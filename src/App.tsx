import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import type { AccountInfo } from '@azure/msal-browser';
import { loadConfig, missingConfig, type AppConfig } from './lib/config';
import * as auth from './lib/auth';
import { GraphClient, GraphError, crawlPhotos, resolveFolder, refreshThumb, type CrawlProgress, type FolderRef, type PhotoItem } from './lib/graph';
import { extractReference, blobToCanvas, loadFaceModels, type ReferenceFace, type FaceObs } from './lib/face';
import { classify, scoreFace, similarityPercent, SENSITIVITY_PRESETS, type FaceHit, type MatchBand } from './lib/matching';
import { matchWithFaceGroup, type MatchSource } from './lib/faceGroups';
import { runFaceSearch } from './lib/search';
import { downloadOne, downloadZip } from './lib/download';
import CameraModal from './components/CameraModal';
import { photosFromFiles, countFolders } from './lib/localFolder';
import { loadApiPhotos } from './lib/photoApi';

type Phase = 'loading' | 'setup' | 'signedOut' | 'connecting' | 'connected' | 'denied' | 'error';
type Preset = keyof typeof SENSITIVITY_PRESETS;
interface Result { faces: FaceObs[]; error?: string }
interface Match { photo: PhotoItem; best: FaceHit; band: MatchBand; faceCount: number; confirmed: boolean; via: MatchSource }

const MOCK = import.meta.env.DEV && new URLSearchParams(window.location.search).has('mock');

const BAND_LABEL: Record<MatchBand, string> = { strong: 'Strong match', likely: 'Likely match', review: 'Needs review', none: 'No match' };

export default function App() {
  const [cfg, setCfg] = useState<AppConfig | null>(null);
  const [phase, setPhase] = useState<Phase>('loading');
  const [account, setAccount] = useState<AccountInfo | null>(null);
  const [message, setMessage] = useState<string>('');
  const clientRef = useRef<GraphClient | null>(null);
  const [folder, setFolder] = useState<FolderRef | null>(null);
  const [photos, setPhotos] = useState<PhotoItem[]>([]);
  const [crawl, setCrawl] = useState<CrawlProgress | null>(null);
  const [indexing, setIndexing] = useState(false);
  const [source, setSource] = useState<'sharepoint' | 'local' | 'cloud' | null>(null);
  const [cloudState, setCloudState] = useState<'idle' | 'loading' | 'unavailable'>('idle');
  const [authError, setAuthError] = useState('');
  const [srcTab, setSrcTab] = useState<'folder' | 'sharepoint' | 'device'>('folder');
  // Optional per-device overrides of the configured sources (not secret; stored in this browser only).
  const readLS = (k: string) => { try { return localStorage.getItem(k) ?? ''; } catch { return ''; } };
  const writeLS = (k: string, v: string) => { try { v ? localStorage.setItem(k, v) : localStorage.removeItem(k); } catch { /* ignore */ } };
  const [customLink, setCustomLink] = useState(() => readLS('apf.folderLink'));
  const [customSp, setCustomSp] = useState(() => readLS('apf.sharePointUrl'));
  const [linkDraft, setLinkDraft] = useState('');
  const [spDraft, setSpDraft] = useState('');
  const folderInputRef = useRef<HTMLInputElement>(null);
  const filesInputRef = useRef<HTMLInputElement>(null);

  const [references, setReferences] = useState<ReferenceFace[]>([]);
  const reference = references[0] ?? null;
  // Learning from the employee's corrections (session memory only).
  const [confirmed, setConfirmed] = useState<Map<string, Float32Array>>(new Map());
  const [rejected, setRejected] = useState<Map<string, Float32Array[]>>(new Map());
  const [viewMode, setViewMode] = useState<'grid' | 'list'>(() => { try { return (localStorage.getItem('apf.view2') as 'grid' | 'list') || 'list'; } catch { return 'list'; } });
  type SortKey = 'match' | 'name' | 'folder' | 'faces';
  const [sort, setSort] = useState<{ key: SortKey; dir: 1 | -1 }>({ key: 'match', dir: -1 });
  const sortBy = (key: SortKey) => setSort((s0) => (s0.key === key ? { key, dir: (s0.dir * -1) as 1 | -1 } : { key, dir: key === 'match' || key === 'faces' ? -1 : 1 }));
  const [thorough, setThorough] = useState(true);
  const [refBusy, setRefBusy] = useState(false);
  const [refError, setRefError] = useState('');
  const [camera, setCamera] = useState(false);

  const [searching, setSearching] = useState(false);
  const [searchDone, setSearchDone] = useState(false);
  const [phaseInfo, setPhaseInfo] = useState<{ phase: 'quick' | 'refine'; total: number; done: number } | null>(null);
  const [startedAt, setStartedAt] = useState(0);
  const [results, setResults] = useState<Map<string, Result>>(new Map());
  const [smartGroup, setSmartGroup] = useState<boolean>(() => { try { return localStorage.getItem('apf.smart') !== '0'; } catch { return true; } });
  const [processed, setProcessed] = useState(0);
  const [preset, setPreset] = useState<Preset>('balanced');
  const [filter, setFilter] = useState<'all' | MatchBand | 'p70' | 'p90'>('all');
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [preview, setPreview] = useState<PhotoItem | null>(null);
  const [zipState, setZipState] = useState<{ done: number; total: number } | null>(null);
  const [toast, setToast] = useState('');
  const abortRef = useRef<AbortController | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);
  const selfieRef = useRef<HTMLInputElement>(null);
  // Phones and tablets: open the device's own front camera directly (no browser camera permission needed).
  const isTouchDevice = typeof window !== 'undefined' && window.matchMedia?.('(pointer: coarse)').matches && /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent);
  const takeSelfie = () => (isTouchDevice ? selfieRef.current?.click() : setCamera(true));

  // ---------- boot ----------
  useEffect(() => {
    (async () => {
      if (MOCK) {
        const mock = await import('./dev/mock');
        setCfg(mock.mockConfig);
        clientRef.current = mock.mockClient();
        setAccount(mock.mockAccount as AccountInfo);
        setPhase('signedOut');
        return;
      }
      const c = await loadConfig();
      setCfg(c);
      if (missingConfig(c).length) return setPhase('setup');
      clientRef.current = new GraphClient(auth.getGraphToken);
      try {
        const acc = await auth.initAuth(c);
        setAccount(acc);
        if (acc) setSrcTab('sharepoint');
      } catch (e) {
        const msg = (e as Error).message || '';
        setSrcTab('sharepoint');
        setAuthError(
          /access_denied|consent|AADSTS65001|AADSTS90094/i.test(msg)
            ? 'Microsoft 365 sign-in for this app needs one-time approval from your IT team. Until then, use a downloaded folder below.'
            : `Sign-in did not complete: ${msg}`,
        );
      }
      setPhase('signedOut');
    })();
    loadFaceModels().catch(() => {}); // warm up in background
  }, []);

  const folderLink = customLink || cfg?.photoFolderLink || '';
  const isHttps = (v: string) => { try { return new URL(v).protocol === 'https:'; } catch { return false; } };
  const saveFolderLink = () => {
    const v = linkDraft.trim();
    if (!isHttps(v)) return setToast('Please paste a full https:// folder link.');
    writeLS('apf.folderLink', v); setCustomLink(v); setLinkDraft(''); setToast('Folder link saved on this device.');
  };
  const resetFolderLink = () => { writeLS('apf.folderLink', ''); setCustomLink(''); setToast('Back to the default event folder.'); };
  const saveSpLink = () => {
    const v = spDraft.trim();
    if (!isHttps(v) || !/sharepoint/i.test(new URL(v).hostname)) return setToast('Please paste a SharePoint or OneDrive for Business folder link.');
    writeLS('apf.sharePointUrl', v); setCustomSp(v); setSpDraft(''); setToast('SharePoint folder saved on this device. Click Connect to use it.');
  };
  const resetSpLink = () => { writeLS('apf.sharePointUrl', ''); setCustomSp(''); setToast('Back to the default SharePoint folder.'); };

  // ---------- connect & index ----------
  const connect = useCallback(async () => {
    if (!cfg || !clientRef.current) return;
    if (!account) return auth.signIn();
    setPhase('connecting');
    setAuthError('');
    setSource('sharepoint');
    setMessage('Checking your access to the event photo folder…');
    try {
      const f = await resolveFolder(clientRef.current, customSp || cfg.sharePointFolderUrl);
      setFolder(f);
      setPhase('connected');
      setIndexing(true);
      setPhotos([]);
      const all = await crawlPhotos(clientRef.current, f, (p, batch) => {
        setCrawl(p);
        if (batch.length) setPhotos((prev) => prev.concat(batch));
      });
      setPhotos(all);
      setIndexing(false);
    } catch (e) {
      setIndexing(false);
      if (e instanceof GraphError && (e.code === 'accessDenied' || e.status === 403)) {
        setMessage(e.message);
        setPhase('denied');
      } else {
        setMessage((e as Error).message);
        setPhase('error');
      }
    }
  }, [cfg, account, customSp]);

  const handleLocalFiles = (files: FileList | null) => {
    if (!files || !files.length) return;
    abortRef.current?.abort();
    const list = photosFromFiles(files);
    if (!list.length) {
      setToast('No JPG, PNG, WEBP or HEIC photos were found in what you selected.');
      return;
    }
    setSource('local');
    setFolder({ driveId: 'local', itemId: 'local', name: list[0].folderPath.split('/')[0] || 'Selected photos' });
    setPhotos(list);
    setCrawl({ foldersScanned: countFolders(list), foldersQueued: 0, photosFound: list.length, currentFolder: '' });
    setIndexing(false);
    setResults(new Map());
    setSelected(new Set());
    setProcessed(0);
   
    setSearchDone(false);
    setPhase('connected');
  };

  // Default source: the shared OneDrive folder served by the photo-folder API (no download, no sign-in).
  const connectCloud = useCallback(async () => {
    if (!cfg?.photoApiUrl) return;
    setCloudState('loading');
    try {
      const r = await loadApiPhotos(cfg.photoApiUrl);
      if (!r || !r.photos.length) { setCloudState('unavailable'); return; }
      setSource('cloud');
      setFolder({ driveId: 'api', itemId: 'api', name: r.index.folderName });
      setPhotos(r.photos);
      setCrawl({ foldersScanned: r.index.folders, foldersQueued: 0, photosFound: r.photos.length, currentFolder: '' });
      setIndexing(false);
      setResults(new Map()); setSelected(new Set()); setProcessed(0); setSearchDone(false);
      setPhase('connected');
      setCloudState('idle');
    } catch {
      setCloudState('unavailable');
    }
  }, [cfg]);
  const cloudTried = useRef(false);
  useEffect(() => {
    if (phase === 'signedOut' && cfg?.photoApiUrl && !account && !cloudTried.current) {
      cloudTried.current = true;
      connectCloud();
    }
  }, [phase, cfg, account, connectCloud]);

  // Auto-connect right after returning from Microsoft sign-in.
  const autoTried = useRef(false);
  useEffect(() => {
    if (phase === 'signedOut' && account && !MOCK && !autoTried.current) {
      autoTried.current = true;
      connect();
    }
  }, [phase, account, connect]);

  // ---------- reference photo ----------
  const handleReference = async (blob: Blob) => {
    setCamera(false);
    setRefBusy(true);
    setRefError('');
    try {
      const canvas = await blobToCanvas(blob, 1280);
      const ref = await extractReference(canvas);
      setReferences((prev) => [...prev, ref].slice(0, 3));
      if (ref.faceCount > 1) setToast(`${ref.faceCount} faces found — using the largest one. For best results use a photo of just you.`);
    } catch (e) {
      setRefError((e as Error).message);
    } finally {
      setRefBusy(false);
    }
  };

  const clearFaceData = () => {
    abortRef.current?.abort();
    setReferences([]);
    setConfirmed(new Map());
    setRejected(new Map());
    setResults(new Map());
    setSelected(new Set());
    setProcessed(0);
   
    setSearchDone(false);
    setToast('Your face data has been cleared from this device.');
  };

  // ---------- search ----------
  /**
   * Scans only photos not analysed yet (or that failed), unless `rescan` is set. Adding more
   * reference photos or answering Me / Not me never needs a new scan — results re-rank instantly.
   */
  const startSearch = async (rescan = false) => {
    if (!reference || !photos.length) return;
    const todo = rescan ? photos : photos.filter((p) => !results.get(p.id) || results.get(p.id)!.error);
    if (!todo.length) { setToast('All photos are already scanned — results update instantly as you add photos or answer Me / Not me.'); return; }
    const ac = new AbortController();
    abortRef.current = ac;
    setSearching(true);
    setSearchDone(false);
    setStartedAt(Date.now());
    if (rescan) {
      setResults(new Map());
      setSelected(new Set());
      setProcessed(0);
     
      setConfirmed(new Map());
      setRejected(new Map());
    } else {
      setProcessed(photos.length - todo.length);
    }
    try {
      await runFaceSearch(source === 'sharepoint' ? clientRef.current : null, todo, (r, phase) => {
        if (phase === 'quick') setProcessed((n) => n + 1);
        setPhaseInfo((pi) => (pi ? { ...pi, done: pi.done + 1 } : pi));
        setResults((prev) => {
          return new Map(prev).set(r.photo.id, { faces: r.faces, error: r.error });
        });
      }, ac.signal, { thorough, onPhase: (phase, total) => setPhaseInfo({ phase, total, done: 0 }) });
      setSearchDone(true);
    } catch (e) {
      if ((e as Error).name !== 'AbortError') setToast((e as Error).message);
    } finally {
      setSearching(false);
      setPhaseInfo(null);
    }
  };

  // ---------- derived ----------
  const facesDetected = useMemo(() => { let n = 0; results.forEach((r) => (n += r.faces.length)); return n; }, [results]);
  const sens = SENSITIVITY_PRESETS[preset];
  const photoById = useMemo(() => new Map(photos.map((p) => [p.id, p])), [photos]);
  // Everything known about the person: reference photos + faces confirmed as "Me".
  const refDescs = useMemo(() => [...references.flatMap((r) => [r.descriptor, ...(r.extra ?? [])]), ...confirmed.values()], [references, confirmed]);
  const negDescs = useMemo(() => [...rejected.values()].flat(), [rejected]);
  // Smart grouping (Google Photos-style face group) — recomputed lazily so scanning stays smooth.
  const deferredResults = useDeferredValue(results);
  const matches = useMemo(() => {
    const list: Match[] = [];
    if (!refDescs.length) return list;
    const faces: { photoId: string; index: number; descriptor: Float32Array; clothing?: Float32Array }[] = [];
    const confIdx = new Map<string, number>();
    deferredResults.forEach((r, id) => {
      const conf = confirmed.get(id);
      r.faces.forEach((f, i) => {
        faces.push({ photoId: id, index: i, descriptor: f.descriptor, clothing: f.clothing });
        if (conf && f.descriptor === conf) confIdx.set(id, i);
      });
    });
    const found = smartGroup
      ? matchWithFaceGroup(faces, { sens, refs: refDescs, negatives: negDescs, confirmed: confIdx })
      : matchWithFaceGroup(faces, { sens, refs: refDescs, negatives: negDescs, confirmed: confIdx, rounds: 0, outfit: false });
    found.forEach((m, id) => {
      const photo = photoById.get(id);
      const r = deferredResults.get(id);
      if (!photo || !r || !Number.isFinite(m.distance)) return;
      const band = m.via === 'confirmed' ? 'strong' : classify(m.distance, sens);
      if (band === 'none') return;
      list.push({ photo, best: { distance: m.distance, box: r.faces[m.index].box }, band, faceCount: r.faces.length, confirmed: m.via === 'confirmed', via: m.via });
    });
    return list.sort((a, b) => a.best.distance - b.best.distance);
  }, [deferredResults, sens, photoById, refDescs, negDescs, confirmed, smartGroup]);

  // "Me" / "Not me": the closest face in that photo becomes a positive or negative example.
  const bestFaceOf = (id: string): FaceObs | null => {
    const r = results.get(id);
    if (!r?.faces.length) return null;
    const m = matches.find((x) => x.photo.id === id);
    if (m) { const f = r.faces.find((x) => x.box === m.best.box); if (f) return f; }
    return r.faces.reduce((a, b) => (scoreFace(b.descriptor, refDescs, negDescs) < scoreFace(a.descriptor, refDescs, negDescs) ? b : a));
  };
  const markMe = (id: string) => {
    const f = bestFaceOf(id);
    if (!f) return;
    setConfirmed((prev) => new Map(prev).set(id, f.descriptor));
    setToast('Thanks — using this photo to find more of you.');
  };
  const markNotMe = (id: string) => {
    const f = bestFaceOf(id);
    if (!f) return;
    setConfirmed((prev) => { const n = new Map(prev); n.delete(id); return n; });
    setRejected((prev) => new Map(prev).set(id, [...(prev.get(id) ?? []), f.descriptor]));
    setSelected((prev) => { const n = new Set(prev); n.delete(id); return n; });
    setToast('Removed. Similar-looking faces will be filtered out.');
  };
  const setView = (v: 'grid' | 'list') => { setViewMode(v); try { localStorage.setItem('apf.view2', v); } catch { /* ignore */ } };
  const pct = (m: Match) => (m.confirmed ? 100 : similarityPercent(m.best.distance));
  const filtered = filter === 'all' ? matches
    : filter === 'p70' ? matches.filter((m) => pct(m) >= 70)
    : filter === 'p90' ? matches.filter((m) => pct(m) >= 90)
    : matches.filter((m) => m.band === filter);
  const coll = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
  const visible = [...filtered].sort((a, b) => {
    const k = sort.key;
    const v = k === 'match' ? pct(a) - pct(b) || b.best.distance - a.best.distance
      : k === 'faces' ? a.faceCount - b.faceCount
      : k === 'name' ? coll.compare(a.photo.name, b.photo.name)
      : coll.compare(a.photo.folderPath, b.photo.folderPath) || coll.compare(a.photo.name, b.photo.name);
    return v * sort.dir;
  });
  const pctCounts = { p70: matches.filter((m) => pct(m) >= 70).length, p90: matches.filter((m) => pct(m) >= 90).length };
  const counts = useMemo(() => {
    const c = { strong: 0, likely: 0, review: 0 };
    matches.forEach((m) => (c[m.band as 'strong'] += 1));
    return c;
  }, [matches]);
  const failedCount = useMemo(() => [...results.values()].filter((r) => r.error).length, [results]);

  // Keep selection limited to current matches when sensitivity changes.
  useEffect(() => {
    const ids = new Set(matches.map((m) => m.photo.id));
    setSelected((prev) => {
      const next = new Set([...prev].filter((id) => ids.has(id)));
      return next.size === prev.size ? prev : next;
    });
  }, [matches]);

  const toggle = (id: string) =>
    setSelected((prev) => {
      const n = new Set(prev);
      n.has(id) ? n.delete(id) : n.add(id);
      return n;
    });

  const doZip = async () => {
    if (!selected.size) return;
    const list = matches.filter((m) => selected.has(m.photo.id)).map((m) => m.photo);
    setZipState({ done: 0, total: list.length });
    try {
      const { failed } = await downloadZip(clientRef.current, list, (done, total) => setZipState({ done, total }));
      setToast(failed.length ? `ZIP ready. ${failed.length} photo(s) could not be downloaded: ${failed.slice(0, 3).join(', ')}` : `ZIP ready — ${list.length} original photo(s).`);
    } catch (e) {
      setToast(`ZIP download failed: ${(e as Error).message}`);
    } finally {
      setZipState(null);
    }
  };

  const doOne = async (p: PhotoItem) => {
    setToast(`Downloading ${p.name}…`);
    try {
      await downloadOne(clientRef.current, p);
      setToast(`Downloaded ${p.name}`);
    } catch (e) {
      setToast((e as Error).message);
    }
  };

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(''), 6000);
    return () => clearTimeout(t);
  }, [toast]);

  // ---------- render ----------
  if (phase === 'loading') return <div className="boot"><div className="spinner" />Loading AI Photo Finder…</div>;

  const connected = phase === 'connected';
  const progressPct = photos.length ? Math.round((processed / photos.length) * 100) : 0;
  const refinePct = phaseInfo?.phase === 'refine' && phaseInfo.total ? Math.round((phaseInfo.done / phaseInfo.total) * 100) : 0;
  const eta = (() => {
    if (!searching || !phaseInfo || phaseInfo.done < 5) return '';
    const elapsed = (Date.now() - startedAt) / 1000;
    const remaining = phaseInfo.phase === 'quick' ? photos.length - processed : phaseInfo.total - phaseInfo.done;
    const perItem = elapsed / Math.max(1, phaseInfo.phase === 'quick' ? phaseInfo.done : phaseInfo.done + photos.length);
    const secs = Math.round(remaining * perItem);
    return secs > 90 ? ` · about ${Math.round(secs / 60)} min left` : secs > 0 ? ` · about ${secs}s left` : '';
  })();

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <span className="logo" aria-hidden="true">◎</span>
          <div>
            <div className="brand-name">{cfg?.appName ?? 'AI Photo Finder'}</div>
            <div className="brand-sub">Find your event photos in seconds</div>
          </div>
        </div>
        {account && (
          <div className="user">
            <span className="avatar">{(account.name ?? account.username ?? '?').slice(0, 1).toUpperCase()}</span>
            <span className="user-name">{account.name ?? account.username}</span>
            {!MOCK && <button className="btn btn-ghost-light btn-sm" onClick={() => { clearFaceData(); auth.signOut(); }}>Sign out</button>}
          </div>
        )}
      </header>

      <main className="container">
        {phase === 'setup' && cfg && (
          <section className="card setup">
            <h2>Administrator setup required</h2>
            <p>This deployment is missing the following settings:</p>
            <ul>{missingConfig(cfg).map((m) => <li key={m}>{m}</li>)}</ul>
            <p>See <b>docs/ADMIN_SETUP.md</b> in the repository for the Microsoft Entra ID registration steps.</p>
          </section>
        )}

        {phase !== 'setup' && (
          <>
            <section className="hero">
              <h1>Find My Event Photos</h1>
              <p>{cfg?.photoFolderLink
                ? <>Get the event photos, add a selfie, and we'll search every folder of <b>{folder?.name ?? 'VYBE 2026'}</b> for photos of you — right on your device.</>
                : <>Sign in with your company Microsoft 365 account, add a selfie, and we'll search every folder of <b>{folder?.name ?? 'VYBE 2026'}</b> for photos of you.</>}</p>
            </section>

            <section className="steps">
              {/* Step 1 */}
              <div className={`card step ${connected ? 'done' : ''}`}>
                <div className="step-no">1</div>
                <h3>Choose your photos</h3>
                {connected ? (
                  <>
                    <div className="status ok">● {source === 'local' ? 'Using photos from this device:' : source === 'cloud' ? 'Connected to shared folder' : 'Connected to'} <b>{folder?.name}</b></div>
                    <p className="muted">
                      {indexing
                        ? `Indexing folders… ${crawl?.foldersScanned ?? 0} folder(s) scanned, ${photos.length} photo(s) found`
                        : `${photos.length.toLocaleString()} photo(s) in ${crawl?.foldersScanned ?? 1} folder(s)`}
                    </p>
                    {indexing && <div className="bar"><span className="bar-indeterminate" /></div>}
                    <button className="link small" onClick={() => { setPhase('signedOut'); setSource(null); setPhotos([]); setFolder(null); setResults(new Map()); setSelected(new Set()); setProcessed(0); setSearchDone(false); }}>Change photo source</button>
                  </>
                ) : (
                  <>
                    <div className="src-tabs" role="tablist" aria-label="Photo source">
                      {([
                        ['folder', 'Event folder'],
                        ['sharepoint', 'Company SharePoint'],
                        ['device', 'My device'],
                      ] as const).map(([k, label]) => (
                        <button key={k} role="tab" aria-selected={srcTab === k} className={`src-tab ${srcTab === k ? 'active' : ''}`} onClick={() => setSrcTab(k)}>
                          {label}{k === 'folder' && <span className="src-default">Default</span>}
                        </button>
                      ))}
                    </div>

                    {srcTab === 'folder' && cfg?.photoApiUrl && (
                      <>
                        <p className="muted small">Photos load straight from the shared <b>VYBE 2026</b> folder — no download, no sign-in.</p>
                        <button className="btn btn-primary btn-lg" onClick={connectCloud} disabled={cloudState === 'loading'}>
                          {cloudState === 'loading' ? 'Loading event photos…' : 'Load event photos'}
                        </button>
                        {cloudState === 'unavailable' && <div className="alert alert-warn">The shared folder isn't available right now. Use the download option below instead.</div>}
                        <div className="or"><span>or download</span></div>
                      </>
                    )}
                    {srcTab === 'folder' && (
                      <>
                        <ol className="howto">
                          <li>Click <b>Open the photo folder</b> → <b>Download</b>, then unzip the file.</li>
                          <li>Click <b>Browse folder</b> and pick the unzipped folder.</li>
                        </ol>
                        {folderLink ? (
                          <a className="btn btn-primary btn-lg" href={folderLink} target="_blank" rel="noreferrer" style={{ marginBottom: 8 }}>Open the photo folder ↗</a>
                        ) : (
                          <div className="alert alert-warn">No photo folder link is set yet. Add one below.</div>
                        )}
                        <button className="btn btn-primary" style={{ width: '100%' }} onClick={() => folderInputRef.current?.click()}>Browse folder</button>
                        <details className="change-src" open={!folderLink}>
                          <summary>Use a different folder link</summary>
                          <p className="muted small">Paste a shared OneDrive, SharePoint or Google Drive folder link. It is saved on this device only.</p>
                          <div className="inline-form">
                            <input type="url" placeholder="https://1drv.ms/f/…" value={linkDraft} onChange={(e) => setLinkDraft(e.target.value)} aria-label="Folder link" />
                            <button className="btn btn-outline" onClick={saveFolderLink}>Save</button>
                          </div>
                          {customLink && <button className="link small" onClick={resetFolderLink}>Reset to the default event folder</button>}
                        </details>
                      </>
                    )}

                    {srcTab === 'sharepoint' && (
                      <>
                        <p className="muted small">Search the company SharePoint folder directly, with no download. Uses the official Microsoft sign-in page. Needs one-time IT approval of this app.</p>
                        <button className="btn btn-primary btn-lg" onClick={connect} disabled={phase === 'connecting'}>
                          {phase === 'connecting' ? 'Connecting…' : 'Connect to Company SharePoint'}
                        </button>
                        {phase === 'connecting' && <p className="muted small">{message}</p>}
                        {authError && <div className="alert alert-warn">{authError}</div>}
                        <details className="change-src">
                          <summary>Use a different SharePoint folder</summary>
                          <p className="muted small">Paste the SharePoint or OneDrive for Business folder link. It is saved on this device only.</p>
                          <div className="inline-form">
                            <input type="url" placeholder="https://<company>.sharepoint.com/…" value={spDraft} onChange={(e) => setSpDraft(e.target.value)} aria-label="SharePoint folder link" />
                            <button className="btn btn-outline" onClick={saveSpLink}>Save</button>
                          </div>
                          {customSp && <button className="link small" onClick={resetSpLink}>Reset to the default SharePoint folder</button>}
                        </details>
                      </>
                    )}

                    {srcTab === 'device' && (
                      <>
                        <p className="muted small">Pick a folder (with all sub-folders) or individual photos already on this computer or phone.</p>
                        <div className="btn-row">
                          <button className="btn btn-primary" style={{ flex: 1 }} onClick={() => folderInputRef.current?.click()}>Browse folder</button>
                          <button className="btn btn-outline" onClick={() => filesInputRef.current?.click()}>Select photos</button>
                        </div>
                      </>
                    )}
                    <p className="muted small">{srcTab === 'sharepoint' ? 'Photos are read with your own Microsoft 365 permissions.' : 'Photos stay on your device; nothing is uploaded.'}</p>
                    <input ref={folderInputRef} type="file" hidden multiple
                      {...({ webkitdirectory: '', directory: '' } as Record<string, string>)}
                      onChange={(e) => { handleLocalFiles(e.target.files); e.target.value = ''; }} />
                    <input ref={filesInputRef} type="file" hidden multiple accept="image/*,.heic,.heif"
                      onChange={(e) => { handleLocalFiles(e.target.files); e.target.value = ''; }} />
                  </>
                )}
                {phase === 'denied' && <div className="alert alert-error"><b>Access denied.</b> {message} <button className="link" onClick={() => setPhase('signedOut')}>Use a downloaded folder instead</button></div>}
                {phase === 'error' && <div className="alert alert-error">{message} <button className="link" onClick={() => setPhase('signedOut')}>Try again or use a downloaded folder</button></div>}
              </div>

              {/* Step 2 */}
              <div className={`card step ${reference ? 'done' : ''} ${!connected ? 'locked' : ''}`}>
                <div className="step-no">2</div>
                <h3>Add your reference photo</h3>
                {references.length > 0 && (
                  <div className="refs">
                    {references.map((r, i) => (
                      <div className="ref-chip" key={i}>
                        <img src={r.preview} alt={`Reference ${i + 1}`} />
                        <button className="ref-x" aria-label="Remove this reference photo" onClick={() => setReferences((prev) => prev.filter((_, j) => j !== i))}>✕</button>
                      </div>
                    ))}
                    <div className="status ok">● {references.length} reference photo{references.length > 1 ? 's' : ''}</div>
                  </div>
                )}
                {references.length > 0 && (() => {
                  const last = references[references.length - 1].quality;
                  return last.level === 'good'
                    ? <div className="quality good">✓ Great photo — clear, well lit and facing the camera.</div>
                    : <div className="quality fair"><b>Usable, but it could be better:</b><ul>{last.tips.map((t) => <li key={t}>{t}</li>)}</ul>Retake it, or add another photo for better accuracy.</div>;
                })()}
                {references.length < 3 && (
                  <>
                    {references.length === 0 ? (
                      <div className="tips">
                        <div className="tips-title">For the best results</div>
                        <ul>
                          <li>☀️ Face a window or light — no strong shadows</li>
                          <li>🙂 Look straight at the camera, face filling the oval</li>
                          <li>🕶️ Remove sunglasses, mask or cap</li>
                          <li>👤 Only you in the photo</li>
                          <li>📸 Tip: add 2–3 photos (front, slight left, slight right)</li>
                        </ul>
                      </div>
                    ) : (
                      <p className="muted">Optional: add {3 - references.length} more photo{3 - references.length > 1 ? 's' : ''} — a slightly different angle, or with/without glasses — to find more of your photos.</p>
                    )}
                    <div className="btn-row">
                      <button className="btn btn-outline" disabled={!connected || refBusy} onClick={() => fileRef.current?.click()}>Upload Reference Photo</button>
                      <button className="btn btn-outline" disabled={!connected || refBusy} onClick={takeSelfie}>Take a Selfie</button>
                      <input ref={selfieRef} type="file" accept="image/*" capture="user" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) handleReference(f); e.target.value = ''; }} />
                    </div>
                    <input ref={fileRef} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) handleReference(f); e.target.value = ''; }} />
                    {refBusy && <p className="muted small"><span className="spinner sm" /> Checking your photo…</p>}
                    {refError && <div className="alert alert-warn">{refError}</div>}
                  </>
                )}
                {refBusy && references.length >= 3 && <p className="muted small"><span className="spinner sm" /> Checking your photo…</p>}
              </div>

              {/* Step 3 */}
              <div className={`card step ${searchDone ? 'done' : ''} ${!reference || !connected ? 'locked' : ''}`}>
                <div className="step-no">3</div>
                <h3>Search all folders</h3>
                <div className="btn-row">
                  {searching ? (
                    <button className="btn btn-outline" onClick={() => abortRef.current?.abort()}>Stop search</button>
                  ) : (
                    <button className="btn btn-primary btn-lg" disabled={!reference || indexing || !photos.length} onClick={() => startSearch(false)}>
                      {searchDone ? (results.size < photos.length ? 'Scan new photos' : '✓ All photos scanned') : 'Start Face Search'}
                    </button>
                  )}
                </div>
                {indexing && reference && <p className="muted small">Waiting for the folder index to finish…</p>}
                <label className="toggle-row small">
                  <input type="checkbox" checked={thorough} onChange={(e) => setThorough(e.target.checked)} disabled={searching} />
                  <span><b>Group-photo mode</b> — after the quick scan, takes a closer look only at group photos to find small faces</span>
                </label>
                <p className="muted small">Your photo is compared with event photos on this device only. Face data is not uploaded or saved.</p>
                {(searching || searchDone) && (
                  <>
                    <div className="bar"><span style={{ width: `${progressPct}%` }} /></div>
                    <p className="muted small">
                      <b>Quick scan:</b> {processed.toLocaleString()} of {photos.length.toLocaleString()} photos ({progressPct}%){phaseInfo?.phase === 'quick' ? eta : ''}
                    </p>
                    {phaseInfo?.phase === 'refine' && (
                      <>
                        <div className="bar"><span style={{ width: `${refinePct}%` }} /></div>
                        <p className="muted small"><b>Group-photo close-ups:</b> {phaseInfo.done} of {phaseInfo.total}{eta} — matches keep appearing below</p>
                      </>
                    )}
                    {searching && <p className="muted small">💡 You can review and download matches while the scan continues.</p>}
                    {searchDone && !searching && <button className="link small" onClick={() => startSearch(true)}>Re-scan all photos</button>}
                  </>
                )}
              </div>
            </section>

            <section className="stats">
              <Stat label="Photos Scanned" value={processed} sub={photos.length ? `of ${photos.length.toLocaleString()}` : ''} />
              <Stat label="Faces Detected" value={facesDetected} />
              <Stat label="Matches Found" value={matches.length} sub={matches.length ? `${counts.strong} strong · ${counts.review} to review` : ''} />
              <Stat label="Selected Photographs" value={selected.size} />
            </section>

            {(matches.length > 0 || searchDone) && (
              <section className="card results">
                <div className="results-head">
                  <div>
                    <h2>Your matching photos</h2>
                    <p className="muted small">Scores are similarity indicators, not identity verification. Tap <b>✓ Me</b> or <b>✕ Not me</b> on any photo — the search learns from your answers and updates instantly.</p>
                    <label className="smart-toggle small" title="Like Google Photos: faces that closely match several of your confident matches are added to your face group, and outfit colour helps with borderline faces.">
                      <input type="checkbox" checked={smartGroup} onChange={(e) => { setSmartGroup(e.target.checked); try { localStorage.setItem('apf.smart', e.target.checked ? '1' : '0'); } catch { /* ignore */ } }} />
                      <span>Smart grouping (Google Photos-style)</span>
                    </label>
                    {(confirmed.size > 0 || rejected.size > 0) && <p className="learn-note small">Learning from {confirmed.size} confirmed and {rejected.size} rejected photo(s).</p>}
                  </div>
                  <div className="controls">
                    <div className="seg" role="group" aria-label="View">
                      <button className={viewMode === 'grid' ? 'on' : ''} onClick={() => setView('grid')} aria-pressed={viewMode === 'grid'}>▦ Grid</button>
                      <button className={viewMode === 'list' ? 'on' : ''} onClick={() => setView('list')} aria-pressed={viewMode === 'list'}>☰ List</button>
                    </div>
                    <label className="small">Sort{' '}
                      <select value={`${sort.key}:${sort.dir}`} onChange={(e) => { const [k, d] = e.target.value.split(':'); setSort({ key: k as SortKey, dir: Number(d) as 1 | -1 }); }}>
                        <option value="match:-1">Match: highest first</option>
                        <option value="match:1">Match: lowest first</option>
                        <option value="name:1">File name: A → Z</option>
                        <option value="name:-1">File name: Z → A</option>
                        <option value="folder:1">Folder: A → Z</option>
                        <option value="folder:-1">Folder: Z → A</option>
                        <option value="faces:-1">Faces: most first</option>
                        <option value="faces:1">Faces: fewest first</option>
                      </select>
                    </label>
                    <label className="small">Sensitivity{' '}
                      <select value={preset} onChange={(e) => setPreset(e.target.value as Preset)}>
                        <option value="strict">Strict</option>
                        <option value="balanced">Balanced</option>
                        <option value="relaxed">Relaxed</option>
                      </select>
                    </label>
                  </div>
                </div>
                <div className="toolbar">
                  <div className="chips">
                    {(['all', 'strong', 'likely', 'review'] as const).map((f) => (
                      <button key={f} className={`chip ${filter === f ? 'active' : ''}`} onClick={() => setFilter(f)}>
                        {f === 'all' ? `All (${matches.length})` : `${BAND_LABEL[f]} (${counts[f]})`}
                      </button>
                    ))}
                    <span className="chip-sep" aria-hidden="true" />
                    {(['p70', 'p90'] as const).map((f) => (
                      <button key={f} className={`chip chip-pct ${filter === f ? 'active' : ''}`} onClick={() => setFilter(f)} title={`Photos with ${f === 'p70' ? 70 : 90}% or higher similarity`}>
                        {f === 'p70' ? '≥ 70%' : '≥ 90%'} ({pctCounts[f]})
                      </button>
                    ))}
                  </div>
                  <div className="btn-row">
                    <button className="btn btn-ghost btn-sm" onClick={() => setSelected(new Set(visible.map((m) => m.photo.id).concat([...selected])))} disabled={!visible.length}>Select all</button>
                    <button className="btn btn-ghost btn-sm" onClick={() => setSelected(new Set())} disabled={!selected.size}>Deselect all</button>
                    <button className="btn btn-primary btn-sm" onClick={doZip} disabled={!selected.size || !!zipState}>
                      {zipState ? `Preparing ZIP ${zipState.done}/${zipState.total}…` : `Download selected (${selected.size}) as ZIP`}
                    </button>
                  </div>
                </div>
                {searchDone && matches.length === 0 && (
                  <div className="empty">No matching photos found. Try the <b>Relaxed</b> sensitivity or a clearer reference photo.</div>
                )}
                {failedCount > 0 && searchDone && <p className="muted small">{failedCount} photo(s) could not be analysed (no preview available or no access).</p>}
                {viewMode === 'grid' ? (
                  <div className="grid">
                    {visible.map((m) => (
                      <Tile key={m.photo.id} m={m} checked={selected.has(m.photo.id)}
                        onToggle={() => toggle(m.photo.id)} onOpen={() => setPreview(m.photo)} onDownload={() => doOne(m.photo)}
                        onMe={() => markMe(m.photo.id)} onNotMe={() => markNotMe(m.photo.id)} client={clientRef.current} />
                    ))}
                  </div>
                ) : (
                  <div className="list" role="table" aria-label="Matching photos">
                    <div className="list-head" role="row">
                      <span />
                      <span>Photo</span>
                      {([['name', 'File name'], ['folder', 'Folder'], ['match', 'Match'], ['faces', 'Faces']] as const).map(([k, label]) => (
                        <button key={k} className={`sort-h ${sort.key === k ? 'on' : ''}`} onClick={() => sortBy(k)} aria-sort={sort.key === k ? (sort.dir === 1 ? 'ascending' : 'descending') : 'none'}>
                          {label} <span className="arrow">{sort.key === k ? (sort.dir === 1 ? '▲' : '▼') : '↕'}</span>
                        </button>
                      ))}
                      <span>Actions</span>
                    </div>
                    {visible.map((m) => (
                      <Row key={m.photo.id} m={m} checked={selected.has(m.photo.id)}
                        onToggle={() => toggle(m.photo.id)} onOpen={() => setPreview(m.photo)} onDownload={() => doOne(m.photo)}
                        onMe={() => markMe(m.photo.id)} onNotMe={() => markNotMe(m.photo.id)} client={clientRef.current} />
                    ))}
                  </div>
                )}
              </section>
            )}

            <section className="privacy muted small">
              🔒 Privacy: face matching runs entirely in your browser. Your reference photos and the face data of event photos are kept in this tab's memory only and are deleted when you close this tab or click{' '}
              <button className="link" onClick={clearFaceData}>Clear my face data</button>. Photos are read with your own Microsoft 365 permissions.
            </section>
          </>
        )}
      </main>

      <footer className="moments footer-banner" aria-label="Group pics example">
        <div className="moments-title">📸 Group pics Example</div>
        <img src={`${import.meta.env.BASE_URL}footer-banner.jpg`} alt="Group pics example" loading="lazy" />
      </footer>

      {camera && <CameraModal onCapture={handleReference} onClose={() => setCamera(false)} />}
      {preview && (
        <PreviewModal photo={preview} result={results.get(preview.id)} sens={sens} refDescs={refDescs} negDescs={negDescs} checked={selected.has(preview.id)}
          onToggle={() => toggle(preview.id)} onDownload={() => doOne(preview)} onClose={() => setPreview(null)} client={clientRef.current} />
      )}
      {toast && <div className="toast" role="status">{toast}</div>}
    </div>
  );
}

function Stat({ label, value, sub }: { label: string; value: number; sub?: string }) {
  return (
    <div className="stat">
      <div className="stat-label">{label}</div>
      <div className="stat-value">{value.toLocaleString()}</div>
      <div className="stat-sub">{sub || '\u00a0'}</div>
    </div>
  );
}

function useThumb(photo: PhotoItem, client: GraphClient | null, large = false) {
  const initial = (large ? photo.thumbLarge?.url : photo.thumbSmall?.url) ?? photo.thumbSmall?.url ?? '';
  const [src, setSrc] = useState(initial);
  useEffect(() => {
    if (!photo.file) return;
    const url = URL.createObjectURL(photo.file);
    setSrc(url);
    return () => URL.revokeObjectURL(url);
  }, [photo.file]);
  const retried = useRef(false);
  const onError = async () => {
    if (retried.current || !client || photo.file || photo.apiBase) return;
    retried.current = true;
    const t = await refreshThumb(client, photo).catch(() => undefined);
    if (t?.url) setSrc(t.url);
  };
  return { src, onError };
}

type ItemProps = { m: Match; checked: boolean; onToggle: () => void; onOpen: () => void; onDownload: () => void; onMe: () => void; onNotMe: () => void; client: GraphClient | null };

function Feedback({ m, onMe, onNotMe }: { m: Match; onMe: () => void; onNotMe: () => void }) {
  return (
    <div className="fb">
      <button className={`fb-btn me ${m.confirmed ? 'on' : ''}`} onClick={onMe} title="Yes, this is me">✓ Me</button>
      <button className="fb-btn notme" onClick={onNotMe} title="Not me — hide and learn">✕ Not me</button>
    </div>
  );
}

/** Face crop cut from the already-loaded thumbnail (no extra download). */
function FaceCrop({ src, box }: { src: string; box: FaceHit['box'] }) {
  const [aspect, setAspect] = useState(0); // height / width of the photo
  const pad = 0.4;
  const bw = box.width * (1 + 2 * pad);
  const bx = Math.max(0, box.x - box.width * pad);
  const cy = box.y + box.height / 2; // face centre (relative)
  // container is square = bw of photo width; img scaled so that bw maps to 100% of container
  const scale = 100 / bw; // img width in % of container
  const left = -(bx / bw) * 100;
  const top = aspect ? -(cy * aspect / bw) * 100 + 50 : 0; // % of container width
  return (
    <span className="facecrop" aria-hidden="true">
      <img src={src} alt="" onLoad={(e) => setAspect(e.currentTarget.naturalHeight / e.currentTarget.naturalWidth)}
        style={{ width: `${scale}%`, left: `${left}%`, top: `${top}%`, visibility: aspect ? 'visible' : 'hidden' }} />
    </span>
  );
}

function Tile(props: ItemProps) {
  const { m, checked } = props;
  const { photo, best, band } = m;
  const { src, onError } = useThumb(photo, props.client);
  return (
    <div className={`tile ${checked ? 'selected' : ''}`}>
      <button className="tile-img" onClick={props.onOpen} aria-label={`Preview ${photo.name}`}>
        {src ? <img src={src} alt={photo.name} loading="lazy" onError={onError} /> : <div className="noimg">No preview</div>}
        <span className={`badge badge-${band}`}>{m.confirmed ? '✓ Confirmed' : `${similarityPercent(best.distance)}% · ${BAND_LABEL[band]}`}</span>{VIA_LABEL[m.via] && <span className="via-tag" title={VIA_TITLE[m.via]}>{VIA_LABEL[m.via]}</span>}
        {m.faceCount > 1 && <span className="faces-pill">👥 {m.faceCount}</span>}
      </button>
      <label className="tile-check">
        <input type="checkbox" checked={checked} onChange={props.onToggle} aria-label={`Select ${photo.name}`} />
      </label>
      <div className="tile-meta">
        <div className="tile-name" title={photo.name}>{photo.name}</div>
        <div className="tile-path" title={photo.folderPath}>📁 {photo.folderPath}</div>
        <div className="tile-actions">
          <Feedback m={m} onMe={props.onMe} onNotMe={props.onNotMe} />
          <button className="link small" onClick={props.onDownload}>Download</button>
        </div>
      </div>
    </div>
  );
}

function Row(props: ItemProps) {
  const { m, checked } = props;
  const { photo, best, band } = m;
  const { src, onError } = useThumb(photo, props.client);
  return (
    <div className={`row ${checked ? 'selected' : ''}`} role="row">
      <label className="row-check"><input type="checkbox" checked={checked} onChange={props.onToggle} aria-label={`Select ${photo.name}`} /></label>
      <button className="row-thumb" onClick={props.onOpen} aria-label={`Preview ${photo.name}`}>
        {src ? <img src={src} alt="" loading="lazy" onError={onError} /> : <span className="noimg">–</span>}
        {src && <FaceCrop src={src} box={best.box} />}
      </button>
      <span className="row-name" title={photo.name}>{photo.name}</span>
      <span className="row-path" title={photo.folderPath}>📁 {photo.folderPath}</span>
      <span><span className={`badge inline badge-${band}`}>{m.confirmed ? '✓ Confirmed' : `${similarityPercent(best.distance)}% · ${BAND_LABEL[band]}`}</span>{VIA_LABEL[m.via] && <span className="via-tag" title={VIA_TITLE[m.via]}>{VIA_LABEL[m.via]}</span>}</span>
      <span className="row-faces">{m.faceCount}</span>
      <span className="row-actions">
        <Feedback m={m} onMe={props.onMe} onNotMe={props.onNotMe} />
        <button className="btn btn-ghost btn-sm" onClick={props.onDownload}>Download</button>
      </span>
    </div>
  );
}

const VIA_LABEL: Partial<Record<MatchSource, string>> = { group: '👥 Face group', outfit: '👕 Outfit match' };
const VIA_TITLE: Partial<Record<MatchSource, string>> = {
  group: 'Closely matches several of your confident matches (found the way Google Photos builds face groups).',
  outfit: 'Borderline face, but the outfit matches your other photos from the event. Please check.',
};

function PreviewModal(props: { photo: PhotoItem; result?: Result; sens: typeof SENSITIVITY_PRESETS.balanced; refDescs: Float32Array[]; negDescs: Float32Array[]; checked: boolean; onToggle: () => void; onDownload: () => void; onClose: () => void; client: GraphClient | null }) {
  const { photo, result, sens } = props;
  const { src, onError } = useThumb(photo, props.client, true);
  useEffect(() => {
    const k = (e: KeyboardEvent) => e.key === 'Escape' && props.onClose();
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, [props]);
  return (
    <div className="modal-backdrop" onClick={props.onClose} role="dialog" aria-modal="true" aria-label="Photo preview">
      <div className="modal preview" onClick={(e) => e.stopPropagation()}>
        <div className="modal-head">
          <div>
            <h3>{photo.name}</h3>
            <div className="muted small">📁 {photo.folderPath}</div>
          </div>
          <button className="icon-btn" onClick={props.onClose} aria-label="Close">✕</button>
        </div>
        <div className="preview-img">
          <div className="preview-inner">
            <img src={src} alt={photo.name} onError={onError} />
            {result?.faces.map((f, i) => {
              const h = { distance: scoreFace(f.descriptor, props.refDescs, props.negDescs), box: f.box };
              const band = Number.isFinite(h.distance) ? classify(h.distance, sens) : 'none';
              return (
                <span key={i} className={`facebox ${band}`} title={band !== 'none' ? `${similarityPercent(h.distance)}% similarity` : ''}
                  style={{ left: `${h.box.x * 100}%`, top: `${h.box.y * 100}%`, width: `${h.box.width * 100}%`, height: `${h.box.height * 100}%` }} />
              );
            })}
          </div>
        </div>
        <div className="modal-actions">
          <label className="consent"><input type="checkbox" checked={props.checked} onChange={props.onToggle} /> <span>Select this photo</span></label>
          <button className="btn btn-primary" onClick={props.onDownload}>{photo.file ? 'Save copy' : 'Download original'}</button>
          {photo.webUrl && !photo.file && <a className="btn btn-ghost" href={photo.webUrl} target="_blank" rel="noreferrer">Open in SharePoint</a>}
        </div>
      </div>
    </div>
  );
}

