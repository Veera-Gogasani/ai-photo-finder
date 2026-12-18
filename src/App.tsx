import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { AccountInfo } from '@azure/msal-browser';
import { loadConfig, missingConfig, type AppConfig } from './lib/config';
import * as auth from './lib/auth';
import { GraphClient, GraphError, crawlPhotos, resolveFolder, refreshThumb, type CrawlProgress, type FolderRef, type PhotoItem } from './lib/graph';
import { extractReference, blobToCanvas, loadFaceModels, type ReferenceFace } from './lib/face';
import { bestHit, classify, similarityPercent, SENSITIVITY_PRESETS, type FaceHit, type MatchBand } from './lib/matching';
import { runFaceSearch } from './lib/search';
import { downloadOne, downloadZip } from './lib/download';
import CameraModal from './components/CameraModal';
import { photosFromFiles, countFolders } from './lib/localFolder';
import { loadApiPhotos } from './lib/photoApi';

type Phase = 'loading' | 'setup' | 'signedOut' | 'connecting' | 'connected' | 'denied' | 'error';
type Preset = keyof typeof SENSITIVITY_PRESETS;
interface Result { hits: FaceHit[]; best: FaceHit | null; error?: string }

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

  const [reference, setReference] = useState<ReferenceFace | null>(null);
  const [refBusy, setRefBusy] = useState(false);
  const [refError, setRefError] = useState('');
  const [camera, setCamera] = useState(false);
  const [consent, setConsent] = useState(false);

  const [searching, setSearching] = useState(false);
  const [searchDone, setSearchDone] = useState(false);
  const [results, setResults] = useState<Map<string, Result>>(new Map());
  const [processed, setProcessed] = useState(0);
  const [facesDetected, setFacesDetected] = useState(0);
  const [preset, setPreset] = useState<Preset>('balanced');
  const [filter, setFilter] = useState<'all' | MatchBand>('all');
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
    setFacesDetected(0);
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
      setResults(new Map()); setSelected(new Set()); setProcessed(0); setFacesDetected(0); setSearchDone(false);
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
      setReference(ref);
      if (ref.faceCount > 1) setToast(`${ref.faceCount} faces found — using the largest one. For best results use a photo of just you.`);
    } catch (e) {
      setReference(null);
      setRefError((e as Error).message);
    } finally {
      setRefBusy(false);
    }
  };

  const clearFaceData = () => {
    abortRef.current?.abort();
    setReference(null);
    setResults(new Map());
    setSelected(new Set());
    setProcessed(0);
    setFacesDetected(0);
    setSearchDone(false);
    setToast('Your face data has been cleared from this device.');
  };

  // ---------- search ----------
  const startSearch = async () => {
    if (!reference || !photos.length) return;
    const ac = new AbortController();
    abortRef.current = ac;
    setSearching(true);
    setSearchDone(false);
    setResults(new Map());
    setSelected(new Set());
    setProcessed(0);
    setFacesDetected(0);
    try {
      await runFaceSearch(source === 'sharepoint' ? clientRef.current : null, photos, reference.descriptor, (r) => {
        setProcessed((n) => n + 1);
        setFacesDetected((n) => n + r.hits.length);
        setResults((prev) => new Map(prev).set(r.photo.id, { hits: r.hits, best: bestHit(r.hits), error: r.error }));
      }, ac.signal);
      setSearchDone(true);
    } catch (e) {
      if ((e as Error).name !== 'AbortError') setToast((e as Error).message);
    } finally {
      setSearching(false);
    }
  };

  // ---------- derived ----------
  const sens = SENSITIVITY_PRESETS[preset];
  const photoById = useMemo(() => new Map(photos.map((p) => [p.id, p])), [photos]);
  const matches = useMemo(() => {
    const list: { photo: PhotoItem; best: FaceHit; band: MatchBand }[] = [];
    results.forEach((r, id) => {
      if (!r.best) return;
      const band = classify(r.best.distance, sens);
      const photo = photoById.get(id);
      if (band !== 'none' && photo) list.push({ photo, best: r.best, band });
    });
    return list.sort((a, b) => a.best.distance - b.best.distance);
  }, [results, sens, photoById]);
  const visible = filter === 'all' ? matches : matches.filter((m) => m.band === filter);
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
                    <button className="link small" onClick={() => { setPhase('signedOut'); setSource(null); setPhotos([]); setFolder(null); setResults(new Map()); setSelected(new Set()); setProcessed(0); setFacesDetected(0); setSearchDone(false); }}>Change photo source</button>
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
                {reference ? (
                  <div className="ref">
                    <img src={reference.preview} alt="Your reference face" />
                    <div>
                      <div className="status ok">● Face detected</div>
                      <button className="link" onClick={() => setReference(null)}>Change photo</button>
                    </div>
                  </div>
                ) : (
                  <>
                    <p className="muted">A clear, front-facing photo of just you works best.</p>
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
              </div>

              {/* Step 3 */}
              <div className={`card step ${searchDone ? 'done' : ''} ${!reference || !connected ? 'locked' : ''}`}>
                <div className="step-no">3</div>
                <h3>Search all folders</h3>
                <label className="consent">
                  <input type="checkbox" checked={consent} onChange={(e) => setConsent(e.target.checked)} />
                  <span>I agree to my photo being compared with event photos on this device. Face data is not uploaded or saved.</span>
                </label>
                <div className="btn-row">
                  {searching ? (
                    <button className="btn btn-outline" onClick={() => abortRef.current?.abort()}>Stop search</button>
                  ) : (
                    <button className="btn btn-primary btn-lg" disabled={!reference || !consent || indexing || !photos.length} onClick={startSearch}>
                      {searchDone ? 'Search again' : 'Start Face Search'}
                    </button>
                  )}
                </div>
                {indexing && reference && <p className="muted small">Waiting for the folder index to finish…</p>}
                {(searching || searchDone) && (
                  <>
                    <div className="bar"><span style={{ width: `${progressPct}%` }} /></div>
                    <p className="muted small">{processed.toLocaleString()} of {photos.length.toLocaleString()} photos analysed ({progressPct}%)</p>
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
                    <p className="muted small">Scores are similarity indicators, not identity verification. Please review each photo before downloading.</p>
                  </div>
                  <div className="controls">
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
                <div className="grid">
                  {visible.map(({ photo, best, band }) => (
                    <Tile key={photo.id} photo={photo} best={best} band={band} checked={selected.has(photo.id)}
                      onToggle={() => toggle(photo.id)} onOpen={() => setPreview(photo)} onDownload={() => doOne(photo)} client={clientRef.current} />
                  ))}
                </div>
              </section>
            )}

            <section className="privacy muted small">
              🔒 Privacy: face matching runs entirely in your browser. Your reference face and the face data of event photos are kept in memory only and are deleted when you close this tab or click{' '}
              <button className="link" onClick={clearFaceData}>Clear my face data</button>. Photos are read with your own Microsoft 365 permissions.
            </section>
          </>
        )}
      </main>

      {camera && <CameraModal onCapture={handleReference} onClose={() => setCamera(false)} />}
      {preview && (
        <PreviewModal photo={preview} result={results.get(preview.id)} sens={sens} checked={selected.has(preview.id)}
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

function Tile(props: { photo: PhotoItem; best: FaceHit; band: MatchBand; checked: boolean; onToggle: () => void; onOpen: () => void; onDownload: () => void; client: GraphClient | null }) {
  const { photo, best, band, checked } = props;
  const { src, onError } = useThumb(photo, props.client);
  return (
    <div className={`tile ${checked ? 'selected' : ''}`}>
      <button className="tile-img" onClick={props.onOpen} aria-label={`Preview ${photo.name}`}>
        {src ? <img src={src} alt={photo.name} loading="lazy" onError={onError} /> : <div className="noimg">No preview</div>}
        <span className={`badge badge-${band}`}>{similarityPercent(best.distance)}% · {BAND_LABEL[band]}</span>
      </button>
      <label className="tile-check">
        <input type="checkbox" checked={checked} onChange={props.onToggle} aria-label={`Select ${photo.name}`} />
      </label>
      <div className="tile-meta">
        <div className="tile-name" title={photo.name}>{photo.name}</div>
        <div className="tile-path" title={photo.folderPath}>📁 {photo.folderPath}</div>
        <button className="link small" onClick={props.onDownload}>Download</button>
      </div>
    </div>
  );
}

function PreviewModal(props: { photo: PhotoItem; result?: Result; sens: typeof SENSITIVITY_PRESETS.balanced; checked: boolean; onToggle: () => void; onDownload: () => void; onClose: () => void; client: GraphClient | null }) {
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
            {result?.hits.map((h, i) => {
              const band = classify(h.distance, sens);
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
