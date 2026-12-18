import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react';
import type { AccountInfo } from '@azure/msal-browser';
import { loadConfig, missingConfig, type AppConfig } from './lib/config';
import * as auth from './lib/auth';
import { GraphClient, GraphError, crawlPhotos, resolveFolder, refreshThumb, type CrawlProgress, type FolderRef, type PhotoItem } from './lib/graph';
import { extractReference, blobToCanvas, loadFaceModels, type ReferenceFace, type FaceObs } from './lib/face';
import { adaptiveSensitivity, centroid, classify, faceScore, similarityPercent, SENSITIVITY_PRESETS, type FaceHit, type MatchBand } from './lib/matching';
import { matchWithFaceGroup, type MatchSource } from './lib/faceGroups';
import { runFaceSearch } from './lib/search';
import { downloadOne, downloadZip } from './lib/download';
import CameraModal from './components/CameraModal';
import { photosFromFiles, countFolders, filesFromDrop } from './lib/localFolder';
import { cosinePercent, discoverEngine, engineHealth, instantMatch, type EngineHealth, type EngineMatch } from './lib/engine';
import { cloudIndexMeta, loadCloudIndex, matchCloud, selfieCode, type CloudIndexMeta } from './lib/cloudSearch';
import { loadApiPhotos } from './lib/photoApi';

type Phase = 'loading' | 'setup' | 'signedOut' | 'connecting' | 'connected' | 'denied' | 'error';
type Preset = keyof typeof SENSITIVITY_PRESETS;
interface Result { faces: FaceObs[]; error?: string }
interface Match { photo: PhotoItem; best: FaceHit; band: MatchBand; faceCount: number; confirmed: boolean; via: MatchSource; engineFace?: string }

const MOCK = import.meta.env.DEV && new URLSearchParams(window.location.search).has('mock');

const BAND_LABEL: Record<MatchBand, string> = { strong: 'Strong match', likely: 'Likely match', review: 'To check', none: 'No match' };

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
  const refBlobs = useRef<Blob[]>([]); // reference photos as JPEG, for the instant engine (memory only)
  const [engine, setEngine] = useState<{ url: string; health: EngineHealth } | null>(null);
  const [instant, setInstant] = useState<EngineMatch[] | null>(null);
  const [instantBusy, setInstantBusy] = useState(false);
  const [instantMsg, setInstantMsg] = useState('');
  const [cloudMeta, setCloudMeta] = useState<CloudIndexMeta | null>(null);
  const refCodes = useRef(new Map<Blob, Float32Array>()); // selfie face codes (memory only)
  const [instantPos, setInstantPos] = useState<string[]>([]);
  const [instantNeg, setInstantNeg] = useState<string[]>([]);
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
  const [tookSecs, setTookSecs] = useState(0);
  const phaseClock = useRef({ start: 0, base: 0 }); // when the current phase began, and items done before it
  const matchRefs = useRef<{ refs: Float32Array[]; negs: Float32Array[]; strong: number; review: number }>({ refs: [], negs: [], strong: 0.42, review: 0.57 });
  const [, setTick] = useState(0); // re-render once a second while scanning so speed / time left stay live
  const [results, setResults] = useState<Map<string, Result>>(new Map());
  const [adaptive, setAdaptive] = useState<boolean>(() => { try { return localStorage.getItem('apf.adaptive') !== '0'; } catch { return true; } });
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

  const [dragging, setDragging] = useState(false);
  const onDropFolder = async (e: React.DragEvent) => {
    e.preventDefault();
    setDragging(false);
    if (connected) return;
    setToast('Reading the dropped folder…');
    const { files, relPaths } = await filesFromDrop(e.dataTransfer);
    handleLocalFiles(files, relPaths);
  };
  const handleLocalFiles = (files: FileList | File[] | null, relPaths?: Map<File, string>) => {
    if (!files || !files.length) return;
    abortRef.current?.abort();
    const list = photosFromFiles(files, relPaths);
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
  // Look for the instant-search engine once photos come from the shared folder; refresh its status while it indexes.
  useEffect(() => {
    if (!cfg?.photoApiUrl) return;
    let stop = false;
    const look = async () => {
      const e = engine ? await engineHealth(engine.url).then((h) => (h ? { url: engine.url, health: h } : null)) : await discoverEngine(cfg.photoApiUrl!);
      if (!stop) setEngine(e);
    };
    look();
    const t = setInterval(look, engine?.health.indexing ? 15000 : 60000);
    return () => { stop = true; clearInterval(t); };
  }, [cfg?.photoApiUrl, engine?.url, engine?.health.indexing]);

  // Cloud face index (built by GitHub Actions): preferred whenever it exists.
  useEffect(() => {
    if (!cfg?.photoApiUrl) return;
    let stop = false;
    const look = async () => { const m = await cloudIndexMeta(cfg.photoApiUrl!); if (!stop) setCloudMeta(m); };
    look();
    const t = setInterval(look, 120000);
    return () => { stop = true; clearInterval(t); };
  }, [cfg?.photoApiUrl]);

  const runInstant = async (pos = instantPos, neg = instantNeg) => {
    if ((!engine && !cloudMeta) || !refBlobs.current.length) return;
    setInstantBusy(true);
    setInstantMsg('');
    try {
      const t0 = Date.now();
      let m: EngineMatch[];
      if (cloudMeta && cfg?.photoApiUrl) {
        const codes: Float32Array[] = [];
        for (const b of refBlobs.current) {
          let c = refCodes.current.get(b);
          if (!c) {
            c = await selfieCode(await blobToCanvas(b, 1280), setInstantMsg);
            refCodes.current.set(b, c);
          }
          codes.push(c);
        }
        setInstantMsg('Comparing with every event photo…');
        m = matchCloud(await loadCloudIndex(cfg.photoApiUrl), codes, pos, neg);
      } else {
        m = await instantMatch(engine!.url, refBlobs.current, pos, neg);
      }
      setInstant(m);
      setSearchDone(true);
      setTookSecs(Math.max(1, Math.round((Date.now() - t0) / 1000)));
    } catch (e) {
      setToast(`${(e as Error).message} You can still use "Scan in my browser".`);
    } finally {
      setInstantBusy(false);
      setInstantMsg('');
    }
  };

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
      const jpeg = await new Promise<Blob | null>((ok) => canvas.toBlob(ok, 'image/jpeg', 0.92));
      setReferences((prev) => {
        const next = [...prev, ref].slice(0, 3);
        if (jpeg && prev.length < 3) refBlobs.current = [...refBlobs.current, jpeg].slice(0, 3);
        return next;
      });
      setInstant(null);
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
    refBlobs.current = [];
    refCodes.current.clear();
    setInstant(null);
    setInstantPos([]);
    setInstantNeg([]);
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
    const startedAtLocal = Date.now();
    setStartedAt(startedAtLocal);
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
      }, ac.signal, {
        thorough,
        onPhase: (phase, total) => { phaseClock.current = { start: Date.now(), base: 0 }; setPhaseInfo({ phase, total, done: 0 }); },
        // Close-ups: skip photos that already have a confident match, do near-misses first.
        borderline: (desc, alt) => {
          const { refs, negs, strong, review } = matchRefs.current;
          const d = faceScore({ descriptor: desc, alt }, refs, negs);
          return d > strong - 0.03 && d <= review + 0.1;
        },
        rankRefine: (faces) => {
          const { refs, negs, strong } = matchRefs.current;
          let best = Infinity;
          for (const f of faces) if (f.score >= 0.5) best = Math.min(best, faceScore(f, refs, negs));
          if (best <= strong) return null;
          return Number.isFinite(best) ? best : 2;
        },
      });
      setSearchDone(true);
    } catch (e) {
      if ((e as Error).name !== 'AbortError') setToast((e as Error).message);
    } finally {
      setTookSecs(Math.round((Date.now() - startedAtLocal) / 1000));
      setSearching(false);
      setPhaseInfo(null);
    }
  };

  // ---------- derived ----------
  const facesDetected = useMemo(() => { let n = 0; results.forEach((r) => (n += r.faces.length)); return n; }, [results]);
  const sens = SENSITIVITY_PRESETS[preset];
  const photoById = useMemo(() => new Map(photos.map((p) => [p.id, p])), [photos]);
  // Everything known about the person: reference photos + faces confirmed as "Me".
  const refDescs = useMemo(() => {
    const base = references.map((r) => r.descriptor);
    const c = centroid(base); // average of 2–3 reference photos, as an extra reference
    return [...references.flatMap((r) => [r.descriptor, ...(r.extra ?? [])]), ...(c ? [c] : []), ...confirmed.values()];
  }, [references, confirmed]);
  const negDescs = useMemo(() => [...rejected.values()].flat(), [rejected]);
  // Smart grouping (Google Photos-style face group) — recomputed lazily so scanning stays smooth.
  const deferredResults = useDeferredValue(results);
  const matches = useMemo(() => {
    const list: Match[] = [];
    if (instant) {
      // Instant engine results (cosine similarity from the stronger server model).
      for (const m of instant) {
        const photo = photoById.get(m.id);
        if (!photo || instantNeg.includes(m.face)) continue;
        const conf = instantPos.includes(m.face);
        const p = conf ? 100 : cosinePercent(m.score);
        list.push({ photo, best: { distance: 0.25 + (1 - p / 100) * 0.875, box: { x: m.box[0], y: m.box[1], width: m.box[2], height: m.box[3] } },
          band: conf ? 'strong' : m.band, faceCount: m.faces, confirmed: conf, via: m.group && !conf ? 'group' : 'reference', engineFace: m.face });
      }
      return list.sort((a, b) => a.best.distance - b.best.distance);
    }
    if (!refDescs.length) return list;
    const faces: { photoId: string; index: number; descriptor: Float32Array; alt?: Float32Array; flip?: Float32Array; clothing?: Float32Array }[] = [];
    const confIdx = new Map<string, number>();
    deferredResults.forEach((r, id) => {
      const conf = confirmed.get(id);
      r.faces.forEach((f, i) => {
        const isConf = !!conf && f.descriptor === conf;
        // Weak detections are usually patterns, decorations or blurred background — not faces.
        if (!isConf && (f.score < 0.5 || Math.min(f.box.width, f.box.height) <= 0)) return;
        faces.push({ photoId: id, index: i, descriptor: f.descriptor, alt: f.alt, flip: f.flip, clothing: f.clothing });
        if (conf && f.descriptor === conf) confIdx.set(id, i);
      });
    });
    // Adaptive thresholds from how far everyone else's faces are from you (needs ~150+ faces).
    const live = adaptive ? adaptiveSensitivity(faces.map((f) => faceScore(f, refDescs)), sens) : sens;
    const found = smartGroup
      ? matchWithFaceGroup(faces, { sens: live, refs: refDescs, negatives: negDescs, confirmed: confIdx })
      : matchWithFaceGroup(faces, { sens: live, refs: refDescs, negatives: negDescs, confirmed: confIdx, rounds: 0, outfit: false });
    found.forEach((m, id) => {
      const photo = photoById.get(id);
      const r = deferredResults.get(id);
      if (!photo || !r || !Number.isFinite(m.distance)) return;
      const band = m.via === 'confirmed' ? 'strong' : classify(m.distance, live);
      if (band === 'none') return;
      list.push({ photo, best: { distance: m.distance, box: r.faces[m.index].box }, band, faceCount: r.faces.length, confirmed: m.via === 'confirmed', via: m.via });
    });
    return list.sort((a, b) => a.best.distance - b.best.distance);
  }, [deferredResults, sens, photoById, refDescs, negDescs, confirmed, smartGroup, adaptive, instant, instantPos, instantNeg]);
  matchRefs.current = { refs: refDescs, negs: negDescs, strong: sens.strong, review: sens.review };
  useEffect(() => {
    if (!searching) return;
    const t = setInterval(() => setTick((n) => n + 1), 1000);
    return () => clearInterval(t);
  }, [searching]);

  // "Me" / "Not me": the closest face in that photo becomes a positive or negative example.
  const bestFaceOf = (id: string): FaceObs | null => {
    const r = results.get(id);
    if (!r?.faces.length) return null;
    const m = matches.find((x) => x.photo.id === id);
    if (m) { const f = r.faces.find((x) => x.box === m.best.box); if (f) return f; }
    return r.faces.reduce((a, b) => (faceScore(b, refDescs, negDescs) < faceScore(a, refDescs, negDescs) ? b : a));
  };
  const markMe = (id: string) => {
    const em = instant && matches.find((x) => x.photo.id === id)?.engineFace;
    if (em) {
      const pos = [...new Set([...instantPos, em])];
      setInstantPos(pos);
      setToast('Thanks — using this photo to find more of you.');
      runInstant(pos, instantNeg);
      return;
    }
    const f = bestFaceOf(id);
    if (!f) return;
    setConfirmed((prev) => new Map(prev).set(id, f.descriptor));
    setToast('Thanks — using this photo to find more of you.');
  };
  const markNotMe = (id: string) => {
    const em = instant && matches.find((x) => x.photo.id === id)?.engineFace;
    if (em) {
      const neg = [...new Set([...instantNeg, em])];
      const pos = instantPos.filter((k) => k !== em);
      setInstantNeg(neg);
      setInstantPos(pos);
      setSelected((prev) => { const n = new Set(prev); n.delete(id); return n; });
      setToast('Removed. Similar-looking faces will be filtered out.');
      runInstant(pos, neg);
      return;
    }
    const f = bestFaceOf(id);
    if (!f) return;
    setConfirmed((prev) => { const n = new Map(prev); n.delete(id); return n; });
    setRejected((prev) => new Map(prev).set(id, [...(prev.get(id) ?? []), f.descriptor]));
    setSelected((prev) => { const n = new Set(prev); n.delete(id); return n; });
    setToast('Removed. Similar-looking faces will be filtered out.');
  };
  const setView = (v: 'grid' | 'list') => { setViewMode(v); try { localStorage.setItem('apf.view2', v); } catch { /* ignore */ } };
  const pct = (m: Match) => (m.confirmed ? 100 : similarityPercent(m.best.distance));
  // Default view shows only confident matches; weak ones live in "To check".
  const filtered = filter === 'all' ? matches.filter((m) => m.band !== 'review')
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
  // Live speed and time left for the current phase.
  const rate = (() => {
    if (!searching || !phaseInfo || phaseInfo.done < 3 || !phaseClock.current.start) return 0;
    return phaseInfo.done / Math.max(1, (Date.now() - phaseClock.current.start) / 60000); // photos per minute
  })();
  const secsLeft = (() => {
    if (!rate || !phaseInfo) return 0;
    const remaining = phaseInfo.phase === 'quick' ? photos.length - processed : phaseInfo.total - phaseInfo.done;
    return Math.round((remaining / rate) * 60);
  })();
  const eta = secsLeft > 90 ? ` · about ${Math.round(secsLeft / 60)} min left` : secsLeft > 0 ? ` · about ${secsLeft}s left` : '';

  const stepState = (n: 1 | 2 | 3) => {
    const done = n === 1 ? connected : n === 2 ? !!reference : searchDone;
    const locked = n === 2 ? !connected : n === 3 ? !reference || !connected : false;
    return done ? 'done' : locked ? 'locked' : 'active';
  };
  const confident = counts.strong + counts.likely;

  return (
    <div className="app">
      <header className="topbar">
        <div className="brand">
          <span className="logo" aria-hidden="true"><Brackets /><span className="logo-dot" /></span>
          <div>
            <div className="brand-name">{cfg?.appName ?? 'AI Photo Finder'}</div>
            <div className="brand-sub">{folder?.name ?? 'VYBE 2026'} event photos</div>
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
      {searching && (
        <div className="topline" role="progressbar" aria-label="Search progress" aria-valuemin={0} aria-valuemax={100}
          aria-valuenow={phaseInfo?.phase === 'refine' ? refinePct : progressPct}>
          <span style={{ width: `${phaseInfo?.phase === 'refine' ? refinePct : progressPct}%` }} />
        </div>
      )}

      {phase === 'setup' && cfg && (
        <main className="container">
          <section className="panel setup">
            <h2>Administrator setup required</h2>
            <p>This deployment is missing the following settings:</p>
            <ul>{missingConfig(cfg).map((m) => <li key={m}>{m}</li>)}</ul>
            <p>See <b>docs/ADMIN_SETUP.md</b> in the repository for the Microsoft Entra ID registration steps.</p>
          </section>
        </main>
      )}

      {phase !== 'setup' && (
        <>
          <section className="hero">
            <div className="hero-inner">
              <div className="hero-copy">
                <h1>Find every photo you're in.</h1>
                <p>Add a selfie and we'll look through all {photos.length ? photos.length.toLocaleString() : ''} photos of <b>{folder?.name ?? 'VYBE 2026'}</b>, including group shots, and show only the ones with your face. Matching runs on your device.</p>
              </div>
              <ScanStage face={references[0]?.preview} scanning={searching} pct={progressPct} found={confident} done={searchDone} />
            </div>
          </section>

          <main className={`workspace ${searchDone && matches.length ? 'has-results' : ''}`}>
            <div className="stepper">
                {/* Step 1 */}
                <section className={`step ${stepState(1)} ${dragging ? 'drag' : ''}`}
                  onDragOver={(e) => { if (!connected && e.dataTransfer.types.includes('Files')) { e.preventDefault(); setDragging(true); } }}
                  onDragLeave={(e) => { if (!e.currentTarget.contains(e.relatedTarget as Node)) setDragging(false); }}
                  onDrop={onDropFolder}>
                  {dragging && <div className="drop-hint">Drop the photo folder here. All sub-folders are included.</div>}
                  <div className="step-mark">{connected ? '✓' : '1'}</div>
                  <div className="step-body">
                    <h3>Choose the photos</h3>
                    {connected ? (
                      <>
                        <p className="status ok">{source === 'local' ? 'Photos from this device' : source === 'cloud' ? 'Shared event folder' : 'Company SharePoint'}: <b>{folder?.name}</b></p>
                        <p className="muted small">
                          {indexing
                            ? `Indexing… ${crawl?.foldersScanned ?? 0} folder(s), ${photos.length} photo(s) so far`
                            : `${photos.length.toLocaleString()} photos in ${crawl?.foldersScanned ?? 1} folder(s)`}
                        </p>
                        {indexing && <div className="bar"><span className="bar-indeterminate" /></div>}
                        <button className="link small" onClick={() => { setPhase('signedOut'); setSource(null); setPhotos([]); setFolder(null); setResults(new Map()); setSelected(new Set()); setProcessed(0); setSearchDone(false); }}>Change photo source</button>
                      </>
                    ) : (
                      <>
                        <div className="src-tabs" role="tablist" aria-label="Photo source">
                          {([
                            ['folder', 'Event folder'],
                            ['sharepoint', 'SharePoint'],
                            ['device', 'My device'],
                          ] as const).map(([k, label]) => (
                            <button key={k} role="tab" aria-selected={srcTab === k} className={`src-tab ${srcTab === k ? 'active' : ''}`} onClick={() => setSrcTab(k)}>{label}</button>
                          ))}
                        </div>

                        {srcTab === 'folder' && cfg?.photoApiUrl && (
                          <>
                            <p className="muted small">Opens the shared <b>VYBE 2026</b> folder directly. No download or sign-in needed.</p>
                            <button className="btn btn-primary btn-lg" onClick={connectCloud} disabled={cloudState === 'loading'}>
                              {cloudState === 'loading' ? 'Loading event photos…' : 'Load event photos'}
                            </button>
                            {cloudState === 'unavailable' && <div className="alert alert-warn">The shared folder isn't available right now. Download it instead, using the steps below.</div>}
                            <div className="or"><span>or use a downloaded copy</span></div>
                          </>
                        )}
                        {srcTab === 'folder' && (
                          <>
                            <ol className="howto">
                              <li>Open the photo folder, click <b>Download</b>, then unzip it.</li>
                              <li>Click <b>Browse folder</b> and pick the unzipped folder.</li>
                            </ol>
                            <div className="btn-row">
                              {folderLink
                                ? <a className="btn btn-outline" href={folderLink} target="_blank" rel="noreferrer">Open photo folder ↗</a>
                                : <div className="alert alert-warn">No photo folder link is set yet. Add one below.</div>}
                              <button className="btn btn-outline" onClick={() => folderInputRef.current?.click()}>Browse folder</button>
                            </div>
                            <details className="change-src" open={!folderLink}>
                              <summary>Use a different folder link</summary>
                              <p className="muted small">Paste a shared OneDrive, SharePoint or Google Drive folder link. It's saved on this device only.</p>
                              <div className="inline-form">
                                <input type="url" placeholder="https://1drv.ms/f/…" value={linkDraft} onChange={(e) => setLinkDraft(e.target.value)} aria-label="Folder link" />
                                <button className="btn btn-outline" onClick={saveFolderLink}>Save</button>
                              </div>
                              {customLink && <button className="link small" onClick={resetFolderLink}>Reset to the event folder</button>}
                            </details>
                          </>
                        )}

                        {srcTab === 'sharepoint' && (
                          <>
                            <p className="muted small">Search the company SharePoint folder with your Microsoft 365 sign-in. Needs one-time IT approval of this app.</p>
                            <button className="btn btn-primary btn-lg" onClick={connect} disabled={phase === 'connecting'}>
                              {phase === 'connecting' ? 'Connecting…' : 'Connect to SharePoint'}
                            </button>
                            {phase === 'connecting' && <p className="muted small">{message}</p>}
                            {authError && <div className="alert alert-warn">{authError}</div>}
                            <details className="change-src">
                              <summary>Use a different SharePoint folder</summary>
                              <p className="muted small">Paste the SharePoint or OneDrive for Business folder link. It's saved on this device only.</p>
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
                            <p className="muted small">Pick a folder (sub-folders included) or individual photos on this computer or phone. Nothing is uploaded.</p>
                            <div className="btn-row">
                              <button className="btn btn-primary" onClick={() => folderInputRef.current?.click()}>Browse folder</button>
                              <button className="btn btn-outline" onClick={() => filesInputRef.current?.click()}>Select photos</button>
                            </div>
                          </>
                        )}
                        <p className="drop-tip small">Tip: you can also drag and drop the unzipped photo folder onto this card.</p>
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
                </section>

                {/* Step 2 */}
                <section className={`step ${stepState(2)}`}>
                  <div className="step-mark">{reference ? '✓' : '2'}</div>
                  <div className="step-body">
                    <h3>Show us your face</h3>
                    {references.length > 0 && (
                      <div className="refs">
                        {references.map((r, i) => (
                          <div className="ref-chip" key={i}>
                            <span className="framed"><img src={r.preview} alt={`Reference ${i + 1}`} /><Brackets /></span>
                            <button className="ref-x" aria-label="Remove this reference photo" onClick={() => { setReferences((prev) => prev.filter((_, j) => j !== i)); refBlobs.current = refBlobs.current.filter((_, j) => j !== i); setInstant(null); }}>✕</button>
                          </div>
                        ))}
                        {references.length < 3 && (
                          <button className="ref-add" disabled={!connected || refBusy} onClick={() => fileRef.current?.click()} aria-label="Add another reference photo">+</button>
                        )}
                      </div>
                    )}
                    {references.length > 0 && (() => {
                      const last = references[references.length - 1].quality;
                      return last.level === 'good'
                        ? <div className="quality good">✓ Clear, well lit and facing the camera.</div>
                        : <div className="quality fair"><b>Usable, but could be clearer:</b><ul>{last.tips.map((t) => <li key={t}>{t}</li>)}</ul>Retake it, or add another photo.</div>;
                    })()}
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
                    ) : references.length < 3 && (
                      <p className="muted small">Optional: add {3 - references.length} more photo{3 - references.length > 1 ? 's' : ''} — a slightly different angle, or with/without glasses — to find more of your photos.</p>
                    )}
                    {references.length < 3 && (
                      <div className="btn-row">
                        <button className="btn btn-outline" disabled={!connected || refBusy} onClick={() => fileRef.current?.click()}>Upload Reference Photo</button>
                        <button className="btn btn-outline" disabled={!connected || refBusy} onClick={takeSelfie}>Take a Selfie</button>
                      </div>
                    )}
                    <input ref={selfieRef} type="file" accept="image/*" capture="user" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) handleReference(f); e.target.value = ''; }} />
                    <input ref={fileRef} type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; if (f) handleReference(f); e.target.value = ''; }} />
                    {refBusy && <p className="muted small"><span className="spinner sm" /> Checking your photo…</p>}
                    {refError && <div className="alert alert-warn">{refError}</div>}
                  </div>
                </section>

                {/* Step 3 */}
                <section className={`step ${stepState(3)}`}>
                  <div className="step-mark">{searchDone ? '✓' : '3'}</div>
                  <div className="step-body">
                    <h3>Search the photos</h3>
                    {(cloudMeta || (engine && engine.health.indexed > 0)) && !searching && (
                      <div className="instant">
                        <div className="instant-head">
                          <span className="bolt" aria-hidden="true">⚡</span>
                          <div>
                            <b>Instant search is on</b>
                            <span>{cloudMeta
                              ? (cloudMeta.photos < cloudMeta.total
                                ? `Indexing photos: ${cloudMeta.photos.toLocaleString()} of ${cloudMeta.total.toLocaleString()} ready`
                                : `${cloudMeta.photos.toLocaleString()} photos ready, ${cloudMeta.faces.toLocaleString()} faces`)
                              : engine!.health.indexing
                                ? `Indexing photos: ${engine!.health.done.toLocaleString()} of ${engine!.health.total.toLocaleString()} ready`
                                : `${engine!.health.indexed.toLocaleString()} photos ready, ${engine!.health.faces.toLocaleString()} faces`}</span>
                          </div>
                        </div>
                        <button className="btn btn-primary btn-lg" disabled={!reference || instantBusy} onClick={() => runInstant()}>
                          {instantBusy ? <><span className="spinner sm light" /> Searching…</> : instant ? 'Search again' : 'Find my photos instantly'}
                        </button>
                        {instantBusy && instantMsg && <p className="muted small instant-msg">{instantMsg}</p>}
                        {instant && !instantBusy && (
                          <p className="instant-done">✓ Found <b>{matches.filter((m) => m.band !== 'review').length}</b> photo{matches.filter((m) => m.band !== 'review').length === 1 ? '' : 's'} with you in {tookSecs || 1}s, using the high-accuracy face model.</p>
                        )}
                        <button className="link small" disabled={!reference} onClick={() => { setInstant(null); startSearch(false); }}>Scan in my browser instead</button>
                      </div>
                    )}
                    {(cloudMeta || (engine && engine.health.indexed > 0)) && !searching ? null : searching ? (
                      <button className="btn btn-outline btn-lg" onClick={() => abortRef.current?.abort()}>Stop search</button>
                    ) : (
                      <button className="btn btn-primary btn-lg" disabled={!reference || indexing || !photos.length} onClick={() => startSearch(false)}>
                        {searchDone ? (results.size < photos.length ? 'Scan new photos' : '✓ All photos scanned') : 'Find my photos'}
                      </button>
                    )}
                    {indexing && reference && <p className="muted small">Waiting for the folder index to finish…</p>}
                    {(searching || (searchDone && !instant)) && (
                      <ScanProgress
                        searching={searching}
                        done={searchDone}
                        phase={phaseInfo?.phase ?? null}
                        scanned={processed}
                        total={photos.length}
                        refineDone={phaseInfo?.phase === 'refine' ? phaseInfo.done : 0}
                        refineTotal={phaseInfo?.phase === 'refine' ? phaseInfo.total : 0}
                        rate={rate}
                        secsLeft={secsLeft}
                        found={confident}
                        faces={facesDetected}
                        took={tookSecs}
                        onRescan={() => startSearch(true)}
                      />
                    )}
                    <details className="options">
                      <summary>Search options</summary>
                      <label className="toggle-row small">
                        <input type="checkbox" checked={thorough} onChange={(e) => setThorough(e.target.checked)} disabled={searching} />
                        <span><b>Group-photo close-ups</b>: take a second, closer look at crowded photos to find small faces</span>
                      </label>
                      <label className="toggle-row small">
                        <input type="checkbox" checked={smartGroup} onChange={(e) => { setSmartGroup(e.target.checked); try { localStorage.setItem('apf.smart', e.target.checked ? '1' : '0'); } catch { /* ignore */ } }} />
                        <span><b>Smart grouping</b>: like Google Photos, also include faces that closely match several of your confident matches</span>
                      </label>
                      <label className="toggle-row small">
                        <input type="checkbox" checked={adaptive} onChange={(e) => { setAdaptive(e.target.checked); try { localStorage.setItem('apf.adaptive', e.target.checked ? '1' : '0'); } catch { /* ignore */ } }} />
                        <span><b>Adaptive matching</b>: compare each face with the whole crowd, so your photos stand out even when your selfie's lighting differs from the event photos</span>
                      </label>
                      <label className="toggle-row small">Sensitivity
                        <select value={preset} onChange={(e) => setPreset(e.target.value as Preset)}>
                          <option value="strict">Strict</option>
                          <option value="balanced">Balanced</option>
                          <option value="relaxed">Relaxed</option>
                        </select>
                      </label>
                    </details>
                  </div>
                </section>
            </div>
            <p className="privacy small">
                🔒 Face matching runs in your browser. Your selfie and face data stay in this tab only and are deleted when you close it, or <button className="link" onClick={clearFaceData}>clear them now</button>.
              </p>

            <section className="results-col" aria-label="Your photos">
              {references.length > 0 && (matches.length > 0 || searching) && (
                <div className="ref-showcase">
                  <div className="ref-showcase-faces">
                    {references.map((r, i) => (
                      <span className="framed" key={i}><img src={r.preview} alt={`Reference photo ${i + 1}`} /><Brackets /></span>
                    ))}
                  </div>
                  <div>
                    <div className="ref-showcase-label">Searching for this face</div>
                    <div className="muted small">{references.length} reference photo{references.length > 1 ? 's' : ''}{confirmed.size ? `, plus ${confirmed.size} photo${confirmed.size > 1 ? 's' : ''} you confirmed` : ''}</div>
                  </div>
                </div>
              )}
              <div className="results-head">
                <div>
                  <h2>{matches.length ? 'Photos with you' : 'Your photos will appear here'}</h2>
                  <div className="metrics">
                    <Metric value={instant ? (cloudMeta?.photos ?? engine?.health.indexed ?? 0) : processed} label={`of ${photos.length.toLocaleString()} scanned`} />
                    <Metric value={instant ? (cloudMeta?.faces ?? engine?.health.faces ?? 0) : facesDetected} label="faces checked" />
                    <Metric value={confident} label="photos with you" strong />
                    {counts.review > 0 && <Metric value={counts.review} label="to check" />}
                  </div>
                </div>
                {matches.length > 0 && (
                  <div className="seg" role="group" aria-label="View">
                    <button className={viewMode === 'grid' ? 'on' : ''} onClick={() => setView('grid')} aria-pressed={viewMode === 'grid'}>Grid</button>
                    <button className={viewMode === 'list' ? 'on' : ''} onClick={() => setView('list')} aria-pressed={viewMode === 'list'}>List</button>
                  </div>
                )}
              </div>

              {matches.length === 0 && (
                <div className="empty">
                  {references.length > 0 ? (
                    <div className="empty-ref">
                      {references.map((r, i) => (
                        <span className={`empty-frame ${i ? 'small' : ''}`} key={i}><img src={r.preview} alt={`Reference photo ${i + 1}`} /><Brackets /></span>
                      ))}
                    </div>
                  ) : <div className="empty-frame" aria-hidden="true"><Brackets /></div>}
                  {references.length > 0 && !searching && !searchDone && <h3>Ready to search for this face</h3>}
                  {searching ? <p>Scanning… photos with your face will show up here as soon as they're found.</p>
                    : searchDone ? <p>No photos with your face yet. Try <b>Relaxed</b> sensitivity in Search options, or add a clearer selfie.</p>
                    : references.length > 0 ? <p>Click <b>Find my photos</b> on the left. Every photo where this face appears, alone or in a group, will show up here.</p>
                    : <p>Only photos where your face is found, alone or in a group, are shown here. Photos without you are never listed.</p>}
                </div>
              )}

              {matches.length > 0 && (
                <>
                  <div className="toolbar">
                    <div className="chips" role="group" aria-label="Filter">
                      {([
                        ['all', `All matches`, confident],
                        ['strong', BAND_LABEL.strong, counts.strong],
                        ['likely', BAND_LABEL.likely, counts.likely],
                        ['p90', '90%+', pctCounts.p90],
                        ['p70', '70%+', pctCounts.p70],
                        ['review', 'To check', counts.review],
                      ] as const).map(([f, label, n]) => (
                        <button key={f} className={`chip ${filter === f ? 'active' : ''} ${f === 'review' ? 'chip-review' : ''}`} onClick={() => setFilter(f)} aria-pressed={filter === f}>
                          {label} <span className="chip-n">{n}</span>
                        </button>
                      ))}
                    </div>
                    <label className="sort small">Sort
                      <select value={`${sort.key}:${sort.dir}`} onChange={(e) => { const [k, d] = e.target.value.split(':'); setSort({ key: k as SortKey, dir: Number(d) as 1 | -1 }); }}>
                        <option value="match:-1">Best match first</option>
                        <option value="match:1">Weakest match first</option>
                        <option value="name:1">File name A–Z</option>
                        <option value="name:-1">File name Z–A</option>
                        <option value="folder:1">Folder A–Z</option>
                        <option value="folder:-1">Folder Z–A</option>
                        <option value="faces:-1">Most faces first</option>
                        <option value="faces:1">Fewest faces first</option>
                      </select>
                    </label>
                  </div>
                  {filter === 'review' && <p className="note">These faces look a bit like you but the match is weak. Mark each with <b>✓ Me</b> or <b>✕ Not me</b>; your answers improve the other results instantly.</p>}
                  {(confirmed.size > 0 || rejected.size > 0) && <p className="learn-note small">Learning from {confirmed.size} confirmed and {rejected.size} rejected photo(s).</p>}
                  {failedCount > 0 && searchDone && <p className="muted small">{failedCount} photo(s) couldn't be analysed (no preview available or no access).</p>}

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
                </>
              )}
            </section>
          </main>

          {matches.length > 0 && (
            <div className={`selection-bar ${selected.size ? 'has' : ''}`} role="region" aria-label="Selection">
              <span className="sel-count"><b>{selected.size}</b> selected</span>
              <button className="btn btn-ghost-light btn-sm" onClick={() => setSelected(new Set(visible.map((m) => m.photo.id).concat([...selected])))} disabled={!visible.length}>Select all {visible.length}</button>
              <button className="btn btn-ghost-light btn-sm" onClick={() => setSelected(new Set())} disabled={!selected.size}>Clear</button>
              <button className="btn btn-primary" onClick={doZip} disabled={!selected.size || !!zipState}>
                {zipState ? `Preparing ZIP ${zipState.done}/${zipState.total}…` : `Download ${selected.size || ''} as ZIP`}
              </button>
            </div>
          )}
        </>
      )}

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

function fmtTime(secs: number) {
  if (secs <= 0) return '–';
  if (secs < 90) return `${secs}s`;
  const m = Math.round(secs / 60);
  return m < 90 ? `${m} min` : `${Math.floor(m / 60)} h ${m % 60} min`;
}

/** Search progress: big percentage, two-stage bar, and live speed / time left / found. */
function ScanProgress(p: { searching: boolean; done: boolean; phase: 'quick' | 'refine' | null; scanned: number; total: number; refineDone: number; refineTotal: number;
  rate: number; secsLeft: number; found: number; faces: number; took: number; onRescan: () => void }) {
  const quickPct = p.total ? Math.round((p.scanned / p.total) * 100) : 0;
  const refinePct = p.refineTotal ? Math.round((p.refineDone / p.refineTotal) * 100) : 0;
  const inRefine = p.phase === 'refine';
  const headline = p.done && !p.searching ? 100 : inRefine ? refinePct : quickPct;
  const label = !p.searching ? (p.done ? 'Search complete' : 'Search stopped')
    : inRefine ? 'Taking a closer look at group photos' : 'Scanning photos for your face';
  return (
    <div className={`scan ${p.searching ? 'running' : ''}`}>
      <div className="scan-top">
        <div className="scan-pct">{headline}<small>%</small></div>
        <div className="scan-label">
          <b>{label}</b>
          <span>{inRefine ? `${p.refineDone.toLocaleString()} of ${p.refineTotal.toLocaleString()} group photos` : `${p.scanned.toLocaleString()} of ${p.total.toLocaleString()} photos`}</span>
        </div>
      </div>
      <div className="scan-track" role="progressbar" aria-valuemin={0} aria-valuemax={100} aria-valuenow={quickPct} aria-label="Quick scan">
        <span className="scan-fill" style={{ width: `${quickPct}%` }} />
      </div>
      <div className="scan-stages">
        <span className={`stage-pill ${quickPct === 100 ? 'ok' : p.searching && !inRefine ? 'now' : ''}`}>1 Quick scan</span>
        <span className="stage-line"><span style={{ width: `${inRefine || p.done ? refinePct || (p.done ? 100 : 0) : 0}%` }} /></span>
        <span className={`stage-pill ${p.done ? 'ok' : inRefine ? 'now' : ''}`}>2 Group close-ups</span>
      </div>
      <div className="scan-stats">
        {p.searching ? (
          <>
            <div><b>{p.rate ? Math.round(p.rate) : '–'}</b><span>photos / min</span></div>
            <div><b>{fmtTime(p.secsLeft)}</b><span>time left</span></div>
          </>
        ) : (
          <>
            <div><b>{p.faces.toLocaleString()}</b><span>faces checked</span></div>
            <div><b>{fmtTime(p.took)}</b><span>time taken</span></div>
          </>
        )}
        <div className="found"><b>{p.found.toLocaleString()}</b><span>photos with you</span></div>
      </div>
      {p.searching && <p className="scan-note">Matches appear in the results below while the search runs.</p>}
      {p.done && !p.searching && <button className="link small" onClick={p.onRescan}>Re-scan all photos</button>}
    </div>
  );
}

/** A small group photo, drawn as simple silhouettes, with one person framed. Abstract on purpose. */
function GroupSketch({ framed, tone }: { framed: number; tone: string }) {
  const people = [18, 38, 58, 78];
  return (
    <svg viewBox="0 0 96 72" className="sketch" aria-hidden="true">
      <rect width="96" height="72" fill={tone} />
      {people.map((x, i) => (
        <g key={i} opacity={i === framed ? 1 : 0.55}>
          <circle cx={x} cy={i % 2 ? 30 : 27} r="7" fill="#dbe4f3" />
          <path d={`M${x - 12} 72 Q${x - 12} ${i % 2 ? 42 : 39} ${x} ${i % 2 ? 41 : 38} Q${x + 12} ${i % 2 ? 42 : 39} ${x + 12} 72 Z`} fill="#dbe4f3" />
        </g>
      ))}
      <g fill="none" stroke="#5eead4" strokeWidth="1.6" strokeLinecap="round">
        {(() => { const x = people[framed], y = framed % 2 ? 30 : 27, r = 11, k = 4; return (
          <path d={`M${x - r} ${y - r + k}V${y - r}H${x - r + k} M${x + r - k} ${y - r}H${x + r}V${y - r + k} M${x - r} ${y + r - k}V${y + r}H${x - r + k} M${x + r - k} ${y + r}H${x + r}V${y + r - k}`} />
        ); })()}
      </g>
    </svg>
  );
}

/** Hero centrepiece: a 3D stack of event photos being scanned, with the employee's own face on top. */
function ScanStage({ face, scanning, pct, found, done }: { face?: string; scanning: boolean; pct: number; found: number; done: boolean }) {
  return (
    <div className={`stage ${scanning ? 'is-scanning' : ''}`} aria-hidden="true">
      <div className="stage-3d">
        <div className="card3d c3"><GroupSketch framed={2} tone="#1d3474" /></div>
        <div className="card3d c2"><GroupSketch framed={0} tone="#213b82" /></div>
        <div className="card3d c1">
          {face ? <img src={face} alt="" /> : <span className="silhouette"><span /><span /></span>}
          <Brackets />
          <span className="beam" />
        </div>
        <div className="stage-floor" />
      </div>
      <div className="stage-caption">
        {scanning ? <><b>{pct}%</b> scanned, <b>{found}</b> photo{found === 1 ? '' : 's'} with you so far</>
          : done ? <><b>{found}</b> photo{found === 1 ? '' : 's'} with you</>
          : face ? 'Ready to search for this face' : 'Your face goes here'}
      </div>
    </div>
  );
}

/** Gentle 3D tilt that follows the pointer (mouse only; off for touch and reduced motion). */
function useTilt<T extends HTMLElement>() {
  const ref = useRef<T>(null);
  const onPointerMove = (e: React.PointerEvent) => {
    if (e.pointerType !== 'mouse' || !ref.current) return;
    const r = ref.current.getBoundingClientRect();
    const x = (e.clientX - r.left) / r.width - 0.5, y = (e.clientY - r.top) / r.height - 0.5;
    ref.current.style.setProperty('--ry', `${(x * 10).toFixed(2)}deg`);
    ref.current.style.setProperty('--rx', `${(-y * 8).toFixed(2)}deg`);
    ref.current.style.setProperty('--gx', `${((x + 0.5) * 100).toFixed(0)}%`);
    ref.current.style.setProperty('--gy', `${((y + 0.5) * 100).toFixed(0)}%`);
  };
  const onPointerLeave = () => { ref.current?.style.setProperty('--rx', '0deg'); ref.current?.style.setProperty('--ry', '0deg'); };
  return { ref, onPointerMove, onPointerLeave };
}

/** The face-detection frame: four corner brackets. Used for the logo, selfies, face crops and empty states. */
function Brackets() {
  return (
    <span className="brackets" aria-hidden="true"><i /><i /><i /><i /></span>
  );
}

function Metric({ value, label, strong }: { value: number; label: string; strong?: boolean }) {
  return (
    <span className={`metric ${strong ? 'strong' : ''}`}>
      <b>{value.toLocaleString()}</b> {label}
    </span>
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
      <span className="facecrop-clip">
        <img src={src} alt="" onLoad={(e) => setAspect(e.currentTarget.naturalHeight / e.currentTarget.naturalWidth)}
          style={{ width: `${scale}%`, left: `${left}%`, top: `${top}%`, visibility: aspect ? 'visible' : 'hidden' }} />
      </span>
      <Brackets />
    </span>
  );
}

function Tile(props: ItemProps) {
  const { m, checked } = props;
  const { photo, best, band } = m;
  const { src, onError } = useThumb(photo, props.client);
  const tilt = useTilt<HTMLDivElement>();
  return (
    <div className={`tile ${checked ? 'selected' : ''}`} {...tilt}>
      <button className="tile-img" onClick={props.onOpen} aria-label={`Preview ${photo.name}`}>
        {src ? <img src={src} alt={photo.name} loading="lazy" onError={onError} /> : <div className="noimg">No preview</div>}
        {src && <span className="tile-face"><FaceCrop src={src} box={best.box} /></span>}
        <span className="tile-tags">
          <span className={`badge badge-${band}`}>{m.confirmed ? '✓ Confirmed' : `${similarityPercent(best.distance)}% ${BAND_LABEL[band]}`}</span>
          {VIA_LABEL[m.via] && <span className="via-tag" title={VIA_TITLE[m.via]}>{VIA_LABEL[m.via]}</span>}
        </span>
        {m.faceCount > 1 && <span className="faces-pill" title={`${m.faceCount} faces in this photo`}>👥 {m.faceCount}</span>}
      </button>
      <label className="tile-check">
        <input type="checkbox" checked={checked} onChange={props.onToggle} aria-label={`Select ${photo.name}`} />
      </label>
      <div className="tile-meta">
        <div className="tile-name" title={photo.name}>{photo.name}</div>
        <div className="tile-path" title={photo.folderPath}>{photo.folderPath}</div>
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
      <span className="row-path" title={photo.folderPath}>{photo.folderPath}</span>
      <span><span className={`badge inline badge-${band}`}>{m.confirmed ? '✓ Confirmed' : `${similarityPercent(best.distance)}% ${BAND_LABEL[band]}`}</span>{VIA_LABEL[m.via] && <span className="via-tag" title={VIA_TITLE[m.via]}>{VIA_LABEL[m.via]}</span>}</span>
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
              const h = { distance: faceScore(f, props.refDescs, props.negDescs), box: f.box };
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

