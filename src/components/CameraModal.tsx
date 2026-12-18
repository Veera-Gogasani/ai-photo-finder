import { useEffect, useRef, useState } from 'react';

interface Props {
  onCapture: (blob: Blob) => void;
  onClose: () => void;
}

type CamError = { kind: 'blocked' | 'nocamera' | 'busy' | 'unsupported'; text: string } | null;

function browserHelp(): string {
  const ua = navigator.userAgent;
  if (/Edg\//.test(ua)) return 'Click the lock icon at the left of the address bar → Permissions for this site → Camera → Allow, then click "Try again".';
  if (/Chrome\//.test(ua)) return 'Click the camera or lock icon at the left of the address bar → Camera → Allow, then click "Try again".';
  if (/Firefox\//.test(ua)) return 'Click the camera icon in the address bar → remove "Blocked temporarily", then click "Try again" and choose Allow.';
  if (/Safari\//.test(ua)) return 'Open Safari → Settings for this Website → Camera → Allow, then click "Try again".';
  return 'Allow camera access for this site in your browser settings, then click "Try again".';
}

/**
 * Live selfie capture (Windows webcams, Mac, Android Chrome, iPhone Safari). The camera starts
 * as soon as this opens; the browser shows its own "Allow camera" prompt the first time.
 * Websites cannot grant themselves camera access, so if it was blocked we show exact steps,
 * a retry button, and a fallback to upload a photo.
 */
export default function CameraModal({ onCapture, onClose }: Props) {
  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const fallbackRef = useRef<HTMLInputElement>(null);
  const [error, setError] = useState<CamError>(null);
  const [starting, setStarting] = useState(true);
  const [facing, setFacing] = useState<'user' | 'environment'>('user');
  const [attempt, setAttempt] = useState(0);
  const [countdown, setCountdown] = useState<number | null>(null);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      setError(null);
      setStarting(true);
      if (!window.isSecureContext || !navigator.mediaDevices?.getUserMedia) {
        setError({ kind: 'unsupported', text: 'This browser window cannot use the camera. Open the app link in Chrome, Edge or Safari, or upload a photo instead.' });
        setStarting(false);
        return;
      }
      try {
        const stream = await navigator.mediaDevices.getUserMedia({
          video: { facingMode: facing, width: { ideal: 1280 }, height: { ideal: 1280 } },
          audio: false,
        });
        if (cancelled) {
          stream.getTracks().forEach((t) => t.stop());
          return;
        }
        streamRef.current = stream;
        if (videoRef.current) {
          videoRef.current.srcObject = stream;
          await videoRef.current.play().catch(() => {});
        }
      } catch (e) {
        const name = (e as Error).name;
        if (name === 'NotAllowedError' || name === 'SecurityError') {
          setError({ kind: 'blocked', text: `Camera access is blocked for this site. ${browserHelp()}` });
        } else if (name === 'NotFoundError' || name === 'OverconstrainedError') {
          setError({ kind: 'nocamera', text: 'No camera was found on this device. Upload a photo instead.' });
        } else {
          setError({ kind: 'busy', text: 'The camera is being used by another app (Teams, Zoom…). Close it and click "Try again", or upload a photo.' });
        }
      } finally {
        if (!cancelled) setStarting(false);
      }
    })();
    return () => {
      cancelled = true;
      streamRef.current?.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    };
  }, [facing, attempt]);

  const capture = () => {
    const v = videoRef.current;
    if (!v || !v.videoWidth) return;
    const c = document.createElement('canvas');
    c.width = v.videoWidth;
    c.height = v.videoHeight;
    const ctx = c.getContext('2d')!;
    if (facing === 'user') {
      ctx.translate(c.width, 0);
      ctx.scale(-1, 1);
    }
    ctx.drawImage(v, 0, 0);
    c.toBlob((b) => b && onCapture(b), 'image/jpeg', 0.92);
  };

  // Hands-free option: 3-2-1 countdown, then capture.
  useEffect(() => {
    if (countdown === null) return;
    if (countdown === 0) {
      setCountdown(null);
      capture();
      return;
    }
    const t = setTimeout(() => setCountdown((n) => (n === null ? null : n - 1)), 1000);
    return () => clearTimeout(t);
  }, [countdown]); // eslint-disable-line react-hooks/exhaustive-deps

  return (
    <div className="modal-backdrop" role="dialog" aria-modal="true" aria-label="Take a selfie">
      <div className="modal camera-modal">
        <div className="modal-head">
          <h3>Take a Selfie</h3>
          <button className="icon-btn" onClick={onClose} aria-label="Close">✕</button>
        </div>
        {error ? (
          <div className="alert alert-warn">{error.text}</div>
        ) : (
          <div className="camera-frame">
            <video ref={videoRef} playsInline muted className={facing === 'user' ? 'mirror' : ''} />
            <div className="face-guide" aria-hidden="true" />
            {starting && <div className="camera-overlay">Starting camera… if your browser asks, click <b>Allow</b>.</div>}
            {countdown !== null && <div className="camera-count">{countdown}</div>}
          </div>
        )}
        <p className="hint">Fit your face inside the oval, look straight at the camera, face a light source, and remove sunglasses or a mask. Tip: use <b>Auto-capture</b> so the photo isn't shaky.</p>
        <div className="modal-actions">
          {!error && (
            <>
              <button className="btn btn-primary" onClick={capture} disabled={starting}>Capture photo</button>
              <button className="btn btn-ghost" onClick={() => setCountdown(3)} disabled={starting || countdown !== null}>Auto-capture in 3 s</button>
              <button className="btn btn-ghost" onClick={() => setFacing((f) => (f === 'user' ? 'environment' : 'user'))}>Switch camera</button>
            </>
          )}
          {error && error.kind !== 'nocamera' && error.kind !== 'unsupported' && (
            <button className="btn btn-primary" onClick={() => setAttempt((n) => n + 1)}>Try again</button>
          )}
          <button className="btn btn-ghost" onClick={() => fallbackRef.current?.click()}>Upload a photo instead</button>
          <input
            ref={fallbackRef}
            type="file"
            accept="image/*"
            capture="user"
            hidden
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onCapture(f);
            }}
          />
        </div>
      </div>
    </div>
  );
}
