import { useEffect, useRef, useState } from 'react';

interface Props {
  onCapture: (blob: Blob) => void;
  onClose: () => void;
}

/**
 * Live selfie capture using getUserMedia (Windows webcams, Android Chrome, iPhone Safari).
 * Requires HTTPS. If the camera is blocked or unavailable, offers the phone's native camera
 * through <input capture="user"> instead.
 */
export default function CameraModal({ onCapture, onClose }: Props) {
  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const fallbackRef = useRef<HTMLInputElement>(null);
  const [error, setError] = useState<string | null>(null);
  const [facing, setFacing] = useState<'user' | 'environment'>('user');

  useEffect(() => {
    let cancelled = false;
    (async () => {
      setError(null);
      if (!navigator.mediaDevices?.getUserMedia) {
        setError('This browser cannot open the camera here. Use "Open phone camera" below instead.');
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
        setError(
          name === 'NotAllowedError'
            ? 'Camera permission was denied. Allow camera access in your browser settings, or use "Open phone camera".'
            : name === 'NotFoundError'
              ? 'No camera was found on this device. Upload a photo instead.'
              : 'The camera could not be started. Close other apps using it, or upload a photo instead.',
        );
      }
    })();
    return () => {
      cancelled = true;
      streamRef.current?.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    };
  }, [facing]);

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

  return (
    <div className="modal-backdrop" role="dialog" aria-modal="true" aria-label="Take a selfie">
      <div className="modal camera-modal">
        <div className="modal-head">
          <h3>Take a Selfie</h3>
          <button className="icon-btn" onClick={onClose} aria-label="Close">✕</button>
        </div>
        {error ? (
          <div className="alert alert-warn">{error}</div>
        ) : (
          <div className="camera-frame">
            <video ref={videoRef} playsInline muted className={facing === 'user' ? 'mirror' : ''} />
            <div className="face-guide" aria-hidden="true" />
          </div>
        )}
        <p className="hint">Face the camera, remove sunglasses, and make sure your face is well lit.</p>
        <div className="modal-actions">
          {!error && (
            <>
              <button className="btn btn-primary" onClick={capture}>Capture photo</button>
              <button className="btn btn-ghost" onClick={() => setFacing((f) => (f === 'user' ? 'environment' : 'user'))}>
                Switch camera
              </button>
            </>
          )}
          <button className="btn btn-ghost" onClick={() => fallbackRef.current?.click()}>Open phone camera</button>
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
