# AI Photo Finder — Instant Search Engine (optional)

A small Python server that makes AI Photo Finder searches **instant and more accurate**.

* **Index once:** reads every event photo through the Cloudflare photo API and stores one face
  code per face (no photos) in `data/` on this computer.
* **Search in about a second:** the web app sends the employee's selfie; it is analysed in memory,
  compared with the index, and discarded.
* **Models:** YuNet face detector (MIT) + **AuraFace v1** recogniser (Apache-2.0, ArcFace-style,
  512-D, commercial use allowed). Faces are aligned on 5 points; each face is read normally and
  mirrored and the two are averaged.
* **Public link:** a free Cloudflare quick tunnel; the engine registers its current link with the
  photo API (`/api/engine`) using the key in `engine.key`, so the web app finds it automatically.
  When this computer is off, the web app falls back to scanning in the browser.

## Run (Windows)
Double-click **Start-AI-Photo-Engine.bat** and keep the window open.

## Files that are NOT in the repository
`engine.key` (registration key), `data/` (face index), `models/`, `.venv/`, `cloudflared.exe`.

## Settings (environment variables)
`PHOTO_API_URL`, `PORT` (8765), `INDEX_WORKERS` (2), `RESCAN_SECONDS` (1200),
`RECOGNISER_FILE` / `RECOGNISER_URL` (any ArcFace-compatible ONNX), `RUNNER` (auto | opencv).

## Privacy
Face codes of people in the event photos are personal (biometric) data. Keep `data/` on this
computer, delete it after the event (`data/index.*`), and get HR approval before hosting it elsewhere.
