/**
 * "Face group" matching — the approach used by Google Photos, Apple Photos and Immich, adapted to
 * one person's search.
 *
 * Google Photos turns every face into a numeric face model (FaceNet-style embedding), then groups
 * faces that are very similar and likely the same person. Apple and Immich add a second,
 * conservative "grow the cluster" pass, which raises recall a lot: a side-on face that is far from
 * your selfie is often very close to *other* photos of you from the same event.
 *
 * Here:
 *  1. Core group  — faces that match the reference photos strongly (plus faces confirmed as "Me").
 *  2. Expansion   — a face joins when it is close to SEVERAL group members (mean of its 3 nearest,
 *                   not just one, so a single look-alike can't drag strangers in), it is still
 *                   reasonably close to the references, and closer to the group than to any
 *                   "Not me" face. Repeated a few rounds, like agglomerative clustering.
 *  3. One per photo — two faces in the same photo are almost never the same person, so only the
 *                   best face of each photo can be you.
 *  4. Outfit cue  — like Google's "clothing and visual cues within a similar timeframe": for a
 *                   borderline face only, a strong clothing-colour match with your group nudges it
 *                   up one level. Clothing alone never creates a match.
 *
 * Pure functions (no browser APIs) so they are unit-tested.
 */
import { euclidean, faceScore, type Sensitivity } from './matching';

export interface GroupFace {
  photoId: string;
  index: number; // face index inside the photo
  descriptor: ArrayLike<number>;
  alt?: ArrayLike<number>; // straightened view of a tilted face
  flip?: ArrayLike<number>; // original + mirrored average
  clothing?: ArrayLike<number>; // normalised colour histogram of the upper body, if visible
}

export type MatchSource = 'reference' | 'group' | 'outfit' | 'confirmed';

export interface FaceMatch {
  photoId: string;
  index: number;
  distance: number; // effective distance used for ranking and bands
  via: MatchSource;
}

export interface GroupOptions {
  sens: Sensitivity;
  refs: ArrayLike<number>[];
  negatives?: ArrayLike<number>[];
  confirmed?: Map<string, number>; // photoId -> face index confirmed as "Me"
  rounds?: number;
  /** Mean distance to the 3 nearest group members needed to join (tighter than the reference bands). */
  joinDistance?: number;
  /** Faces further than this from every reference are never considered, however they chain. */
  maxRefDistance?: number;
  outfit?: boolean;
}

/** Histogram intersection of two normalised histograms: 1 = identical colours, 0 = nothing shared. */
export function histIntersection(a: ArrayLike<number>, b: ArrayLike<number>): number {
  let s = 0;
  for (let i = 0; i < a.length; i++) s += Math.min(a[i], b[i]);
  return s;
}

function meanOfNearest(desc: ArrayLike<number>, members: ArrayLike<number>[], k: number): number {
  const ds: number[] = [];
  for (const m of members) ds.push(euclidean(desc, m));
  ds.sort((a, b) => a - b);
  const n = Math.min(k, ds.length);
  if (!n) return Infinity;
  let s = 0;
  for (let i = 0; i < n; i++) s += ds[i];
  return s / n;
}

export function matchWithFaceGroup(faces: GroupFace[], o: GroupOptions): Map<string, FaceMatch> {
  const negatives = o.negatives ?? [];
  const joinDistance = o.joinDistance ?? Math.min(0.42, o.sens.strong);
  const maxRef = o.maxRefDistance ?? o.sens.review + 0.08;
  const rounds = o.rounds ?? 4;
  const best = new Map<string, FaceMatch>(); // photoId -> chosen face
  const consider = (m: FaceMatch) => {
    const cur = best.get(m.photoId);
    if (!cur || m.distance < cur.distance) best.set(m.photoId, m);
  };

  // Score everything against the references once.
  const refDist = faces.map((f) => faceScore(f, o.refs, negatives));

  // 1. Core group.
  const members: ArrayLike<number>[] = [];
  const memberClothing: ArrayLike<number>[] = [];
  const inGroup = new Set<string>(); // photoIds already represented in the group
  faces.forEach((f, i) => {
    const conf = o.confirmed?.get(f.photoId);
    if (conf === f.index) {
      consider({ photoId: f.photoId, index: f.index, distance: 0, via: 'confirmed' });
    } else if (Number.isFinite(refDist[i])) {
      consider({ photoId: f.photoId, index: f.index, distance: refDist[i], via: 'reference' });
    }
  });
  for (const m of best.values()) {
    if (m.via === 'confirmed' || m.distance <= o.sens.strong) {
      const f = faces.find((x) => x.photoId === m.photoId && x.index === m.index)!;
      members.push(f.descriptor);
      if (f.clothing) memberClothing.push(f.clothing);
      inGroup.add(m.photoId);
    }
  }

  // 2. Expansion rounds (only faces plausibly related to the references are candidates).
  const candidates = faces
    .map((f, i) => ({ f, i }))
    .filter(({ f, i }) => refDist[i] <= maxRef && !inGroup.has(f.photoId));
  for (let r = 0; r < rounds && members.length >= 2; r++) {
    const joined: { f: GroupFace; d: number }[] = [];
    for (const { f } of candidates) {
      if (inGroup.has(f.photoId)) continue;
      const d = meanOfNearest(f.descriptor, members, 3);
      if (d > joinDistance) continue;
      if (negatives.length) {
        let neg = Infinity;
        for (const n of negatives) neg = Math.min(neg, euclidean(f.descriptor, n));
        if (neg + 0.02 < d) continue;
      }
      joined.push({ f, d });
    }
    if (!joined.length) break;
    // One face per photo: keep the closest face of each photo this round.
    const perPhoto = new Map<string, { f: GroupFace; d: number }>();
    for (const j of joined) {
      const c = perPhoto.get(j.f.photoId);
      if (!c || j.d < c.d) perPhoto.set(j.f.photoId, j);
    }
    for (const { f, d } of perPhoto.values()) {
      const cur = best.get(f.photoId);
      // Group evidence is strong but indirect, so it lands in "likely" at best, never above the reference result.
      const eff = Math.min(cur?.distance ?? Infinity, Math.max(d, o.sens.strong + 0.01));
      if (!cur || eff < cur.distance) best.set(f.photoId, { photoId: f.photoId, index: f.index, distance: eff, via: 'group' });
      members.push(f.descriptor);
      if (f.clothing) memberClothing.push(f.clothing);
      inGroup.add(f.photoId);
    }
  }

  // 3. Outfit cue for borderline faces.
  if (o.outfit !== false && memberClothing.length >= 2) {
    for (const [pid, m] of best) {
      if (m.via === 'confirmed' || m.distance <= o.sens.likely || m.distance > o.sens.review) continue;
      const f = faces.find((x) => x.photoId === pid && x.index === m.index);
      if (!f?.clothing) continue;
      let hits = 0;
      for (const c of memberClothing) if (histIntersection(f.clothing, c) >= 0.72) hits++;
      if (hits >= 2) best.set(pid, { ...m, distance: o.sens.likely - 0.005, via: 'outfit' });
    }
  }
  return best;
}
