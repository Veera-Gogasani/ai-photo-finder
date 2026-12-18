/**
 * Pure matching logic (no browser APIs) so it can be unit-tested.
 *
 * face-api produces a 128-number descriptor per face. The Euclidean distance between two
 * descriptors is small for the same person (typically < 0.45) and larger for different people.
 * A score is a similarity INDICATOR only — never proof of identity — which is why
 * borderline results are put in a "Review" bucket for the employee to confirm by eye.
 */
export type MatchBand = 'strong' | 'likely' | 'review' | 'none';

export interface Sensitivity {
  strong: number; // distance at or below => strong
  likely: number; // distance at or below => likely
  review: number; // distance at or below => needs review
}

export const SENSITIVITY_PRESETS: Record<'strict' | 'balanced' | 'relaxed', Sensitivity> = {
  strict: { strong: 0.4, likely: 0.47, review: 0.53 },
  balanced: { strong: 0.42, likely: 0.5, review: 0.57 },
  relaxed: { strong: 0.45, likely: 0.54, review: 0.62 },
};

export function euclidean(a: ArrayLike<number>, b: ArrayLike<number>): number {
  if (a.length !== b.length) throw new Error('Descriptor length mismatch');
  let s = 0;
  for (let i = 0; i < a.length; i++) {
    const d = a[i] - b[i];
    s += d * d;
  }
  return Math.sqrt(s);
}

export function classify(distance: number, s: Sensitivity): MatchBand {
  if (distance <= s.strong) return 'strong';
  if (distance <= s.likely) return 'likely';
  if (distance <= s.review) return 'review';
  return 'none';
}

/** Maps distance to a 0–100 similarity indicator (0.30 → ~95, 0.45 → ~78, 0.60 → ~60). */
export function similarityPercent(distance: number): number {
  const v = 100 * (1 - Math.max(0, distance - 0.25) / 0.875);
  return Math.round(Math.max(0, Math.min(100, v)));
}

export interface FaceHit {
  distance: number;
  box: { x: number; y: number; width: number; height: number }; // relative 0..1
}

/** Best (smallest) distance among all faces found in a group photo. */
export function bestHit(hits: FaceHit[]): FaceHit | null {
  let best: FaceHit | null = null;
  for (const h of hits) if (!best || h.distance < best.distance) best = h;
  return best;
}
