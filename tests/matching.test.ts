import { describe, it, expect } from 'vitest';
import { classify, euclidean, similarityPercent, bestHit, SENSITIVITY_PRESETS } from '../src/lib/matching';
import { zipPathFor } from '../src/lib/download';

describe('matching', () => {
  const s = SENSITIVITY_PRESETS.balanced;
  it('computes euclidean distance', () => expect(euclidean([0, 3], [4, 0])).toBe(5));
  it('bands distances', () => {
    expect(classify(0.3, s)).toBe('strong');
    expect(classify(0.48, s)).toBe('likely');
    expect(classify(0.55, s)).toBe('review');
    expect(classify(0.7, s)).toBe('none');
  });
  it('similarity indicator is monotonic and bounded', () => {
    expect(similarityPercent(0.2)).toBe(100);
    expect(similarityPercent(0.45)).toBeGreaterThan(similarityPercent(0.55));
    expect(similarityPercent(2)).toBe(0);
  });
  it('picks the closest face in a group photo', () => {
    const box = { x: 0, y: 0, width: 1, height: 1 };
    expect(bestHit([{ distance: 0.7, box }, { distance: 0.41, box }, { distance: 0.6, box }])!.distance).toBe(0.41);
    expect(bestHit([])).toBeNull();
  });
});

describe('zipPathFor', () => {
  it('keeps folder structure and de-duplicates names', () => {
    const used = new Set<string>();
    const p = { id: '1', driveId: 'd', name: 'IMG 1.jpg', folderPath: 'VYBE 2026/Day 1', size: 1 };
    expect(zipPathFor(p, used)).toBe('VYBE 2026/Day 1/IMG 1.jpg');
    expect(zipPathFor(p, used)).toBe('VYBE 2026/Day 1/IMG 1 (2).jpg');
    expect(zipPathFor({ ...p, name: 'a:b?.png' }, used)).toBe('VYBE 2026/Day 1/a_b_.png');
  });
});

import { scoreFace } from '../src/lib/matching';
import { tileRects } from '../src/lib/tiles';
describe('scoreFace', () => {
  it('uses the closest of several references', () => {
    expect(scoreFace([0, 0], [[3, 4], [0, 1]])).toBe(1);
  });
  it('rejects faces closer to a "Not me" face', () => {
    expect(scoreFace([0, 0], [[0, 1]], [[0, 0.1]])).toBe(Infinity);
    expect(scoreFace([0, 0], [[0, 0.1]], [[0, 1]])).toBeCloseTo(0.1);
  });
  it('returns Infinity with no references', () => expect(scoreFace([0], [])).toBe(Infinity));
});
describe('tileRects', () => {
  it('covers the whole image with overlapping tiles', () => {
    const t = tileRects(1600, 1200, 2);
    expect(t).toHaveLength(4);
    expect(Math.max(...t.map((r) => r.x + r.w))).toBe(1600);
    expect(Math.max(...t.map((r) => r.y + r.h))).toBe(1200);
    expect(t[0].w).toBeGreaterThan(800); // overlap
  });
});
