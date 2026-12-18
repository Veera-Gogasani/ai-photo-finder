import { describe, it, expect } from 'vitest';
import { matchWithFaceGroup, histIntersection, type GroupFace } from '../src/lib/faceGroups';
import { SENSITIVITY_PRESETS } from '../src/lib/matching';

// Deterministic 128-d vectors: base + small offset along one axis gives controlled distances.
const vec = (base: number, offsets: Record<number, number> = {}) => {
  const v = new Float32Array(128);
  v[base] = 1;
  for (const [k, d] of Object.entries(offsets)) v[+k] += d;
  return v;
};
const sens = SENSITIVITY_PRESETS.balanced; // strong .42 likely .50 review .57
const me = vec(0);

describe('matchWithFaceGroup', () => {
  it('adds a face that is far from the selfie but close to several group members', () => {
    // Side-on face: 0.60 from selfie (no match alone) but ~0.3 from three confident matches.
    const g1 = vec(0, { 1: 0.30 }), g2 = vec(0, { 1: 0.32 }), g3 = vec(0, { 1: 0.34 });
    const side = vec(0, { 1: 0.60 });
    const faces: GroupFace[] = [
      { photoId: 'a', index: 0, descriptor: g1 }, { photoId: 'b', index: 0, descriptor: g2 },
      { photoId: 'c', index: 0, descriptor: g3 }, { photoId: 'd', index: 0, descriptor: side },
    ];
    const without = matchWithFaceGroup(faces, { sens, refs: [me], rounds: 0 });
    expect(without.get('d')!.distance).toBeGreaterThan(sens.review);
    const withGroup = matchWithFaceGroup(faces, { sens, refs: [me] });
    expect(withGroup.get('d')!.via).toBe('group');
    expect(withGroup.get('d')!.distance).toBeLessThanOrEqual(sens.likely);
  });

  it('does not let one look-alike drag a stranger in (needs several close members)', () => {
    const g1 = vec(0, { 1: 0.30 }), g2 = vec(0, { 2: 0.30 });
    const stranger = vec(0, { 1: 0.45, 3: 0.45 }); // close to g1 only, far from refs
    const faces: GroupFace[] = [
      { photoId: 'a', index: 0, descriptor: g1 }, { photoId: 'b', index: 0, descriptor: g2 },
      { photoId: 'x', index: 0, descriptor: stranger },
    ];
    const res = matchWithFaceGroup(faces, { sens, refs: [me] });
    expect(res.get('x')?.via ?? 'reference').not.toBe('group');
  });

  it('keeps only one face per photo', () => {
    const faces: GroupFace[] = [
      { photoId: 'p', index: 0, descriptor: vec(0, { 1: 0.2 }) },
      { photoId: 'p', index: 1, descriptor: vec(0, { 2: 0.3 }) },
    ];
    const res = matchWithFaceGroup(faces, { sens, refs: [me] });
    expect(res.size).toBe(1);
    expect(res.get('p')!.index).toBe(0);
  });

  it('respects Not me faces', () => {
    const g1 = vec(0, { 1: 0.30 }), g2 = vec(0, { 1: 0.32 }), g3 = vec(0, { 1: 0.34 });
    const twin = vec(0, { 1: 0.60 });
    const faces: GroupFace[] = [
      { photoId: 'a', index: 0, descriptor: g1 }, { photoId: 'b', index: 0, descriptor: g2 },
      { photoId: 'c', index: 0, descriptor: g3 }, { photoId: 'd', index: 0, descriptor: twin },
    ];
    const res = matchWithFaceGroup(faces, { sens, refs: [me], negatives: [twin] });
    expect(res.get('d')?.via).not.toBe('group');
  });

  it('uses outfit only to lift borderline faces, never to create a match', () => {
    const shirt = new Float32Array(28); shirt[0] = 1;
    const other = new Float32Array(28); other[10] = 1;
    const faces: GroupFace[] = [
      { photoId: 'a', index: 0, descriptor: vec(0, { 1: 0.2 }), clothing: shirt },
      { photoId: 'b', index: 0, descriptor: vec(0, { 2: 0.2 }), clothing: shirt },
      { photoId: 'border', index: 0, descriptor: vec(0, { 5: 0.54 }), clothing: shirt }, // review band
      { photoId: 'far', index: 0, descriptor: vec(9), clothing: shirt }, // not a face match at all
      { photoId: 'diffShirt', index: 0, descriptor: vec(0, { 6: 0.54 }), clothing: other },
    ];
    const res = matchWithFaceGroup(faces, { sens, refs: [me], rounds: 0 });
    expect(res.get('border')!.via).toBe('outfit');
    expect(res.get('border')!.distance).toBeLessThanOrEqual(sens.likely);
    expect(res.get('far')?.distance ?? Infinity).toBeGreaterThan(sens.review);
    expect(res.get('diffShirt')!.via).toBe('reference');
  });

  it('histIntersection', () => {
    expect(histIntersection([0.5, 0.5], [0.5, 0.5])).toBeCloseTo(1);
    expect(histIntersection([1, 0], [0, 1])).toBe(0);
  });
});
