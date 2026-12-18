import { describe, it, expect } from 'vitest';
import { adaptiveSensitivity, SENSITIVITY_PRESETS } from '../src/lib/matching';

const s = SENSITIVITY_PRESETS.balanced;
describe('adaptiveSensitivity', () => {
  it('keeps fixed thresholds when there are too few faces', () => {
    expect(adaptiveSensitivity([0.9, 0.8, 0.85], s)).toEqual(s);
  });
  it('relaxes by at most one band when the crowd is far away', () => {
    // crowd around 0.95 with small spread -> outliers near 0.5 become likely/strong
    const crowd = Array.from({ length: 400 }, (_, i) => 0.95 + ((i % 21) - 10) * 0.004);
    const a = adaptiveSensitivity(crowd, s);
    expect(a.strong).toBeGreaterThan(s.strong);
    expect(a.strong).toBeLessThanOrEqual(s.likely);
    expect(a.likely).toBeLessThanOrEqual(s.review);
    expect(a.review).toBeGreaterThanOrEqual(s.review);
  });
  it('never tightens below the fixed thresholds', () => {
    const crowd = Array.from({ length: 400 }, (_, i) => 0.5 + (i % 50) * 0.01); // crowd overlaps the bands
    const a = adaptiveSensitivity(crowd, s);
    expect(a.strong).toBeGreaterThanOrEqual(s.strong);
    expect(a.likely).toBeGreaterThanOrEqual(s.likely);
  });
});
