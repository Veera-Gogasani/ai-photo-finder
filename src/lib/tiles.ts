/** Tile rectangles covering the image with overlap, so faces on tile edges are seen whole. */
export function tileRects(w: number, h: number, grid = 2, overlap = 0.25) {
  const tw = Math.round(w / (grid - (grid - 1) * overlap));
  const th = Math.round(h / (grid - (grid - 1) * overlap));
  const rects: { x: number; y: number; w: number; h: number }[] = [];
  for (let r = 0; r < grid; r++) {
    for (let c = 0; c < grid; c++) {
      const x = grid === 1 ? 0 : Math.round((c * (w - tw)) / (grid - 1));
      const y = grid === 1 ? 0 : Math.round((r * (h - th)) / (grid - 1));
      rects.push({ x, y, w: tw, h: th });
    }
  }
  return rects;
}

