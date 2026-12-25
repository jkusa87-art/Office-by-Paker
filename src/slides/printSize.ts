// Dimensions in points, output in CSS pixels. A4 leaves 8 mm on each edge.
export function slidePrintSize(w: number, h: number, pdf: boolean) {
  const landscape = w >= h;
  const paperW = Math.floor((landscape ? 281 : 194) * 96 / 25.4);
  const paperH = Math.floor((landscape ? 194 : 281) * 96 / 25.4);
  const scale = pdf ? 96 / 72 : Math.min(paperW / w, paperH / h);
  const width = w * scale, height = h * scale;
  return {width, height, scale, landscape,
    left: pdf ? 0 : Math.max(0, (paperW - width) / 2),
    top: pdf ? 0 : Math.max(0, (paperH - height) / 2)};
}
