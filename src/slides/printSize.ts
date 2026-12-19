// Deck dimensions are points. Browser layout uses 96 CSS pixels per inch.
export function slidePrintSize(w: number, h: number, pdf: boolean) {
  // A4 landscape with 8 mm margins. Round down to avoid an extra paper page.
  const scale = pdf ? 96 / 72 : Math.min(Math.floor(281 * 96 / 25.4) / w, Math.floor(194 * 96 / 25.4) / h);
  return {width: w * scale, height: h * scale, scale};
}
