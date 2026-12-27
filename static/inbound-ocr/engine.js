(function () {
  "use strict";

  const MAX_ROWS = 100;

  // Find each closed box as three full-width gray rules: top, header divider, bottom.
  function findOrderBoxes({data, width, height}) {
    const rules = [];
    for (let y = 0; y < height; y++) {
      let gray = 0;
      for (let i = 0; i < 80; i++) {
        const x = Math.round(width * (.04 + .92 * i / 79));
        const offset = (y * width + Math.min(x, width - 1)) * 4;
        const brightness = data[offset];
        if (brightness >= 175 && brightness <= 247 &&
            Math.abs(brightness - data[offset + 1]) <= 7 &&
            Math.abs(brightness - data[offset + 2]) <= 9) gray++;
      }
      if (gray < 74) continue;
      const last = rules[rules.length - 1];
      if (last && y === last.end + 1) last.end = y;
      else rules.push({start: y, end: y});
    }
    const lines = rules
      .filter(rule => rule.end - rule.start <= Math.max(4, width * .003))
      .map(rule => Math.round((rule.start + rule.end) / 2));
    const boxes = [];
    for (let i = 0; i + 2 < lines.length;) {
      const [top, split, bottom] = lines.slice(i, i + 3);
      const header = split - top;
      if (header >= width * .016 && header <= width * .082 && bottom - split >= width * .045) {
        boxes.push({top, split, bottom});
        i += 3;
      } else {
        i++;
      }
    }
    return boxes;
  }

  function cropsForBox(width, {top, split, bottom}) {
    const header = split - top;
    const crop = (left, right, from, to) => {
      const x = Math.round(width * left);
      const y = Math.round(from);
      return {x, y, width: Math.round(width * right) - x, height: Math.max(1, Math.round(to) - y)};
    };
    return {
      tracking: crop(.17, .67, top + header * .10, split - header * .07),
      weight: crop(.792, .901, split + width * .009, bottom - width * .005),
    };
  }

  function pickTracking(text) {
    const found = new Set(
      text.toUpperCase().match(/\b(?:[A-Z]{1,6}\d{7,}[A-Z0-9]*|\d{9,})\b/g) || []
    );
    if (found.size !== 1) return "";
    const [tracking] = found;
    return tracking.length <= 50 ? tracking : "";
  }

  function pickWeight(text) {
    const found = new Set();
    for (const match of text.matchAll(/(?:^|[^\w.,])(\d+(?:[.,][ \t]*\d+)?)[ \t]*K[ \t]*G\b/gim)) {
      const value = match[1].replace(/\s/g, "").replace(",", ".");
      if (Number(value) <= 10000) found.add(value);
    }
    return found.size === 1 ? [...found][0] : "";
  }

  function toInboundLine(tracking, weight) {
    const code = tracking.normalize("NFKC").trim().toUpperCase();
    const kg = weight.normalize("NFKC").trim().replace(",", ".");
    if (!/^[A-Z0-9]{8,50}$/.test(code) ||
        !/^\d+(?:\.\d+)?$/.test(kg) || Number(kg) > 10000) return null;
    // Matches the existing parser's explicit single-number-and-weight format.
    return `單號：${code} 重量：${kg} KG`;
  }

  async function recognizeBoxes(worker, boxes, width, getCrop, onProgress = () => {}) {
    const rows = [];
    for (const [index, box] of boxes.entries()) {
      onProgress(index + 1, boxes.length);
      const crop = cropsForBox(width, box);
      await worker.setParameters({tessedit_pageseg_mode: "7", tessedit_char_whitelist: ""});
      const trackingText = (await worker.recognize(await getCrop(crop.tracking))).data.text;
      await worker.setParameters({
        tessedit_pageseg_mode: "6", tessedit_char_whitelist: "0123456789.,KGkg "
      });
      const weightText = (await worker.recognize(await getCrop(crop.weight))).data.text;
      rows.push({position: index + 1, tracking: pickTracking(trackingText), weight: pickWeight(weightText)});
    }
    return rows;
  }

  const engine = {MAX_ROWS, findOrderBoxes, cropsForBox, pickTracking, pickWeight, toInboundLine, recognizeBoxes};
  if (typeof module !== "undefined" && module.exports) module.exports = engine;
  else window.OrangeCatInboundOCR = engine;
})();
