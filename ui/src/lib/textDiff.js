const segmenter = typeof Intl.Segmenter === "function" ? new Intl.Segmenter("ja", { granularity: "grapheme" }) : null;
const characters = (value) => segmenter ? Array.from(segmenter.segment(value), ({ segment }) => segment) : Array.from(value);

// Compare visible characters so Japanese combining marks and emoji stay together.
export function textDiff(beforeValue, afterValue) {
  const before = characters(String(beforeValue ?? ""));
  const after = characters(String(afterValue ?? ""));
  const result = { before: [], after: [] };
  const append = (side, text, changed) => {
    if (!text) return;
    const parts = result[side];
    if (parts.length && parts[parts.length - 1].changed === changed) parts[parts.length - 1].text += text;
    else parts.push({ text, changed });
  };
  const same = (text) => { append("before", text, false); append("after", text, false); };
  let start = 0;
  while (start < before.length && start < after.length && before[start] === after[start]) start++;
  let endBefore = before.length, endAfter = after.length;
  while (endBefore > start && endAfter > start && before[endBefore - 1] === after[endAfter - 1]) { endBefore--; endAfter--; }
  same(before.slice(0, start).join(""));
  const left = before.slice(start, endBefore), right = after.slice(start, endAfter);
  // Bound work for unusually long pasted fields while retaining the common ends.
  if (left.length * right.length > 1_000_000) {
    append("before", left.join(""), true); append("after", right.join(""), true);
  } else {
    const matrix = Array.from({ length: left.length + 1 }, () => new Uint32Array(right.length + 1));
    for (let i = left.length - 1; i >= 0; i--) {
      for (let j = right.length - 1; j >= 0; j--) {
        matrix[i][j] = left[i] === right[j] ? matrix[i + 1][j + 1] + 1 : Math.max(matrix[i + 1][j], matrix[i][j + 1]);
      }
    }
    let i = 0, j = 0;
    while (i < left.length || j < right.length) {
      if (i < left.length && j < right.length && left[i] === right[j]) { same(left[i++]); j++; }
      else if (i < left.length && (j === right.length || matrix[i + 1][j] >= matrix[i][j + 1])) append("before", left[i++], true);
      else append("after", right[j++], true);
    }
  }
  same(before.slice(endBefore).join(""));
  return result;
}
