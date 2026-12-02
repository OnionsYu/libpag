import type { Descriptor } from "./descriptors";
import type { TextContent, TextRun } from "./model";

// Txt2 stores Photoshop's composed lines (/L), segments (/S) and glyph runs (/G).
// Keep the UTF-16 source text and styles. Glyph indices alone cannot identify ligatures or
// surrogate pairs, so the source lengths, cached text and complete coverage are checked.
export function positionedText(t: TextContent, editor: Descriptor | undefined) {
  const text = t.runs.map((r) => r.text).join("");
  if (editor?.Editor?.Text !== text + "\r" || !t.anchor || t.vertical) return;
  const frames = editor["FontVectorData ???"]?.[2];
  if (!Array.isArray(frames) || frames.length !== 1) return;
  const blocks: { x: number; y: number; run: TextRun }[] = [];
  let cursor = 0,
    styleIndex = 0,
    styleStart = 0;
  function visit(node: Descriptor): boolean {
    if (node._type !== "/L") return Array.isArray(node[6]) && node[6].every(visit);
    const y = node[0]?.[0]?.[1] ?? 0;
    for (const segment of node[6] || []) {
      if (segment._type !== "/S" || segment[20] !== cursor) return false;
      for (const glyphs of segment[6] || []) {
        const lengths = glyphs[10]?.[1];
        if (
          glyphs._type !== "/G" ||
          !Array.isArray(lengths) ||
          !lengths.every((n) => Number.isInteger(n) && n > 0)
        )
          return false;
        const count = lengths.reduce((a: number, b: number) => a + b, 0),
          end = Math.min(text.length, cursor + count);
        if (cursor >= text.length) {
          cursor += count;
          continue;
        }
        while (styleIndex < t.runs.length && styleStart + t.runs[styleIndex].text.length <= cursor)
          styleStart += t.runs[styleIndex++].text.length;
        const style = t.runs[styleIndex];
        if (!style || end > styleStart + style.text.length) return false;
        const slice = text.slice(cursor, end).replace(/\r$/, "");
        const x = glyphs[8]?.[0];
        if (!Number.isFinite(x) || !Number.isFinite(y) || /[\r\n]/.test(slice)) return false;
        if (slice)
          blocks.push({ x: t.anchor!.x + x, y: t.anchor!.y + y, run: { ...style, text: slice } });
        cursor += count;
      }
    }
    return true;
  }
  if (visit(frames[0]) && cursor >= text.length && cursor <= text.length + 1 && blocks.length)
    return blocks;
}
