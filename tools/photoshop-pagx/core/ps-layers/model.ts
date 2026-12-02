// All rectangles are in document pixels, with a top-left origin. Siblings are in paint order.
export interface Bounds {
  left: number;
  top: number;
  right: number;
  bottom: number;
}
export interface TextRun {
  text: string;
  family: string;
  face: string;
  size: number;
  color: string;
  weight: number;
  italic: boolean;
  tracking: number;
}
export interface TextContent {
  kind: "text";
  box: Bounds;
  align: "left" | "center" | "right" | "justify";
  runs: TextRun[];
  lineHeight: number;
  wrap: boolean;
  // Single-line point text exposes an actual alphabetic baseline in Photoshop.
  baseline?: { x: number; y: number };
}
export interface PathComponent {
  operation: "union" | "difference" | "intersect" | "xor";
  rule: "nonzero" | "evenodd";
  d: string;
}
export interface Geometry {
  d: string;
  rule: "nonzero" | "evenodd";
  components?: PathComponent[];
  primitive?: { type: "rect" | "ellipse"; bounds: Bounds; radius?: number };
}
export interface GradientPaint {
  kind: "linear" | "radial";
  x: number;
  y: number;
  dx: number;
  dy: number;
  stops: { offset: number; color: string; alpha: number }[];
}
export interface TilePaint {
  kind: "pattern";
  src: string;
  width: number;
  height: number;
  matrix: number[];
}
export type Paint = string | GradientPaint | TilePaint;
export interface PathContent extends Geometry {
  kind: "path";
  fill: Paint;
  stroke?: {
    color: Paint;
    width: number;
    align: "inside" | "center" | "outside";
    cap: "butt" | "round" | "square";
    join: "miter" | "round" | "bevel";
    miter: number;
    alpha: number;
    dashes: number[];
    offset: number;
    outline?: Geometry;
  };
}
export type Content =
  | TextContent
  | PathContent
  | { kind: "group"; children: PsLayer[]; artboard?: { background: string } }
  | { kind: "pixels" }
  | { kind: "adjustment" }
  | { kind: "appearance"; reason: string };

export interface PsLayer {
  id: number;
  name: string;
  visible: boolean;
  bounds: Bounds;
  contentBounds: Bounds;
  opacity: number;
  fillOpacity: number;
  blend: string;
  clipped: boolean;
  userMask: boolean;
  vectorMask: boolean;
  effects: boolean;
  backdropDependent: boolean;
  content: Content;
}
export interface PsDocument {
  width: number;
  height: number;
  resolution: number;
  layers: PsLayer[];
  compositeReason?: string;
}
export function canvas(doc: PsDocument): Bounds {
  return { left: 0, top: 0, right: doc.width, bottom: doc.height };
}
export function nonempty(b: Bounds): boolean {
  return (
    [b.left, b.top, b.right, b.bottom].every(Number.isFinite) &&
    b.right > b.left &&
    b.bottom > b.top
  );
}
export function intersection(a: Bounds, b: Bounds): Bounds {
  return {
    left: Math.max(a.left, b.left),
    top: Math.max(a.top, b.top),
    right: Math.min(a.right, b.right),
    bottom: Math.min(a.bottom, b.bottom),
  };
}
