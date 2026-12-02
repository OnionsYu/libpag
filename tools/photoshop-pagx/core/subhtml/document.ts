// A deliberately small authoring surface of spec/html_subset.zh_CN.md.
export type Tag =
  | "filter"
  | "feOffset"
  | "feComposite"
  | "feColorMatrix"
  | "feGaussianBlur"
  | "defs"
  | "g"
  | "rect"
  | "ellipse"
  | "clipPath"
  | "mask"
  | "use"
  | "image"
  | "pattern"
  | "linearGradient"
  | "radialGradient"
  | "stop"
  | "html"
  | "head"
  | "meta"
  | "body"
  | "div"
  | "p"
  | "span"
  | "br"
  | "svg"
  | "path"
  | "text"
  | "img";
export type Attributes = Record<string, string | number>;
export interface Element {
  tag: Tag;
  attributes: Attributes;
  children: Array<Element | string>;
}
export function el(
  tag: Tag,
  attributes: Attributes = {},
  children: Array<Element | string> = [],
): Element {
  return { tag, attributes, children };
}
function escape(value: string): string {
  return value
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "\ufffd")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}
export function cssFamily(family: string): string {
  return (
    '"' +
    family
      .replace(/\\/g, "\\\\")
      .replace(/"/g, '\\"')
      .replace(/[\r\n]/g, " ") +
    '"'
  );
}
export function serialize(root: Element): string {
  const ids = new Set<string>();
  function write(node: Element | string): string {
    if (typeof node === "string") return escape(node);
    if (node.attributes.id !== undefined) {
      const id = String(node.attributes.id);
      if (ids.has(id)) throw new Error("Duplicate subHTML id: " + id);
      ids.add(id);
    }
    const attrs = Object.entries(node.attributes)
      .map(([key, value]) => {
        if (typeof value === "number" && !Number.isFinite(value)) throw new Error("Invalid " + key);
        return " " + key + '="' + escape(String(value)) + '"';
      })
      .join("");
    // HTML parsers ignore a self-closing slash on non-void HTML elements such as an empty group.
    if (node.tag === "img" || node.tag === "br" || node.tag === "meta")
      return "<" + node.tag + attrs + "/>";
    return "<" + node.tag + attrs + ">" + node.children.map(write).join("") + "</" + node.tag + ">";
  }
  return write(root);
}
