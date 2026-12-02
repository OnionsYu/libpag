import {
  Bounds,
  canvas,
  nonempty,
  PsDocument,
  PsLayer,
  TextContent,
  PathContent,
  ImageContent,
  InstanceContent,
  LayerMask,
} from "../ps-layers/model";

import { blendModes } from "../ps-layers/blend";

interface Base {
  blendMode?: string;
  masks?: LayerMask[];
  id: string;
  name: string;
  bounds: Bounds;
}
export interface Raster extends Base {
  kind: "raster";
  // Empty selection means the full Photoshop document composite.
  sourceIds: number[];
  read: "composite" | "isolated" | "pixels";
  reason?: string;
  opacity?: number;
}
export type Node =
  | Raster
  | (Base & { kind: "instance"; content: InstanceContent; opacity: number })
  | (Base & { kind: "image"; content: ImageContent; opacity: number })
  | (Base & { kind: "text"; content: TextContent; opacity: number })
  | (Base & { kind: "path"; content: PathContent; opacity: number })
  | (Base & {
      kind: "group";
      children: Node[];
      opacity: number;
      isolated: boolean;
      background?: string;
      invert?: number;
    });
export interface Plan {
  nodes: Node[];
  rasters: Raster[];
}

function collectRasters(nodes: Node[]): Raster[] {
  return nodes.flatMap((node) =>
    node.kind === "group" ? collectRasters(node.children) : node.kind === "raster" ? [node] : [],
  );
}

function needsBackdrop(layer: PsLayer): boolean {
  if (
    layer.backdropDependent ||
    (layer.blend !== "normal" &&
      layer.blend !== "passThrough" &&
      (!blendModes[layer.blend] || layer.fillOpacity !== 1))
  )
    return true;
  if (layer.content.kind === "adjustment") return !layer.clipped && !layer.content.invert;
  return (
    layer.content.kind === "group" &&
    layer.blend === "passThrough" &&
    layer.content.children.some(
      (c) => c.visible && (needsBackdrop(c) || (c.content.kind === "adjustment" && !c.clipped)),
    )
  );
}

export function planDocument(doc: PsDocument): Plan {
  const extent = canvas(doc);
  if (!nonempty(extent)) throw new Error("Invalid Photoshop canvas size");
  function raster(
    id: string,
    name: string,
    bounds: Bounds,
    sourceIds: number[],
    read: Raster["read"],
    reason?: string,
  ): Raster {
    return { kind: "raster", id, name, bounds, sourceIds, read, reason };
  }
  function single(layer: PsLayer): Node | undefined {
    const id = "ps-" + layer.id;
    const { content, name } = layer;
    const bounds = content.kind === "text" ? content.box : layer.bounds;
    const base = { id, name, bounds, masks: layer.masks, blendMode: blendModes[layer.blend] };
    if (!nonempty(bounds)) return;
    const needsMask =
      !layer.masks && (layer.userMask || (layer.vectorMask && content.kind !== "path"));
    let reason: string | undefined;
    if (content.kind === "appearance") reason = content.reason;
    else if (needsMask) reason = "图层蒙版的源数据无法独立读取";
    else if (layer.effects) reason = "图层样式或滤镜需要 Photoshop 合成";
    else if (layer.fillOpacity !== 1 && content.kind === "group") reason = "组填充不透明度";
    if (reason) return raster(id, name, layer.bounds, [layer.id], "isolated", reason);
    if (content.kind === "group") {
      const children = stack(content.children, bounds);
      // An isolated capture inside a colored artboard already contains its background. Capturing
      // the board once keeps that background from obscuring editable siblings below the capture.
      if (
        content.artboard &&
        content.artboard.background !== "transparent" &&
        collectRasters(children).some((child) => child.read === "isolated")
      ) {
        return raster(id, name, bounds, [layer.id], "isolated", "画板背景与子图层效果共同合成");
      }
      return {
        ...base,
        kind: "group",
        children,
        opacity: layer.opacity * layer.fillOpacity,
        isolated: layer.blend !== "passThrough",
        background: content.artboard?.background,
      };
    }
    if (content.kind === "instance")
      return { ...base, kind: "instance", content, opacity: layer.opacity * layer.fillOpacity };
    if (content.kind === "image")
      return { ...base, kind: "image", content, opacity: layer.opacity * layer.fillOpacity };
    if (content.kind === "text")
      return { ...base, kind: "text", content, opacity: layer.opacity * layer.fillOpacity };
    if (content.kind === "path")
      return { ...base, kind: "path", content, opacity: layer.opacity * layer.fillOpacity };
    // Raw pixels contain no layer opacity. The isolated composite bakes it exactly once.
    return {
      ...raster(id, name, bounds, [layer.id], "pixels"),
      opacity: layer.opacity * layer.fillOpacity,
      blendMode: base.blendMode,
    };
  }
  function stack(all: PsLayer[], scope: Bounds, root = false): Node[] {
    // Form clipping chains before dropping hidden layers: an invisible base hides its clipped siblings.
    const chains: PsLayer[][] = [];
    for (const layer of all) {
      if (layer.clipped && chains.length) chains[chains.length - 1].push(layer);
      else chains.push([layer]);
    }
    const visible = chains
      .filter((chain) => chain[0].visible)
      .map((chain) => chain.filter((layer) => layer.visible));
    let lastBackdrop = -1;
    visible.forEach((chain, index) => {
      if (chain.some(needsBackdrop)) lastBackdrop = index;
    });
    const nodes: Node[] = [];
    if (lastBackdrop >= 0) {
      const prefix = visible.slice(0, lastBackdrop + 1).flat();
      const top = prefix[prefix.length - 1];
      const whole = root && lastBackdrop === visible.length - 1;
      nodes.push(
        raster(
          "stack-" + top.id,
          top.name,
          scope,
          whole ? [] : prefix.map((l) => l.id),
          whole ? "composite" : "isolated",
          "调整层或混合效果依赖下方图层",
        ),
      );
    }
    for (const chain of visible.slice(lastBackdrop + 1)) {
      if (chain.length > 1) {
        const [base, ...clips] = chain;
        if (
          base.clipBase &&
          clips.every((l) => l.content.kind !== "adjustment" && !needsBackdrop(l))
        ) {
          const opaque = single({
            ...base,
            content: base.clipBase.opaque,
            opacity: 1,
            blend: "normal",
            vectorMask: false,
          });
          if (opaque) {
            nodes.push({
              kind: "group",
              id: "clip-" + base.id,
              name: base.name,
              bounds: base.bounds,
              opacity: base.opacity,
              blendMode: blendModes[base.blend],
              isolated: true,
              masks: [base.clipBase.mask],
              children: [
                opaque,
                ...clips.flatMap((l) => {
                  const n = single(l);
                  return n ? [n] : [];
                }),
              ],
            });
            continue;
          }
        }
        nodes.push(
          raster(
            "clip-" + chain[0].id,
            chain[0].name,
            scope,
            chain.map((l) => l.id),
            "isolated",
            "剪贴链与基底共同合成",
          ),
        );
      } else if (chain[0].content.kind === "adjustment" && chain[0].content.invert) {
        const layer = chain[0];
        if (nodes.length) {
          const children = nodes.splice(0);
          nodes.push({
            kind: "group",
            id: "ps-" + layer.id,
            name: layer.name,
            bounds: scope,
            children,
            opacity: 1,
            isolated: true,
            invert: layer.opacity * layer.fillOpacity,
          });
        }
      } else {
        const node = single(chain[0]);
        if (node) nodes.push(node);
      }
    }
    return nodes;
  }
  const nodes = doc.compositeReason
    ? [raster("composite", "Photoshop", extent, [], "composite", doc.compositeReason)]
    : stack(doc.layers, extent, true);
  return { nodes, rasters: collectRasters(nodes) };
}
