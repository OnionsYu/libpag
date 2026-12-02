import type { Bounds, Geometry } from "../core/ps-layers/model";
import type { PDFRawStream } from "pdf-lib";
declare function require(name: string): any;
const { app, action, constants: C } = require("photoshop");
const { storage } = require("uxp");
type Matrix = [number, number, number, number, number, number];
function concat(a: Matrix, b: Matrix): Matrix {
  return [
    a[0] * b[0] + a[2] * b[1],
    a[1] * b[0] + a[3] * b[1],
    a[0] * b[2] + a[2] * b[3],
    a[1] * b[2] + a[3] * b[3],
    a[0] * b[4] + a[2] * b[5] + a[4],
    a[1] * b[4] + a[3] * b[5] + a[5],
  ];
}

// Photoshop's print renderer supplies the original cubic outline of its aligned dashes and
// warped glyphs as an image clip. Accept only the simple, single-page clipped image paint.
async function imageClips(
  bytes: ArrayBuffer,
  box: Bounds,
  ppi: number,
  height: number,
): Promise<Geometry[]> {
  const pdf: typeof import("pdf-lib") = require("../vendor/pdf-lib.js");
  const document = await pdf.PDFDocument.load(bytes, { updateMetadata: false });
  const pages = document.getPages();
  if (pages.length !== 1) throw Error("印刷轮廓含多个页面");
  const page = pages[0],
    contents = page.node.Contents();
  const streams =
    contents instanceof pdf.PDFArray
      ? contents.asArray().map((r) => document.context.lookup(r))
      : [contents];
  const parts: string[] = [];
  for (const stream of streams) {
    if (!(stream instanceof pdf.PDFRawStream)) throw Error("无法读取印刷内容流");
    const data = pdf.decodePDFRawStream(stream as PDFRawStream).decode();
    for (let i = 0; i < data.length; i += 8192)
      parts.push(String.fromCharCode(...data.subarray(i, i + 8192)));
    parts.push("\n");
  }
  const scale = ppi / 72;
  let matrix: Matrix = [scale, 0, 0, -scale, -box.left, height - box.top];
  let clip: Geometry | undefined;
  const stack: { matrix: Matrix; clip?: Geometry }[] = [],
    painted: Geometry[] = [],
    path: string[] = [],
    operands: string[] = [];
  function point(x: number, y: number) {
    return [
      matrix[0] * x + matrix[2] * y + matrix[4],
      matrix[1] * x + matrix[3] * y + matrix[5],
    ].join(" ");
  }
  for (const token of parts.join("").trim().split(/\s+/)) {
    if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(token) || token.startsWith("/")) {
      operands.push(token);
      continue;
    }
    const n = operands.map(Number);
    function check(count: number) {
      if (n.length !== count || n.some((x) => !Number.isFinite(x)))
        throw Error("无效的印刷轮廓坐标");
    }
    switch (token) {
      case "q":
        stack.push({ matrix, clip });
        break;
      case "Q": {
        const saved = stack.pop();
        if (!saved) throw Error("印刷状态不匹配");
        ({ matrix, clip } = saved);
        break;
      }
      case "cm":
        check(6);
        matrix = concat(matrix, n as Matrix);
        break;
      case "m":
      case "l":
        check(2);
        path.push(token.toUpperCase() + point(n[0], n[1]));
        break;
      case "c":
        check(6);
        path.push("C" + [point(n[0], n[1]), point(n[2], n[3]), point(n[4], n[5])].join(" "));
        break;
      case "h":
        path.push("Z");
        break;
      case "re":
        check(4);
        path.push(
          "M" +
            point(n[0], n[1]) +
            "L" +
            point(n[0] + n[2], n[1]) +
            "L" +
            point(n[0] + n[2], n[1] + n[3]) +
            "L" +
            point(n[0], n[1] + n[3]) +
            "Z",
        );
        break;
      case "W":
      case "W*":
        if (clip || !path.length) throw Error("复合印刷裁切无法单独还原");
        clip = { d: path.join(" "), rule: token === "W" ? "nonzero" : "evenodd" };
        break;
      case "n":
        path.length = 0;
        break;
      case "Do":
        if (!clip || !/^\/Im\d+$/.test(operands[0])) throw Error("印刷数据缺少矢量裁切");
        painted.push(clip);
        break;
      default:
        throw Error("不支持的印刷轮廓操作 " + token);
    }
    operands.length = 0;
  }
  if (stack.length || !painted.length) throw Error("未取得完整印刷轮廓");
  return painted;
}

export async function printOutline(
  doc: any,
  layer: any,
  box: Bounds,
  paints: number,
  ctx: any,
): Promise<Geometry> {
  const fs = storage.localFileSystem,
    folder = await fs.getTemporaryFolder();
  const file = await folder.createFile(
    "pagx-outline-" + Date.now() + "-" + Math.random().toString(36).slice(2) + ".pdf",
  );
  let copy: any;
  try {
    copy = await app.createDocument({
      width: doc.width,
      height: doc.height,
      resolution: doc.resolution,
      mode: C.NewDocumentMode.RGB,
      depth: 8,
      profile: "sRGB IEC61966-2.1",
      fill: "transparent",
      name: "PAGX outline",
    });
    await ctx.hostControl.registerAutoCloseDocument(copy.id);
    await action.batchPlay([{ _obj: "select", _target: [{ _ref: "document", _id: doc.id }] }], {});
    await layer.duplicate(copy);
    const [_, reply] = await action.batchPlay(
      [
        { _obj: "select", _target: [{ _ref: "document", _id: copy.id }] },
        {
          _obj: "save",
          as: { _obj: "photoshopPDFFormat", preserveEditing: false, vectorData: true },
          in: { _path: fs.createSessionToken(file), _kind: "local" },
          documentID: copy.id,
          copy: true,
          lowerCase: true,
          _options: { dialogOptions: "dontDisplay" },
        },
      ],
      {},
    );
    if (reply?._obj === "error") throw Error(reply.message);
    const clips = await imageClips(
      await file.read({ format: storage.formats.binary }),
      box,
      doc.resolution,
      doc.height,
    );
    if (clips.length !== paints) throw Error("独立图层的印刷绘制数量不匹配");
    return clips[clips.length - 1];
  } finally {
    try {
      if (copy && !ctx.isCancelled) await copy.closeWithoutSaving();
    } finally {
      await file.delete();
    }
  }
}
