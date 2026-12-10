# HTMLExporter 原生 D2C 模块接入方案

建议在 `src/pagx/html/d2c/` 实现 C++ 结构化 HTML 导出。输入是已经导入内存的 `PAGXDocument`，输出是可修改文案、可随内容伸缩的 HTML。转换顺序、节点模型、样式和资源占位契约以仓库中的脚本为准。下文的 C++ 文件及接口均为拟议设计，第 5 节的数据来自实际运行的参考脚本。[脚本源码](../../../../pagx2html.mjs) · [脚本流程说明](../../../../pagx2html.md)

## 1. 接入 HTML exporter

在 `HTMLExporter.cpp` 提取 `BuildHTML()` 开头的文档准备逻辑，按需执行 `applyLayout()`，检查布局状态与未解析的外部导入。以现有 `HTMLPlusDarkerRenderer::RenderAll()` 调用之前的位置作为分流点。高保真路径执行原有预处理，通过 `HTMLWriter` 输出图层，再舍入坐标、提取样式、封装固定画布。D2C 路径从同一份文档构建语义树、CSS 和响应式页面。两条路径共享 `HTMLBuilder` 转义、蒙版引用收集、磁盘和内存 ZIP 的资源写出。[现有接入位置](../HTMLExporter.cpp#L203) · [资源写入实现](../HTMLWriterUtils.cpp#L56)

**CLI** 在 `pagx export --format html` 下增加 `--html-profile d2c`，缺省走现有高保真路径。`CommandExport.cpp::ExportToHTML` 使用同一次 `FromFile` 的结果调用 C++ API。拟议调用示例为

```sh
pagx export --format html --html-profile d2c --input '落地页@1x.pagx' --output out/page.html --html-report
```

**C++** 在 `HTMLExporter` 上增加下列具名入口。独立的 `HTMLD2COptions` 承载 D2C 参数，旧二进制调用者仍按原布局传递 `HTMLExportOptions`，现有 `ToFile(doc, path, {})` 等调用也能唯一解析。`HTMLOutputMode` 只表达 Fragment 与 FullDocument。[公共 API](../../../../include/pagx/HTMLExporter.h) · [CLI 入口](../../../cli/CommandExport.cpp#L576)

| 拟议入口 | 画板选择与交付 |
| --- | --- |
| `ToD2CHTML` | 选中一张画板，返回片段或完整 HTML。沿用必选绝对 `resourceDir` 及其目录名作为资源 URL 前缀的约定。 |
| `ToD2CFiles` | CLI 调用此入口。一次建立文档索引，按场景顺序输出所有匹配画板，返回成功状态及已写完的文件列表。单张使用指定的 HTML 路径。多张使用 `<stem>-<画板名>.html`，每页使用自己的同名资源目录。 |
| `ToD2CData` | 选中一张画板，通过 `MemZipWriter` 返回含完整 `index.html` 及所需 `assets/` 条目的 ZIP。资源条目写入失败时返回空指针和具体错误。 |

名称选择器沿用 MJS 的精确匹配，另提供从 1 起算的画板序号处理重名。单页入口在候选多于一张时返回名称与序号供选择，零匹配返回错误。批量入口先生成完整文件名清单，对空名、路径分隔符以及清理后重名的情况使用稳定名称与顺序后缀。实测 `Board/A` 和 `Board:A` 在 MJS 中会写到同一路径，C++ 的验收要求两份文件均可打开。每页资源准备成功后再发布该页 HTML，批量中途失败时返回已完成页及出错画板。

`CFG` 映射为每次调用的选项和内部常量。基线采用 `fit=auto`、遮挡剔除开启、`iconMax=160`、单图 SVG 上限 1500、`webfont=none`，`keepDecor`、`svgIcons`、`templates`、`names` 默认关闭。CLI 对应提供 `--html-frame`、`--html-frame-index`、`--html-fit`、`--html-no-cull`、`--html-keep-decor`、`--html-icon-max`、`--html-svg-icons`、`--html-assets`、`--html-templates`、`--html-names`、`--html-webfont`、`--html-font-css` 和 `--html-report`。可选报告由库返回结构化数据，由 CLI 打印。当前 CMake 在 `PAG_BUILD_PAGX` 内递归收集 `src/pagx/html/` 并单列 `importer/`，可以直接收录 `d2c/` 的 C++ 文件。ZIP 入口沿用现有 HTML/PPT 编译条件。[构建配置](../../../../CMakeLists.txt#L456)

## 2. 执行流程与目录划分

```mermaid
flowchart LR
  Doc["PAGXDocument"] --> Index["建索引与遮挡剔除"]
  Index --> Frames["发现和选择画板"]
  Frames --> Build["逐画板递归构建 IR"]
  Build --> Flow["在容器返回前推断布局、折叠"]
  Flow --> Sem["标注整页语义"]
  Sem --> Emit["prepare → emit → stylesheet"]
  Emit --> Out["封装 HTML、交付资源和报告"]
```

| 拟放入 `d2c/` 的文件 | 对应 MJS | 职责与阶段产物 |
| --- | --- | --- |
| `D2CExporter.h/.cpp` | `convert`、`find_frames`、`convert_frame`、`fit_assets` | 调度文档预处理和选板。每张画板创建一个 page 和一个 emitter，构建子树后对无布局的 page 执行 `flowify(page, true)`，最后封装片段或整页。 |
| `D2CNode.h` | `N`、`walk`、`plain` | 定义五类 IR 节点、布局、富文本 run 与图形载荷。后续阶段在同一棵树上工作。 |
| `D2CConverter.h/.cpp`、`D2CGeometry.cpp` | `Converter`、`visible/cull_occluded/expand`、`lrect/prect/subtree_extent/stats/build/collapse` | 从类型化节点建立索引、计算几何和可见性，处理辅助层、绘制顺序及子树分类。`build` 返回零到多个节点，允许穿透无绘制的包装层。 |
| `D2CGraphics.cpp`、`D2CText.cpp`、`D2CSvg.cpp` | `graphic/paint_css`、`text_node/relayout_lines`、`svg_of/svg_layer` | 实现 converter 的叶节点构建。分别产出形状样式、带样式的文本 run、图片或带 viewBox 的 SVG 载荷。 |
| `D2CFlowLayout.cpp` | `flowify/infer_stack/region/arrange_col/arrange_row/absorb/input_field` | 在子节点几何齐备时还原行列、背景、换行和输入框。推断失败时保留局部定位，记录重叠、变换或越界原因。 |
| `D2CSemantics.cpp` | `annotate(page)` | 在整页布局确定后识别按钮、标题、页眉、导航、区段、页脚，设置 `tag/role/hint`。 |
| `D2CEmitter.h/.cpp`、`D2CAssets.cpp` | `Emitter.prepare/emit/cls/stylesheet/sprite/templates/asset` | 先统计字体与组件频次，遍历 IR 时登记 CSS 类和 SVG 符号，最后生成样式表、精灵图及模板。资源解析接入 exporter 的输出上下文。 |

几何、图形、文本和 SVG 文件分开实现同一个内部 converter。输入框由 `input_field` 的几何判定形成，语义阶段据此处理内部文本，发射阶段负责生成标签。

## 3. 核心数据结构

| C++ 数据 | 需要表达的内容 |
| --- | --- |
| 文档索引与 `D2CFrame` | converter 只读借用 Layer、Composition、Image、PathData，复用已解析的引用和 `CollectMaskReferenceLayers`。`D2CFrame` 保存场景序号、名字、源 ID、本地边界及画板来源，可以代表一个 Layer 或文档画布。 |
| `D2CNode` | `Box / Text / Input / Shape / Placeholder` 对应 `box/text/input/shape/ph`。每个节点拥有有序子节点，保存源节点标识、父坐标系几何、局部变换、绘制顺序、paint、clip、opacity 和 blend。记录组件 ID/name、设计坐标 `po` 和语义 `tag/role/hint/isContext`。合成的行列节点可无源 ID。 |
| `D2CLayout` 与节点布局字段 | 可选布局描述方向、主轴与行间距、可换行、四边 padding、align 和 justify。子项分别记录宽高的 fixed/hug/fill、flow/grow/stretch、推断边距、背景层、局部堆叠、静态撑高锚点及内容是否装得下。 |
| `D2CTextRun` 与图形载荷 | run 保存原文、字体族、字号、字重、字距、颜色或渐变、大小写、装饰。节点保存主 run 下标、换行、截断、锚点及输入类型。图形保存来源、缩放模式、占位种类和可选 SVG 内容，直到发射时决定具体标签。 |
| 每次调用和每张画板的状态 | 文档级保存遮挡集合、展开结果、本地边界、子树范围和统计缓存。MJS 的 `stats` 四项分别为文本、位图、图形数量和最大字号。依赖实例或父变换的结果按实例计算。每页独立保存 CSS 签名、分配顺序、符号、模板及布局回退记录。报告将文档级冲突数与当前画板计数分别列出。 |

节点通过 `Node::customData` 读取设计工具元数据，键已去掉 `data-` 前缀，例如 `node-type`、`stack-positioning`、`component-id`。普通 PAGX 或内存创建的文档直接使用类型化字段。MJS 用 XML 中是否写了 `flex` 判定 grow，且在缺少 `alignment` 时取 start。C++ 模型已将这两个字段的缺省值落实为 0 和 Stretch。原生适配层采用正 flex 权重、显式设计元数据和模型的对齐值，给这两个差异各设一个最小用例。导入时发现的问题沿用 `doc.errors`，转换报告补充当前模型中可观察到的回退。这个读取方式同时适用于 `FromFile`、`FromXML` 和程序创建的文档。[节点数据](../../../../include/pagx/nodes/Node.h) · [导入处理](../../PAGXImporter.cpp#L282)

## 4. 转换规则与回退

1. **遮挡剔除。** 在同父、坐标可信的兄弟之间按绘制顺序比较。只有上层实心不透明矩形完全覆盖下层的可见范围，才将下层加入剔除集合。下层的可见范围包含外伸的后代和效果，并与父裁剪窗相交。自动布局中的流内子项跳过比较。圆角、透明位图、蒙版、旋转或背景混合使覆盖范围存疑时保留两个节点。先收集再提交标记，同时清除所有依赖可见性的缓存。
2. **选板与几何。** 从场景树识别设计图层类型和有结构证据的辅助层，合成资源定义只供实例引用。按 `find_frames` 顺序选择可见的 `node-type=15` 层及同级符合尺寸条件（宽高均至少 320）的 `4/15/16` 层。设计稿缺少 15 时展开 `__layout`，沿仅含大尺寸候选的单层包装向下查找，再取该级非文本候选。普通 PAGX 缺少设计画板线索或仅有直接绘制的文本时，以 `doc.width × doc.height` 建立一张画布，将顶层可见内容按序送入 `build`。画板局部原点 `(x0,y0)` 只扣除一次。区分作者尺寸、本地几何、父系矩形和布局解算位置。百分比及约束使用解算值，带矩阵的线段使用局部路径交叉验证，避免二次叠加平移或旋转。非正或非有限画板尺寸返回包含所选画板的错误。
3. **子树构建。** 按 MJS 顺序处理文本、蒙版组、无文本图形或面板、插画、透明包装、普通容器。对 `__layout`、`__clip`、`__masked_by*`、`__wrap_row*` 和 `__slot` 同时核对结构或对应元数据。只在能保留裁剪、变换、透明度、绘制顺序及组件身份时展开或折叠。`scrollRect` 携带的原点参与内容偏移，深层越界也要保留裁剪。引用合成按实例处理，以当前递归路径判环，重复使用同一合成的兄弟都可输出。无法用 CSS 表达的图形进入 SVG 或资源占位并记录原因。混合文本与图形的原生 Layer 保留其背景、合成、子层、前景的绘制顺序。
4. **布局与文案。** 优先采用显式横纵布局和有效辅助层。设计稿中 `stack-positioning` 优先于 `includeInLayout`，冲突进入报告。无布局容器先吸收满足条件的底层背景，再沿 Y、X 投影切分行列。切分须保留重叠内容的先后关系。不可分的区块保留局部层叠或绝对坐标，满足底部文本锚定条件时允许撑高。裁剪窗保持设计高度。负 gap 用后续流内兄弟的负 margin 表达。文本内容取 `Text::text`，保留富文本、显式换行及省略号。由 `GlyphRun` 恢复行界只在能对应原文字符边界时执行，连字、emoji 或多个 glyph 对一个字符时保留原文交给浏览器换行。
5. **语义与样式。** `annotate` 使用位置、结构、文本、字号及字重判定 HTML 标签，按钮内文使用 `span`，可识别输入保留 `label/input` 与 placeholder。`role` 和 `hint` 用于类名。发射器以规范化属性键值作为去重签名，按首次遇见的顺序分配类名。复现脚本的高频颜色变量（至少三次）、字体变量、重复组件模板及按 viewBox 和内容去重的 SVG 符号。几何计算保留精度，到 CSS 序列化时按脚本的 `fmt/px` 规则舍入。
6. **资源与下游契约。** 优先消费 `Image::data`（含调用方 `loadFileDataMap` 提供的字节），其次解析可读本地图片及显式 `assets` 目录中的哈希文件。`FromFile` 已处理输入文件相对路径，内存文档可显式给出资源基目录。对已确认可用的图片复用 `GetImageSrc`、MIME 检测和 `HTMLWriterContext::writeResource`。需要保留裁剪或组合效果的资源以整个节点为单位。未解析的哈希、待导出的复杂图形输出 `.ph` 及 `.ph-img/.ph-icon`、`data-ph`、可用的 `data-src`。有源 ID 时输出 `data-node-id` 和 `data-export="png|svg"`。`__slot` 按脚本规则找到实际可导出的子 ID。无 ID 的内容保留占位尺寸并记入报告。有组件标识的幸存节点输出 `data-comp-id` 及可用的 `data-comp-name`，独立于调试选项 `names`。源图缺失产生占位，已选资源无法交付则返回写入错误。[脚本发射契约](../../../../pagx2html.mjs#L2375)
7. **视口与片段。** 整页支持 `auto/rem/vw/scale/zoom/none`。auto 按选中画板宽度取值，宽度 ≤ 750 走 rem，其余走 scale。Fragment 的 reset、CSS 变量、SVG ID 和缩放目标限制在片段根内，可传 `scopeId` 供同页多实例使用。片段的 rem 等比换算使用局部长度变量，scale/zoom 测量嵌入容器，在与整页相同的可用宽度下得到相同几何。D2C 的响应式样式由 emitter 一次生成。

## 5. 实稿参考基线

对 `/Users/yucong/Downloads/pagxtest` 的 10 个文件执行了两轮。第一轮采用 MJS 默认选项并开启 `--report`，第二轮增加 `--svg-icons --templates --names`。两轮各得到 10 个 HTML。表中的画板尺寸取自脚本实际选中的画板，单位为设计像素。

| 输入 | 选中画板尺寸 | 默认 CSS 类 | 默认资源占位 | 第二轮 SVG 符号 | 第二轮模板 |
| --- | ---: | ---: | ---: | ---: | ---: |
| 1111.pagx | 1920 × 4061 | 119 | 39 | 24 | 2 |
| Group 2147239001.pagx | 1920 × 8648 | 297 | 123 | 49 | 4 |
| Group 2147239002.pagx | 1920 × 6205.86 | 355 | 108 | 49 | 2 |
| Group 2147239238.pagx | 800 × 1628 | 54 | 22 | 19 | 2 |
| 官网首页.pagx | 1920 × 4582 | 305 | 69 | 39 | 5 |
| 已登录.pagx | 1920 × 1494 | 145 | 42 | 29 | 3 |
| 落地页@1x.pagx | 1920 × 3997 | 170 | 48 | 21 | 2 |
| 行业-零售.pagx | 1920 × 3645 | 110 | 35 | 17 | 5 |
| 角色分配弹窗.pagx | 1080 × 750 | 26 | 7 | 3 | 0 |
| 详情页.pagx | 1920 × 5241 | 535 | 171 | 84 | 19 |

只有“已登录”和“落地页@1x”含 `node-type=15`。后者的文档尺寸为 6310 × 18886，实际选中的“落地页”画板为 1920 × 3997。“角色分配弹窗”实际选中名为 `__clip` 的层。10 张实稿在 auto 下全选 scale。原始文档共含 260 个 `Image`，来源全部为 `hash:`。未提供资源目录时默认输出共 664 个占位，包含位图、图标及效果层。报告还记录了 2405 处流式定位标记冲突。第二轮共生成 334 个 SVG 符号和 44 个模板。

复现时使用仓库版本 `f3b5c14be` 的 `pagx2html.mjs`。该版本导入的同目录 `_contract.mjs` 未随仓库提供。以下命令在临时目录运行脚本原件的副本，两项默认输出路径函数只作导入占位，调用即报错。显式传入 `-o` 的两轮均未调用它们。从仓库根目录执行

```sh
(
  set -eu
  corpus="${PAGX_TEST_DIR:-/Users/yucong/Downloads/pagxtest}"
  work="$(mktemp -d /tmp/pagx-d2c.XXXXXXXX)"
  work="$(cd "$work" && pwd -P)"
  cp pagx2html.mjs "$work/"
  cat > "$work/_contract.mjs" <<'JS'
export function ensureD2cPath() { throw new Error('Pass an explicit -o'); }
export const displayPath = ensureD2cPath;
JS
  mkdir "$work/default" "$work/svg"
  for input in "$corpus"/*.pagx; do
    name="$(basename "$input" .pagx)"
    node "$work/pagx2html.mjs" "$input" -o "$work/default/$name.html" --report > "$work/default/$name.log"
    node "$work/pagx2html.mjs" "$input" -o "$work/svg/$name.html" --report --svg-icons --templates --names > "$work/svg/$name.log"
    test -s "$work/default/$name.log" && test -s "$work/svg/$name.log" || exit 1
  done
  echo "$work"
)
```

## 6. 实施顺序与验收

| 交付步骤 | 验收依据 |
| --- | --- |
| 1. 接通文档、选板与 IR | 以 MJS 的 `find_frames` 和 `Converter` 结果做对照，逐页核验画板身份、顺序、边界、文本 run、组件和占位源 ID。补一份无设计元数据、含多个顶层图层和直接 Text 的内存文档，以及同名和文件名清理后重名的多画板文档。 |
| 2. 移植绘制、流式布局与语义 | 对同一输入比较归一化 DOM 的父子关系、绘制顺序、标签、原文、输入框 placeholder、组件和占位属性。以可复现的小图覆盖流内误剔除、旋转细线、带蒙版的兄弟、嵌套裁剪、负 gap 和换行。对合成引用环与共享实例分别断言终止及实例数。 |
| 3. 完成 emitter、资源和三个输出入口 | 在两轮配置下逐页核验类所代表的样式、符号和模板引用、选择器及路径有效性。补测内嵌图片、相对路径、可解析与缺失的哈希、资源写入失败、两个片段同页以及 ZIP 内每个本地 URL 对应的条目。重复执行应得到稳定的结构与命名。 |
| 4. 浏览器验收与默认路径回归 | 固定 Chromium 版本、字体、资源和 DPR，在设计宽度及窄视口对同一画板的 MJS/C++ 结果截图并采集关键元素边界。将流式正文加长，检查容器撑高、后续内容移动、裁剪和单行截断。另测 750/751 两侧的 auto 及显式 fit 模式。用现有 `PAGXHtmlTest`、`PAGXHTMLDataTest` 和 `HTMLStyleExtractorTest` 回归高保真路径。 |

对照时只归一化排版缩进、自动类名和资源目录前缀。保留文本中有意义的空白、类所指向的实际声明和资源引用关系。设计尺寸下使用相同字体且无变换的确定性盒子，建议逐边误差不超过 0.5 CSS px。结构、文案、组件归属、错误剔除和未解析链接逐项断言。原生模型语义或保守回退造成的有意差异，应关联通用规则及最小回归用例。实稿目录由测试参数传入，仓库内的小用例承担常规 CI。
