# Photoshop PAGX 导出插件

Photoshop 2026 的 UXP Hybrid 插件。在 **增效工具 → PAGX 导出** 菜单中选择文档来源和导出格式，或在同名面板中先选择 **PAGX**（默认）或 **subHTML**，再选择文档。已验证的宿主为 macOS Apple Silicon 上的 Photoshop 27.4.0。

| 操作 | 导出的内容 |
| --- | --- |
| 导出当前文档 | 点击命令时的活动文档，包含未保存的图层修改，也支持尚未存盘的新文档。 |
| 选择 PSD 并导出 | 选择一份本地 PSD。若同一文件已打开，使用它在 Photoshop 中的当前版本。其余文件由插件临时打开，任务结束后关闭，并恢复原活动文档。 |

两种格式都导出一个静态画布，保留画板的位置、背景和裁切范围。面板会列出为保留外观而栅格化的图层及原因。

| 格式 | 输出 |
| --- | --- |
| PAGX | 单个 `.pagx` 文件，内嵌图片和排版用到的字形。 |
| subHTML | 建议文件名为 `文档名.subset.html`。PNG 图片内嵌为 data URI，路径使用内联 SVG，可直接用浏览器打开或单独移动。保留为文字的图层引用字体名称，查看时使用本机字体。 |

导出的 subHTML 可以直接交给仓库的导入器。

```sh
pagx import design.subset.html --html-no-snapshot --images embed -o design.pagx
```

## 转换架构

```text
Photoshop DOM / batchPlay / Imaging API
                 ↓
        PS 文档与图层模型
                 ↓
        转换器与合成计划 ← Photoshop 副本或合成像素
                 ↓
        subHTML 文档 ── 内嵌 PNG → .subset.html
                 ↓
        临时 PNG + libpag HTMLImporter
                 ↓
        内嵌资源的 PAGX
```

| 位置 | 职责 |
| --- | --- |
| `plugin/host.ts` | 读取 Photoshop 描述符与像素。按文档和图层 ID 操作，在副本中隔离需要合成的图层。 |
| `core/ps-layers/` | 归一化图层顺序、文档像素坐标、文字单位、路径、可见性、剪贴和混合属性。模型可独立于 Photoshop 构造。 |
| `core/converter/` | 根据合成依赖保留结构或请求像素，把文档坐标转换为父容器的局部坐标，生成有绘制顺序的节点。 |
| `core/subhtml/` | 定义导出器写入的元素子集，负责属性编码、文本转义及 ID 唯一性。 |
| `native/` | 在插件进程内调用仓库的 HTML importer，关闭自动 flex 推断，解析内联 SVG，嵌入 PNG 和字形，将完整结果原子写入目标。 |
| `plugin/export.ts`、`plugin/panel.ts` | 两个入口共用的文档生命周期、选择器、进度、取消与结果展示。 |

图层语义和目标子集分别以仓库规范为依据。[PSD 图层规范](../../spec/psd_layer_spec.zh_CN.md) · [HTML 子集规范](../../spec/html_subset.zh_CN.md) · [HTML importer](../../src/pagx/html/importer)

### 导出时如何选择表示

转换器分别读取内容、填充、描边、蒙版、实例变换和合成关系。能够独立表达的属性写入 PAGX 节点，能够组合表达的外观通过多个节点保留。Photoshop 能提供最终贝塞尔轮廓时，插件可用路径保留形状。需要专有算法时，按依赖范围取本层、剪贴组或参与混合的下方图层，面板列出原因。PAGX 与 subHTML 共用这套规划。各类外观的验收方法见[逐例测试说明](test/fixtures/README.md)。

## 构建、加载与打包

从仓库根目录执行。沿用 libpag 的原生构建环境，另需 Ninja、Node.js、npm、Python 3 和已解压的 Adobe UXP Hybrid SDK。macOS 使用 Xcode 命令行工具，Windows 可在配置好 C++ 工具链的 x64 开发者终端构建。构建脚本按运行平台放置原生模块。Windows x64 与 Intel Mac 的宿主运行仍待验证。[Adobe Hybrid 构建指南](https://developer.adobe.com/uxp/guides/how-to/hybrid-plugins/build)

```sh
npm ci --prefix tools/photoshop-pagx
python3 tools/photoshop-pagx/build.py --sdk /absolute/path/to/uxp-hybrid-plugin-sdk
```

在 Adobe UXP Developer Tools 中执行 **Add Plugin**，选择 `tools/photoshop-pagx/dist/manifest.json`，再执行 **Load**。开发加载需要 Photoshop 和 UDT 启用开发模式。插件运行时的转换全部在本地完成。

在 UDT 的插件操作菜单选择 **Package…** 可得到 CCX。使用 Adobe UDT CLI 时，传入绝对清单路径，确保 Photoshop 能解析同目录下的原生模块。

```sh
mkdir -p tools/photoshop-pagx/build/package
uxp plugin package --apps PS \
  --manifest "$PWD/tools/photoshop-pagx/dist/manifest.json" \
  --outputPath "$PWD/tools/photoshop-pagx/build/package"
```

本机安装包位于 `build/package/org.libpag.photoshop.pagx_PS.ccx`。开发实例卸载后，可双击 CCX 或使用 Adobe Unified Plugin Installer Agent 安装。macOS 默认使用本机临时签名。构建正式发行版时，通过 `PAGX_CODESIGN_IDENTITY` 指定 Developer ID，并按 Adobe 指引完成公证和目标架构验证。[Adobe 打包指南](https://developer.adobe.com/uxp/guides/how-to/distribution/package/) · [安装方式](https://developer.adobe.com/uxp/guides/how-to/distribution/install/)

## 矢量形状与填充

源矩形和椭圆在形状参数与路径对应时保留为 PAGX 基元。一般轮廓保留贝塞尔控制点和闭合状态。复合路径保留原始操作顺序，浏览器使用同一组操作计算出的轮廓。线性、径向、角度、菱形和镜像渐变保留色标与透明度，插件从 Photoshop 读取一维颜色曲线以还原其中点和插值方式。图案保留一个内嵌重复单元、缩放、旋转和相位。

实线描边保留宽度、对齐、端帽和连接。对于 Photoshop 在内侧或外侧单独排布的虚线，插件读取临时单层印刷副本中的贝塞尔轮廓，并将填充和描边绘制为独立矢量。临时副本在导出结束时关闭。

## 文字与蒙版

点文字保留基线和仿射变换，竖排使用纵向 TextBox。段落优先读取 PSD 中已经完成的折行、样式范围和每行基线。Photoshop 能提供统一颜色的变形字形轮廓时，弧形文字保留为矢量路径。像素图层上的矢量蒙版、形状上的像素蒙版、无描边填充的软矢量蒙版和组蒙版可独立于内容保存，浓度和羽化在蒙版内合成。

纯色形状的普通颜色或渐变叠加、实色效果描边，以及无扩展、无杂色、线性轮廓的内阴影和投影可以独立绘制。源填充、样式和整个图层分别应用各自的不透明度。发光、斜面浮雕及光泽等专有效果可在对应图层合成。

## 合成与智能对象

剪贴链对共同基底的透明度只应用一次。可表达的混合模式和图层透明度独立保留。普通、无局部蒙版的反相调整可把颜色矩阵施加在作用域内的下方内容，并保留调整强度。Blend If 和依赖背景的复杂调整按合成顺序处理。

PSD、PSB 及可独立解析的静态 SVG 智能对象可作为共享的 `Composition`。实例分别保留仿射或四角投影变换。SVG 的几何、符号和简单类样式通过原生 SVG 导入器解析。普通高斯智能滤镜施加在变换后的实例上。局部滤镜蒙版通过互补权重混合原始和模糊实例，两者引用同一份可编辑源。高反差保留、非投影网格变形等组合由 Photoshop 合成相应实例。

照片保持像素素材。对于沿像素网格缩小的纯像素嵌入对象，插件可采用 Photoshop 的置入采样保留原稿在文档分辨率下的外观，实例变换和矢量蒙版仍独立。源文档含矢量时，插件校验分层转入 sRGB 后的合成再选择表示。单色位图和 16/32 位合成由 Photoshop 转换并保留透明度。未保存文档的元数据从临时副本读取，画板坐标换算回当前原稿。

## 分层验证

可直接打开的分层 PSD、Photoshop 参考 PNG、特性矩阵和逐例验收结果见 [PSD 导出回归样本](test/fixtures/README.md)。其中包含独立的点文字、复合路径、剪贴、混合、调整层、智能对象、颜色模式和跨特性的组合稿。

```sh
npm test --prefix tools/photoshop-pagx
npm run test:coverage --prefix tools/photoshop-pagx
python3 tools/photoshop-pagx/test/native_export.py \
  tools/photoshop-pagx/build/tools/photoshop-pagx/native/photoshop-pagx-check
```

Jest 测试覆盖转换逻辑，并通过模拟 Photoshop 和 UXP 接口验证插件的读取、导出、取消和清理行为。`test:coverage` 将逐行报告写入 `coverage/jest/index.html`，包括未执行的模块。Python 测试使用与插件相同的原生导出实现，验证文本、路径、嵌入素材、像素和写入失败后的文件状态。若构建时指定了 `--build-dir`，将测试程序路径改为对应目录。

宿主回归使用独立开发插件 ID。将 Photoshop 安装目录中的 Adobe `all-layer-types.psd` 提供给准备脚本，并选择空测试目录。测试载入后会自动运行，创建的副本和文档由测试负责清理。

```sh
python3 tools/photoshop-pagx/test/prepare_host_test.py \
  "/path/to/all-layer-types.psd" /absolute/path/to/empty-test-folder
uxp plugin load --apps PS --manifest /absolute/path/to/empty-test-folder/manifest.json
```

测试插件的 `PluginData` 目录包含 `report.json`、PAGX、subHTML 和 Photoshop 独立采集的参考 PNG。用带渲染支持的 `pagx` 命令及 Python Pillow 检查文件结构和预乘 RGBA 像素。覆盖磁盘与当前文档、已打开且有修改的 PSD、未保存文字、双画板、带透明度的剪贴链、16 位文档和取消导出。subHTML 用例会单独复制到新目录，重新导入并与直接导出的 PAGX 比对渲染结果。

```sh
python3 tools/photoshop-pagx/test/verify_host.py "/path/to/PluginData" --pagx pagx
```

在 Photoshop 27.4.0 和本仓库的 PAGX 渲染器上，磁盘 PSD、当前文档、双画板及 16 位宿主样稿的预乘 RGBA 与 Photoshop 逐像素一致。透明剪贴链的最大单通道差为 1，带独立矢量蒙版的 Adobe 多图层样稿最大单通道平均绝对误差为 0.073（8 位范围 0–255）。未保存的 Arial 文字保留 `Text`、`GlyphRun` 和内嵌字形。4 组独立 subHTML 由同一原生导出器重导入后，与直接 PAGX 回渲逐像素一致。
