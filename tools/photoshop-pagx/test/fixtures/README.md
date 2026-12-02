# Photoshop → PAGX 测试原稿

用 Photoshop 打开 [mixed-scene.psd](psd/mixed-scene.psd)，选择「增效工具 → PAGX 导出 → 导出当前文档为 PAGX」。这张卡片在同一画布上放置了可编辑标题、矢量圆点、剪贴纹理和带样式的页脚。可以同时检查图层顺序、文字和路径是否保留，再与 [Photoshop 合成参考图](reference/mixed-scene.png) 对照。其余原稿位于 [psd](psd)，基准图位于 [reference](reference)，文件按同名配对。

## 设计与覆盖

以保存后能重新打开的 PSD 状态作为覆盖单位。绘图工具写入的普通像素共用像素样本。文字、形状、蒙版、效果、调整层和智能滤镜则在源稿中保留各自的 Photoshop 语义。独立原稿隔离导出分支，同一份原稿中的对照组保持几何或底图相同，最后用组合稿检查跨层相互作用。文档级参数各用独立文件，以免位深、色彩配置或顶层调整一次触发整幅合成，掩盖其他特性。

| 特性 | 原稿 | 打开和导出时观察的内容 |
| --- | --- | --- |
| 图层树、顺序与边界 | [empty](psd/empty.psd)、[flattened](psd/flattened.psd)、[layers](psd/layers.psd) | 全透明占位、拼合背景、同名中文和特殊字符、隐藏父组、空组、嵌套锁定层、负坐标和右下越界。重叠色块检验绘制顺序、像素 Alpha、图层与组不透明度。 |
| 多级分组 | [deep-stack](psd/deep-stack.psd) | 8 行 × 8 块半透明色片，分行后两两成组，共四级。检查 64 个具名叶节点、嵌套关系及重叠边缘。 |
| 简单形状与描边 | [paths](psd/paths.psd) | 亚像素矩形、椭圆贝塞尔曲线、实线居中描边。导出的三个几何对象要能作为路径检查。 |
| 复合轮廓和填充 | [compound-paths](psd/compound-paths.psd)、[fills](psd/fills.psd)、[pattern-fill](psd/pattern-fill.psd) | 减去子路径的孔洞、异或交叠、三色标与透明度色标的线性和径向渐变、内侧虚线、无填充外描边、自制的 9 × 7 重复图案。 |
| 文字单位与字符 | [type-72](psd/type-72.psd)、[type-300](psd/type-300.psd)、[international-type](psd/international-type.psd) | 相同像素字号和基线分别存于 72、300 ppi 的原稿中，用于检查 PAGX 的字符串、字号、字形和落点。另测中文、拉丁字母、组合重音、连续空格和 XML 特殊字符。 |
| 排版和文字变换 | [typography](psd/typography.psd)、[warp-type](psd/warp-type.psd) | 段落框、居中、强制换行、多样式区间、字距、旋转和直排。弧形文字与同字同字号的未变形点文字放置在上下两行。 |
| 蒙版和剪贴 | [masks](psd/masks.psd)、[vector-mask](psd/vector-mask.psd)、[clipping](psd/clipping.psd) | 启用及禁用的像素蒙版、浓度与羽化、矢量与像素蒙版共存、组蒙版、普通像素层的矢量蒙版。剪贴稿有半透明基底、连续两个剪贴层、隐藏基底和独立矢量标记。 |
| 图层样式 | [effects](psd/effects.psd)、[style-gallery](psd/style-gallery.psd) | 同一外观分别使用 Opacity 40%、Fill 40% 和 Fill 0%，三者都有投影、内阴影和外描边。另一份分别观察内外发光、颜色和渐变叠加、斜面浮雕及光泽。 |
| 混合与依赖范围 | [blend-modes](psd/blend-modes.psd)、[group-backdrop](psd/group-backdrop.psd)、[blend-if](psd/blend-if.psd) | 27 种图层混合模式各有自己的有色底图，包括溶解及 HSL 类模式。另测穿透组与隔离组中的调整、组不透明度和下方灰色通道 Blend If 分离滑块。观察上方独立标记是否保留。 |
| 调整层 | [adjustment-gallery](psd/adjustment-gallery.psd)、[adjustment-stack](psd/adjustment-stack.psd) | 左上为原色带，其余 11 格依次测试色阶、曲线、色相/饱和度、亮度/对比度、自然饱和度、曝光、黑白、阈值、色调分离、反相和渐变映射。单独的整幅调整稿测试连续调整的合成顺序。 |
| 智能对象 | [smart-objects](psd/smart-objects.psd)、[linked-object](psd/linked-object.psd) | 嵌入源、共享副本、嵌套、旋转、倾斜、高斯模糊和高反差保留智能滤镜。链接稿含原始与水平翻转实例，共用 [links/tile.png](psd/links/tile.png)，移动时带上同级 links 目录。 |
| 画板与编辑状态 | [artboards](psd/artboards.psd)、[channels-comps](psd/channels-comps.psd) | 双画板异尺寸、错位和越界子层，白色及透明背景共存。另一份保存了额外 Alpha 通道和两份图层复合，导出依据保存时的可见状态。 |
| 色彩配置与颜色模式 | [adobe-rgb](psd/adobe-rgb.psd)、[untagged](psd/untagged.psd)、[gray](psd/gray.psd)、[cmyk](psd/cmyk.psd)、[lab](psd/lab.psd)、[indexed](psd/indexed.psd)、[bitmap](psd/bitmap.psd) | 共享色带和透明色块，分别考察不同 RGB 配置、无 ICC、灰度、CMYK、Lab、32 色索引和 1 位黑白。比较输出的 sRGB 颜色与 Alpha。 |
| 高位深 | [rgb16](psd/rgb16.psd)、[rgb16-opaque](psd/rgb16-opaque.psd)、[rgb32](psd/rgb32.psd) | 透明与拼合的 16 位稿形成对照，含直接写入的 16 位样值。32 位稿具有浮点色带和超过 1.0 的高光，单独记录向 8 位输出的结果。 |

## 判定方式

1. **核验输入。** Photoshop 生成并保存 PSD，关闭后从磁盘重开。检查 PSD 文件签名、版本、模式、通道位深、画布和 ppi。默认使用 257 × 173 像素和 8 位 sRGB，画板采用 Photoshop 保存后的实际画布。点文字以 Arial 为对照，中文使用原稿中记录的中文字体。
2. **建立独立参考。** 参考图取自重开的 PSD。普通 sRGB 原稿和 1 位黑白原稿由 Photoshop 直接另存 PNG。画板及非 sRGB 的 8 位合成按文档坐标读出 sRGB 像素。高位深和索引稿使用临时合成副本转换为 8 位 sRGB，再保存 PNG。HDR 的参考记录本机 Photoshop 的 8 位转换外观。回归时先核对新读出的参考和随库冻结的参考，再评价导出器。[Adobe 文档保存 API](https://developer.adobe.com/photoshop/uxp/2022/ps-reference/classes/document) · [Imaging API](https://developer.adobe.com/photoshop/uxp/2022/ps-reference/media/imaging)
3. **检查 PAGX 结构。** 实际调用插件的「选择 PSD」入口共用的导出函数，经过图层读取、合成规划、subHTML 和原生 HTMLImporter。检查所有图片内嵌、文字与字形、路径和描边、组层级、隐藏基底、画板裁切以及组合稿中独立保留的内容。[插件映射](../../README.md) · [HTML importer](../../../../src/pagx/html/importer)
4. **比较播放结果。** 以 1× 调用 `pagx render`，整幅画布比较四通道的预乘 RGBA。完全透明像素里的 RGB 不参与误差。纯栅格样本允许每通道最多 1 级量化误差。含简单矢量的样本要求最大单通道平均绝对误差 ≤ 0.5，且通道差超过 16 的像素占可见区域 ≤ 2%。文字另查墨迹包围盒、覆盖量和双向 2 像素邻域。这些门槛针对本套固定画布和字号，完整比较规则见 [verify.py](verify.py)。

## 本机实测

2026-12-02 在 macOS Apple Silicon、Photoshop 27.4.0、导出插件 0.2.0、PAGX CLI 0.4.47 上复测。交付文件复制到新目录后，38 份 PSD 全部重开，38 张 Photoshop 参考图与冻结基准的预乘像素一致。35 份成功生成 PAGX，其中 32 份通过结构和回渲验收。两个外链实例均解析到新目录随附的素材。数字按测试文件计数。[逐例结果](results.txt)

| 未通过的样本 | 实际表现 |
| --- | --- |
| [blend-if](psd/blend-if.psd) | 导出了 PAGX。分离滑块区域显示了错误的底色和覆盖色，通道差超过 16 的像素占可见区域 26.65%，最大单通道平均绝对误差为 11.162。 |
| [typography](psd/typography.psd) | 样式段和换行进入了 PAGX。段落文字的上边缘与行内位置偏移，最大单通道平均绝对误差为 6.665，超出文字判据。 |
| [international-type](psd/international-type.psd) | 中文与组合重音仍在，第二行 `&` 两侧的两个空格分别被收成一个。字符串断言能单独检出此差异。 |
| [rgb16](psd/rgb16.psd)、[rgb32](psd/rgb32.psd) | 含透明度的高位深稿在导出阶段返回 Photoshop 错误 -1。使用相同内容的 16 位拼合对照稿成功导出，回渲与参考逐像素一致。 |
| [bitmap](psd/bitmap.psd) | Photoshop 可以打开并另存 PNG。导出器请求像素时，宿主明确返回 getPixels 不支持 bitmap 源色彩空间。 |

## 复跑及再生成

原稿可直接用于插件面板的「选择 PSD 并导出」。要批量复跑，先按[插件构建说明](../../README.md)准备 `dist`，再从仓库根目录运行以下命令。测试插件使用独立 ID，每次在自己的 `PluginData` 下创建一个新的 `run-*` 目录。`report.json` 记录 Photoshop 版本、逐例结果和原活动文档是否恢复。

```sh
python3 tools/photoshop-pagx/test/fixtures/prepare.py /absolute/path/to/empty-stage
uxp plugin load --apps PS --manifest /absolute/path/to/empty-stage/manifest.json
python3 tools/photoshop-pagx/test/fixtures/verify.py /absolute/path/to/PluginData/run-id --pagx pagx
```

校验脚本使用 Python 3、Pillow 和带渲染功能的 PAGX CLI。添加 `--render-dir /path/to/rendered` 可保留 PAGX 回渲 PNG。准备脚本和校验脚本都接受重复的 `--case`，例如 `--case paths --case clipping`。再生成时给准备脚本加 `--generate`，新的 PSD 和参考图写入该次运行的 `psd/`、`reference/`。用于回归的基准由人工核对后更新。Photoshop 自行分配图层 ID 和文档元数据，再生成以图层语义和外观为准。

## 扩展顺序

- 新增能力时，从能单独触发它的一份原稿开始，再添加一个会改变合成范围的组合。例如给调整层加剪贴、置入穿透组或增加其上方的独立文字，用同一个色带确认影响范围。
- 后续高优先级场景包括路径文字及复杂文字整形、丢失外链、透视或网格变形、滤镜蒙版和多实例样式。对视频、时间轴、生成式变体分别约定要导出哪一帧或哪个状态，再采集参考图。
- PSB 超大画布、损坏文件、压缩编码差异适合单设文件兼容性测试。取消、未保存修改和写入失败已有宿主或原生集成用例。源文件分类及验收维度见 [PSD 图层规范 §4.8](../../../../spec/psd_layer_spec.zh_CN.md)、[Photoshop 原子能力](../../../../docs/Photoshop-2026-图像与矢量原子能力.md)和[开发指南 §18](../../../../docs/Photoshop-2026-插件开发指南.md)。
