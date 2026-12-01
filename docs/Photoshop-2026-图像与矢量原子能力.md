# Photoshop 2026 图像与矢量原子能力

本文以 macOS 安装目录 `/Applications/Adobe Photoshop 2026` 中的 **Photoshop 27.4.0** 为基准，构建号为 `20260218.r.15 6bd4063`，本机 Adobe Camera Raw 版本为 **18.2.2**。版本取自应用和插件的 `Info.plist`，功能名称与本机简体中文资源及 Adobe 桌面版文档核对。[Adobe 版本记录][release]

一张圆角照片可以同时包含三种数据。照片像素记录每个位置的颜色，矢量蒙版记录四个圆角的轮廓，曲线调整层记录亮度的映射关系。更换照片、修改圆角、提亮暗部时，各自改变的是不同的数据。下文按这种可以独立表达、调整或保存的能力拆解。

- **文档和合成**　[文档与颜色](#文档与颜色) · [图层与合成](#图层与合成) · [选区与蒙版](#选区与蒙版)
- **矢量和文字**　[路径与形状](#路径与形状) · [文字与字形](#文字与字形)
- **像素处理**　[填充与绘画](#填充与绘画) · [像素修饰与重建](#像素修饰与重建) · [色调与色彩调整](#色调与色彩调整) · [变换与多图合成](#变换与多图合成)
- **效果和交付**　[滤镜](#滤镜) · [图层样式](#图层样式) · [智能对象](#智能对象) · [生成式图像](#生成式图像) · [表示转换与输出](#表示转换与输出)

## 文档与颜色

| 原子能力 | 可表达的内容与边界 |
| --- | --- |
| 像素网格与画布 | 文档的宽和高以像素计，画布确定最终可见的矩形范围。扩展画布可容纳新内容。非破坏性裁剪可保留图层在裁剪框外的像素，之后还能重新取景。 |
| 打印分辨率 | PPI 把像素尺寸换算成物理尺寸。3000 像素宽的图以 300 PPI 输出时宽 10 英寸。关闭重采样后改变 PPI，已有的 3000 个横向采样仍在。 |
| 重采样 | 改变像素数量并计算新网格的颜色。邻近采样保留像素画的硬边，双线性和双三次插值综合邻域颜色，缩小时多个旧采样可能汇入一个新像素。 |
| 颜色模式 | RGB 用红、绿、蓝描述颜色，CMYK 用四种工艺油墨描述分色，Lab 分离明度和两个色度轴，灰度用一个明暗分量。模式决定原色通道以及可用的调整和滤镜。 |
| 限色与分色 | 位图模式用 1 位表达黑白。索引颜色用最多 256 个调色板条目表达像素。双色调用曲线把灰度分配给一至四种油墨。多通道模式可独立处理各分色通道。 |
| 通道位深与 HDR | 位深决定每个通道存储明暗的精度。8 位通道有 256 个编码值，16 位用于保留更细的调色过渡，32 位浮点可表达超过常规白点的高光。位深和颜色模式共同限定功能。 |
| ICC 配置文件 | 指定配置文件会保留通道数值、改变这些数值的颜色解释。转换配置文件会按目标色域重算数值，尽量保持外观。软打样可预览目标设备或纸张上的色彩表现。 |
| 颜色、Alpha 与专色通道 | 颜色通道共同组成可见图像。额外的 Alpha 通道可存储灰度选区，专色通道记录单独一版油墨的覆盖量。三者可有相似的灰度缩略图，在输出时承担不同作用。 |

例如，同一张 3000 像素宽的 RGB 照片可以有不同的打印尺寸。若要判断渐变会不会出现色带，还要看位深和调色过程。若要判断印刷能否还原鲜艳蓝色，还要看目标配置文件的色域。[尺寸与重采样][size] · [颜色模式][modes] · [配置文件][profiles] · [通道][channels]

## 图层与合成

### 图层保存什么

| 对象 | 保存的数据 | 可独立变化的部分 |
| --- | --- | --- |
| 像素图层 | 颜色采样和逐像素透明度 | 笔触、擦除、修复可以改写局部像素。普通透明图层可让下层从空白处显示。背景图层具有固定底层位置和透明限制，转换为普通图层后可具有透明区域。 |
| 填充图层 | 纯色、渐变或图案的定义 | 替换色值、色标或图案会重新生成整层外观。蒙版可单独限定填充范围。 |
| 调整图层 | 一组色调、色彩或纹理参数 | 对其作用范围内的下方合成结果重新计算。同一组曲线可以作用于多层，也可以剪贴到单个基底层。 |
| 形状图层 | 矢量轮廓、形状填充和描边 | 锚点、圆角、内部颜色和边线宽度可分别编辑。屏幕预览和位图输出按各自的像素网格渲染，分层文档仍可保留原始几何。 |
| 文字图层 | 字符串、字符属性、段落属性及排版几何 | 改字可重新排版，字体、字号和颜色可按文字范围变化。 |
| 智能对象图层 | 内嵌源内容或外部文件引用，以及此实例的变换 | 同一份素材可以以不同尺寸和角度出现，各实例可带各自的蒙版、样式和智能滤镜。 |
| 生成式图层 | 生成的图像内容及该图层可用的候选变体 | 可在候选外观间切换，原图层可继续独立编辑。 |
| 组与画板 | 组保存父子关系和堆叠顺序。画板是带矩形边界的特殊组 | 组可整体变换、遮罩或混合。画板裁切其成员的显示范围，一份文档可容纳多个独立尺寸的画板。 |
| 画框 | 占位轮廓与置入其中的图像内容 | 边框和内部取景可分别变化。替换内容可沿用同一轮廓，支持矩形、椭圆及自定形状等画框。 |
| 图层复合 | 对一组图层可见性、位置、外观等属性的快照 | 同一文档可以记录几个设计状态。后续改动原始像素时，引用它们的多个状态都会反映改动。 |

图层顺序决定遮挡及调整层的作用对象。图层链接可让多个对象联动移动，位置锁定可保护布局，透明像素锁定可约束绘画范围。图层合并把所选内容的可见外观写入合成结果，原先分别编辑这些层的粒度随之消失。[调整与填充图层][adjust] · [画板][artboards] · [画框][frames] · [图层复合][comps]

### 两层怎样形成一个颜色

| 原子能力 | 合成规则 |
| --- | --- |
| 不透明度与填充不透明度 | 图层不透明度控制含样式在内的整体贡献。填充不透明度控制内容本身。在常规混合设置下，文字填充为 0% 仍可留下清晰的图层样式描边或投影。 |
| 正常与溶解 | 正常模式按覆盖程度叠合颜色。溶解用离散像素在上、下层颜色间取样，部分透明的边缘因此呈颗粒状。 |
| 压暗与提亮 | 正片叠底把两个通道值相乘，白色作为上层时保留下方颜色。滤色对反相通道作相乘再反相，黑色作为上层时保留下方颜色。变暗、变亮则比较同位置的通道值。 |
| 对比与差异 | 叠加、柔光、强光根据底色或混合色的明暗改变对比。差值取通道差的绝对值，相同且完全不透明的两幅图在该模式下重合处呈黑色，可用于检查配准。 |
| 颜色分量混合 | 色相、饱和度、颜色、明度模式组合上下层的不同颜色分量。例如“颜色”可给灰度纹理着色，同时沿用下层的明暗关系。 |
| 组穿透与组内合成 | “穿透”允许组内调整层或混合模式作用到组外下方图层。组设为“正常”等模式时，先合成组内成员，再把整个组与外部叠合。 |
| 混合颜色带（Blend If） | 可按当前层或下方合成的灰度、特定通道值选择参与混合的范围。分开的阈值可把硬切换变成渐变，例如让底图的纸纹仅从高光处透出。 |
| 通道混合限制与挖空 | 可指定合成影响哪些颜色通道。“挖空”让上层轮廓向下穿过中间图层，浅挖空和深挖空决定穿越的层级范围。 |

混合模式读取下方已有的颜色。因此，同一片半透明阴影放在白纸和蓝布上会得到不同结果，只保存孤立图层的预览不足以重现两种合成外观。[混合模式][blend-modes] · [不透明度与组穿透][blend-groups] · [高级混合][blend-options]

## 选区与蒙版

选区记录“下一个编辑动作在每个位置作用多少”。蒙版把类似的范围持久附着到图层、组或效果上。在普通图层蒙版中，白色完全显示、黑色完全隐藏、中间灰部分显示。例如，不透明内容经过 50% 灰的蒙版，再以 60% 图层不透明度正常合成，对该处的有效覆盖约为 30%。[图层蒙版][layer-mask] · [Alpha 通道与选区][alpha]

| 原子能力 | 依据、结果与精度 |
| --- | --- |
| 几何与手绘选区 | 矩形、椭圆、单行、单列、自由轮廓或多边形给出位置范围。选区本身可以平移、缩放或旋转，调整的是编辑范围。 |
| 按颜色或明暗选择 | 魔棒按色差容差及邻接性取样。色彩范围按样本及颜色容差选取相似像素，也能按高光、中间调、阴影提取局部。 |
| 按边缘或对象选择 | 磁性套索、快速选择利用局部边界。对象选择、选择主体、天空、人物及人物部位利用识别结果生成可继续修正的选区。 |
| 范围组合与边界偏移 | 新建、相加、相减、相交和反选组合已有范围。扩展、收缩移动边界，边界选区可留下围绕轮廓的一圈区域。 |
| 消除锯齿与羽化 | 消除锯齿用边缘像素的部分覆盖表达斜线。羽化在边缘两侧形成有宽度的过渡带。两者都可产生灰阶，控制的边缘尺度不同。 |
| 精细抠取 | 平滑减少锯齿和不规则起伏，对比度收紧软边，移动边缘整体内缩或外扩。细化边缘可估计毛发等复杂边界。净化颜色还会改变边缘像素的颜色，以减轻原背景染色。 |
| 快速蒙版与保存选区 | 快速蒙版把临时选区显示成可绘制的遮罩。保存到 Alpha 通道后，同一范围可以重载、相交或继续修整。 |
| 像素蒙版 | 每个位置各存一个灰度值，能描述头发、烟雾、脏污或渐隐。蒙版与内容可以链接或独立定位，浓度控制遮挡强度，羽化控制过渡宽度。 |
| 矢量蒙版 | 用可编辑路径确定可见轮廓。缩放时重新计算边缘覆盖，可附加浓度和羽化。同一图层可以兼有矢量蒙版和像素蒙版，例如前者定产品外形，后者定玻璃透明度。 |
| 剪贴蒙版 | 使用下方基底图层的非透明区域限定上方连续的剪贴层。基底可以是文字或形状，上方可以是照片、纹理或调整层。修改基底轮廓会联动改变显示范围。 |
| 通道运算 | “应用图像”把源图层或源通道按混合方式写入目标。“计算”可混合两个单通道，输出新通道、选区或新文档，适合利用颜色通道间的反差构造蒙版。 |

例如抠取玻璃瓶时，瓶身的光滑外缘适合用路径保存，半透明瓶壁适合用灰度蒙版描述，边缘染上的旧背景颜色则属于颜色修复。三种处理分别改变轮廓、覆盖量和颜色。[细化选区边缘][selection-edges] · [矢量蒙版][vector-mask] · [剪贴蒙版][clipping] · [通道运算][calculations]

## 路径与形状

### 几何与轮廓

| 原子能力 | 可表达的几何 |
| --- | --- |
| 锚点、线段、曲线段 | 两个锚点可界定直线段或三次贝塞尔曲线段。曲线的两个控制点分别决定离开起点、到达终点时的切线方向和弯曲幅度。 |
| 平滑点与角点 | 平滑点两侧手柄方向共线，可保持切向连续。角点的手柄可独立改变，能表达尖角、急转或直线与曲线的连接。 |
| 开放与闭合子路径 | 开放轮廓具有起点和终点，适合线条或文字基线。闭合轮廓可定义区域，适合徽标、孔洞和裁切边界。一条路径可以包含多个互不连接的子路径。 |
| 路径组件与局部编辑 | 可移动、缩放、旋转整个组件，也可只改变一个锚点、一个手柄或一段曲线。增删锚点、分开或连接端点会改变轮廓结构。 |
| 几何布尔运算 | 合并取并集，减去顶层形状从下方区域扣除前方组件，相交只保留重叠区域，排除重叠可在两个相交图形中去掉交集。同心圆相减可以表达有孔的圆环。 |
| 组件顺序与合并 | 同一形状可保留多个能分别移动的组件，顺序会影响相减结果。合并形状组件可将当前组合固化为结果路径，此后编辑的是结果轮廓。 |
| 工作路径与存储路径 | 文档可保存多个命名路径。临时工作路径可能被后续绘制替换。路径本身记录几何，可被选区、蒙版、填充或描边复用。 |
| 几何与像素覆盖互换 | 路径转选区按像素网格取样，可附带消除锯齿和羽化。选区转路径按容差拟合边界，容差小通常带来更多锚点。原选区的羽化灰阶在拟合时舍去。 |

同一条闭合曲线可以作为无外观的路径保存，也可以用作形状的轮廓或照片的矢量蒙版。标记为剪贴路径并随支持的格式保存后，排版软件也能用这条轮廓确定照片的可见范围。[路径与绘制模式][path-modes] · [路径组件与运算][path-ops] · [路径与选区转换][path-selection] · [剪贴路径][print-path]

### 形状、填充与描边

| 原子能力 | 参数与成像结果 |
| --- | --- |
| 参数化基本形状 | 矩形可保留宽高及四个独立圆角半径，椭圆可保留宽高，三角形和多边形可表达规则轮廓。星形可调尖角数量、内半径和圆角，内半径决定凹入深度。 |
| 线段、箭头与自定形状 | 线段可有宽度和起止箭头，箭头的尺寸与凹度影响尖端外形。自定形状可复用预先定义的轮廓，复杂标志可以包含多个子路径和孔洞。 |
| 实时形状与普通路径 | 实时形状保留半径、边数等有几何意义的参数。某些锚点级编辑会将其转为普通路径，之后可逐点改轮廓，原有实时形状参数随转换消失。 |
| 形状填充 | 内部可为无填充、纯色、渐变或图案。轮廓与填充相互独立，例如把矩形从蓝色改为渐变时，四角半径和孔洞仍可单独调整。 |
| 形状描边 | 描边可单独设颜色、渐变、图案及宽度。闭合轮廓可设内侧、居中、外侧对齐。实线、虚线、点线及划线与间隔长度决定边线节奏。 |
| 端点与连接 | 开放线端可平截、圆头或方头外伸。连接处可斜接成尖角、圆接或斜角切平。端帽决定线终止处的外观，连接样式决定两段折线的拐角。 |
| 沿路径落笔 | 画笔可沿已有路径沉积像素，笔尖纹理、间距和模拟压力可形成粗细变化。笔迹和作为导向的路径各自保存，之后移动锚点不会带动已画好的笔迹。 |

**同样一圈白边，有三种可编辑对象。** 形状描边随路径、端点与拐角重算。图层样式描边依附图层内容的可见轮廓，照片和文字也能使用。沿路径落笔得到带笔尖纹理的像素，之后可以局部擦除。[形状填充与描边][shape-paint] · [描边几何][stroke] · [星形参数][star] · [沿路径落笔][stroke-path]

## 文字与字形

| 原子能力 | 编辑单位与结果 |
| --- | --- |
| 点文本与段落文本 | 点文本由起始位置确定，输入可继续延伸，显式换行决定分行。段落文本受边界框约束，改宽度会触发自动换行和段落重排。 |
| 路径文字与区域文字 | 开放或闭合路径可作为文字基线，字形沿轮廓方向排列。闭合形状也可作为排版区域，行在区域内部折行。圆周标题与圆内多行说明分别使用这两种几何关系。 |
| 字符属性与字形选择 | 同层内的字符范围可分别指定字体、字形、字号、字色、字距、基线偏移及缩放。OpenType 字体可提供连字和替代字形，可变字体可沿其提供的字重、字宽等轴连续变化。 |
| 段落属性与文字方向 | 对齐、两端对齐、缩进、段前段后间距和行距控制文本的密度与落点。横排和直排为中西文标牌、标题及正文提供不同的文字方向。 |
| 文本变形 | 弧形、旗形、波形等将排版结果映射到变形轮廓，仍可修改文字。沿路径排版改变的是各字形的排列基线，变形文本还可弯曲字形本身。 |
| 文字轮廓与像素 | 从文字建立工作路径可另外得到字形轮廓并保留文字层。转为形状后编辑字形锚点，字符和排版属性随转换消失。栅格化则将当时的字形外观固定成像素。 |

一个弧形商标可以保留为可改字的路径文字。从商标生成字形轮廓后，其中一个字的一笔也能单独改形。两种表示的编辑单位分别是字符和锚点。[文字图层][type] · [路径与区域文字][type-path] · [文字转形状或路径][type-convert] · [可变字体][variable-font]

## 填充与绘画

| 原子能力 | 输入与结果 |
| --- | --- |
| 纯色与邻域填充 | 纯色为范围内的位置给出同一颜色。油漆桶从种子位置出发，按容差和是否连续确定填充区域。填充可写入像素，也可用参数化填充图层持有颜色。 |
| 渐变 | 颜色色标和透明度色标分别描述沿渐变的变化，中点决定相邻色标的过渡位置。线性、径向、角度、对称和菱形决定颜色如何分布到二维平面。位置、方向和尺度决定渐变落点。 |
| 图案 | 将一个图块周期性重复，可控制缩放、旋转及在画面上的起始位置。图案填充保留图块与铺设参数，图案图章可只在笔触覆盖处绘制纹理。 |
| 笔尖与笔迹 | 画笔沿轨迹重复印下笔尖。直径、硬度、圆度、角度、间距决定单次印迹及连续性。铅笔适合硬边色块和逐像素绘制。 |
| 不透明度与流量 | 不透明度限制一笔可达到的覆盖程度，流量决定每次笔尖沉积的速度。低流量笔尖在一次连续笔触中反复经过同一处，颜色可逐渐累积。 |
| 笔刷动态 | 大小、角度、散布、颜色、透明度等可随笔压、倾斜、方向或随机抖动变化。纹理笔尖和双重画笔可改变单个印迹内部的颗粒及缺口。笔压和倾斜取决于输入设备。 |
| 混合与涂抹 | 混合器画笔按湿度、载色、混合与流量，在笔上颜色和画布颜色之间交换颜料。涂抹沿移动方向拖带已有颜色，产生延展或揉开的外观。 |
| 擦除与透明锁定 | 普通像素层的橡皮擦可直接降低局部透明度。锁定透明像素可在现有内容覆盖范围内改色。两种行为分别改变覆盖量或受覆盖量约束。 |

一条带噪点的渐隐笔迹可用笔尖纹理表达颗粒、用逐渐降低的笔压表达覆盖率。存为笔刷预设可复用绘制规则，落在像素层上的每一笔则保存为颜色与透明度采样。[画笔动态][brush] · [绘画工具][painting] · [渐变色标][stops] · [渐变形态][gradients]

## 像素修饰与重建

| 原子能力 | 来源与处理结果 |
| --- | --- |
| 仿制图章 | 把明确取样位置的像素复制到另一处。源与目标的偏移可跟随笔迹，取样还可旋转、缩放或镜像。适合复制砖缝等需要保持方向和位置对应的纹理。 |
| 修复画笔 | 用指定源提供纹理，同时让修复区域与目标附近的明暗、颜色相融合。例如修除皮肤小斑点时，周围面部光照仍能延续。 |
| 污点修复与修补 | 污点修复由算法选择邻近纹理来源，适合小面积瑕疵。修补以整块选区建立源区域和目标区域的对应，适合范围较大的破损。 |
| 内容识别填充 | 根据缺口周围允许采样的真实图像区域合成补片。可限定采样区域，并允许颜色适配、旋转、缩放或镜像，以延续砖墙、树叶等已有纹理。 |
| 内容识别移动 | 移动或延伸选定主体时适配新位置的边缘，并估算原位置露出的背景。移动量和周围能提供的纹理共同影响接缝。 |
| 移除干扰物 | 依据涂抹或圈定的范围移除人物、线缆等。补回内容可依所用模式取自周围纹理或由生成模型提供，结果是替代原区域的图像像素。 |
| 局部明暗与饱和度 | 减淡和加深对指定范围提亮或压暗，可偏重阴影、中间调或高光。海绵在笔触覆盖处增加或降低饱和度，适合修正局部色彩强弱。 |

修复一条横穿墙砖的划痕时，仿制能精确对齐砖缝，修复画笔能把砖面纹理融入原来的光照，内容识别填充能利用更大的候选区域补全缺口。三者对“替换像素来自哪里”给出不同控制。[仿制图章][clone] · [修复画笔][heal] · [内容识别填充参数][caf]

## 色调与色彩调整

调整图层把映射参数与源像素分开保存，图层位置、蒙版和剪贴关系决定它处理哪些内容。同类校色若直接应用于普通像素层，当前计算结果会写入像素。直方图描述亮度或各通道的数量分布，颜色取样器可读取指定位置的数值，便于判断黑白场截断或局部偏色。[调整图层][adjust] · [色彩调整命令][color]

| 原子能力 | 调整关系 |
| --- | --- |
| 亮度、对比度与曝光度 | 亮度改变整体明暗，对比度改变亮暗间的分离程度。曝光度调整可结合位移和灰度系数校正，32 位 HDR 素材还可在更大的亮度范围内调整。 |
| 色阶 | 输入黑点、白点和中间调决定原有数值怎样铺开，输出黑白点限定最终范围。分通道调整还可校正色偏。 |
| 曲线 | 多个控制点规定输入与输出的对应。可固定高光，只提亮较暗的一段，也可在单个颜色通道上校色。S 形曲线可增加中间调的对比。 |
| 阴影与高光 | 按暗部和亮部的局部范围分别调整细节，色调宽度与半径影响相邻区域的过渡，用于逆光人像或明暗跨度大的照片。 |
| 色相、饱和度与明度 | 可改变全图或某一颜色范围的色相、鲜艳程度和明度。范围的过渡控制相邻颜色受到影响的程度，例如单独改变橙色衣物的色相。 |
| 颜色和自然饱和度 | 色温沿冷暖轴移动，色调沿绿至洋红轴移动。饱和度调整整体颜色强度，自然饱和度对低饱和颜色的提升更明显。 |
| 色彩平衡、可选颜色与照片滤镜 | 色彩平衡可分别处理阴影、中间调和高光的偏色。可选颜色微调特定颜色族中的分色成分。照片滤镜以指定滤色和浓度给画面着色。 |
| 通道混合与黑白 | 通道混合器用输入通道的加权组合构造输出通道。黑白调整按原有颜色类别控制灰阶亮度，可让原本同样亮的红衣与绿叶变成不同深浅的灰。 |
| 渐变映射与颜色查找 | 渐变映射按输入明暗给颜色，例如暗部取深蓝、亮部取淡黄。颜色查找表（LUT）按输入颜色组合取得输出颜色，可复用完整的调色外观。 |
| 反相、阈值与色调分离 | 反相翻转各通道值。阈值按指定分界把像素分成黑白两类。色调分离限制每通道可用的色阶数，产生分段的色块。 |
| 清晰度和去除薄雾 | 在该版本支持的 8 位和 16 位模式下，一个调整层可控制两项参数。清晰度主要改变中间调的局部对比，去除薄雾改变雾感及远景反差，蒙版可限制天空等区域受到的影响。 |
| 颗粒 | 独立的颗粒调整层可控制数量、大小和粗糙度，用于匹配照片质感。颗粒参数、蒙版与源照片可分别编辑。 |

**Camera Raw 的输入决定可处理的信息。** 相机 RAW 显影从传感器数据及相机元数据出发，能重新解释白平衡、曝光、镜头校正、锐化及降噪，并保留原始数据。Camera Raw 滤镜接收当前图层已经成像的像素，仍可调色调、颜色和质感。依赖原始输入的处理受素材与入口限制，例如“超级分辨率”属于 Camera Raw 打开文件时可用的增强功能。[Camera Raw 的两种入口][raw] · [超级分辨率][raw-enhance] · [颜色和自然饱和度][vibrance] · [清晰度、去雾与颗粒][clarity]

## 变换与多图合成

| 原子能力 | 空间关系与输出 |
| --- | --- |
| 平移、缩放、旋转、翻转 | 改变位置、尺寸、朝向或镜像关系。路径变换更新几何，普通像素层的缩放和任意角度旋转需要重采样，智能对象可从保留的源内容重新渲染。 |
| 斜切、扭曲与透视 | 斜切使边沿某一方向倾斜。扭曲可分别定位四角，透视可表达远近造成的收敛，例如让平面海报贴合墙面四角。 |
| 网格变形与操控变形 | 网格变形用控制网格弯曲局部区域。操控变形用图钉固定或移动关键点，使四肢、衣物等连通区域随之弯折。 |
| 透视变形 | 用一个或多个相连平面描述场景透视，调整平面的方向及相邻边之间的关系，例如让建筑的两面墙在改视角后继续共享棱线。 |
| 内容识别缩放 | 根据图像内容分配局部压缩或拉伸量，可用已保存选区保护重点区域。例如横向收窄背景时，给人物保留较接近原来的宽度。 |
| 对齐与分布 | 基于边缘、中心和间距排列图层或路径组件。照片自动对齐则识别不同画面共有的影像特征，估算平移、旋转、缩放或投影关系。 |
| 全景拼接 | 根据重叠区域配准多幅照片，选择平面、圆柱或球面等投影，并融合接缝两侧的色调和细节，生成覆盖更广视野的画面。 |
| 景深合成 | 多张构图相近、焦点各异的照片对齐后，自动混合为各层生成蒙版，让每层较清晰的区域进入最终画面。 |
| 多曝光 HDR | 合并同一场景的不同曝光以保留暗部至高光的亮度信息。32 位结果可保留 HDR 数据，映射到 8 位或 16 位时会把较大亮度范围压入输出范围。 |
| 统计堆栈 | 对已配准的多张图在同一像素位置求均值、中间值等统计量。均值可降低随机噪声，中间值可弱化只在少数帧出现的移动物体。 |

景深合成、多曝光合成和中间值堆栈都读入多张照片，依据分别是局部清晰度、曝光差异和同位置像素的统计分布。[变换类型][transform] · [自动混合][auto-blend] · [合并到 HDR][hdr] · [图像堆栈][stacks]

## 滤镜

滤镜读取图像或选区的像素。直接作用于普通像素层时，处理结果写入该层。支持智能滤镜的效果可随智能对象保存参数，并在源内容改变后重新计算。可用滤镜受图层类型、颜色模式和通道位深制约，例如滤镜库中的许多艺术效果以 8 位 RGB 图像为工作条件。[滤镜概览][filters-overview] · [滤镜分类与兼容性][filters]

| 原子能力 | 计算或视觉结果 | 代表性控制 |
| --- | --- | --- |
| 邻域模糊 | 方框模糊平均矩形邻域，高斯模糊给邻近采样更高权重。半径增大后，更大尺度的细节融在一起。 | 半径、选区范围 |
| 保留边缘的平滑 | 表面模糊优先平滑颜色接近的区域，让较强边界保有反差，适合皮肤、天空或绘画色块。 | 半径、阈值 |
| 运动模糊 | 动感模糊沿直线方向拉长细节。径向模糊模拟绕中心旋转或向外缩放，路径模糊可让拖影沿弯曲轨迹改变方向。 | 角度、距离、中心、运动路径 |
| 景深与散景 | 镜头模糊可依深度图和焦距位置区分清晰与失焦区域。模糊画廊的场景、光圈及移轴效果可通过控制点、椭圆或带状区域定义空间变化。 | 深度来源、焦平面、光圈形状、模糊范围 |
| 边缘锐化 | USM 锐化按原图与模糊副本的差异增强边缘对比。智能锐化可针对高斯、镜头或运动模糊模型，并调节降噪。 | 数量、半径、阈值或模糊模型 |
| 高频提取 | 高反差保留将细节和轮廓突出在接近中性灰的背景上。半径控制保留下来的细节尺度，结果可再与原图混合。 | 半径、后续混合方式 |
| 噪声生成与抑制 | 添加杂色可生成均匀或高斯噪声。中间值以邻域中位数抑制孤立异常点，减少杂色及蒙尘与划痕可在去噪和保留纹理间调节。 | 数量、分布、单色、半径、细节保留 |
| 极值与自定卷积 | 最小值扩大暗区，最大值扩大亮区，可收紧或扩张黑白蒙版。自定滤镜允许用邻域权重矩阵、缩放和位移计算新的像素值。 | 邻域半径、卷积系数、缩放、位移 |
| 空间扭曲与置换 | 波浪、旋转扭曲、球面化按空间规则重新取样。置换滤镜用另一幅图的通道值驱动位置偏移，可使印花随布纹起伏。 | 波长、振幅、中心、置换图及位移比例 |
| 液化 | 前推、旋转、收缩、膨胀在局部移动像素。冻结区域可以保护轮廓，面部识别可把眼、鼻、嘴等区域的形变量参数化。 | 笔刷尺寸与压力、冻结蒙版、面部参数 |
| 镜头校正 | 校正桶形或枕形畸变、色差和暗角，可通过镜头配置文件或手动参数使建筑线条、边缘颜色及角落亮度更接近预期。 | 畸变系数、通道偏移、暗角 |
| 像素化、风格化与渲染 | 马赛克按色块重构图像，查找边缘与浮雕强调亮度变化。艺术滤镜可形成笔触或纸张质感。云彩、纤维、镜头光晕还可生成原图中没有的纹理或光效。 | 单元大小、细节尺度、纹理、光源位置，依滤镜而定 |
| 神经滤镜 | 模型估算皮肤平滑、黑白照片上色或 JPEG 瑕疵去除等结果。部分模型需下载。依滤镜支持情况，结果可保存为新图层、蒙版图层或智能滤镜。 | 特定模型的强度、局部控制及输出方式 |

**智能滤镜的顺序和蒙版决定最终外观。** 同一智能对象的滤镜列表从下往上计算。例如，先加杂色再模糊会软化已加入的颗粒，先模糊再加杂色则会留下清楚的颗粒。每项滤镜可有独立的参数、显隐、混合模式和不透明度，这组滤镜共用一张滤镜蒙版。黑色蒙版区域会隐去该处的滤镜效果，底下的图层内容仍按自身透明度参与合成。[智能滤镜次序][smart-filters] · [滤镜蒙版][filter-mask] · [镜头模糊][lens-blur] · [神经滤镜输出][neural]

## 图层样式

图层样式以当前图层的内容和轮廓为依据生成外观。文字换字、形状改轮廓或像素透明度变化时，开启的样式会按新的内容重算。[图层样式与参数][styles]

| 原子能力 | 外观来自哪里 | 主要参数 |
| --- | --- | --- |
| 投影与内阴影 | 由轮廓产生有方向的阴影，可落在对象外部或内部边缘。 | 颜色、混合模式、不透明度、角度、距离、扩展或阻塞、大小 |
| 外发光与内发光 | 以边缘或内部为起点形成光晕，可有柔和衰减或多段轮廓。 | 颜色或渐变、大小、范围、轮廓、杂色 |
| 样式描边 | 沿内容外缘生成色带，也能描摹照片透明边界和文字字形。 | 内侧、居中、外侧，宽度，纯色、渐变或图案 |
| 颜色、渐变与图案叠加 | 在原层覆盖的区域内叠加另一种着色。底层内容和覆盖外观可分别保留。 | 混合模式、不透明度、渐变方向与尺度、图案尺度 |
| 斜面和浮雕 | 沿轮廓构造高光和暗部，形成凸起、凹入或压印的视觉效果。纹理与光泽等高线可调节表面起伏。 | 样式、深度、方向、大小、软化、光源方位和高度 |
| 光泽 | 在图层内部产生偏移并交叠的明暗纹路，可模拟缎面反光。 | 混合模式、颜色、角度、距离、大小、等高线 |
| 效果组合与全局光 | 同层可以组合多种效果，部分效果支持多重实例，例如粗细不同的两圈描边。投影、内阴影、斜面和浮雕可共享全局光方向。 | 单项显隐、实例参数、全局光角度 |

例如，按钮换字后，投影、外描边和浮雕仍可分别改动。若把同样的外观合成为普通像素层，阴影边缘、字面颜色与高光就成为同一幅图里的颜色采样。[图层不透明度与效果][blend-groups] · [全局光][global-light]

## 智能对象

| 原子能力 | 可保留的数据与行为 |
| --- | --- |
| 嵌入源内容 | 把原始图像、矢量图稿或一个多层文档封装在当前文档中。外层把它作为一个图层参与合成，内部源仍可单独编辑。 |
| 链接外部源 | 图层引用磁盘上的源文件，多个文档可共享素材。源文件更新后可刷新实例，重新读取或编辑源需要能访问原文件。 |
| 共享实例与独立副本 | 嵌入对象的普通副本可共享同一源，修改源会更新这些实例。通过拷贝新建的独立智能对象可拥有自己的源。每个实例保有自身在父文档中的位置与变换。 |
| 保留源分辨率或矢量几何 | 小图标先缩小再放大时，实例可从保留的源重新采样。矢量图稿能按新尺寸重新渲染，照片可恢复到源所记录的细节，进一步放大时仍受源采样限制。 |
| 源替换与嵌套 | 可替换源素材并沿用外层变换、样式和智能滤镜。源素材的尺寸或宽高比会影响替换后的构图。智能对象内部还能包含独立图层或其他智能对象。 |
| 源编辑与实例效果 | 主文档可改变外层蒙版、变换与合成。源文字、路径或分层图像的编辑发生在源内容中。父文档看到的是源内容经过这些外层处理后的结果。 |

例如，同一张包装标签可同时贴在正面瓶身和侧面瓶身。共享标签源可以统一改品牌字样，而两个瓶身分别保有自己的透视、蒙版和高光。[智能对象][smart] · [共享与独立副本][smart-copy] · [替换源内容][smart-replace]

## 生成式图像

27.4.0 已包含下列图像生成能力。该版本的云端生成依赖互联网连接及账号可用的服务，具体模型和额度由服务决定。输出中的建筑、衣物或文字可以有清楚的轮廓，其内容仍是生成的图像像素。[Adobe 发布说明][gen-release] · [生成能力与联网要求][gen-faq]

| 原子能力 | 已有信息 | 新产生的内容 |
| --- | --- | --- |
| 局部生成式填充 | 选区、周围图像、可选文字提示或参考图 | 在指定区域新增、替换或移除对象，并估算与上下文相符的边缘、光照和纹理。生成层可保留候选变体。 |
| 生成式扩展 | 原图边缘、扩展后的画布及可选提示 | 在新增范围中推断场景的延续，例如将竖幅照片延伸为横幅，并为原画面外的区域生成内容。 |
| 生成图像与背景 | 整体描述、参考内容，或需要保留的主体 | 可生成整幅图像，也可为既有主体生成新的场景背景。主体轮廓及原始图层可继续参与合成。 |
| 协调（Harmonize） | 待融入的前景与已有背景 | 为前景生成与背景相符的色彩、光照和阴影，使两者具有相近的环境光感。 |
| 生成式放大 | 原始像素及目标倍率 | 生成更大尺寸的图像并估算高频纹理。新增细节属于模型推断，区别于源图已有的采样。 |
| 生成相似变体 | 已有的生成结果 | 以选定结果为参照继续生成外观相近的候选，适用于填充、扩展、背景及图像生成。 |

在有规律的墙砖上补洞时，内容识别填充可重组已有的砖面纹理。若要在同一区域添一扇原图里没有的窗，生成式填充还能依据语义构造窗框、玻璃和反光。[生成式功能][gen] · [参考图与填充][clarity] · [生成相似变体][similar]

## 表示转换与输出

### 同一内容转成了什么

| 转换 | 结果保留什么 | 此后编辑的单位 |
| --- | --- | --- |
| 文字转工作路径／形状 | 两者都可得到字形轮廓。建立工作路径可另外保留原文字层，转为形状则用轮廓取代文字对象。 | 路径上的锚点、线段及形状外观 |
| 形状或文字栅格化 | 保留当前分辨率下的边缘覆盖和外观，源锚点或字符信息从栅格化结果中消失。 | 图层像素 |
| 矢量蒙版转像素蒙版 | 保存此刻每个像素位置的显示程度，轮廓曲线已被取样。 | 灰度蒙版像素 |
| 填充内容栅格化 | 可只把填充变为像素并保留矢量蒙版。内部纹理可逐像素修饰，外缘仍可通过路径改变。 | 内部像素和独立的蒙版路径 |
| 智能对象栅格化 | 将当前实例的变换和智能滤镜固化为像素，实例中的源引用及可调滤镜栈随转换消失。 | 当前尺寸的像素 |
| SVG、AI 和 PDF 素材 | 矢量素材可以作为智能对象置入，保留源轮廓以便缩放。普通 PDF 页面也可以按指定分辨率解释为图像，页中文字和图形在该图层中成为像素。 | 智能对象及其源内容，或一次栅格化得到的像素 |
| Illustrator 对象转入 | 图稿可作为形状、路径或像素进入文档，也可尝试保留分层结构。能映射的对象可成为原生图层，部分复杂外观会渲染为像素。 | 原生图层、锚点或像素，取决于导入表示 |

例如，置入带字的矢量标志可以保留整个源图稿的缩放质量。标志作为原生路径进入时，Photoshop 可直接编辑其中一个锚点。作为智能对象进入时，对这个锚点的编辑发生在源图稿中。[栅格化的对象与范围][rasterize] · [位图与矢量素材][vector-files] · [PDF 页面的成像][pdf-open] · [Illustrator 图稿的导入表示][ai-import] · [分层导入][ai-layers]

### 文件中能带走什么

| 输出 | 典型保留内容 | 再次使用时的边界 |
| --- | --- | --- |
| PSD／PSB | Photoshop 图层树、文字、形状、蒙版、通道、调整、样式及智能对象等。PSD 的文件大小上限是 2 GB，PSB 可容纳更大的分层文档。 | 链接智能对象仍引用外部源，重新排版文字还取决于所需字体。 |
| 带图层的 TIFF | 可同时保存复合图像、通道，以及 Photoshop 专用图层信息。 | 其他 TIFF 阅读器通常使用复合图像，对 Photoshop 图层数据的解释取决于软件支持。 |
| Photoshop PDF | 可容纳位图、文字和矢量内容，“保留 Photoshop 编辑功能”选项可附带 Photoshop 编辑数据。 | PDF 页面的绘制内容与供 Photoshop 重开的图层数据用途不同，保留程度取决于对象及保存选项。 |
| PNG | 无损压缩的合成像素，可保留逐像素透明度和半透明边缘。 | 圆角、文字和投影成为固定尺寸的采样。重新着色或改字需要原始结构，或重新处理这些像素。 |
| JPEG | 有损压缩的合成照片，透明区域要与底色合成。 | 重开后得到单幅不透明图像，压缩可能在细线、文字边缘及高对比区域引入伪影。 |
| 导出路径至 Illustrator | 可把指定路径或文档路径输出为矢量轮廓，用于跨软件对齐、裁切或继续编辑几何。 | 路径交换传递轮廓。照片、像素滤镜、图层样式及完整合成外观需要相应的图像或文档格式承载。 |

以带投影的圆角商品照片为例，PSD 可分别保存原图、圆角路径和投影参数，PNG 可保留阴影边缘的半透明像素，单独导出的路径可精确描述圆角轮廓。三份文件分别满足后续改图、直接显示和复用轮廓的需要。[文件格式与位深][formats] · [Photoshop PDF][pdf] · [路径交换][path-export]

[release]: https://helpx.adobe.com/cn/photoshop/desktop/whats-new/photoshop-on-desktop-release-notes.html
[size]: https://helpx.adobe.com/photoshop/desktop/crop-resize-transform/resize-adjust-resolution/image-size-resolution-and-resampling.html
[modes]: https://helpx.adobe.com/photoshop/desktop/adjust-color/choose-colors/color-modes-in-photoshop.html
[profiles]: https://helpx.adobe.com/photoshop/desktop/adjust-color/color-profiles/change-a-documents-color-profile.html
[channels]: https://helpx.adobe.com/photoshop/desktop/adjust-color/hdr-and-channel-manipulation/channels-in-photoshop.html
[adjust]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/color-adjustment-fill-layers/work-with-adjustment-and-fill-layers.html
[artboards]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/layout-design-tools/get-started-artboards.html
[frames]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/layout-design-tools/draw-frames.html
[comps]: https://helpx.adobe.com/photoshop/desktop/create-manage-layers/create-layer-compositions/create-and-manage-layer-comps.html
[blend-modes]: https://helpx.adobe.com/cn/photoshop/desktop/repair-retouch/adjust-light-tone/blending-mode-descriptions.html
[blend-groups]: https://helpx.adobe.com/photoshop/desktop/create-manage-layers/apply-layer-effects/set-layer-opacity-and-blending-modes.html
[blend-options]: https://helpx.adobe.com/photoshop/desktop/create-manage-layers/apply-layer-effects/use-advanced-blending-options.html
[layer-mask]: https://helpx.adobe.com/cn/photoshop/desktop/create-masks/layer-masks/add-layer-masks.html
[alpha]: https://helpx.adobe.com/photoshop/desktop/create-masks/layer-masks/alpha-channels-and-masks-in-photoshop.html
[selection-edges]: https://helpx.adobe.com/cn/photoshop/desktop/make-selections/refine-modify-selections/refine-and-soften-selection-edges.html
[vector-mask]: https://helpx.adobe.com/photoshop/desktop/create-masks/layer-masks/mask-layers-with-vector-masks.html
[clipping]: https://helpx.adobe.com/photoshop/desktop/create-masks/layer-masks/create-and-manage-clipping-masks.html
[calculations]: https://helpx.adobe.com/photoshop/desktop/adjust-color/hdr-and-channel-manipulation/blend-channels-using-calculations.html
[path-modes]: https://helpx.adobe.com/photoshop/desktop/draw-shapes-paths/draw-lines-curves/understand-shapes-paths-and-drawing-modes.html
[path-ops]: https://helpx.adobe.com/photoshop/desktop/draw-shapes-paths/create-shapes/manage-path-components.html
[path-selection]: https://helpx.adobe.com/photoshop/desktop/make-selections/refine-modify-selections/convert-paths-and-selections.html
[print-path]: https://helpx.adobe.com/photoshop/desktop/print/create-image-clipping-paths-for-transparency.html
[shape-paint]: https://helpx.adobe.com/cn/photoshop/desktop/draw-shapes-paths/create-shapes/fill-and-stroke-shapes.html
[stroke]: https://helpx.adobe.com/photoshop/desktop/draw-shapes-paths/create-shapes/set-and-manage-shape-stroke-options.html
[star]: https://helpx.adobe.com/cn/photoshop/desktop/draw-shapes-paths/create-shapes/draw-star-shapes.html
[stroke-path]: https://helpx.adobe.com/photoshop/desktop/apply-painting-techniques/create-fill-with-patterns/stroke-paths-with-color.html
[type]: https://helpx.adobe.com/photoshop/desktop/text-typography/type-layers-creation/type-layers-in-photoshop.html
[type-path]: https://helpx.adobe.com/cn/photoshop/desktop/text-typography/text-on-paths-shapes/add-text-along-paths-or-inside-shapes.html
[type-convert]: https://helpx.adobe.com/cn/photoshop/desktop/text-typography/text-on-paths-shapes/convert-text-to-shapes-or-work-paths.html
[variable-font]: https://helpx.adobe.com/cn/photoshop/desktop/text-typography/select-manage-fonts/use-opentype-variable-fonts.html
[brush]: https://helpx.adobe.com/photoshop/desktop/apply-painting-techniques/fill-objects-selections-layers/brush-dynamics-settings.html
[painting]: https://helpx.adobe.com/cn/photoshop/desktop/apply-painting-techniques/fill-objects-selections-layers/painting-tools-overview.html
[stops]: https://helpx.adobe.com/cn/photoshop/desktop/adjust-color/color-effects-techniques/edit-a-gradient.html
[gradients]: https://helpx.adobe.com/cn/photoshop/desktop/adjust-color/color-effects-techniques/apply-gradient-fill.html
[clone]: https://helpx.adobe.com/cn/photoshop/desktop/repair-retouch/heal-clone/retouch-images-with-the-clone-stamp-tool.html
[heal]: https://helpx.adobe.com/cn/photoshop/using/tool-techniques/healing-brush-tool.html
[caf]: https://helpx.adobe.com/cn/photoshop/desktop/repair-retouch/remove-objects-fill-space/adjust-content-aware-fill-settings.html
[color]: https://helpx.adobe.com/photoshop/desktop/adjust-color/color-corrections/color-adjustment-commands.html
[raw]: https://helpx.adobe.com/cn/camera-raw/desktop/get-started/overview-and-setup/differences-camera-raw-camera-raw.html
[raw-enhance]: https://helpx.adobe.com/camera-raw/desktop/edit-and-enhance-images/sharpening-and-noise/enhance.html
[vibrance]: https://helpx.adobe.com/photoshop/desktop/create-manage-layers/color-adjustment-fill-layers/correct-color-balance-with-color-and-vibrance.html
[clarity]: https://blog.adobe.com/en/publish/2026/01/27/new-photoshop-innovations-provide-creative-pros-more-control-realism-precision
[transform]: https://helpx.adobe.com/photoshop/desktop/crop-resize-transform/resize-adjust-resolution/transform-images-shapes-and-paths.html
[auto-blend]: https://helpx.adobe.com/cn/photoshop/desktop/create-masks/blend-images/auto-blend-layers-command-overview.html
[hdr]: https://helpx.adobe.com/photoshop/desktop/adjust-color/hdr-and-channel-manipulation/merge-photos-into-an-hdr-image.html
[stacks]: https://helpx.adobe.com/cn/photoshop/using/image-stacks.html
[filters-overview]: https://helpx.adobe.com/cn/photoshop/desktop/effects-filters/get-started-with-filters/filters-overview.html
[filters]: https://helpx.adobe.com/photoshop/desktop/effects-filters/blur-sharpen-filters/filter-effects-reference.html
[smart-filters]: https://helpx.adobe.com/photoshop/desktop/effects-filters/smart-filters/apply-and-manage-smart-filters.html
[filter-mask]: https://helpx.adobe.com/photoshop/desktop/effects-filters/smart-filters/mask-smart-filter-effects.html
[lens-blur]: https://helpx.adobe.com/cn/photoshop/desktop/effects-filters/blur-sharpen-filters/create-depth-of-field-with-lens-blur.html
[neural]: https://helpx.adobe.com/cn/photoshop/desktop/effects-filters/neural-filters/neural-filter-categories-and-output-options.html
[styles]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/apply-layer-effects/layer-style-effects-and-options-overview.html
[global-light]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/apply-layer-effects/set-a-global-lighting-angle-for-all-layers.html
[smart]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/smart-objects/smart-objects-overview-and-benefits.html
[smart-copy]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/smart-objects/duplicate-an-embedded-smart-object.html
[smart-replace]: https://helpx.adobe.com/cn/photoshop/desktop/create-manage-layers/smart-objects/replace-the-contents-of-a-smart-object.html
[gen-release]: https://blog.adobe.com/en/publish/2025/10/28/11-new-ways-accelerate-your-creative-process-creative-cloud
[gen-faq]: https://helpx.adobe.com/photoshop/desktop/generative-ai/frequently-asked-questions-about-generative-ai-features.html
[gen]: https://helpx.adobe.com/photoshop/desktop/generative-ai/generative-ai-features-overview.html
[similar]: https://helpx.adobe.com/photoshop/desktop/generative-ai/get-new-variations-of-generated-content-with-generate-similar.html
[rasterize]: https://helpx.adobe.com/photoshop/desktop/create-manage-layers/get-started-layers/rasterize-layers.html
[ai-import]: https://helpx.adobe.com/photoshop/desktop/app-integrations/paste-illustrator-art-into-photoshop.html
[ai-layers]: https://helpx.adobe.com/photoshop/desktop/app-integrations/paste-illustrator-artwork-into-photoshop-as-layers.html
[formats]: https://helpx.adobe.com/cn/photoshop/desktop/save-and-export/export-files-to-different-formats/photoshop-file-formats-overview.html
[pdf]: https://helpx.adobe.com/cn/photoshop/desktop/save-and-export/save-files/save-as-photoshop-pdf.html
[path-export]: https://helpx.adobe.com/photoshop/desktop/app-integrations/use-photoshop-images-in-adobe-illustrator.html
[vector-files]: https://helpx.adobe.com/photoshop/desktop/create-open-import-images/import-files/use-raster-and-vector-files.html
[pdf-open]: https://helpx.adobe.com/photoshop/desktop/create-open-import-images/import-files/open-pdf-files-in-photoshop.html
