# AI4PPT 调研结论

2026 年 12 月 12 日 · 阶段性判断 · [实验方案](./EXPERIMENT_PLAN.md) · [作品对比图册](./ppt-gallery.html) · [成本计算器](./ppt-costs.html)

## 一、今天确定的方向

**押注通用模型的编程能力（Coding），让模型通过程序直接创作可编辑课件。语言、绘图库和渲染引擎保持开放。**

CourseMaker 已经有逐页讲义和讲稿。下一步要验证，模型能否从这些材料出发，自主设计页面、编写程序、运行并检查结果，交付教师愿意直接使用、也方便继续修改的 PPTX。

- 本轮排除 AI 生图、整页图片反向拆解、图文混合生成和自研绘图语言。已有的图片转换功能仍可服务于存量课件。
- JavaScript、Python、SVG、HTML/CSS、OOXML 等都可以用。SVG 是描述矢量图形的标记语言，既可由模型直接写，也可由任意语言计算后生成。
- 用户可以一次发起生成。内部允许多次执行、渲染和修改，保留每次尝试的成本与结果。
- 先探索视觉和编辑能力的上限，再研究稳定性、成本和规模化。**今天没有选定技术栈，也没有完成模型横评。**

## 二、为什么从讲义直接生成

现有流程先把讲义拆成页，生成整页图片，再对图片做 OCR、擦字、补底和文本框重建。上游已经有准确文字，下游却要从像素重新推断文字、位置和结构。

CourseMaker 的[图片转 PPT 实验记录](../coursemaker/experiments/editable_ppt_agent/EVALUATION.md)中，一次 20 页中间版本实验用了 83 次调用、1,127,863 个供应商报告的 token。独立验收发现 17 页存在问题。后续经过复核、修复和候选选择，交付版有 918 个文本框和 20 张背景图。插画、图标等仍不能逐项编辑。这组数据来自特定商业计划书，不能当作当前线上失败率或费用账单。

| CourseMaker 位置 | 对新路线的意义 |
|---|---|
| [server/prompts.py](../coursemaker/server/prompts.py) 中的 `slides_prompt` | 现有分页要求逐字保留讲义。建议保留原文作为依据，允许模型提炼投影文字，详细解释放到备注 |
| [server/course_logic.py](../coursemaker/server/course_logic.py) 中的 `build_slides_from_segmented_handout` | 可从每页的 `body`、`prompt` 接入，后续结合 `script` 写入讲稿 |
| [server/services/editable_ppt.py](../coursemaker/server/services/editable_ppt.py) | 现有转换依赖完成的图片文件。新实验应从生图前分出独立路径 |
| [server/services/video_build.py](../coursemaker/server/services/video_build.py) | 视频目前依赖逐页图片。可测试用最终 PPTX 的渲染帧供现有视频流程使用 |

以上相对链接假设两个仓库在同一父目录下。本轮未修改 CourseMaker。

## 三、真实作品说明了什么

[本地图册](./ppt-gallery.html)收录 13 份公开 PPTX 的选页与一张 HTML 原稿，共 36 张预览。下载版经 LibreOffice 重新渲染，逐页核对了 XML 对象和来源。可从图册跳转至原项目及原始文件。

| 优先看 | 实际检查结果 | 选型启示 |
|---|---|---|
| [PPT Master · Kubernetes](https://github.com/hugohe3/ppt-master-examples/tree/main/examples/ppt169_kubernetes_blueprint_2026) 第 1、5、10 页 | 13 页，0 个图片对象，141 个组合，2 张原生图表，3 张原生表格 | SVG 转原生形状可以支撑复杂架构图。应同时考察分组和数据编辑 |
| [PPT Master · 波的干涉与衍射](https://github.com/hugohe3/ppt-master-examples/tree/main/examples/ppt43_wave_interference_diffraction) 第 7、12 页 | 两页均无图片对象，全套另有 6 个图片对象 | 波前、传播方向和局部放大可以用几何图形表达。不能据此把全套归为无图生成 |
| [Slide Recipes · 感知机](https://github.com/CacinieP/slide-recipes/tree/main/cases/perceptron) 第 5、7、8 页 | 浅色版 15 页，390 个形状，2 张原生表格，0 张图片，0 个组合 | PptxGenJS 可直接绘制网络和分类边界，整体移动一组节点却可能很费劲 |
| [同题对比 · Take-Two](https://github.com/jacknzheng/pptx-ablations/tree/main/outputs/gpt5.5-visualqa) 第 8 页 | 同一模型配置下，PPTX Skill 版的环形图有内嵌工作簿，HTML 版对应图为图片 | 视觉相似的图表，编辑能力可能差得很远。另一份直接生成的版本也把图表画成了图片 |
| [傅里叶变换](https://github.com/hugohe3/ppt-master-examples/tree/main/examples/ppt43_fourier_transform_formulas_zh) 第 7 页 | 文件中有 8 个 Office 公式节点，本地 LibreOffice 渲染出现空白 | 需要分别验收 PowerPoint、WPS 和视频帧，尤其注意公式与中文字体 |

这些样例证明了可行性。不同作者的模型、设计规范、素材、修订次数和投入并不一致，无法据此给语言或框架排名。今天未在桌面 PowerPoint、WPS 中逐项试改。

## 四、保留哪些候选路线

| 路线 | 值得验证的优势 | 主要风险与成本因素 |
|---|---|---|
| [PptxGenJS](https://github.com/gitbrent/PptxGenJS)、[python-pptx](https://github.com/scanny/python-pptx) 等原生对象库 | 数据图表、表格、文字和备注可直接构建。程序可用函数和循环简化复杂图形 | 坐标、换行和视觉层级依赖模型与排版检查。可参考 [Anthropic PPTX 工作流](https://github.com/anthropics/skills/tree/main/skills/pptx) |
| [SVG → DrawingML](https://github.com/hugohe3/ppt-master) | 曲线、几何、原理图等自由度高，和 PPT 同为二维坐标布局 | 长路径会消耗大量 token。需处理中文换行、图形碎片、连接关系和图表数据 |
| [HTML/CSS → PPTX](https://github.com/icip-cas/PPTAgent) | 浏览器擅长文本布局，可复用网页预览能力 | 要检查[转换器](https://github.com/Design-Arena/html-to-pptx)对字体、滤镜、图表的处理，导出可能回退为局部图片 |
| 直接写 OOXML、其他语言或工具组合 | 可针对公式、分组、特殊对象精确控制 | XML 冗长，文件关系、兼容性和修复成本需实测。允许模型自主选择 |

## 五、视频作品带来的新判断

近期作品展示了从创意到代码，再到渲染、回看和修改的能力。同一模型可以使用多种工具。以下案例尤其适合课程产品参考。

- [GPT-6.3 Astra · Strata](https://developers.openai.com/showcase/strata) 先构建可交互的三维场景，再通过连续镜头交付视频。[The Little Door](https://developers.openai.com/showcase/the-little-door) 则使用 Metal 4 渲染器，并多轮调整动作和镜头。
- [Claude Fable 5.2 社区作品 · 水波槽](https://miaai-lab.github.io/Claude-Fable-5.2-HTML-Files/065-ripple-tank.html) 的[源码](https://github.com/MiaAI-Lab/Claude-Fable-5.2-HTML-Files/blob/main/065-ripple-tank.html)可见 WebGL 和着色器。学生可以切换波源、狭缝与反射场景。模型归属依据作品集标注。

值得押注的是模型能用程序表达几何、数据、运动和交互，并根据渲染结果纠错。未来可探索同一段计算逻辑同时服务交互实验、动画和 PPT。Canvas、WebGL、Blender 的最终画面不会自动变成可编辑对象，仍需保留数据和几何关系或另写原生导出逻辑。第一轮只用 PPTX 验证主目标。

## 六、成本和性能的证据边界

用 [DeepSeek V4.1 分词器](https://github.com/deepseek-ai/deepseek-recipe/tree/main/static/tokenizers/v41)对四个自拟中文页面计数。各版本使用相同文案和坐标，逐个展开文字与矩形，省略公共初始化。这里测的是描述长度，没有调用模型生成完整课件。

| 写法 | 实测平均输出 token / 页 | 20 页 Flash 空闲价估算 | 20 页 Flash 高峰价估算 |
|---|---:|---:|---:|
| PptxGenJS | 628 | ¥0.295 | ¥0.589 |
| HTML 行内样式 | 629.75 | ¥0.295 | ¥0.590 |
| SVG | 386.25 | ¥0.237 | ¥0.473 |

估算假设每页输入 2,000 token，代码长度为样例均值的 2.5 倍，每页额外输出 1,000 token，另加 20% 整页重试。按[调研日公开价格](https://api-docs.deepseek.com/zh-cn/quick_start/pricing/)和缓存未命中计算，未计独立视觉复核、计算资源、人工和网关差价。[计算器](./ppt-costs.html)中保留早期简写指令作为历史对照，已排除出实验。以上数字不能外推为旗舰模型自主编程的单课预算。

本地将四页重复五次，构建 235 个原生对象。一次测试中 python-pptx 组装约 0.09 秒，LibreOffice 转 PDF 约 2.07 秒，生成预览约 0.54 秒，共约 2.70 秒。未计模型生成、调试和排队，不能代表复杂课件端到端延迟。

**下一次讨论的依据应是同题成品、实际修改体验和完整运行账单。** 具体做法见[实验方案](./EXPERIMENT_PLAN.md)。
