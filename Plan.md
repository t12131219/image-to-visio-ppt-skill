# `visio-forge` Plugin & Skill 构建与验证完整计划（Plan.md · v3.1）

> **目标**：借鉴 `cell_su7` 的插件工程架构与防回归纪律，构建一个面向 **Microsoft Visio (`.vsdx`) 与 Microsoft PowerPoint (`.pptx`) 双目标**的**全品类通用**、**本地免费优先**、**支持 Antigravity 与 Codex 双平台**的完整插件包（`plugins/visio-forge/`，保留单一向后兼容 Skill ID）。用户提供 `PNG / JPG / WebP` 任意科研图表（架构图、流程图、机制曲线图、高密度演化时间线图、生物医学插画、3D 渐变图等），优先由**当前 Agent 主导一次建模**，按需输出高度一致且可编辑的 `.vsdx`、`.pptx` 或双格式交付包（`--format vsdx | pptx | both`）。
>
> **状态**：**M0–M4（Visio `.vsdx` 基线）已全部完成并通过 53/53 回归测试**；v3.1 经三方专项子代理评审并完成 `/grill-me` 5/5 逐项核对定稿，新增可编辑 `.pptx` 双格式扩展（M5–M6）及其完整 L1–L5 测试验证体系。

---

## 1. 核心产品定位与关键拍板（`/grill-me` + v3.0 三方评审共识）

| 决策维度 | 最终拍板方案 |
| --- | --- |
| **输出目标与单一 Skill ID** | **双格式可编辑输出**：支持 `--format vsdx | pptx | both`；**保留单一向后兼容 Skill ID `visio-forge`**（展示名 `VisioForge · VSDX & PPTX`，避免双技能路由冲突与重复 85% 上游管线）。意图自动识别：提 Visio 出 `.vsdx`、提 PPT 出 `.pptx`、提“都要”出双格式；未指定时单句确认一次（显式调用 `$visio-forge` 默认 `.vsdx`） |
| **PPTX 画布尺寸策略** | **默认自适应标准页（`--slide-preset auto_standard`）**：横图（`w ≥ h`）用标准 **16:9 宽屏**（`13.333 × 7.5 in`），竖图（`h > w`）用标准 **竖版 A4**（`8.268 × 11.693 in`），图形等比居中并留 `0.3 in` 安全边距；支持 `--slide-preset match_image | 16x9 | a4_portrait | 4x3` 显式覆盖 |
| **目标覆盖范围** | **全品类通用**：覆盖架构/流程图、算法机制/曲线/公式图、高密度演化时间线图（16-54-46 类），以及生物医学插画、3D 渐变与复杂图标 |
| **绘制主体与跨 Agent 兼容** | **优先调用当前多模态 Agent（Codex / Antigravity）直接主导一次建模与视觉复核**；Python 脚本负责 OCR/CV 精确坐标锚点辅助、确定性 `.vsdx`/`.pptx` 双后端编译与自动化验证 |
| **PPTX 编译器技术路线** | **零新增 `pip` 依赖**：`ir_to_pptx.py` 采用纯 **`lxml` + `zipfile`** 基于本机 Office16 导出干净种子 **`resources/base_template.pptx`**（与 `ir_to_vsdx.py` 对称，不引入 `python-pptx`，速度更快且原生掌控贝塞尔/连接符/OMML/斜线/阴影 XML） |
| **矢量化与成本策略** | **本地免费 + 可选外部 API 双轨并重**：结构化图默认本地 `semantic` / `hybrid`（0 费用）；生物/3D 复杂插画默认走本地开源 **`vtracer`** 免费追踪，同时内置可选 **小描 API 适配器**（默认关闭，按需授权启用） |
| **精度辅助机制** | 引入轻量纯 CPU 本地 OCR（**`rapidocr-onnxruntime`**）+ `scikit-image` 边缘/色板量测，为 Agent 预提取密集/斜排文字的精确像素坐标与色值，攻克 80+ 文本块的超密集图 |
| **双质量档位（用户可选）** | ① **`fidelity_first`（默认首选，视觉 1:1 复刻优先）**：追求最高像素对齐与 SSIM，Visio 锁折点 / PPTX 超 4 折点走 `<a:custGeom>` 开放折线，复杂公式优先原生可编辑 OMML（PPTX `<a14:m>`）或 Word/PPT 矢量辅助导入（Visio EMF）；<br>② **`editability_first`（可选，可编辑性绝对优先）**：全部文字与公式强保原生可编辑文本框/OMML，全部连线开启拖拽自动重路由（Visio `ConFixedCode=1` / PPTX `<p:cxnSp>` 粘附），接受轻微排版偏差 |
| **Office 跨应用矢量辅助桥** | 本机已确认安装 **Word / PowerPoint / Visio 全套 Office16 COM**。Visio 对原生不支持的公式/特效走 **`office_aux_bridge.py`** 导出 EMF 矢量导入；PPTX 对复杂公式优先抽取 Word OMML `<m:oMath>` 直嵌为原生可编辑 `<a14:m>` 公式，偏心径向渐变等直接走 PPT 原生 `<a:gradFill>` |
| **打包与分发形态** | 仿 `cell_su7` 做成完整开源可分发插件包：`plugins/visio-forge/` + `setup.ps1` + `install.py` + `doctor.py`，同时兼容 Antigravity（`.agents/skills/` / `~/.gemini/config/skills/`）与 Codex（`.codex-plugin/plugin.json` + `agents/openai.yaml`） |
| **运行交互与交付包** | **全程安静无头运行**（Visio `Visio.InvisibleApp` / PPT `WithWindow=False`，不抢桌面焦点）；独立任务目录交付 `final.vsdx` / `final.pptx` + 实机导出预览图 + 共享 `diagram-ir.json`、`text-manifest.json`、`master.svg`、`qa_report.json`；支持可选 `--open-visio` / `--open-ppt` 完成后前台打开 |

---

## 2. 本机环境与依赖基线（已核查）

| 检查项 | 本机现状 | 处理策略 |
| --- | --- | --- |
| **Microsoft Office COM** | **Word + PowerPoint + Visio Office16 全部已安装** (`VISIO.EXE`, `Word.Application`, `PowerPoint.Application`) | Visio COM 用于导出 `.vsdx` 种子、静默校验与渲染；PowerPoint COM（`powerpoint_app_session` 已在 `com_utils.py` 就绪）用于导出 `.pptx` 种子与 PPTX L3/L5 无头验证；Word COM 用于 OMML 公式构建与 `<m:oMath>` 抽取 |
| **Python 运行时** | **`E:\anaconda3\envs\Visio\python.exe`** (Python 3.12.16，指定专用环境) | 已安装 `pywin32`, `lxml`, `Pillow`, `numpy`, `scipy`, `scikit-image`, `fonttools`, `matplotlib`, `rapidocr-onnxruntime`, `vtracer`, `pytest`, `pytest-timeout` |
| **PPTX 新增依赖** | **0 个新增依赖**（无需 `python-pptx`） | `ir_to_pptx.py` 直接复用已装 `lxml` + 标准库 `zipfile` 写入 `resources/base_template.pptx` |
| **本地实测数据集** | `Pictures/` 下共 **21 张**真实科研图（16 张分层基准图 + 5 张新增深度学习架构图） | 16 张纳入 Tier 1–3 双格式分层回归基准，其中 2 张新增图（`17-15-10`, `17-18-34`）已用于实时 `vtracer` `--mode trace` 端到端回归 |

---

## 3. 架构设计：借鉴 `cell_su7` 与面向 Visio / PPTX 双后端升级

### 3.1 对 `cell_su7` 的继承与舍弃边界

| 类别 | 具体机制 | 决策与理由 |
| --- | --- | --- |
| **必须继承的工程防线** | ① 完整插件包形态（`plugins/` + `setup.ps1` + `doctor.py` + `.codex-plugin`）<br>② 文字清单与源坐标系锚定（`source_canvas` + `source_bbox`）<br>③ 复合路径镂空单形状保护（Visio 多 `Geometry` / PPTX 单 `<a:custGeom><a:pathLst>` 单 `<a:path>` 多子路径，防白色镂空变实心“白板”）<br>④ 严格“从后往前（back-to-front）”层级与安全去重规则<br>⑤ 旋转文本基线枢轴反算<br>⑥ 零位图偷渡门禁（严禁拿原图 PNG/Bitmap 冒充矢量）<br>⑦ 零白边精确画布纵横比、纯 OOXML 跨平台编译、非法渐变显式报错与极简 5 步用户进度反馈纪律 | 全部是 `cell_su7` 实战沉淀的防回归资产，完整移植为 Visio/PPTX 双端确定性脚本与 `pytest` 门禁 |
| **必须舍弃的历史包袱** | ① 强绑定付费外部 API（禁止本地生成）与强制外部图像模型去字<br>② `prepare_geometry_cache.py` 强行将所有 `rect`/`line`/`circle` 压平为贝塞尔且禁 `tspan`/虚线/箭头<br>③ PowerShell 主编排、12 光标实时录屏动画与动漫视频生成 | 全品类重建需要原生预设形状、原生 1D 连接线、自由曲线、OMML 原生公式/EMF 矢量辅助与本地免费闭环，纯 Python + 轻入口脚本更稳定易分发 |

### 3.2 核心流水线：一次共享建模 + 双后端确定性编译

```text
原图 (PNG/JPG/WebP)
  │
  ├─► [Stage 1: 100% 共享侦察与锚点预提取 (Python 辅助)]
  │    probe_image.py (尺寸/色板/结构特征) + extract_anchors.py (rapidocr-onnxruntime 精确文字框/旋转角 + skimage 边框/圆候选)
  │
  ├─► [Stage 2: 100% 共享 Agent 主导建模与路由决策 (Codex / Antigravity)]
  │    选择 Format:  vsdx | pptx | both
  │    选择 Profile: fidelity_first (默认) | editability_first
  │    选择 Route:   semantic (结构/演化图) | hybrid (机制/曲线/公式图) | trace (生物/3D 插画)
  │    ├─ Track A (语义建模): 输出唯一 diagram-ir.json (v1.0) + text-manifest.json (v2.0) + measure_primitives.py 校准
  │    ├─ Track B (自由矢量): remove_text_local.py -> vectorize.py (local_vtracer / local_skimage_contours / direct_svg / 可选 xiaomiao_api)
  │    └─ Track C (Office 辅助桥·按需): Word/PPT COM -> OMML 原生公式 (<m:oMath>) 或无损 EMF 矢量 (office_aux_vector)
  │
  ├─► [Stage 3: 规范化缓存 + 双后端分叉编译]
  │    normalize_ir.py -> .cache/normalized-ir.json（保留完整多色标渐变 stops 与精确径向中心 cx/cy，同时附加 visio_stops/visio_dir）
  │    ├─► merge_master_svg.py -> master.svg (跨平台参考备份)
  │    ├─► [vsdx | both] ir_to_vsdx.py (base_template.vsdx + 按需 EMF 导入) -> final.vsdx
  │    └─► [pptx | both] ir_to_pptx.py (base_template.pptx + 原生 OMML/gradFill/pattFill) -> final.pptx
  │
  └─► [Stage 4: 静默真机验证与共享自检闭环 (上限 2 轮)]
       ├─► [vsdx | both] verify_vsdx.py (L2 静态 -> Visio COM preview_vsdx.png -> L4 + qa_diff_vsdx.png)
       ├─► [pptx | both] verify_pptx.py (L2 静态 -> PowerPoint COM preview_pptx.png -> L4 + qa_diff_pptx.png)
       └─► [both] 跨格式一致性校验 (parity_gauss15_ssim / parity_fg_bbox_iou / parity_delta_e)
       -> 共享 apply_ir_patch.py 最小 JSON Patch (文字偏差走双端 --text-only-rebuild <5s 热修) -> 交付干净结果目录
```

---

## 4. 核心技术契约与 Visio `.vsdx` 映射规范

### 4.1 双质量档位行为对照（`--profile fidelity_first | editability_first`）

| 能力项 | **`fidelity_first`（默认首选 · 视觉 1:1 复刻优先）** | **`editability_first`（可选 · 可编辑性绝对优先）** |
| --- | --- | --- |
| **正交/多折点连线** | 默认 `ConFixedCode=2`（锁死精确折点，保留端点粘附）；超密集斜向/交叉线束（如 `16-54-46`）可按需输出精确多段自由折线确保零偏移 | 全部优先输出原生 1D 连接线并设 `ConFixedCode=1`（`RerouteAsNeeded`，拖框自动正交重路由） |
| **常规与密集文字** | 优先原生 Visio 富文本框；对极紧字距/特殊字体区或易折行斜排标注，允许按需微调字号/紧缩或降级为精准矢量路径保零溢出 | 一律强制保留原生 Visio 可编辑文本框，接受因 Office 字体度量产生的轻微排版差 |
| **复杂数学公式（分数/大括号/积分）** | 优先走 **`office_aux_bridge.py`（Word OMML → PPT 矢量导出 → Visio 导入）** 或 `matplotlib.mathtext` 纯矢量路径，确保 1:1 出版级外观，并在 `User.LaTeX` 保存源码 | 强制拆解为 Visio 原生 `brace_curly` + 富文本上下标 `runs`（`Pos=1/2`）文本框，确保双击即可修改每个字符 |
| **Visio 不支持的渐变/3D 特效** | 经 **`office_aux_bridge.py`** 由 PPT 生成后导出可缩放矢量导入，或由 `vtracer` 分层矢量还原 | 映射至最接近的 Visio 原生 `FillGradient`（≤10 色标、5 预设径向中心）并记录降级说明 |

### 4.2 双后端与坐标系/精度铁律
- **主编译器（`ir_to_vsdx.py`）**：基于本机 Visio Office16 导出的干净种子 **`resources/base_template.vsdx`**，使用 `lxml` + `zipfile` 毫秒级确定性写入。
- **坐标系与物理尺寸**：IR 为左上角原点像素坐标；Visio 为左下角原点英寸坐标，**锁定长边 `10.0 in`**（另一边严格匹配原图纵横比、无白边，支持 `--page-width`/`--page-height` 覆写）。角度 `vis_rad = -math.radians(deg)`。
- **确定性精度**：所有坐标、字号英寸（`pt / 72.0`）、线宽、弧度与比例统一 **6 位小数**（去尾零、`<1e-6` 归零、**严禁科学计数法**）。
- **透明度与主题防坑**：`Trans = 1.0 - opacity`；所有生成形状显式 `LineStyle="0" FillStyle="0" TextStyle="0"` 与 `QuickStyleFillMatrix="0"` 彻底屏蔽 Office16 主题幽灵改色（Theme Ghosting）。

### 4.3 统一数据契约：`diagram-ir.json` v1.0 & `text-manifest.json` v2.0
- **`diagram-ir.json` v1.0**：
  - 支持原生 `<Section N="Layer">` 分层（背景、描摹曲线、原生形状与表格、连接线、标注与辅助公式）。
  - 9 类零 Master 依赖原生语义图元：`rect`、`round_rect`（`Rounding`）、`ellipse`（支持旋转与空心）、`chevron`、`block_arrow`、`brace_curly`（4 段对称 `NURBSTo`）、`axis`、`error_bar`、`table_grid`（独立单元格 + Group 编组）。
  - 新增 `aux_vector` 元素类型（承接 Word/PPT 辅助桥生成的 OMML 公式或特殊矢量效果，携带 `aux_kind: "omml_equation" | "ppt_effect"`、`latex` / `ppt_spec` 与精确 `bbox`）。
  - **渐变向后兼容保留（v3.0 微调）**：`normalize_ir.py` 在 `stops` 中保留完整多色标（供 PPTX 无损使用），在 `(cx, cy)` 中保留精确径向中心（供 PPTX `<a:fillToRect>`）；Visio 专属裁剪结果写入 `visio_stops`（≤10 个）与 `visio_dir`（缺失时 `ir_to_vsdx.py` 回退 `stops[:10]`），不升级 IR 主版本号。
- **`text-manifest.json` v2.0**：
  - 新增 `ocr_draft_ref` 关联本地 `rapidocr-onnxruntime` 预提取锚点；
  - 支持 `binding.mode`（`shape_interior | edge_label | standalone`）、任意 `rotation_deg`（含 `16-54-46` 沿斜线排布的文字与 `fig_arch_03` 90° 竖排）、`box_style.fill` 浮标底板；
  - 富文本 `runs[]` 支持 `bold`, `italic`, `underline`, **`strikethrough`**（`<Cell N="Strikethru" V="1"/>`）, **`script`**（`normal | sup | sub` → `Pos=0/1/2`）。
  - 独立文本框默认边距清零（`0 pt`）+ `fonttools` 真实测宽留白 `+6%~10%`，预注册 Office16 `<FaceNames>` 字体表。

### 4.4 Visio 核心难关定案
1. **1D 连接线双保险**：采用零旋转 1D 范式（`Angle=0`, `Width=EndX-BeginX`, `Height=EndY-BeginY`）+ 目标 `<Section N="Connection">` 静态点对点粘附 + 按 Profile 切换 `ConFixedCode=2`（默认锁折点）或 `1`（自动重路由）。
2. **`NURBSTo` 自由曲线**：M0 用本机 Visio Office16 COM `DrawNURBS` 反解锁定权威 XML；保留 `PolylineTo`（$\le 0.15\text{pt}$）作为降级兜底。
3. **复合路径镂空防“白板”**：单 `<Shape>` + 多 `<Section N="Geometry" IX="i">` + 外轮廓和内孔均设 `NoFill=0`（仅开放线设 `NoFill=1`）+ `normalize_ir.py` 绕向归一化（外 CCW / 洞 CW / 岛 CCW）。
4. **斜线填充（Hatch）**：矩形与闭合 `NURBSTo` 弯曲走廊均优先使用原生 `FillPattern = 2..24` + 独立前后景透明度，零碎线负担。
5. **Word / PPT 矢量辅助桥（`office_aux_bridge.py`）实现规范**：
   - **路线 A（默认·零剪贴板污染）**：Python 通过 `pywin32` 后台启动隔离 PID 的 `Word.Application` / `PowerPoint.Application`（`Visible=False` / 静默模式）构建 OMML 公式或特殊矢量形状 → 调用 PPT `Shape.Export(path, ppShapeFormatEMF)`（或 SVG）导出高清无损矢量 → `ir_to_vsdx.py` 或 Visio COM 后处理阶段调用 `page.Import(emf_path)` 精准定位缩放到目标 `bbox` 并写入 `User.QA_Origin="office_aux_vector"`。
   - **路线 B（受保护兜底）**：仅当特定 Office 特效无法通过 `Shape.Export` 无损保留时，启用带剪贴板备份/恢复的 `Word -> PPT -> Visio PasteSpecial(EMF)` 流程，全程 PID 隔离并清理所有临时 Office 进程。
6. **可插拔矢量化接口（`VectorizerAdapter`）**：
   - `local_vtracer`（生物/3D 复杂插画与 `trace` 模式默认，纯本地免费 Rust 轮子）；
   - `local_skimage_contours`（`hybrid` 模式光滑函数曲线与误差带默认，零额外依赖、点数极简）；
   - `direct_svg`（已有 SVG 直接规范化/语义提升）；
   - `xiaomiao_api`（可选付费插件，沿用 `cell_su7` DPAPI 安全凭据、单次费用确认与 `credits_left` 快照显示，默认禁用）。

### 4.5 DfT 可测试性元数据契约（Visio `<Section N="User">` & PPTX `<p:cNvPr>` / `custom.xml`）
- **PageSheet / Presentation 级**：`SourceWidthPx`, `SourceHeightPx`, `ScalePxPerInch`, `TextManifestSha256`, `QA_RouteMode`, `QA_Profile`；PPTX 写入标准 OPC 部件 `docProps/custom.xml` 并额外记录内容视口元数据 **`SlidePreset`, `ContentX_EMU`, `ContentY_EMU`, `ContentW_EMU`, `ContentH_EMU`**（供 L2/L4 精准裁剪比对，规避标准页留白失真）
- **Shape 级**：`QA_SourceId`, `QA_Role`, `QA_Origin`（`semantic_native | roi_freeform | traced_vector | office_aux_vector`）, `QA_ZIndex`（可选 `LaTeX`）；PPTX 写入 `<p:cNvPr name="<ir_id>" descr="<compact_json>"/>`

### 4.6 PowerPoint (`.pptx`) DrawingML 映射契约（`ir_to_pptx.py`）

- **纯 `lxml` + `zipfile` 零依赖种子编译**：基于本机 Office16 PowerPoint COM 导出的干净空模板 **`resources/base_template.pptx`**（附 SHA256），不引入 `python-pptx`。
- **坐标系、画布尺寸与整数 EMU 精度**：
  - 左上角原点、Y 向下，与 IR 像素坐标系天然对齐；`1 in = 914400 EMU`，`1 pt = 12700 EMU`，全部 `<a:off>`/`<a:ext>` 严格取有限整数 EMU（禁止浮点/科学计数法/负宽高）；
  - 旋转角 `rot = round(rotation_deg * 60000) % 21600000`（顺时针，与 IR 同号）；反向连线须保持 `<a:ext cx/cy >= 0>` 并置 `flipH="1"` / `flipV="1"`；
  - **默认幻灯片尺寸 `--slide-preset auto_standard`**：横图（`w ≥ h`）输出标准 **16:9 宽屏**（`13.333 × 7.5 in` = `12192000 × 6858000 EMU`），竖图（`h > w`）输出标准 **竖版 A4**（`8.268 × 11.693 in` = `7560000 × 10692000 EMU`）；图形严格保持原图纵横比等比居中，四周保留 **`0.3 in` 安全边距**（`ContentX_EMU, ContentY_EMU, ContentW_EMU, ContentH_EMU` 写入 `docProps/custom.xml`）；支持 `--slide-preset match_image | 16x9 | a4_portrait | 4x3` 显式切换（`match_image` 锁定长边 `10.0 in` 零白边，与 `.vsdx` 1:1 对齐）。
- **原生语义图元与复合路径镂空**：
  - `rect` / `container` → `<a:prstGeom prst="rect">`、`round_rect` → `roundRect`（`adj` 保黄点圆角）、`ellipse` → `ellipse`、`chevron` → `chevron`、`block_arrow` → `rightArrow` + `rot`、`brace_curly` → `leftBrace`/`rightBrace` 或 4 段 `<a:cubicBezTo>`；
  - `table_grid` 默认采用 `<p:grpSp>` 编组独立原生 `<p:sp>` 单元格（彻底避开 PPT `<a:tbl>` 自动撑高、禁斜线与主题条纹问题；后续可选 `--native-ppt-table` 给规整数据表）；
  - `freeform_path` / `traced_vector` 复合镂空**强制单 `<p:sp>` + 单 `<a:path w="100000" h="100000">` 多 `<a:moveTo>...<a:close/>` 子路径**（复用 `normalize_ir.py` 异向绕向，满足 PowerPoint 非零绕数镂空）；纯开放曲线强制 `<a:path fill="none">` + `<a:noFill/>`。
- **样式映射（完整多色标与原生斜线）**：
  - `<a:gradFill rotWithShape="1">` 直接消费完整 `stops`（支持 `>10` 色标）与精确 `<a:fillToRect>` 偏心径向中心；
  - `<a:pattFill prst="...">`：`diagonal_up` → `ltUpDiag`/`wdUpDiag`、`diagonal_down` → `ltDnDiag`、`diagonal_cross` → `diagCross`、`cross`/`grid` → `smGrid`、`horizontal` → `horz`、`vertical` → `vert`、`dots` → `pct20`，前后景支持独立 `<a:alpha>`；
  - `<a:ln>` 支持 `w`（EMU）、`<a:prstDash>` 与 `<a:headEnd>`/`<a:tailEnd>`；阴影映射 `<a:effectLst><a:outerShdw>`。
- **富文本（`<p:txBody>`）**：清零边距（`lIns/tIns/rIns/bIns="0"`）+ `<a:noAutofit/>`；字号 `sz = max(100, round(pt * 100))`；上下标 `baseline="30000" | "-25000"`；删除线 `strike="sngStrike"`；中英混排**必须同时写入 `<a:latin>`、`<a:ea>` 与 `<a:cs>` 字体**；`standalone`/`edge_label` 默认 `wrap="none"` 防误折行，`shape_interior` 用 `wrap="square"`。
- **PPTX 双质量档位对照**：

| 能力项 | **`fidelity_first`（默认 · 视觉 1:1 复刻优先）** | **`editability_first`（可选 · 原生编辑优先）** |
| --- | --- | --- |
| **连接线** | 2~4 点常规连线走 `<p:cxnSp>` 粘附；`>4` 折点高密度线束（`16-45-14`/`16-54-46`）走 `<a:custGeom>` 开放折线 + `<a:tailEnd>` 锁死折点 | 全部优先输出原生 `<p:cxnSp>`（`straightConnector1`/`bentConnector3`/`curvedConnector3`）+ `<a:stCxn>`/`<a:endCxn>` 粘附（**注意 `rect` 端口 `0/1/2/3`，`ellipse` 8 端口 `T=0,L=2,B=4,R=6`**） |
| **复杂公式 (`aux_vector`)** | 优先从 `word_app_session` `BuildUp()` 抽取原生 `<m:oMath>` 直嵌 `<mc:AlternateContent><a14:m>`；仅超紧排版降级为白名单 EMF（`ppt/media/aux_NNN.emf`） | 强制原生可编辑文本 `runs`（`baseline`/`strike`）或原生 `<a14:m>` OMML 公式 |
| **规则表格 (`table_grid`)** | `<p:grpSp>` 编组独立原生 `<p:sp>` 单元格（像素对齐、支持单格斜线 Hatch、双击可改字） | 同左默认 `<p:grpSp>`；显式传 `--native-ppt-table` 时为规则二维数据矩阵生成原生 `<a:tbl>` |

---

## 5. 插件包目录结构（仿 `cell_su7` · 双 Agent / 双格式通用）

```text
e:\VScode_Program\Visio-skill\
├── Plan.md                                     # 本构建与验证计划（v3.0）
├── setup.ps1                                   # Windows 一键初始化：安装 Python 依赖、校验模板、调用 install.py 与 doctor.py
├── install.py                                  # 跨 Agent 安装器：同步到 Antigravity (.agents/skills 或 ~/.gemini/config/skills) 与 Codex skills 目录
├── doctor.py                                   # 环境体检工具：检测 Visio/PPT/Word COM、Python 依赖、rapidocr、vtracer、pytest 与常用字体
├── requirements.txt                            # 依赖清单（核心 + rapidocr-onnxruntime + vtracer + pytest + pytest-timeout，PPTX 零新增依赖）
├── plugins/
│   └── visio-forge/                            # 实际落地插件目录（保持单一向后兼容 Skill ID: visio-forge）
│       ├── .codex-plugin/
│       │   └── plugin.json                     # Codex 插件元数据清单（displayName: VisioForge · VSDX & PPTX）
│       └── skills/
│           └── visio-forge/
│               ├── SKILL.md                    # 精简主入口（覆盖 vsdx/pptx/both 意图路由、Profile、5 步进度、自检闸门）
│               ├── agents/
│               │   └── openai.yaml             # Codex Agent 元数据配置
│               ├── resources/
│               │   ├── base_template.vsdx      # 本机 Visio Office16 干净种子模板（附 SHA256）
│               │   └── base_template.pptx      # [M5] 本机 PowerPoint Office16 干净空页种子模板（附 SHA256）
│               ├── references/
│               │   ├── diagram-ir-schema.md    # Hybrid IR v1.0 + aux_vector 规范
│               │   ├── text-manifest-v2.md     # 富文本/上下标/删除线/斜排标注/OCR 锚点规范
│               │   ├── visio-mapping-rules.md  # ShapeSheet / 1D Connector / NURBSTo / FillPattern 映射细则
│               │   ├── pptx-mapping-rules.md   # [M5] DrawingML / custGeom / cxnSp / OMML / pattFill 映射细则
│               │   ├── office-aux-bridge.md    # Word/PPT -> Visio/PPTX 公式与特殊矢量辅助桥接规范
│               │   ├── vectorizer-backends.md  # vtracer / skimage / direct_svg / 可选 xiaomiao_api 指南
│               │   └── qa-visual-repair.md     # 三联差异拼图解读与 JSON Patch 修复协议
│               └── scripts/
│                   ├── probe_image.py          # 预分析：分辨率、主色板、结构特征、推荐路由
│                   ├── extract_anchors.py      # rapidocr-onnxruntime + skimage 预提取文字精确坐标/角度与图形候选
│                   ├── measure_primitives.py   # skimage 辅助校准：bbox 边缘吸附、精确 Hex 取色、折点量测
│                   ├── remove_text_local.py    # 本地去字：四点 quad 掩码 + Otsu + 中位数 / biharmonic 修补
│                   ├── vectorize.py            # VectorizerAdapter 调度入口（4 种适配器 + build_trace_ir）
│                   ├── office_aux_bridge.py    # Word/PPT -> Visio/PPTX 矢量公式桥接（PID 隔离）
│                   ├── normalize_ir.py         # 独立预处理：绕向归一化、完整色标保留 + visio_stops、6位小数、去重
│                   ├── merge_master_svg.py     # IR + Text Manifest v2 -> master.svg
│                   ├── ir_to_vsdx.py           # 原生 .vsdx 编译器（--profile, --text-only-rebuild <5s）
│                   ├── render_vsdx_preview.py  # 静默导出 Visio 预览图（PID 隔离 Visio COM）
│                   ├── verify_vsdx.py          # Visio 验证入口：L2 + L3 + L4 + 三联拼图
│                   ├── export_pptx_seed.py     # [M5] 本机 PowerPoint COM 导出 resources/base_template.pptx
│                   ├── ir_to_pptx.py           # [M5] 原生 .pptx 编译器（纯 lxml/zipfile，--profile, --slide-preset, --text-only-rebuild）
│                   ├── render_pptx_preview.py  # [M5] 静默导出 PPTX 预览图（PID 隔离 PowerPoint COM，WithWindow=0）
│                   ├── verify_pptx.py          # [M5] PPTX 验证入口：L2 + L3 + L4 + 三联拼图 + 跨格式 parity
│                   └── apply_ir_patch.py       # 应用 RFC 6902 JSON Patch 增量修补共享 IR/Manifest
└── tests/
    ├── conftest.py                             # session 级 PID 绑定 Visio/PPT/Word COM 夹具（office_zero_leak_guard）
    ├── fixtures/                               # M0 9 黄金夹具 + Smoke 3 + Core 4 + Complex 9
    ├── test_unit_geometry.py                   # Visio L1 单测
    ├── test_vsdx_static_gate.py                # Visio L2 静态门禁
    ├── test_visio_com_golden.py                # Visio L3+L5 9 黄金夹具
    ├── test_m1_smoke.py / test_m2_core.py / test_m3_complex.py # Visio 16+2 真图回归
    ├── test_fault_injection.py                 # Visio M4 5 类故障注入 + 双平台打包
    ├── test_unit_pptx.py                       # [M5] PPTX L1 单元测试
    ├── test_pptx_com_golden.py                 # [M5] PPTX L3+L5 9 黄金夹具
    ├── test_pptx_benchmark.py                  # [M6] 全量 16+2 图 PPTX 回归 + 跨格式一致性
    └── test_pptx_fault_injection.py            # [M6] PPTX 5 类故障注入检出与自动修复
```

**交付目录结构（兼容 `--format vsdx | pptx | both`）**：
```text
outputs/<job_name>/
├── final.vsdx               # [vsdx | both] 最终可编辑 Visio 文件（可选 --open-visio 打开）
├── final.pptx               # [pptx | both] 最终可编辑 PowerPoint 文件（可选 --open-ppt 打开）
├── preview_vsdx.png         # [vsdx | both] 本机 Visio 实机导出预览图（仅 vsdx 时兼容镜像 preview.png）
├── preview_pptx.png         # [pptx | both] 本机 PowerPoint 实机导出预览图
├── qa_diff_vsdx.png         # [vsdx | both] Visio 三联诊断拼图
├── qa_diff_pptx.png         # [pptx | both] PPTX 三联诊断拼图
├── text-manifest.json       # 共享活文字清单（供双端同步 --text-only-rebuild）
├── diagram-ir.json          # 共享混合 IR
├── master.svg               # 跨平台参考矢量备份
└── qa_report.json           # 统一验证报告（含 targets.vsdx / targets.pptx 分项与跨格式 parity 指标）
```

---

## 6. 五层自动化验证与测试体系（L1–L5）

### 6.1 五层验证金字塔

- **L1 单元测试（`pytest`，离线 2–5s）**：坐标往返误差 $< 10^{-4}\text{ in}$、`NURBSTo` 最大 Hausdorff 误差 $< 0.5\text{ pt}$、复合路径绕向归一化、富文本 `<cp>`/`<pp>` 索引闭环、旋转枢轴反算（$< 0.01\text{ in}$）、6 位小数零科学计数法、OCR 锚点格式转换与非法渐变显式报错。
- **L2 `.vsdx` 静态包与结构门禁（`zipfile` + `lxml`，`< 1s`，每次必跑）**：
  - OPC ZIP、`[Content_Types].xml`、`.rels` 引用闭环与 Visio 2012 命名空间校验；
  - **零位图偷渡硬门禁 + 辅助矢量精准白名单**：
    - 严禁任何位图伪装（`ForeignType="Bitmap"` 或 `visio/media/` 嵌入 PNG/JPG 充当矢量图，一律硬 FAIL）；
    - **仅放行**带有 `User.QA_Origin="office_aux_vector"` 标记、格式为可缩放矢量（EMF/SVG/原生群组）且单对象面积占比受控（如公式或局部特效，防整页偷渡）的 Word/PPT 辅助对象；
  - Shape ID 全局唯一、有限数值、页面宽高比误差 $\le 0.5\%$、越界率 $< 2\%$、静态白板预警（大面积白底不得排在队列中后段）、文本召回率 $\ge 98\%$（注：在 `fidelity_first` 模式下，`office_aux_vector` 公式对象的 `User.LaTeX` 同步计入文本覆检）。
- **L3 真机 Office COM 静默打开与导出（`pywin32`）**：
  - **PID 级防泄露与防误杀**：`DispatchEx("Visio.InvisibleApp")`（以及辅助桥时的私有 `Word`/`PowerPoint` 实例）均通过 `GetWindowThreadProcessId` 绑定专属 PID，`AlertResponse=7`、`AutoRecoverInterval=0`、`ScreenUpdating=0`，只读打开，30s 单用例超时，`try/finally + atexit` 精准回收，**严禁全局 `taskkill /IM VISIO.EXE`**。
  - 验证零修复弹窗打开，导出 `visio_dom_snapshot.json` 与等比例高分 `preview.png`。
- **L4 定量视觉保真度指标（原图 vs `preview.png`）**：

| 指标 | `semantic` / Core 档门槛 | `hybrid` / Complex 档门槛 | `fidelity_first` 目标导向 |
| --- | --- | --- | --- |
| **宽高比 & 外包盒 IoU** | 比例差 $\le 0.5\%$；IoU $\ge 0.94$ | 比例差 $\le 0.5\%$；IoU $\ge 0.90$ | 优先对齐每像素边界 |
| **结构相似度 (SSIM)** | $\ge 0.88$ | $\ge 0.80$（硬底线 $0.75$） | `fidelity_first` 力争较基准再提升 $+0.03\sim 0.05$ |
| **边缘 F1 & 双向 Chamfer** | F1 $\ge 0.84$；Chamfer $\le 2.0\text{ px}$ | F1 $\ge 0.74$；Chamfer $\le 3.0\text{ px}$ | 捕获漏线、断箭头与曲线漂移 |
| **颜色误差 ($\Delta E_{2000}$ + EMD)** | 中位 $\le 5.0$；P90 $\le 12.0$；EMD $\le 0.06$ | 中位 $\le 7.0$；P90 $\le 16.0$；EMD $\le 0.09$ | 捕获偏色与主题幽灵覆盖 |
| **文字内容 & 位置偏差** | 相似度 $\ge 0.98$；偏移 $\le 1.2\%$；异常互叠 $=0$ | 相似度 $\ge 0.96$；偏移 $\le 1.8\%$；异常互叠 $=0$ | 覆盖 OCR 锚点纠偏与斜排文字 |
| **白板 / 误填充守卫** | 墨水召回 $\ge 0.92$；**白洞 $=0$；误填充 $=0$** | 墨水召回 $\ge 0.86$；**白洞 $=0$；误填充 $=0$** | $8\times 8$ 网格逐格巡检 |

> **M1 实测校准注记**：对 100% 原生可编辑 Visio 文本与 AI/自定义字体位图对比时，因字形微差（1–2px），严格 7×7 `ssim` 在文字区内天然受限于 `0.36–0.46`。因此原生可编辑 Core 档采用“严格结构/颜色/召回硬门槛（`fg_bbox_iou >= 0.95`、`chamfer <= 2.0px`、`edge_f1 >= 0.79`、`ink_recall >= 0.89`、`delta_e_median <= 6.0`、白洞/误填充 `= 0`、文字召回 `>= 98%`）+ 抗微差 `ssim >= 0.67` 与 `gauss15_ssim >= 0.75`”。

- **L5 可编辑性自动化验收（临时副本真机 COM 写回测，按 `User.QA_Origin` 与 `QA_Profile` 差异化断言）**：
  - `semantic_native`：平移核心节点验定位更新（`editability_first` 下强断言 1D Glue 随动率 $\ge 85\%$；`fidelity_first` 下允许锁折点或自由折线）；改 `FillForegnd` 导出图真实变品红；改 `shape.Text` 另存重开保留且样式不丢；
  - `roi_freeform` / `traced_vector`：断言非位图、复合镂空单 Shape 整体平移不散架、开放曲线 `NoFill=1`；
  - `office_aux_vector`：断言放大 300% 导出边缘锐利无像素马赛克（真矢量）、可独立移动/缩放不崩且保留 `User.LaTeX` / `User.AuxSource` 元数据。

### 6.2 `Pictures/` 全部 16 张实测图分层测试矩阵（含新增 16-54-46 演化图）

默认 **10 张 `semantic` + 6 张 `hybrid`**，另加 **2 次强制 `--mode trace` 回归**及 **1 组生物/3D 渐变插画专项回归**：

| 测试层级 | 文件名 | 默认路由 | 核心特征与验收难点 | L4 档位 |
| --- | --- | --- | --- | --- |
| **Tier 1: Smoke (3 张)** | `fig_arch_02_tscb_component_pipeline.png` | `semantic` | 4 色胶囊标题、虚线容器、曲线/直线虚线箭头、底部花括号 | Core |
| | `fig_04_byte_general_mechanism.png` | `semantic` | 6×6 BWT 矩阵表、圆形二叉树节点、跨格弧形箭头、`✓` 符号 | Core |
| | `fig_arch_03_tscb_hybrid_architecture.png` | `semantic` | 双泳道、**90° 旋转竖排文本**（`Components`/`Pipeline`）、4 列虚线区 | Core |
| **Tier 2: Core (4 张)** | `fig_arch_01_tscb_macro_architecture.png` | `semantic` | 大号 Chevron 流程底板 + 内嵌箭块（大面积底板 Z-order 与白板防线） | Core |
| | `Snipaste_2026-12-28_16-45-14.png` | `semantic` | Cloud/Edge 双域 + 高密度多色正交折线 + `if: Δ>λ` 粉底标签 | Core |
| | `Snipaste_2026-12-28_16-44-50.png` | `semantic` | UML 时序图生命线、斜向消息箭与旋转标签、半透明块箭、红叉叠层 | Core |
| | `fig_06_point_selection_mechanism.png` | `hybrid` | 4 坐标子图、空心带边圆点、半透明滑窗、阴影三角形与垂足标 | Complex |
| **Tier 3: Complex (9 张)** | `fig_01_piecewise_mechanism.png` | `hybrid` | 可行锥灰域、放大插图、**三次贝塞尔曲线 + 半透明弯曲误差带**、$\lceil\log_2(2\varepsilon+1)\rceil$ 公式（可验 Word/PPT 公式桥） | Complex |
| | `fig_02_predictive_mechanism.png` | `hybrid` | IEEE-754 位表（**蓝色删除线**）、决策树、斜线/网格 Hatch、`⊕` 公式 | Complex |
| | `fig_03_transform_mechanism.png` | `hybrid` | Haar 蝶形交叉线网、位平面红花括号、3 类高频迷你波形 | Complex |
| | `fig_05_numeric_coding_mechanism.png` | `hybrid` | 高斯钟形曲线、4×4 Z-order 空间填充曲线、`CUT(p)` 与密集上下标 | Complex |
| | `fig_07_symbol_dictionary_mechanism.png` | `hybrid` | **Hybrid 旗舰压测图**：三色半透明背景 + **弯曲斜线 Hatch 误差走廊** + 波形字典表 | Complex |
| | `Snipaste_2026-12-28_16-44-30.png` | `semantic` | 紧凑多色位域表、**大括号分段公式**（验双 Profile 与公式桥）、斜线格、忠实保留源拼写（`Singnificant`） | Complex |
| | `Snipaste_2026-12-28_16-44-40.png` | `semantic` | 阶梯叠放滑窗 + **斜向旋转彩色虚线椭圆叠加**（Z-order 与透明叠加压测） | Complex |
| | `Snipaste_2026-12-28_16-45-00.png` | `semantic` | **大面积斜线 Hatch 块**（验 `FillPattern` 性能）、红梯形放大投影、虚线弧箭 | Complex |
| | **`Snipaste_2026-12-28_16-54-46.png`（新增）** | `semantic` | **超密集演化时间线旗舰压测图**：14 纵栏渐进色底、35+ 编号圆节点、50+ 斜向/多段虚实箭头、**80+ 密集与沿线斜排文字**（核心考核 `rapidocr-onnxruntime` 锚点 + Agent 建模精度） | Complex |
| **Trace & 全品类专项回归** | 强制 `--mode trace` 跑 `fig_07` & `fig_arch_02` + 生物/3D 渐变样例 | `trace` | 验证本地 `vtracer` 追踪 + 去字 + 复合镂空 + 可选 `xiaomiao_api` 适配接口不退化 | Trace 专项 |

### 6.3 Agent 运行期自检闭环（Self-Check Loop）
每次生成 `.vsdx` / `.pptx` 后，Skill 强制调用对应 `verify_vsdx.py` / `verify_pptx.py`：
1. L2 秒级硬门禁（不通过直接阻断，不启 Office COM）；
2. L3+L4 静默真机导出与打分，生成 `qa_report.json`（含 Top-5 超差坐标与 `QA_SourceId`）和三联诊断拼图；
3. Agent 复核并执行最多 2 轮最小 JSON Patch 修复（纯文字偏移走 `--text-only-rebuild` `< 5s` 同步热修）；2 轮后仍未达标则绝不伪造通过或偷贴位图，透明交付并列出残余微调建议。

### 6.4 PowerPoint (`.pptx`) L1–L5 自动化验证与跨格式一致性体系（v3.0 新增）

- **L1 单元测试（`tests/test_unit_pptx.py`，离线 `< 2s`）**：
  - EMU 整数往返误差 `< 0.5 px`（严禁浮点/科学计数法/`NaN`/负宽高）；
  - `<a:custGeom>` 三次贝塞尔 Hausdorff 误差 `< 0.5 pt`，复合路径单 `<p:sp>` 单 `<a:path>` 多子路径与异向绕向校验，开放曲线强制 `<a:path fill="none">` + `<a:noFill/>`；
  - `<a:xfrm rot>` 顺时针换算与 `flipH`/`flipV` 反向连接线检查、旋转基线枢轴误差 `< 0.5 pt`；
  - 富文本 `sz`（1/100 pt）、`baseline="30000/-25000"`、`strike="sngStrike"`、`<a:latin>+<a:ea>+<a:cs>` 字体对、零边距 `<a:bodyPr>`；
  - `<p:cxnSp>` 连接点索引表验证（`rect/roundRect: 0/1/2/3`，`ellipse: 0/2/4/6`）。
- **L2 静态包与结构门禁（`scripts/verify_pptx.py`，`< 1s`，每次必跑）**：
  - OPC ZIP 完整性、`[Content_Types].xml`、`_rels/.rels`、`ppt/presentation.xml`、`ppt/slides/slide1.xml` 及全部 `.rels` 引用闭环；
  - `<p:spPr>`/`<a:ln>` 严格 DrawingML XSD 子元素顺序校验；同页 `cNvPr/@id >= 2` 全局唯一递增；
  - **零位图偷渡硬门禁 + 白名单**：严禁 `<p:pic>` 或 `ppt/media/*.png|jpg|jpeg|bmp|gif|tif|webp` 充当矢量图（硬报 `RASTER_SMUGGLING`）；仅放行 `cNvPr/@descr` 标记 `qa_origin="office_aux_vector"` 且单对象面积占比 `<= 0.35` 的纯矢量 `.emf`/`.svg`（若使用 `<asvg:svgBlip>` 仅放行配对的规范 fallback PNG）；
  - 内容视口（`ContentW_EMU / ContentH_EMU`，读自 `docProps/custom.xml`）宽高比误差 `<= 0.5%`、全页元素越界率 `< 2%`、`STATIC_WHITEBOARD_RISK` 白板遮挡预警、`COMPOUND_PATH_SPLIT_RISK` 复合路径拆分预警、`BROKEN_CONNECTOR`（`<a:stCxn>`/`<a:endCxn>` 悬空引用）、`text_recall >= 98%`（`fidelity_first` 下同步纳入 `latex` 与 `<m:oMath>` 文本）。
- **L3 真机 PowerPoint Office16 COM 静默渲染（`scripts/render_pptx_preview.py`）**：
  - 复用 `com_utils.py` 中 PID 隔离的 `powerpoint_app_session()` + `tests/conftest.py` 新增 `ppt_session` fixture（受 `office_zero_leak_guard` 守卫零进程泄露，**严禁 `taskkill /IM POWERPNT.EXE`**）；
  - 使用 `Presentations.Open(path, ReadOnly=-1, Untitled=0, WithWindow=0)` + `DisplayAlerts=1`（绝不设 `app.Visible = False`），验证零修复弹窗、零焦点抢占；
  - 使用 `slide.Export(png_path, "PNG", export_w, export_h)` 精确导出整张高分幻灯片画布（无 tight-crop 畸变），同时导出 `pptx_dom_snapshot.json`；非 Windows 无 PowerPoint 环境降级 `soffice` 参考预览并显式标注 `render_backend="libreoffice_fallback"`。
- **L4 定量视觉保真度 & 跨格式一致性门禁（Same-IR Parity）**：
  - **`auto_standard` / 留白页裁剪规则**：当幻灯片四周存在标准页安全留白（如 16:9 / A4 竖版），`verify_pptx.py` 必须先依据 `docProps/custom.xml` 的 `(ContentX_EMU, ContentY_EMU, ContentW_EMU, ContentH_EMU)` 将 `preview_pptx.png` 精准裁剪至内容视口，再与原图及 `preview_vsdx.png` 对齐计算指标（防止白边稀释 SSIM/IoU 或误报白洞）；
  - 复用 `compute_visual_metrics()`，对齐 `Plan.md` §6.1 Core/Complex 校准门槛（`white_hole_cells == []`、`overfill_cells == []`、零异常互叠）；
  - `--format both` 同源比对（`preview_vsdx.png` vs 裁剪后的内容视口 `preview_pptx.png`）：要求 **`parity_gauss15_ssim >= 0.85`、`parity_fg_bbox_iou >= 0.94`、`parity_delta_e_median <= 4.0`**、宽高比差 `<= 0.5%`、文本召回差 `<= 2%`。
- **L5 真机 PowerPoint COM 可编辑性验收（临时副本写回测）**：
  - `semantic_native`：平移节点验证 `<p:cxnSp>` 粘附随动（`editability_first` 下随动率 `>= 85%`）；改 `Fill.ForeColor.RGB = 0x8000FF`（BGR 品红）导出图新增 `> 500 px` 品红像素；改 `TextFrame2.TextRange.Text` 另存重开保留且样式不丢；
  - `traced_vector`：复合镂空图形为单 `Shape`，平移后外环与内孔同步移动且不破孔；
  - `office_aux_vector`：放大 300% 导出边缘锐利无锯齿，可独立移动/缩放。
- **PPTX 9 个黄金夹具（`test_pptx_com_golden.py`）+ 5 类故障注入（`test_pptx_fault_injection.py`）**：
  - 复用 `tests/fixtures/golden_01..09*.json` 同源验证：① 复合镂空、② 三次贝塞尔精度、③ 双 Profile `<p:cxnSp>` 粘附+改品红、④ 富文本/上下标/删除线/旋转/改字往返、⑤ 圆角+`pattFill` 斜线+阴影、⑥ 1000 图元打开+导出 `< 15s`、⑦ 退化/开放路径 `noFill`、⑧ 防主题变蓝（`ΔE < 2.0`）+ 半透明叠加、⑨ 原生 `<a14:m>` OMML 公式 / 共享 EMF 300% 缩放无锯齿；
  - 5 类 PPTX 故障注入（检出率目标 **100%**）：白板遮挡（`STATIC_WHITEBOARD_RISK` + 自动 Patch 移除）、漏字（`text_recall < 0.98` + `< 5s` `--text-only-rebuild`）、位图偷渡（`ppt/media/*.png` & `<p:pic>` 双拦截）、坐标越界（`oob_area_ratio > 2%`）、断线（`normalize_ir` & `<a:endCxn id="99999"/>` `BROKEN_CONNECTOR` 双拦截）。

---

## 7. 分阶段开发路线图与量化准入门槛（M0–M6）

> **M0–M4（Visio `.vsdx` 全量基线）已完成**：`doctor.py` 全绿，`pytest tests -v --timeout=60` **53/53 全部通过（0 残留 Office 进程）**。

### M0：插件骨架、全依赖底座、Office16 模板与 9 黄金夹具（已完成 · 22/22 通过）
- **核心任务**：
  1. 搭建 `plugins/visio-reconstruct/` 目录骨架、`setup.ps1`、`install.py`、`doctor.py` 与 `requirements.txt`；安装 `pytest`, `pytest-timeout`, `rapidocr-onnxruntime`, `vtracer` 并运行 `doctor.py` 全绿；
  2. 用本机 Visio Office16 COM 导出干净种子 `resources/base_template.vsdx`，实测反解 `NURBSTo` 与 `ConFixedCode=1/2` 权威 XML；
  3. 搭建 `normalize_ir.py`、`ir_to_vsdx.py`（核心子集，支持双 Profile）、`office_aux_bridge.py`（最小 OMML 公式桥）、`render_vsdx_preview.py`、`verify_vsdx.py` 与 PID 绑定无泄露 `conftest.py`；
  4. 跑通 **M0 9 个黄金合成夹具**：
     - ① 复合路径镂空（同心环 + 洞中岛 + 渐变镂空）
     - ② `NURBSTo` 三次贝塞尔曲线精度
     - ③ 1D 正交连接线（`Angle=0` + Static Glue + `ConFixedCode=1/2` 双档 + 箭头 + 虚线）
     - ④ 富文本（上下标 `Pos=1/2` + 删除线 `Strikethru=1` + 中英混排 + 90°/斜角旋转）
     - ⑤ 原生圆角矩形 + 闭合曲线 `FillPattern` 斜线填充 + 阴影
     - ⑥ 千级图元无弹窗性能（打开 + 导出 `< 15s`）
     - ⑦ 退化与极值几何守卫（0 宽/0 高线段、`<1pt` 短线、开放路径 `NoFill=1`）
     - ⑧ Theme Ghosting 与半透明多层叠加守卫（指定采样点 $\Delta E < 2.0$）
     - ⑨ **Word/PPT 矢量公式辅助桥夹具**（OMML 公式经 PPT 矢量导出导入 Visio，验证 300% 缩放无锯齿、零位图、白名单标记合法、零 Office 进程泄露）
- **Exit Criteria**：`doctor.py` 全绿；L1 全绿；9/9 黄金夹具 100% 通过 L2 + L3（零修复弹窗）+ L5；零孤儿 `VISIO.EXE / WINWORD.EXE / POWERPNT.EXE` 残留。

### M1：Smoke 3 图端到端贯通与 OCR 锚点上线（已完成 · 29/29 通过）
- **核心任务**：实现 `probe_image.py`、`extract_anchors.py`（`rapidocr-onnxruntime` + `skimage`）、`measure_primitives.py`、9 类原生图元、`table_grid` 编组、`merge_master_svg.py` 与 `SKILL.md` v1；打通 Smoke 3 图（`fig_arch_02`, `fig_04`, `fig_arch_03`）。
- **Exit Criteria**：3/3 通过 L2 + L3 + L5；L4 全部达 Core 档（SSIM $\ge 0.88$，Edge F1 $\ge 0.84$，文字召回 $\ge 98\%$）；白洞格 $= 0$。

### M2：Core 4 图与高密度正交/斜线路由达标（已完成 · 35/35 通过）
- **核心任务**：攻克大号 Chevron 底板 Z-order（`fig_arch_01`）、高密度正交线束（`Snipaste_16-45-14`）、UML 斜向标注（`Snipaste_16-44-50`）与 `hybrid` 局部 ROI 首秀（`fig_06`），双 Profile 切换实测验证。
- **Exit Criteria**：Smoke 3 + Core 4 共 7/7 通过 L2 + L3 + L5；`editability_first` 下 1D Glue 随动率 $\ge 85\%$；`fidelity_first` 下 7 张均值 SSIM $\ge 0.88$、Edge F1 $\ge 0.83$、异常文本互叠 $= 0$。

### M3：Complex 全量 16 图 + 全品类插画（`vtracer` & 公式桥）攻坚（已完成 · 47/47 通过）
- **核心任务**：完善 `remove_text_local.py`、`vectorize.py`（`local_vtracer` + `local_skimage_contours` + `direct_svg` + 可选 `xiaomiao_api` 插件接口）与 `office_aux_bridge.py` 生产化；攻克 Tier 3 全部 9 张图（含第 16 张超密集演化时间线图 `Snipaste_2026-12-28_16-54-46.png` 与 `fig_07` 弯曲斜线走廊），并跑通 2 次强制 `--mode trace` 及生物/3D 渐变样例回归。
- **Exit Criteria**：16/16 全过 L2 + L3 + L5；Complex 9 张全达 Complex 档（SSIM $\ge 0.80$，Edge F1 $\ge 0.74$，文字相似度 $\ge 0.96$）；单页打开+导出 $< 15\text{s}$；复合路径与 Hatch 零退化。

### M4：Agent 自检闭环、故障注入与双平台打包发布（已完成 · 53/53 通过）
- **核心任务**：实现 `apply_ir_patch.py`、`--text-only-rebuild` `< 5s` 热修、三联诊断图 `qa_diff_panel.png`、`test_fault_injection.py` 与渐进式 `SKILL.md` / `references/` 定稿；实测 `setup.ps1` 与 `install.py` 在 Antigravity 和 Codex 下的自动发现与调用。
- **Exit Criteria**：5 类人工故障注入（白板遮挡、漏字、位图偷渡、坐标越界、断线）**检出率 100%**；文本/Z-order 故障自动修复成功率 $\ge 80\%$；全量 16 图无人值守回归一键全绿，无任何 Office 进程泄露。

### M5：PPTX 种子模板、核心编译器、L1–L5 验证底座与 9 黄金夹具（v3.0 新增 · 预计 2 天）
- **核心任务**：
  1. 微调 `normalize_ir.py` 向后兼容保留完整多色标 `stops` 与精确径向中心 `(cx, cy)`（Visio 裁剪结果写入 `visio_stops`/`visio_dir`）；
  2. 实现 `export_pptx_seed.py` 导出本机 Office16 干净 `resources/base_template.pptx`（附 SHA256）；
  3. 实现 `ir_to_pptx.py`（纯 `lxml` + `zipfile`，支持 `--profile fidelity_first|editability_first`、`--slide-preset auto_standard|match_image|16x9|a4_portrait|4x3`、`--native-ppt-table` 与 `--text-only-rebuild` `< 5s` 热修）及原生 `<a14:m>` OMML 公式嵌入 / 白名单 EMF 兜底；
  4. 实现 `render_pptx_preview.py`（PID 隔离 `powerpoint_app_session` + `WithWindow=0` + 精确像素 `Slide.Export`）与 `verify_pptx.py`（L2 静态门禁 + 零位图偷渡/白名单 + L4 指标 + 跨格式 parity）；在 `tests/conftest.py` 新增 `ppt_session` fixture；
  5. 编写 `tests/test_unit_pptx.py` 与 `tests/test_pptx_com_golden.py`（复用现有 9 个黄金夹具 IR）。
- **Exit Criteria**：PPTX L1 全绿；9/9 PPTX 黄金夹具 100% 通过 L2 + L3（零修复弹窗、零焦点抢占）+ L5；`office_zero_leak_guard` 验证零 `POWERPNT.EXE / VISIO.EXE / WINWORD.EXE` 残留；既有 Visio 53/53 测试零回归。

### M6：全量 16+2 图 PPTX 基准、跨格式一致性、5 类故障注入与 v3.0 交付（v3.0 新增 · 预计 2 天）
- **核心任务**：
  1. 新增 `tests/test_pptx_benchmark.py`，将全部 16 张分层基准图 + 2 张实时 `vtracer` Trace 图（`17-15-10`, `17-18-34`）跑通 PPTX 编译与 `--format both` 跨格式一致性校验；
  2. 新增 `tests/test_pptx_fault_injection.py`，覆盖全部 5 类 PPTX 故障注入与自动修复 / `< 5s` 文本热修；
  3. 更新 `SKILL.md`（扩展 `.pptx`/`--format` 触发与 5 步进度）、新增 `references/pptx-mapping-rules.md`、更新 `plugin.json`/`openai.yaml`（`VisioForge · VSDX & PPTX`）、`doctor.py`（增加 PowerPoint COM 导出体检）与工作区 `install.py --force` 部署。
- **Exit Criteria**：16/16 + 2/2 全部通过 PPTX L2 + L3 + L4（Core/Complex 校准门槛）+ L5；18/18 跨格式一致性达标（`parity_gauss15_ssim >= 0.85`、`parity_fg_bbox_iou >= 0.94`、`parity_delta_e_median <= 4.0`）；5/5 PPTX 故障注入检出率 100%；双平台安装与全量回归一键全绿，零 Office 进程泄露。

---

## 8. 关键风险与兜底预案

| 风险点 | 潜在后果 | 预防与兜底机制 |
| --- | --- | --- |
| **Word/PPT COM 辅助桥引发剪贴板干扰或弹窗卡死** | 破坏用户剪贴板或后台进程挂起 | 首选 `Shape.Export(EMF/SVG)` + Visio `Page.Import`（零剪贴板触碰）；所有 Office 实例独立 PID 隔离 + `AlertResponse=7` + 30s 超时精准清理 |
| **超密集斜排文字（`16-54-46`）OCR 漏检或角度不准** | 80+ 标签漏字或旋转错位 | `rapidocr-onnxruntime` 预提取四点多边形算精确角度 + Agent 多模态全图复核补漏 + `< 5s` 文本热修闭环 |
| **Office16 `NURBSTo` 节点向量差异** | Visio 打开弹窗修复或曲线畸变 | M0 用本机 Visio COM 实绘反解锁定权威 XML；保留 `PolylineTo`（$\le 0.15\text{pt}$）降级开关 |
| **生物/3D 复杂图 `vtracer` 产生过多碎路径** | Visio/PPT 打开缓慢或卡顿 | 设 `filter_speckle`、路径简化容差与单页路径上限；提供可选 `xiaomiao_api` 高保真升级 |
| **Visio 字体度量差异与主题幽灵改色** | 单行标签换行溢出、白色底变蓝底 | 清零文本框边距 + `fonttools` 真实测宽 `+6%~10%` 裕量 + `LineStyle/FillStyle/TextStyle="0"` 屏蔽主题 |
| **PowerPoint DrawingML XSD 元素顺序严格校验**（v3.0） | `<p:spPr>`/`<a:ln>` 标签倒置直接触发“发现内容问题/需要修复”弹窗 | 严格按 `xfrm → prstGeom/custGeom → fill → ln → effectLst` 与 `fill → prstDash → join → headEnd → tailEnd` 构建，并由 M5 真机 COM 打开验证零弹窗 |
| **PowerPoint 负值 `<a:ext>` 与异构连接点索引**（v3.0） | 反向连接线损坏文件；椭圆连线粘到 45° 角落 | `<a:ext cx, cy>` 强制 `>= 0` 并配 `flipH="1"`/`flipV="1"`；连接点查表区分 `rect/roundRect (0/1/2/3)` 与 **`ellipse (0/2/4/6)`** |
| **PowerPoint COM 禁止 `app.Visible=False`**（v3.0） | 直接设 `Visible=False` 抛 COM 异常 | 保持默认并强制用 `Presentations.Open(path, ReadOnly=-1, Untitled=0, WithWindow=0)` + `DisplayAlerts=1`，通过 `Slide.Export` 无头导出 |
| **PPTX `<a:ea>` 字体缺失与三套单位混用**（v3.0） | 中英混排回退字体撑破文本框；字号/角度/透明反转错误 | 同时显式写入 `<a:latin>`、`<a:ea>`、`<a:cs>`；严格封装 `sz`（1/100 pt）、`w`（EMU=`pt*12700`）、`rot`/`ang`（1/60000°）、`alpha`（不透明度 `0..100000`，与 Visio `Trans` 相反） |
| **PPTX `<p:spTree>` ID 冲突与白板/位图偷渡**（v3.0） | 重复 `cNvPr id` 或占用保留 `id="1"` 导致修复弹窗 | `<p:nvGrpSpPr>` 保留 `id="1"`，全页形状/编组子元素 `id` 从 `2` 起单调递增唯一；L2 严禁未授权 `ppt/media/*.png|jpg|bmp` 与 `<p:pic>` |
| **标准幻灯片留白导致 L4 指标失真**（v3.1） | `auto_standard`（16:9 / A4 竖版）四周安全留白稀释 SSIM/IoU 或与 `preview_vsdx.png` 错位 | `ir_to_pptx.py` 在 `docProps/custom.xml` 精确写入 `ContentX/Y/W/H_EMU`；L2 校验内容视口纵横比，L4 与跨格式 Parity 先按视口裁剪再打分 |
