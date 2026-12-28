# `visio-reconstruct` Plugin & Skill 构建与验证完整计划（Plan.md · v2.0）

> **目标**：借鉴 `cell_su7` 的插件工程架构与防回归纪律，构建一个面向 **Microsoft Visio (`.vsdx`)** 的**全品类通用**、**本地免费优先**、**支持 Antigravity 与 Codex 双平台**的完整插件包（`plugins/visio-reconstruct/`）。用户提供 `PNG / JPG / WebP` 任意科研图表（架构图、流程图、机制曲线图、高密度演化时间线图、生物医学插画、3D 渐变图等），优先由**当前 Agent 主导绘制与校验**，输出与原图高度一致的 `.vsdx` 文件与干净交付包。
>
> 本文档经三方专项子代理两轮评审，并通过 `/grill-me` 逐项核对定稿（v2.0）。

---

## 1. 核心产品定位与关键拍板（`/grill-me` 共识摘要）

| 决策维度 | 最终拍板方案 |
| --- | --- |
| **目标覆盖范围** | **全品类通用**：覆盖架构/流程图、算法机制/曲线/公式图、高密度演化时间线图（16-54-46 类），以及生物医学插画、3D 渐变与复杂图标 |
| **绘制主体与跨 Agent 兼容** | **优先调用当前多模态 Agent（Codex / Antigravity）直接主导绘制与视觉复核**；Python 脚本负责 OCR/CV 精确坐标锚点辅助、确定性 `.vsdx` 编译与自动化验证 |
| **矢量化与成本策略** | **本地免费 + 可选外部 API 双轨并重**：结构化图默认本地 `semantic` / `hybrid`（0 费用）；生物/3D 复杂插画默认走本地开源 **`vtracer`** 免费追踪，同时内置可选 **小描 API 适配器**（默认关闭，按需授权启用） |
| **精度辅助机制** | 引入轻量纯 CPU 本地 OCR（**`rapidocr-onnxruntime`**）+ `scikit-image` 边缘/色板量测，为 Agent 预提取密集/斜排文字的精确像素坐标与色值，攻克 80+ 文本块的超密集图 |
| **双质量档位（用户可选）** | ① **`fidelity_first`（默认首选，视觉 1:1 复刻优先）**：追求最高像素对齐与 SSIM，密集连线锁折点/可退化为自由折线，复杂公式与超紧字体区可走矢量路径或 Word/PPT 矢量辅助导入防漂移；<br>② **`editability_first`（可选，可编辑性绝对优先）**：全部文字与公式强保原生 Visio 文本框，全部连线开启拖拽自动正交重路由，接受轻微排版偏差 |
| **Office 跨应用矢量辅助桥** | 本机已确认安装 **Word / PowerPoint / Visio 全套 Office16 COM**。对 Visio 原生不支持的元素（如 Word OMML 复杂公式、PPT 偏心径向渐变/3D 效果），通过 **`office_aux_bridge.py`** 经 Word/PPT 导出高清可缩放矢量（优先 `Shape.Export` 为 EMF/SVG + Visio `Page.Import` 免污染剪贴板，辅以受保护剪贴板 `PasteSpecial` 兜底） |
| **打包与分发形态** | 仿 `cell_su7` 做成完整开源可分发插件包：`plugins/visio-reconstruct/` + `setup.ps1` + `install.py` + `doctor.py`，同时兼容 Antigravity（`.agents/skills/` / `~/.gemini/config/skills/`）与 Codex（`.codex-plugin/plugin.json` + `agents/openai.yaml`） |
| **运行交互与交付包** | **全程安静无头运行**（`Visio.InvisibleApp`，不抢桌面焦点）；独立任务目录交付 `final.vsdx` + Visio 实机导出图 `preview.png` + `text-manifest.json`（保留 `diagram-ir.json` 与 `master.svg` 供二次微调）；支持可选参数 `--open-visio` 完成后前台打开预览 |

---

## 2. 本机环境与依赖基线（已核查）

| 检查项 | 本机现状 | M0 处理策略 |
| --- | --- | --- |
| **Microsoft Office COM** | **Word + PowerPoint + Visio Office16 全部已安装** (`VISIO.EXE`, `Word.Application`, `PowerPoint.Application`) | Visio COM 用于导出种子模板、静默校验与渲染；Word/PPT COM 用于 `office_aux_bridge.py` 复杂公式与特殊矢量效果辅助 |
| **Python 运行时** | `E:\anaconda3\python.exe` (Python 3.10.9) | 已预装 `pywin32`, `lxml`, `Pillow`, `numpy`, `fonttools`, `scikit-image`, `scipy`, `matplotlib`, `torch` |
| **M0 必需安装依赖** | 4 个纯本地免费轮子 | `pip install pytest pytest-timeout rapidocr-onnxruntime vtracer`（`opencv-python` 保持非必需，图像量测/去字默认基于已装 `scikit-image + scipy + Pillow`） |
| **本地实测数据集** | `Pictures/` 下共 **16 张**真实科研图（含最新演化时间线图 `Snipaste_2026-12-28_16-54-46.png`） | 全部纳入 Tier 1–3 分层基准测试集，另加生物/3D 复杂插画回归样例验证 `vtracer` 与可选外部适配器 |

---

## 3. 架构设计：借鉴 `cell_su7` 与面向 Visio 的全面升级

### 3.1 对 `cell_su7` 的继承与舍弃边界

| 类别 | 具体机制 | 决策与理由 |
| --- | --- | --- |
| **必须继承的工程防线** | ① 完整插件包形态（`plugins/` + `setup.ps1` + `doctor.py` + `.codex-plugin`）<br>② 文字清单与源坐标系锚定（`source_canvas` + `source_bbox`）<br>③ 复合路径镂空单形状保护（防白色镂空变实心“白板”）<br>④ 严格“从后往前（back-to-front）”层级与安全去重规则<br>⑤ 旋转文本基线枢轴反算<br>⑥ 零位图偷渡门禁（严禁拿原图 PNG/Bitmap 冒充矢量）<br>⑦ 非法渐变显式报错与极简 5 步用户进度反馈纪律 | 全部是 `cell_su7` 实战沉淀的防回归资产，完整移植为 Visio 版确定性脚本与 `pytest` 门禁 |
| **必须舍弃的历史包袱** | ① 强绑定付费外部 API（禁止本地生成）与强制外部图像模型去字<br>② `prepare_geometry_cache.py` 强行将所有 `rect`/`line`/`circle` 压平为贝塞尔且禁 `tspan`/虚线/箭头<br>③ PowerShell 主编排、12 光标实时录屏动画与动漫视频生成 | 全品类 Visio 重建需要原生形状、自由曲线、Word/PPT 矢量辅助与本地免费闭环，统一纯 Python + 轻入口脚本更稳定易分发 |

### 3.2 核心流水线：Agent 主导 + 精度锚点辅助 + 双轨 Hybrid IR

```text
原图 (PNG/JPG/WebP)
  │
  ├─► [Stage 1: 侦察与锚点预提取 (Python 辅助)]
  │    probe_image.py (尺寸/色板/结构特征) + extract_anchors.py (rapidocr-onnxruntime 精确文字框/旋转角 + skimage 边框/圆候选)
  │
  ├─► [Stage 2: Agent 主导建模与路由决策 (Codex / Antigravity)]
  │    选择 Profile: fidelity_first (默认) | editability_first
  │    选择 Route:   semantic (结构/演化图) | hybrid (机制/曲线/公式图) | trace (生物/3D 插画)
  │    ├─ Track A (语义建模): Agent 结合锚点草稿输出结构化 diagram-ir.json + 纠偏后的 text-manifest.json (v2.0)
  │    │                      -> measure_primitives.py (skimage 像素边缘吸附、精确 Hex 取色、折点量测)
  │    ├─ Track B (自由矢量): 针对曲线 ROI 或生物/3D 整图 -> remove_text_local.py (或图像编辑模型)
  │    │                      -> vectorize.py (local_vtracer / local_skimage_contours / direct_svg / 可选 xiaomiao_api)
  │    └─ Track C (Office 辅助桥·按需): 遇复杂 OMML 公式 / 偏心径向渐变 / 3D 效果
  │                           -> office_aux_bridge.py (Word/PPT COM -> EMF/SVG 矢量 -> 标记 office_aux_vector)
  │
  ├─► [Stage 3: 确定性规范化与编译]
  │    normalize_ir.py (绕向归一化、渐变色标<=10、6位小数清洗、字体预检、去重)
  │    ├─► merge_master_svg.py -> master.svg (参考备份/跨平台预览)
  │    └─► ir_to_vsdx.py (基于 resources/base_template.vsdx + 按需合入 Track C 矢量) -> final.vsdx
  │
  └─► [Stage 4: 静默真机验证与 Agent 自检闭环 (上限 2 轮)]
       verify_vsdx.py (L2 静态门禁 -> L3 Visio COM 静默导出 preview.png -> L4 定量打分 + qa_diff_panel.png)
       -> Agent 审图生成最小 JSON Patch (文字偏差走 --text-only-rebuild <5s 热修) -> 交付干净结果目录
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

### 4.5 DfT 可测试性元数据契约（`<Section N="User">`）
- **PageSheet 级**：`User.SourceWidthPx`, `User.SourceHeightPx`, `User.ScalePxPerInch`, `User.TextManifestSha256`, `User.QA_RouteMode`, `User.QA_Profile`
- **Shape 级**：`User.QA_SourceId`, `User.QA_Role`, `User.QA_Origin`（`semantic_native | roi_freeform | traced_vector | office_aux_vector`）, `User.QA_ZIndex`（可选 `User.LaTeX`）

---

## 5. 插件包目录结构（仿 `cell_su7` · 双 Agent 通用）

```text
e:\VScode_Program\Visio-skill\
├── Plan.md                                     # 本构建与验证计划
├── setup.ps1                                   # Windows 一键初始化：安装 Python 依赖、校验 base_template、调用 install.py 与 doctor.py
├── install.py                                  # 跨 Agent 安装器：同步/链接到 Antigravity (.agents/skills 或 ~/.gemini/config/skills) 与 Codex skills 目录
├── doctor.py                                   # 环境体检工具：检测 Visio/PPT/Word COM、Python 依赖、rapidocr、vtracer、pytest 与常用字体
├── requirements.txt                            # 依赖清单（核心 + rapidocr-onnxruntime + vtracer + pytest + pytest-timeout）
├── plugins/
│   └── visio-reconstruct/
│       ├── .codex-plugin/
│       │   └── plugin.json                     # Codex 插件元数据清单
│       └── skills/
│           └── visio-reconstruct/
│               ├── SKILL.md                    # <180 行精简主入口（Antigravity & Codex 通用：触发词、Profile 选择、路由树、5 步进度、自检闸门）
│               ├── agents/
│               │   └── openai.yaml             # Codex Agent 元数据配置
│               ├── resources/
│               │   └── base_template.vsdx      # M0 本机 Visio Office16 导出干净种子模板（附 SHA256）
│               ├── references/
│               │   ├── diagram-ir-schema.md    # Hybrid IR v1.0 + aux_vector 规范
│               │   ├── text-manifest-v2.md     # 富文本/上下标/删除线/斜排标注/OCR 锚点规范
│               │   ├── visio-mapping-rules.md  # ShapeSheet / 1D Connector / NURBSTo / FillPattern 映射细则
│               │   ├── office-aux-bridge.md    # Word/PPT -> Visio 公式与特殊矢量辅助桥接规范
│               │   ├── vectorizer-backends.md  # vtracer / skimage / direct_svg / 可选 xiaomiao_api 指南
│               │   └── qa-visual-repair.md     # 三联差异拼图解读与 JSON Patch 修复协议
│               └── scripts/
│                   ├── probe_image.py          # 预分析：分辨率、主色板、结构特征、推荐路由
│                   ├── extract_anchors.py      # rapidocr-onnxruntime + skimage 预提取文字精确坐标/角度与图形候选供 Agent 参考
│                   ├── measure_primitives.py   # skimage 辅助校准：bbox 边缘吸附、精确 Hex 取色、折点量测
│                   ├── remove_text_local.py    # 本地去字：Otsu 字形掩码 + 边缘中位数 / biharmonic 修补
│                   ├── vectorize.py            # VectorizerAdapter 调度入口（4 种适配器）
│                   ├── office_aux_bridge.py    # Word/PPT -> Visio 高清矢量公式与特殊效果桥接（PID 隔离）
│                   ├── normalize_ir.py         # 独立预处理：绕向归一化、色标<=10、6位小数清洗、去重、字体检查
│                   ├── merge_master_svg.py     # IR + Text Manifest v2 -> master.svg
│                   ├── ir_to_vsdx.py           # 原生 .vsdx 编译器（支持 --profile 与 --text-only-rebuild <5s 热修）
│                   ├── render_vsdx_preview.py  # 静默导出预览图：Visio COM (PID 隔离) -> soffice -> SVG fallback
│                   ├── verify_vsdx.py          # 一键验证入口：L2 静态门禁 + L3 COM 导出 + L4 打分 + 拼图
│                   └── apply_ir_patch.py       # 应用 RFC 6902 JSON Patch 增量修补 IR/Manifest
└── tests/
    ├── conftest.py                             # session 级 PID 绑定 Visio/PPT/Word COM 夹具（防进程泄露）
    ├── fixtures/                               # M0 9 个黄金合成夹具（含 Word/PPT 矢量公式夹具与生物渐变夹具）
    ├── test_unit_geometry.py                   # L1：坐标/NURBS/绕向/富文本/精度单测
    ├── test_vsdx_static_gate.py                # L2：OPC/Schema/零位图偷渡/辅助矢量白名单/白板预警/文本召回
    ├── test_visio_com_golden.py                # L3+L5：M0 9 黄金夹具真机打开、导出与可编辑性写回测
    ├── test_pictures_benchmark.py              # L2–L5：Pictures/ 16 张真图分层回归与指标打分
    └── test_fault_injection.py                 # M4：5 类故障注入检出与自动修复验证
```

**交付目录结构（每次任务独立目录，默认静默无头生成）**：
```text
output/visio_job_N/
├── final.vsdx               # 最终交付的可编辑 Visio 文件（可选 --open-visio 完成后打开）
├── preview.png              # 本机 Visio 实机导出对比预览图
├── text-manifest.json       # 最终文字清单（含源坐标，便于二次核对/热修）
├── diagram-ir.json          # 最终混合 IR（支持后续局部微调重编）
├── master.svg               # 跨平台参考矢量备份
└── qa_report.json           # 验证报告（默认不向用户刷屏，按需查阅）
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
每次生成 `.vsdx` 后，Skill 强制调用 `verify_vsdx.py`：
1. L2 秒级硬门禁（不通过直接阻断，不启 Visio）；
2. L3+L4 静默真机导出与打分，生成 `qa_report.json`（含 Top-5 超差坐标与 `User.QA_SourceId`）和三联诊断拼图 `qa_diff_panel.png`；
3. Agent 复核并执行最多 2 轮最小 JSON Patch 修复（纯文字偏移走 `--text-only-rebuild` `< 5s` 热修）；2 轮后仍未达标则绝不伪造通过或偷贴位图，透明交付并列出残余微调建议。

---

## 7. 分阶段开发路线图与量化准入门槛（M0–M4）

### M0：插件骨架、全依赖底座、Office16 模板与 9 黄金夹具（预计 1–2 天）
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

### M1：Smoke 3 图端到端贯通与 OCR 锚点上线（预计 2–3 天）
- **核心任务**：实现 `probe_image.py`、`extract_anchors.py`（`rapidocr-onnxruntime` + `skimage`）、`measure_primitives.py`、9 类原生图元、`table_grid` 编组、`merge_master_svg.py` 与 `SKILL.md` v1；打通 Smoke 3 图（`fig_arch_02`, `fig_04`, `fig_arch_03`）。
- **Exit Criteria**：3/3 通过 L2 + L3 + L5；L4 全部达 Core 档（SSIM $\ge 0.88$，Edge F1 $\ge 0.84$，文字召回 $\ge 98\%$）；白洞格 $= 0$。

### M2：Core 4 图与高密度正交/斜线路由达标（预计 2–3 天）
- **核心任务**：攻克大号 Chevron 底板 Z-order（`fig_arch_01`）、高密度正交线束（`Snipaste_16-45-14`）、UML 斜向标注（`Snipaste_16-44-50`）与 `hybrid` 局部 ROI 首秀（`fig_06`），双 Profile 切换实测验证。
- **Exit Criteria**：Smoke 3 + Core 4 共 7/7 通过 L2 + L3 + L5；`editability_first` 下 1D Glue 随动率 $\ge 85\%$；`fidelity_first` 下 7 张均值 SSIM $\ge 0.88$、Edge F1 $\ge 0.83$、异常文本互叠 $= 0$。

### M3：Complex 全量 16 图 + 全品类插画（`vtracer` & 公式桥）攻坚（预计 3–4 天）
- **核心任务**：完善 `remove_text_local.py`、`vectorize.py`（`local_vtracer` + `local_skimage_contours` + `direct_svg` + 可选 `xiaomiao_api` 插件接口）与 `office_aux_bridge.py` 生产化；攻克 Tier 3 全部 9 张图（含第 16 张超密集演化时间线图 `Snipaste_2026-12-28_16-54-46.png` 与 `fig_07` 弯曲斜线走廊），并跑通 2 次强制 `--mode trace` 及生物/3D 渐变样例回归。
- **Exit Criteria**：16/16 全过 L2 + L3 + L5；Complex 9 张全达 Complex 档（SSIM $\ge 0.80$，Edge F1 $\ge 0.74$，文字相似度 $\ge 0.96$）；单页打开+导出 $< 15\text{s}$；复合路径与 Hatch 零退化。

### M4：Agent 自检闭环、故障注入与双平台打包发布（预计 1–2 天）
- **核心任务**：实现 `apply_ir_patch.py`、`--text-only-rebuild` `< 5s` 热修、三联诊断图 `qa_diff_panel.png`、`test_fault_injection.py` 与渐进式 `SKILL.md` / `references/` 定稿；实测 `setup.ps1` 与 `install.py` 在 Antigravity 和 Codex 下的自动发现与调用。
- **Exit Criteria**：5 类人工故障注入（白板遮挡、漏字、位图偷渡、坐标越界、断线）**检出率 100%**；文本/Z-order 故障自动修复成功率 $\ge 80\%$；全量 16 图无人值守回归一键全绿，无任何 Office 进程泄露。

---

## 8. 关键风险与兜底预案

| 风险点 | 潜在后果 | 预防与兜底机制 |
| --- | --- | --- |
| **Word/PPT COM 辅助桥引发剪贴板干扰或弹窗卡死** | 破坏用户剪贴板或后台进程挂起 | 首选 `Shape.Export(EMF/SVG)` + Visio `Page.Import`（零剪贴板触碰）；所有 Office 实例独立 PID 隔离 + `AlertResponse=7` + 30s 超时精准清理 |
| **超密集斜排文字（`16-54-46`）OCR 漏检或角度不准** | 80+ 标签漏字或旋转错位 | `rapidocr-onnxruntime` 预提取四点多边形算精确角度 + Agent 多模态全图复核补漏 + `< 5s` 文本热修闭环 |
| **Office16 `NURBSTo` 节点向量差异** | Visio 打开弹窗修复或曲线畸变 | M0 用本机 Visio COM 实绘反解锁定权威 XML；保留 `PolylineTo`（$\le 0.15\text{pt}$）降级开关 |
| **生物/3D 复杂图 `vtracer` 产生过多碎路径** | Visio 打开缓慢或卡顿 | 设 `filter_speckle`、路径简化容差与单页路径上限；提供可选 `xiaomiao_api` 高保真升级与 PPT 辅助矢量兜底 |
| **Visio 字体度量差异与主题幽灵改色** | 单行标签换行溢出、白色底变蓝底 | 清零文本框边距 + `fonttools` 真实测宽 `+6%~10%` 裕量 + `LineStyle/FillStyle/TextStyle="0"` 屏蔽主题 |
