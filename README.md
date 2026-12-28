# image-to-visio-ppt-skill

**VisioForge (`visio-forge`)** — Local-first, Agent-led **image to editable Microsoft Visio (`.vsdx`) & PowerPoint (`.pptx`)** reconstruction skill for **Antigravity** and **Codex**.

Repository: [https://github.com/t12131219/image-to-visio-ppt-skill](https://github.com/t12131219/image-to-visio-ppt-skill)

基于**单一共享 IR（`diagram-ir.json` v1.0 + `text-manifest.json` v2.0）**，将科研机制图、系统架构图、流程图、高密度正交线束图、UML 时序图、演化时间线与插画截图（PNG / JPG / WebP）直接重建为**纯矢量、零位图偷渡、真机 Office COM 验证通过**的可编辑 `.vsdx` 与/或 `.pptx` 文件（支持 `--format vsdx | pptx | both`）。

## Core Features

- **Dual Output Formats (Single Shared IR)**
  - **Microsoft Visio (`.vsdx`)**：基于干净种子 `resources/base_template.vsdx` 的 OOXML 编译器（`ir_to_vsdx.py`），屏蔽 Theme Ghosting（`LineStyle/FillStyle/TextStyle="0"`、`QuickStyle*Matrix="0"`），支持复合路径镂空（`NoFill=0`）、`NURBSTo` 三次贝塞尔曲线（带 `PolylineTo` 降级）、`FillPattern` 对角斜线、`<=10` stop `FillGradient`、阴影、富文本上下标与删除线、旋转外包框锚点限位（避免文本框越界触发导出微缩）、图形与 1D 连接线按 `z_index` 统一混排及 Static Glue。
  - **Microsoft PowerPoint (`.pptx`)**：纯 `lxml` + `zipfile` 零 `python-pptx` 的 DrawingML OOXML 编译器（`ir_to_pptx.py`），基于干净种子 `resources/base_template.pptx`，支持幻灯片预设 `--slide-preset auto_standard | match_image | 16x9 | a4_portrait | 4x3`（默认横图 `16:9`、竖图 `A4` 竖版并保留 `0.3 in` 安全边距）、原生 `<p:grpSp>` 表格或 `--native-ppt-table` `<a:tbl>` 数据表、完整多停靠点渐变、`<a:custGeom>` 复合镂空与四向花括号、原生可编辑 OMML 公式（`<a14:m><m:oMathPara>`，由 Word `BuildUp()` 提取，带 EMF 兜底）及 `<p:cxnSp>` 粘附连接线。
- **Dual-Layer Structural Auto-Routing (`probe_image.py` + `SKILL.md`)**
  - 基于图像结构特征（正交边占比 `hv_edge_ratio`、平坦像素率 `flat_pixel_ratio`、边缘背景梯度 `gradient_bg_score`、矩形框计数 `box_region_count` 与局部曲线区域 `hybrid_rois`）精准推荐 `semantic` / `hybrid` / `trace`，输出置信度与原因，避免把架构图/框图误降级为易涂抹的纯 `trace`；同时在 `SKILL.md` 中约定 Agent 强制优先遵循路由、编译前视觉校对文字并在失真时自动升级模式。
- **Overlapping Partition → Zoomed Inspection → Overlap-Aware Stitch → Zoomed QA**
  - **智能重叠分区 (`partition_diagram.py`)**：在文字框 `≥ 25`、边缘密度 `≥ 0.055`、极端宽高比或存在 `< 16 px` 小字时自动触发。优先沿留白沟槽切分（`structural_gutters`），无明显沟槽时回退 `overlapping_grid`（`15%–18%` 重叠），简图保持 `single_view`。为每个分区输出 LANCZOS 放大图与**不遮挡原图的外置全局像素标尺**，以及全局坐标锚点 JSON。
  - **重叠去重与跨区连线融合 (`stitch_tiles_ir.py`)**：按 `IoU` 与文本相似度合并相邻分区重叠带内的重复图形与文字（优先保留远离裁切边的完整副本并维护 `id_remap`），并自动融合在重叠区相遇的跨分区连接线。
  - **局部放大质检 (`render_zoomed_qa_tiles`)**：复用同一分区清单生成 `Source | Rendered | Diff` 局部放大对比图，按最差 SSIM 排序，配合 `apply_ir_patch.py` 定向修补。
- **Zero-Dep OCR & Border-Safe Inpainting (`extract_anchors.py` / `remove_text_local.py`)**
  - 采用盒内 4-bit 众数桶估计背景色并加对比度保护，避免窄框紧邻粗黑边框导致的**浅色字隐身/取色反转**与抹字黑斑；对低分辨率图（`min(w, h) < 1100`）自动 `2×` Lanczos 上采样 OCR，并基于 TrueType `cap-height`（`0.96` 换算）修正默认字号估算。
  - 纯色框内直接干净平填，仅真渐变区域启用紧边距 `biharmonic` 修补；`vectorize.py` 按图幅自适应调整 `filter_speckle` 保留细线与符号，并按 `estimate_text_width_px` 约束字号防溢出。
- **Two-Stage Text-Scale Calibration (`calibrate_text_scale.py`)**
  - Stage 1（`--stage pre`）：基于本机真实 TrueType 字体度量（`Arial`/`Times New Roman`/`Cambria Math` 等），逐框独立 1:1 拟合原图文字墨迹宽高（等比例缩放同框多 `runs` 与上下标，带 `shape_interior` 防溢出上限）。
  - Stage 2（`--stage audit`）：同时核对 Visio 与 PPTX 渲染预览的真实字高/字宽占比，对偏差超出 `±8%` 的文字做阻尼微调并配合 `< 5s` `--text-only-rebuild` 写回共享 `text-manifest.json`。
- **Dual Quality Profiles**
  - `fidelity_first` *(default)*：1:1 视觉对齐优先。Visio 锁定密集折线航点（`ConFixedCode=2`）并经 `office_aux_bridge.py` 导入矢量公式/特效；PPTX 将 `> 4` 航点线束锁定为 `<a:custGeom>` 折线并优先输出原生 OMML 公式。
  - `editability_first`：可编辑性优先。全部文本与公式保持原生可编辑，Visio 启用动态正交重路由（`ConFixedCode=1`），PPTX 输出带连接点的 `<p:cxnSp>` 粘附连接线。
- **L1–L5 Verification & Self-Repair Loop**
  - **L1**：坐标 / EMU / 绕向 / 渐变 / 旋转连接点 / 花括号四向 / 断线 / 自动路由 / 分区拼接单元测试。
  - **L2**：OPC 完整性、零位图偷渡（`RASTER_SMUGGLING`）、白名单、白板遮挡（`STATIC_WHITEBOARD_RISK`）、越界与 `BROKEN_CONNECTOR` 静态门禁。
  - **L3**：无头 `Visio.InvisibleApp` / `WithWindow=0` PowerPoint 真机打开与导出预览图（PID 隔离绑定，零进程泄露）。
  - **L4**：`ssim`、`gauss15_ssim`、`fg_bbox_iou`、`edge_f1`、`delta_e_median`、`ink_recall`、`white_hole_cells` / `overfill_cells` 网格守卫、三联差异图及分区放大 QA。
  - **L5**：副本编辑移动保存往返测试 + `< 5s` `--text-only-rebuild` 热修闭环（`both` 模式含跨格式一致性检查）。

## Requirements

- Windows 10/11 + **Microsoft Visio** 与/或 **Microsoft PowerPoint**（已实测 Office 16；OMML 公式桥需 Word）
- Python 3.10+（推荐独立 Conda 环境，例如 `E:\anaconda3\envs\Visio\python.exe`）
- 依赖列表见 [requirements.txt](./requirements.txt)（`pywin32`, `lxml`, `Pillow`, `numpy`, `scipy`, `scikit-image`, `fonttools`, `matplotlib`, `rapidocr-onnxruntime`, `vtracer`, `pytest`, `pytest-timeout`）

## Quick Start

### 1. 克隆仓库

```powershell
git clone https://github.com/t12131219/image-to-visio-ppt-skill.git
cd image-to-visio-ppt-skill
```

### 2. 安装依赖、生成种子模板并体检

```powershell
# 自动安装依赖、导出 base_template.vsdx / base_template.pptx（如缺失）并运行 doctor.py
.\setup.ps1 -PythonPath "E:\anaconda3\envs\Visio\python.exe"
```

单独运行环境体检：

```powershell
python doctor.py
```

### 3. 安装 Skill 到 Antigravity / Codex

```powershell
# 安装到当前工作区 (.agents/skills/visio-forge)
python install.py --target antigravity-workspace --force

# 安装到 Antigravity 全局 (~/.gemini/config/skills/visio-forge)
python install.py --target antigravity-global --force

# 安装到 Codex (~/.codex/skills/visio-forge)
python install.py --target codex --force

# 一键安装全部目标
python install.py --target all --force
```

### 4. 在 Agent 中直接使用

安装后上传任意 PNG / JPG / WebP 图像并提出需求即可：

- `根据这个图，生成可编辑 .vsdx 文件`
- `根据这个图，生成可编辑 PPT (.pptx) 文件`
- `根据这个图，生成可编辑 .vsdx 和 PPT 文件`

### 5. 核心脚本 CLI 速查

```powershell
# 预分析图像结构并自动推荐路由 (semantic / hybrid / trace)
python plugins/visio-forge/skills/visio-forge/scripts/probe_image.py --image input.png --output probe.json

# 提取 OCR 锚点（含盒内众数取色、对比度保护与低分图 2x 上采样）
python plugins/visio-forge/skills/visio-forge/scripts/extract_anchors.py --image input.png --output anchors.json

# 复杂图/多联图/长竖图智能重叠分区并生成外置全局坐标标尺放大图
python plugins/visio-forge/skills/visio-forge/scripts/partition_diagram.py --image input.png --output-dir tiles --anchors anchors.json

# 将各分区 IR 与文字清单去重并融合跨区连接线
python plugins/visio-forge/skills/visio-forge/scripts/stitch_tiles_ir.py --manifest tiles/tiles_manifest.json --tile-dir tiles --out-ir diagram-ir.json --out-manifest text-manifest.json

# 两阶段字号比例校准（Stage 1 编译前 TrueType 墨迹 1:1 拟合；Stage 2 双端渲染复核微调）
python plugins/visio-forge/skills/visio-forge/scripts/calibrate_text_scale.py --stage pre --source input.png --manifest text-manifest.json --out-manifest text-manifest.json --report text_scale_pre.json
python plugins/visio-forge/skills/visio-forge/scripts/calibrate_text_scale.py --stage audit --source input.png --vsdx-preview preview_vsdx.png --pptx final.pptx --pptx-preview preview_pptx.png --manifest text-manifest.json --out-manifest text-manifest.json --report text_scale_audit.json

# 自动 trace 模式（仅用于插画/不规则图：局部去字 + vtracer 矢量化 -> IR + text manifest）
python plugins/visio-forge/skills/visio-forge/scripts/vectorize.py --image input.png --anchors anchors.json --backend local_vtracer --build-trace-ir trace_bundle.json

# 编译为 Visio .vsdx（默认 fidelity_first）
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_vsdx.py --ir diagram-ir.json --text-manifest text-manifest.json --ir-cache norm-ir.json --output-vsdx final.vsdx --profile fidelity_first

# 编译为 PowerPoint .pptx（默认 auto_standard + fidelity_first）
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_pptx.py --ir diagram-ir.json --text-manifest text-manifest.json --ir-cache norm-ir.json --output-pptx final.pptx --profile fidelity_first --slide-preset auto_standard

# 仅改文字快速热修 (< 5s)
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_vsdx.py --text-only-rebuild --ir-cache norm-ir.json --text-manifest text-manifest.json --output-vsdx final.vsdx
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_pptx.py --text-only-rebuild --ir-cache norm-ir.json --text-manifest text-manifest.json --output-pptx final.pptx

# Visio：L2 静态门禁 + L3 真机渲染 + L4 三联差异图
python plugins/visio-forge/skills/visio-forge/scripts/verify_vsdx.py --vsdx final.vsdx --source input.png --manifest text-manifest.json --output-dir qa_out

# PowerPoint：先无头 COM 导出预览 PNG，再执行 L2/L4 校验与差异图输出
python plugins/visio-forge/skills/visio-forge/scripts/render_pptx_preview.py --pptx final.pptx --output-png preview_pptx.png
python plugins/visio-forge/skills/visio-forge/scripts/verify_pptx.py --pptx final.pptx --source-image input.png --preview-png preview_pptx.png --text-manifest text-manifest.json --diff-panel qa_diff_pptx.png --report qa_report_pptx.json
```

## Testing

无外部图片依赖的核心测试（开箱即跑）：

```powershell
pytest tests/test_unit_geometry.py tests/test_vsdx_static_gate.py tests/test_visio_com_golden.py tests/test_unit_pptx.py tests/test_pptx_com_golden.py tests/test_partition_stitch.py -v --timeout=60
```

完整端到端回归套件（共 **98 项测试**，覆盖 VSDX Smoke/Core/Complex/实时 `trace`/故障注入、PPTX 单元测试/黄金夹具/故障注入/基准测试、自动路由与取色修复以及分区拼接测试）：

> 出于版权与隐私考虑，`Pictures/` 不随仓库提交。将对应基准原图放入仓库根目录 `Pictures/` 后即可运行全量回归：

```powershell
pytest tests -v --timeout=60
```

已实测通过基准：**`doctor.py` 零错误、`pytest` 98/98 全部通过、21 张 `Pictures/` 图双格式（`.vsdx` + `.pptx`）21/21 `PASS`**（零位图偷渡、`text_recall=1.00`、零白洞/过填、L5 可编辑性通过）。

## Directory Layout

```text
.
├── plugins/
│   └── visio-forge/
│       ├── .codex-plugin/plugin.json
│       └── skills/visio-forge/
│           ├── SKILL.md
│           ├── agents/openai.yaml
│           ├── references/                 # IR v1.0, Text Manifest v2.0 & PPTX mapping rules
│           │   ├── diagram-ir-schema.md
│           │   ├── pptx-mapping-rules.md
│           │   └── text-manifest-v2.md
│           ├── resources/                  # base_template.vsdx & base_template.pptx (+ sha256)
│           └── scripts/                    # 21 scripts: Shared IR/OCR/Partition/Stitch/TextScale + VSDX & PPTX
│               ├── apply_ir_patch.py
│               ├── calibrate_text_scale.py
│               ├── com_utils.py
│               ├── export_pptx_seed.py
│               ├── export_visio_seed.py
│               ├── extract_anchors.py
│               ├── ir_to_pptx.py
│               ├── ir_to_vsdx.py
│               ├── measure_primitives.py
│               ├── merge_master_svg.py
│               ├── normalize_ir.py
│               ├── office_aux_bridge.py
│               ├── partition_diagram.py
│               ├── probe_image.py
│               ├── remove_text_local.py
│               ├── render_pptx_preview.py
│               ├── render_vsdx_preview.py
│               ├── stitch_tiles_ir.py
│               ├── vectorize.py
│               ├── verify_pptx.py
│               └── verify_vsdx.py
├── tests/
│   ├── fixtures/                           # Golden, Smoke, Core, Complex & Real IR fixtures
│   ├── conftest.py
│   ├── test_fault_injection.py
│   ├── test_m1_smoke.py
│   ├── test_m2_core.py
│   ├── test_m3_complex.py
│   ├── test_partition_stitch.py
│   ├── test_pipeline_upgrades.py
│   ├── test_pptx_benchmark.py
│   ├── test_pptx_com_golden.py
│   ├── test_pptx_fault_injection.py
│   ├── test_text_scale_calibration.py
│   ├── test_unit_geometry.py
│   ├── test_unit_pptx.py
│   ├── test_visio_com_golden.py
│   └── test_vsdx_static_gate.py
├── doctor.py
├── install.py
├── setup.ps1
├── requirements.txt
├── Plan.md
├── LICENSE
└── README.md
```

## License

[MIT](./LICENSE)
