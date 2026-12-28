# VisioForge (`visio-forge`)

**Local-first, Agent-led image-to-editable Microsoft Visio (`.vsdx`) & PowerPoint (`.pptx`) reconstruction skill** for **Antigravity** and **Codex**.

基于**单一共享 IR（`diagram-ir.json` v1.0 + `text-manifest.json` v2.0）**，将科研机制图、系统架构图、流程图、高密度正交线束图、UML 时序图、演化时间线与插画截图（PNG / JPG / WebP）直接重建为**纯矢量、零位图偷渡、真机 Office COM 验证通过**的可编辑 `.vsdx` 与/或 `.pptx` 文件（支持 `--format vsdx | pptx | both`）。

## Core Features

- **Dual Output Formats (Single Shared IR)**
  - **Microsoft Visio (`.vsdx`)**：基于干净种子 `resources/base_template.vsdx` 的 OOXML 编译器（`ir_to_vsdx.py`），屏蔽 Theme Ghosting（`LineStyle/FillStyle/TextStyle="0"`、`QuickStyle*Matrix="0"`），支持复合路径镂空（`NoFill=0`）、`NURBSTo` 三次贝塞尔曲线（带 `PolylineTo` 降级）、`FillPattern` 对角斜线、`<=10` stop `FillGradient`、阴影、富文本上下标与删除线、旋转文本及 1D Static Glue。
  - **Microsoft PowerPoint (`.pptx`)**：纯 `lxml` + `zipfile` 零 `python-pptx` 的 DrawingML OOXML 编译器（`ir_to_pptx.py`），基于干净种子 `resources/base_template.pptx`，支持幻灯片预设 `--slide-preset auto_standard | match_image | 16x9 | a4_portrait | 4x3`、原生 `<p:grpSp>` 表格或 `--native-ppt-table` `<a:tbl>` 数据表、完整多停靠点渐变、`<a:custGeom>` 复合镂空与曲线、原生可编辑 OMML 公式（`<a14:m><m:oMathPara>`，由 Word `BuildUp()` 提取，带 EMF 兜底）及连接线重着色/粘附随动。
- **Dual Quality Profiles**
  - `fidelity_first` *(default)*：1:1 视觉对齐优先。Visio 锁定密集折线航点（`ConFixedCode=2`）并经 `office_aux_bridge.py` 导入矢量公式/特效；PPTX 将 `> 4` 航点线束锁定为 `<a:custGeom>` 折线并优先输出原生 OMML 公式。
  - `editability_first`：可编辑性优先。全部文本与公式保持原生可编辑，Visio 启用动态正交重路由（`ConFixedCode=1`），PPTX 输出带连接点的 `<p:cxnSp>` 粘附连接线。
- **Three Routing Modes (100% Shared Upstream)**
  - `semantic`：架构图、流程图、表格、UML 时序图等结构图，直接输出原生图元、1D 连接线与富文本。
  - `hybrid`：含坐标轴/标签与平滑曲线/误差带的算法机制图，结构与文字保持原生，曲线 ROI 走本地矢量化。
  - `trace`：插画、3D 渐变与不规则图形，自动执行四点 `quad` 掩码局部去字 + 本地 `vtracer` 零成本样条矢量化（并预留可选云端接口 `xiaomiao_api` 鉴权守卫）。
- **L1–L5 Verification & Self-Repair Loop**
  - **L1**：坐标/EMU/绕向/渐变/旋转连接点/大括号/断线单元测试。
  - **L2**：OPC 完整性、零位图偷渡（`RASTER_SMUGGLING`）、白名单、白板遮挡（`STATIC_WHITEBOARD_RISK`）、越界与 `BROKEN_CONNECTOR` 静态门禁。
  - **L3**：无头 `Visio.InvisibleApp` / `WithWindow=0` PowerPoint 真机打开与导出预览图（PID 隔离绑定，零进程泄露）。
  - **L4**：`ssim`、`gauss15_ssim`、`fg_bbox_iou`、`edge_f1`、`delta_e_median`、`ink_recall`、`white_hole_cells` / `overfill_cells` 网格守卫及三联差异图。
  - **L5**：副本编辑移动保存往返测试 + `< 5s` `--text-only-rebuild` 热修闭环（`both` 模式含跨格式一致性检查）。

## Requirements

- Windows 10/11 + **Microsoft Visio** 与/或 **Microsoft PowerPoint**（已实测 Office 16；OMML 公式桥需 Word）
- Python 3.10+（推荐独立 Conda 环境，例如 `E:\anaconda3\envs\Visio\python.exe`）
- 依赖列表见 [requirements.txt](./requirements.txt)（`pywin32`, `lxml`, `Pillow`, `numpy`, `scipy`, `scikit-image`, `fonttools`, `matplotlib`, `rapidocr-onnxruntime`, `vtracer`, `pytest`, `pytest-timeout`）

## Quick Start

### 1. 安装依赖、生成种子模板并体检

```powershell
# 自动安装依赖、导出 base_template.vsdx / base_template.pptx（如缺失）并运行 doctor.py
.\setup.ps1 -PythonPath "E:\anaconda3\envs\Visio\python.exe"
```

单独运行环境体检：

```powershell
python doctor.py
```

### 2. 安装 Skill 到 Antigravity / Codex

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

### 3. 核心脚本速查

```powershell
# 提取 OCR 锚点与轮廓候选
python plugins/visio-forge/skills/visio-forge/scripts/extract_anchors.py --image input.png --output anchors.json

# 自动 trace 模式（局部去字 + vtracer 矢量化 -> IR + text manifest）
python plugins/visio-forge/skills/visio-forge/scripts/vectorize.py --image input.png --anchors anchors.json --backend local_vtracer --build-trace-ir trace_bundle.json

# 编译为 Visio .vsdx（默认 fidelity_first）
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_vsdx.py --ir diagram-ir.json --text-manifest text-manifest.json --ir-cache norm-ir.json --output-vsdx final.vsdx --profile fidelity_first

# 编译为 PowerPoint .pptx（默认 auto_standard + fidelity_first）
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_pptx.py --ir diagram-ir.json --text-manifest text-manifest.json --ir-cache norm-ir.json --output-pptx final.pptx --profile fidelity_first --slide-preset auto_standard

# 仅改文字快速热修 (< 5s)
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_vsdx.py --text-only-rebuild --ir-cache norm-ir.json --text-manifest text-manifest.json --output-vsdx final.vsdx
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_pptx.py --text-only-rebuild --ir-cache norm-ir.json --text-manifest text-manifest.json --output-pptx final.pptx

# L2 静态门禁 + L3 真机渲染 + L4 三联差异图
python plugins/visio-forge/skills/visio-forge/scripts/verify_vsdx.py --vsdx final.vsdx --source input.png --text-manifest text-manifest.json --diff-panel qa_diff_vsdx.png
python plugins/visio-forge/skills/visio-forge/scripts/verify_pptx.py --pptx final.pptx --source input.png --text-manifest text-manifest.json --diff-panel qa_diff_pptx.png
```

## Testing

无外部图片依赖的核心测试（开箱即跑）：

```powershell
pytest tests/test_unit_geometry.py tests/test_vsdx_static_gate.py tests/test_visio_com_golden.py tests/test_unit_pptx.py tests/test_pptx_com_golden.py -v --timeout=60
```

完整端到端回归套件（含 VSDX Smoke/Core/Complex/实时 `trace`/故障注入，以及 PPTX 单元测试/黄金夹具/故障注入/基准测试）：

> 出于版权与隐私考虑，`Pictures/` 不随仓库提交。将对应基准原图放入仓库根目录 `Pictures/` 后即可运行全量回归：

```powershell
pytest tests -v --timeout=60
```

## Directory Layout

```text
.
├── plugins/
│   └── visio-forge/
│       ├── .codex-plugin/plugin.json
│       └── skills/visio-forge/
│           ├── SKILL.md
│           ├── agents/openai.yaml
│           ├── references/          # IR v1.0, Text Manifest v2.0 & PPTX mapping rules
│           ├── resources/           # base_template.vsdx & base_template.pptx (+ sha256)
│           └── scripts/             # Shared IR/OCR/vectorize + VSDX & PPTX compilers/verifiers
├── tests/
│   ├── fixtures/                    # Golden, Smoke, Core, Complex IR fixtures
│   ├── conftest.py
│   ├── test_unit_geometry.py
│   ├── test_vsdx_static_gate.py
│   ├── test_visio_com_golden.py
│   ├── test_unit_pptx.py
│   ├── test_pptx_com_golden.py
│   ├── test_pptx_fault_injection.py
│   ├── test_pptx_benchmark.py
│   ├── test_m1_smoke.py
│   ├── test_m2_core.py
│   ├── test_m3_complex.py
│   └── test_fault_injection.py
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
