# VisioForge (`visio-forge`)

**Local-first, Agent-led image-to-editable Microsoft Visio (`.vsdx`) reconstruction skill** for **Antigravity** and **Codex**.

将科研机制图、系统架构图、流程图、高密度正交线束图、UML 时序图、演化时间线与插画截图（PNG / JPG / WebP）直接重建为**纯矢量、零位图偷渡、真机 Visio COM 验证通过**的可编辑 `.vsdx` 文件。

## Core Features

- **Dual Quality Profiles**
  - `fidelity_first` *(default)*：1:1 视觉对齐优先，锁定密集折线航点（`ConFixedCode=2`），保留复合镂空路径，复杂公式可通过 Word/PPT 矢量桥无损导入（标记 `User.QA_Origin="office_aux_vector"`）。
  - `editability_first`：可编辑性优先，全部文本保持原生可编辑文本框，启用动态正交重路由与 1D Glue 随动（`ConFixedCode=1`）。
- **Three Routing Modes**
  - `semantic`：架构图、流程图、表格、UML 时序图等结构图，直接输出原生图元、1D 连接线与富文本。
  - `hybrid`：含坐标轴/标签与平滑曲线/误差带的算法机制图，结构与文字保持原生，曲线 ROI 走本地矢量化。
  - `trace`：插画、3D 渐变与不规则图形，自动执行四点 `quad` 掩码局部去字 + 本地 `vtracer` 零成本样条矢量化（并预留可选云端接口 `xiaomiao_api` 鉴权守卫）。
- **Office16 OOXML Compiler (`ir_to_vsdx.py`)**
  - 基于本机 Visio 导出的干净种子模板 `resources/base_template.vsdx`，屏蔽 Theme Ghosting（`LineStyle/FillStyle/TextStyle="0"`、`QuickStyle*Matrix="0"`）。
  - 支持复合路径镂空（`NoFill=0`）、`NURBSTo` 三次贝塞尔曲线（带 `PolylineTo` 降级）、`FillPattern` 对角斜线填充、`<=10` stop `FillGradient`、阴影、富文本上下标（`Pos=1/2`）与删除线（`Strikethru=1`）、旋转文本与 1D Static Glue。
- **L1–L5 Verification & Self-Repair Loop**
  - **L1**：坐标/绕向/渐变/去重/断线单元测试。
  - **L2**：OPC 完整性、零位图偷渡（`RASTER_SMUGGLING`）、白名单、白板遮挡（`STATIC_WHITEBOARD_RISK`）、越界与 `BROKEN_CONNECTOR` 静态门禁。
  - **L3**：无头 `Visio.InvisibleApp` 真机打开与导出预览图（PID 隔离绑定，零进程泄露）。
  - **L4**：`ssim`、`gauss15_ssim`、`fg_bbox_iou`、`edge_f1`、`delta_e_median`、`ink_recall`、`white_hole_cells` / `overfill_cells` 网格守卫及三联差异图。
  - **L5**：副本编辑移动保存往返测试 + `< 5s` `--text-only-rebuild` 热修闭环。

## Requirements

- Windows 10/11 + **Microsoft Visio**（已实测 Office 16；公式桥可选 Word / PowerPoint）
- Python 3.10+（推荐独立 Conda 环境，例如 `E:\anaconda3\envs\Visio\python.exe`）
- 依赖列表见 [requirements.txt](./requirements.txt)（`pywin32`, `lxml`, `Pillow`, `numpy`, `scipy`, `scikit-image`, `fonttools`, `matplotlib`, `rapidocr-onnxruntime`, `vtracer`, `pytest`, `pytest-timeout`）

## Quick Start

### 1. 安装依赖、生成种子模板并体检

```powershell
# 自动安装依赖、导出 base_template.vsdx（如缺失）并运行 doctor.py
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

# 编译为 .vsdx（默认 fidelity_first）
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_vsdx.py --ir diagram-ir.json --text-manifest text-manifest.json --ir-cache norm-ir.json --output-vsdx final.vsdx --profile fidelity_first

# 仅改文字快速热修 (< 5s)
python plugins/visio-forge/skills/visio-forge/scripts/ir_to_vsdx.py --text-only-rebuild --ir-cache norm-ir.json --text-manifest text-manifest.json --output-vsdx final.vsdx

# L2 静态门禁 + L3 真机渲染 + L4 三联差异图
python plugins/visio-forge/skills/visio-forge/scripts/verify_vsdx.py --vsdx final.vsdx --source input.png --text-manifest text-manifest.json --diff-panel qa_diff_panel.png
```

## Testing

无外部图片依赖的核心测试（开箱即跑）：

```powershell
pytest tests/test_unit_geometry.py tests/test_vsdx_static_gate.py tests/test_visio_com_golden.py -v --timeout=60
```

完整端到端回归套件（含 Smoke 3 图、Core 4 图、Complex 9 图、实时 `trace` 2 图及 5 类故障注入，共 53 项测试）：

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
│           ├── references/          # IR v1.0 & Text Manifest v2.0 schema
│           ├── resources/           # base_template.vsdx (+ sha256)
│           └── scripts/             # OOXML compiler, OCR, vectorize, COM verify
├── tests/
│   ├── fixtures/                    # Golden, Smoke, Core, Complex IR fixtures
│   ├── conftest.py
│   ├── test_unit_geometry.py
│   ├── test_vsdx_static_gate.py
│   ├── test_visio_com_golden.py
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
