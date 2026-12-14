<div align="center">

# SOLIDWORKS AI MCP Assistant

**Open-source Model Context Protocol (MCP) server turning SOLIDWORKS into a live, closed-loop AI mechanical engineering copilot.**

[![CI](https://github.com/ugurtemur/solidworks-ai-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/ugurtemur/solidworks-ai-mcp/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![MCP](https://img.shields.io/badge/Protocol-FastMCP-7C3AED)](https://gofastmcp.com/)
[![SOLIDWORKS](https://img.shields.io/badge/SOLIDWORKS-2025%20COM%20%26%20Simulation-DA291C)](https://www.solidworks.com/)
[![License: MIT](https://img.shields.io/badge/License-MIT-10B981.svg)](LICENSE)

*49 live tools for underdefined sketch auditing, part-by-part 3D CAD modeling, assembly auto-mating, MATLAB/Simulink inertia export, and SOLIDWORKS Simulation FEA.*

[Quick Start](#quick-start) · [Live Showcase](#live-showcase) · [Architecture](#architecture) · [Tool Catalog (49)](#complete-tool-catalog-49-tools) · [QA Verification](#live-qa-verification-1212-passed)

</div>

---

## Live Showcase

<p align="center">
  <img src="docs/demo_live.gif" alt="Live Claude Desktop + SOLIDWORKS 2025 CAD and FEA Demo" width="100%" />
</p>
<p align="center"><em>Live split-screen run: Claude Desktop driving SOLIDWORKS 2025 end-to-end (3D modeling &rarr; fillets &rarr; 6061 Alloy &rarr; Static FEA &rarr; Von Mises contour plot).</em></p>

All renders below were generated directly inside **SOLIDWORKS Premium 2025** by the MCP server itself:

| 1. Part-by-Part CAD (120° Pattern & Mirror) | 2. Auto-Mated Assembly (`Fully Defined`) | 3. Static FEA (500 N + 5G Shock Contour) |
| :---: | :---: | :---: |
| ![Gimbal Flange Modeling](docs/demo_part_modeling.png) | ![Assembly Auto-Mate](docs/demo_assembly_mate.png) | ![Static FEA Stress Contour](docs/demo_fea_stress.png) |
| Circular pattern, mirror, 6061 Alloy & visual verification | Revolve shaft + Concentric/Coincident mates + 0 interference | Automated fixture, force, 5G shock, mesh, solve & Von Mises plot |

---

## Why This Project Exists

Most CAD automation scripts blindly push coordinates and fail silently on real engineering models. `solidworks-ai-mcp` implements a **closed-loop engineering workflow**:

- **Design-Intent Sketch Auditing:** Reads existing segments, `RelationManager` constraints, and Smart Dimensions before proposing minimal, clean fixes to reach `fully_defined`.
- **Visual Closed-Loop Verification:** Captures live PNG viewports (`isometric`, `front`, `top`, `right`) so the LLM visually inspects geometry, fillets, and FEA stress concentrations.
- **Mechatronics & Control Ready:** Searches localized (EN/TR) `.sldmat` material libraries and exports exact **SI (`kg·m²`) 3×3 inertia tensors** and Center of Mass for **MATLAB/Simulink & Simscape Multibody**.
- **End-to-End FEA Automation:** Drives **SOLIDWORKS Simulation** (Static, Frequency/Modal, Buckling, Thermal) from fixtures and multi-G shock loads through meshing, solving, FOS reporting, and stress contour rendering.
- **Human-in-the-Loop Safety:** Requires explicit user approval before modifying any CAD model, mate, or FEA study, and offers `--safe-mode` to disable arbitrary COM scripting.

---

## Architecture

```text
┌──────────────────────────────┐        stdio (MCP)        ┌─────────────────────────────────────┐
│  Claude Desktop / Cursor     │ ◄───────────────────────► │  sw_bot.py (FastMCP Server)         │
│  (LLM + Vision Inspection)   │     JSON + PNG Images     │   ├── sw_bot.py      (Core & Sketch)│
└──────────────────────────────┘                           │   ├── sw_advanced.py (3D & Assembly)│
                                                           │   └── sw_fea.py      (Simulation)   │
                                                           └──────────────────┬──────────────────┘
                                                                              │ pywin32 COM (Local)
                                                                              ▼
                                                           ┌─────────────────────────────────────┐
                                                           │  SOLIDWORKS 2025 + Simulation API   │
                                                           │  (.SLDPRT · .SLDASM · .sldmat · FEA)│
                                                           └─────────────────────────────────────┘
```

---

## Quick Start

### Requirements
- **Windows 10 / 11** with **SOLIDWORKS** installed and running *(verified on SOLIDWORKS Premium 2025 SP5.0)*
- **Python 3.10+**
- **Optional (for FEA):** Enable `Tools -> Add-Ins -> SOLIDWORKS Simulation`
- **MCP Client:** Claude Desktop, Cursor, or any stdio-compatible MCP host

### Option A: One-Click Install (No Terminal Required)

1. **[Download ZIP](https://github.com/ugurtemur/solidworks-ai-mcp/archive/refs/heads/main.zip)** (or click the green **Code → Download ZIP** button above).
2. Right-click the ZIP file and select **Extract All**.
3. Open the extracted folder and double-click **`install.bat`** *(automatically checks Python 3.10+, creates `.venv`, installs dependencies, and configures Claude Desktop)*.
4. Open **SOLIDWORKS**, reopen **Claude Desktop**, and start prompting.

> *Tip: For Safe Mode (disables `run_solidworks_python`), run `install.bat --safe-mode` from a terminal.*

### Option B: Developer Install (Git + PowerShell)

#### 1. Clone & Install
```powershell
git clone https://github.com/ugurtemur/solidworks-ai-mcp.git
cd solidworks-ai-mcp

python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

#### 2. Auto-Configure Claude Desktop
Automatically detects both classic `%APPDATA%\Claude` and Windows Store MSIX `%LOCALAPPDATA%\Claude-Data` installations:

```powershell
# Full mode (all 49 tools)
.\.venv\Scripts\python.exe setup_claude.py

# Safe mode (disables run_solidworks_python arbitrary COM bridge)
.\.venv\Scripts\python.exe setup_claude.py --safe-mode
```

Restart Claude Desktop completely (`taskkill /F /IM claude.exe`, then reopen).

---

## Example Prompts

- **Audit & Fix Underdefined Sketch:**
  > *"Run `inspect_sketch_details` on `Sketch1`, identify the missing degrees of freedom, propose the cleanest design-intent constraints, and wait for my approval."*
- **Parametric Part & Visual Check:**
  > *"Create a new 6061 Alloy gimbal flange (Ø80 mm, 10 mm thick) with a Ø20 mm bore and three 120°-spaced Ø6 mm isolator holes via `circular_pattern`, then inspect it with `capture_viewport`."*
- **Assembly Mating & Simulink Export:**
  > *"List assembly components, inspect the flange bore and shaft cylinder with `list_component_entities`, apply Concentric + Coincident mates after my approval, check interference, and output the 3×3 inertia tensor in `kg·m²`."*
- **Static FEA Under Shock Load:**
  > *"Create a Static FEA study, fix the `-X` face, apply 500 N on `+Y` plus 5G shock (`49.05 m/s²`), mesh & solve, report Max Von Mises / URES / FOS, and show the stress contour plot."*

---

## Complete Tool Catalog (49 Tools)

<details>
<summary><b>Click to expand all 49 MCP tools by module</b></summary>

### Core Sketch Audit, 2D/3D Primitives & Viewport (`sw_bot.py`)
- **Inspection & Audit:** `get_active_document_info`, `audit_underdefined_sketches`, `inspect_sketch_details`, `list_faces_and_edges`, `get_mass_properties`, `capture_viewport`
- **Sketch Editing:** `start_sketch_on_plane`, `start_sketch_on_face`, `exit_sketch`, `draw_rectangle`, `draw_circle`, `draw_line`, `draw_arc`, `draw_polygon`, `draw_slot`, `add_sketch_relation`, `add_sketch_dimension`, `add_sketch_fillet`
- **3D Features & Export:** `create_new_part`, `extrude_boss`, `extrude_cut`, `add_fillet`, `add_chamfer`, `shell_part`, `export_model`
- **Universal Bridge:** `run_solidworks_python` *(disabled when `--safe-mode` or `SW_SAFE_MODE=true` is active)*

### Parametric Revision, Advanced 3D, Inertia & Assemblies (`sw_advanced.py`)
- **Parametric Control:** `undo_redo`, `list_dimensions`, `edit_dimension`, `manage_feature`
- **Advanced 3D:** `create_offset_plane`, `revolve_boss_or_cut`, `circular_pattern`, `mirror_features`
- **Materials & Dynamics:** `set_material`, `get_inertia_and_mass`
- **Assemblies (`.SLDASM`):** `create_new_assembly`, `list_assembly_components`, `insert_assembly_component`, `list_component_entities`, `add_assembly_mate`, `check_assembly_interference`

### SOLIDWORKS Simulation FEA (`sw_fea.py`)
- **Setup & Loads:** `fea_check_status`, `fea_create_study`, `fea_add_fixture`, `fea_add_load`, `fea_add_gravity`
- **Solve & Reporting:** `fea_mesh_and_run`, `fea_get_detailed_results`, `fea_show_result_plot`

</details>

---

## Live QA Verification (12/12 Passed)

Both automated FastMCP test batteries pass end-to-end against a live SOLIDWORKS 2025 instance:

```powershell
# Suite 1 (6/6): Part creation, sketch audit & live fix, parametric edit/undo, fillet/plane/material/inertia, PNG viewport, full Static FEA + contour plot
.\.venv\Scripts\python.exe run_live_tests.py

# Suite 2 (6/6): 120° circular pattern, mirror, 5G gravity verification, revolve shaft, assembly creation, auto-mates, interference & assembly inertia
.\.venv\Scripts\python.exe run_assembly_tests.py
```

---

## Repository Structure

```text
solidworks-ai-mcp/
├── .github/workflows/ci.yml  # Automated Windows CI (syntax, import & tool registration checks)
├── docs/                     # Live SOLIDWORKS 2025 demo renders
├── sw_bot.py                 # Core FastMCP server, sketch audit/fix, 2D/3D primitives, viewport, API bridge
├── sw_advanced.py            # Parametric revision, revolve, patterns, mirror, materials, Simulink inertia & assemblies
├── sw_fea.py                 # SOLIDWORKS Simulation COM engine (Static/Modal FEA, loads, mesh, results & plots)
├── install.bat               # Double-click Windows installer (venv + deps + Claude setup)
├── setup_claude.py           # One-click Claude Desktop (MSIX + Classic) configurator
├── run_live_tests.py         # Live QA Suite 1 (6 tests)
├── run_assembly_tests.py     # Live QA Suite 2 (6 tests)
├── pyproject.toml
├── requirements.txt
└── LICENSE
```

---

<details>
<summary><b>Türkçe Özet (Turkish Overview)</b></summary>

`solidworks-ai-mcp`, **SOLIDWORKS 2025** ile yerel COM ve Simulation API üzerinden canlı konuşan açık kaynaklı bir MCP sunucusudur. Eksik tanımlı (underdefined) sketch'leri mevcut ilişki ve ölçülerine göre inceleyip canlı düzeltir, adım adım 3D parça ve montaj kurar, `capture_viewport` ile ekranı görsel olarak doğrular, **MATLAB/Simulink & Simscape** modelleri için SI (`kg·m²`) atalet tensörü çıkarır ve **SOLIDWORKS Simulation** üzerinden Statik/Modal FEA analizi çözüp gerilme kontur haritası üretir.

</details>

---

## License

Released under the [MIT License](LICENSE) — Copyright © 2026 Ugur Temur.
