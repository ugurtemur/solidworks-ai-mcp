\# SOLIDWORKS AI MCP Assistant (`solidworks-ai-mcp`)



\[!\[Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)

\[!\[MCP](https://img.shields.io/badge/Protocol-FastMCP-purple.svg)](https://gofastmcp.com/)

\[!\[SOLIDWORKS](https://img.shields.io/badge/SOLIDWORKS-COM%20%26%20Simulation%20API-red.svg)](https://www.solidworks.com/)

\[!\[License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)



An open-source \*\*Model Context Protocol (MCP)\*\* server that turns \*\*SOLIDWORKS\*\* into a live, closed-loop AI mechanical engineering copilot for \*\*Claude Desktop\*\*, \*\*Cursor\*\*, or any MCP-compatible client.



> \*\*Türkçe Özet:\*\* SOLIDWORKS 2025 ile canlı konuşan, eksik tanımlı (underdefined) sketch'leri tasarım amacına göre bulup düzelten, part-by-part 3D parça ve montaj kuran, görsel doğrulama (`capture\_viewport`) yapan, MATLAB/Simulink için atalet tensörü çıkaran ve Statik/Modal \*\*FEA analizi\*\* çözen açık kaynaklı MCP sunucusu.



\## Core Capabilities (49 Live MCP Tools)



| Module | File | Highlights |

|---|---|---|

| \*\*Sketch Auditor \& Fixer\*\* | `sw\_bot.py` | Reads all segments, relations (`RelationManager`), and Smart Dimensions; applies missing constraints/dimensions live to reach `fully\_defined`. |

| \*\*Part-by-Part 3D CAD\*\* | `sw\_bot.py` | Plane/face sketching (EN/TR locale-safe), rectangles, circles, arcs, polygons, slots, Boss/Cut Extrude, 3D Fillet, Chamfer, Shell, and STEP/STL/SLDPRT export. |

| \*\*Visual Verification\*\* | `sw\_bot.py` | `capture\_viewport` streams live PNG viewport snapshots (`isometric`, `front`, `top`, `right`) to the LLM for visual DFM checks. |

| \*\*Parametric \& Advanced 3D\*\* | `sw\_advanced.py` | `undo\_redo`, `list\_dimensions`, `edit\_dimension`, `manage\_feature`, `create\_offset\_plane`, `revolve\_boss\_or\_cut`, `circular\_pattern`, `mirror\_features`. |

| \*\*Materials \& Simulink Inertia\*\* | `sw\_advanced.py` | Searches localized `.sldmat` libraries and exports mass, CoM, principal moments, and 3x3 inertia tensor in \*\*SI (`kg·m²`)\*\* for MATLAB/Simulink \& Simscape. |

| \*\*Assembly \& Auto-Mating\*\* | `sw\_advanced.py` | Creates assemblies, inserts components, inspects faces/axes in world coordinates, applies `Concentric`, `Coincident`, `Distance`, `Parallel`, `Perpendicular` mates, and runs `InterferenceDetection` (`mm³`). |

| \*\*Simulation FEA Engine\*\* | `sw\_fea.py` | Static / Frequency (Modal) / Buckling / Thermal studies, fixtures, normal/vector forces, pressures, multi-G shock/gravity, meshing \& solving, Von Mises / URES / FOS reports, and PNG stress contour plots. |

| \*\*API Bridge + Safe Mode\*\* | `sw\_bot.py` | `run\_solidworks\_python` unlocks 100% of the SOLIDWORKS COM API with user approval—or disable it via `--safe-mode`. |



\## Live Demo Screenshots



| Side-by-Side CAD Modeling + Visual DFM | Automated Static FEA \& Stress Contour |

|---|---|

| !\[Part Modeling Demo](docs/demo\_part\_modeling.png) | !\[FEA Contour Demo](docs/demo\_fea\_stress.png) |



\## Quick Start (Windows 10/11 + SOLIDWORKS)



```powershell

git clone \[https://github.com/YOUR\_USERNAME/solidworks-ai-mcp.git](https://github.com/YOUR\_USERNAME/solidworks-ai-mcp.git)

cd solidworks-ai-mcp



python -m venv .venv

.\\.venv\\Scripts\\python.exe -m pip install -r requirements.txt



\# Auto-configure Claude Desktop (MSIX + Classic)

.\\.venv\\Scripts\\python.exe setup\_claude.py



\# Or Safe Mode (disables run\_solidworks\_python bridge)

.\\.venv\\Scripts\\python.exe setup\_claude.py --safe-mode

