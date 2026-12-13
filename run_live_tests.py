import asyncio
import json
import os
import sys
import traceback

BASE = os.path.dirname(os.path.abspath(__file__))
if BASE not in sys.path:
    sys.path.insert(0, BASE)

import sw_bot
from fastmcp import Client


def _extract_payload(res):
    """FastMCP Client.call_tool sonucundan JSON dict veya ham icerik cikarir."""
    if hasattr(res, "data") and res.data is not None:
        return res.data
    content = getattr(res, "content", res)
    if isinstance(content, list) and content:
        first = content[0]
        if hasattr(first, "text") and first.text:
            try:
                return json.loads(first.text)
            except Exception:
                return {"text": first.text}
        if hasattr(first, "data"):
            return {"image_base64_len": len(first.data), "mime": getattr(first, "mime_type", "image/png")}
    return {"raw": str(res)}


async def run_qa_battery():
    results = []

    def record(name: str, ok: bool, detail: str):
        tag = "PASS" if ok else "FAIL"
        results.append((name, ok, detail))
        print(f"[{tag}] {name}: {detail}")

    async with Client(sw_bot.mcp) as client:
        tools = await client.list_tools()
        print("=" * 68)
        print(f"SOLIDWORKS AI BOT - CANLI A+ QA TEST BATARYASI ({len(tools)} MCP Araci)")
        print("=" * 68)

        async def call(tool_name: str, **kwargs):
            r = await client.call_tool(tool_name, kwargs)
            return _extract_payload(r)

        # 1) Yeni parca + Sketch + Underdefined Audit + Canli Duzeltme
        try:
            r = await call("create_new_part")
            assert r.get("created"), r
            await call("start_sketch_on_plane", plane="front")
            await call("draw_rectangle", x1_mm=0, y1_mm=0, x2_mm=50, y2_mm=15, centered=True)
            ext = await call("extrude_boss", depth_mm=15)
            assert ext.get("created_feature"), ext
            record("01_Part_Sketch_Extrude", True, f"{r['document']} -> {ext['created_feature']}")
        except Exception as e:
            record("01_Part_Sketch_Extrude", False, f"{e}")
            return results

        # 2) Underdefined tarama + olcu ekleme ile Fully Defined yapma
        try:
            aud = await call("audit_underdefined_sketches")
            assert aud.get("matched_sketch_count", 0) >= 1, aud
            sk_name = aud["sketches"][0]["sketch_name"]
            det = await call("inspect_sketch_details", sketch_name=sk_name)
            lines = [s["name"] for s in det["all_segments"] if s["type"] == "line" and not s["is_construction"]]
            assert len(lines) >= 2, lines
            await call("add_sketch_dimension", sketch_name=sk_name, segment_names=[lines[0]], value_mm=100.0)
            res2 = await call("add_sketch_dimension", sketch_name=sk_name, segment_names=[lines[1]], value_mm=30.0)
            st = res2.get("updated_status", {}).get("status")
            record("02_Sketch_Audit_And_Fix", st == "fully_defined", f"{sk_name} -> {st}")
        except Exception as e:
            record("02_Sketch_Audit_And_Fix", False, f"{e}")

        # 3) Parametrik Olcu Listeleme & Guncelleme + Undo/Redo
        try:
            dims = await call("list_dimensions")
            assert dims.get("dimension_count", 0) >= 2, dims
            d0 = dims["dimensions"][0]["full_name"]
            upd = await call("edit_dimension", dim_full_name=d0, new_value=110.0)
            assert abs(upd.get("new_value", 0) - 110.0) < 0.05, upd
            await call("undo_redo", action="undo", steps=1)
            await call("undo_redo", action="redo", steps=1)
            record("03_Parametric_Edit_Undo", True, f"{d0} -> {upd['new_value']} mm")
        except Exception as e:
            record("03_Parametric_Edit_Undo", False, f"{e}")

        # 4) Yuz/Kenar Kesfi + Fillet + Offset Plane + Malzeme + Simulink Atalet
        try:
            geo = await call("list_faces_and_edges")
            assert geo["face_count"] >= 6, geo
            fil = await call("add_fillet", radius_mm=2.0, axis_filter="Z")
            assert fil.get("created_feature"), fil
            pl = await call("create_offset_plane", reference="front", distance_mm=25.0)
            assert pl.get("created_plane"), pl
            mat = await call("set_material", material_name="6061 Alloy")
            assert mat.get("ok"), mat
            inert = await call("get_inertia_and_mass")
            assert inert.get("mass_g", 0) > 0 and inert.get("inertia_tensor_at_com_kg_m2"), inert
            record(
                "04_Fillet_Plane_Mat_Inertia",
                True,
                f"Fillet={fil['created_feature']}, Mat={mat['matched_name']}, Mass={inert['mass_g']}g, Izz={inert['inertia_tensor_at_com_kg_m2']['Izz']} kg*m2",
            )
        except Exception as e:
            record("04_Fillet_Plane_Mat_Inertia", False, f"{e}")

        # 5) Gorsel Dogrulama (Viewport PNG)
        try:
            img = await call("capture_viewport", view="isometric", width=640, height=480)
            ok_img = isinstance(img, dict) and img.get("image_base64_len", 0) > 1000
            record("05_Viewport_PNG_Capture", ok_img, f"payload={img}")
        except Exception as e:
            record("05_Viewport_PNG_Capture", False, f"{e}")

        # 6) TAM FEA PIPELINE (Simulation Check -> Static -> Fixture -> Force + Gravity -> Mesh & Solve -> Results -> Contour Plot)
        try:
            fstat = await call("fea_check_status")
            assert fstat.get("simulation_ready"), fstat

            # Sol (-X) yuzu sabitle, Sag (+X) yuze 500 N kuvvet + 1G yercekimi uygula
            geo2 = await call("list_faces_and_edges")
            planes = [f for f in geo2["faces"] if f["type"] == "plane"]
            left_faces = [f for f in planes if f.get("direction") == "-X"]
            right_faces = [f for f in planes if f.get("direction") == "+X"]
            top_faces = [f for f in planes if f.get("direction") == "+Y"]
            assert left_faces and (top_faces or right_faces), "Uygun FEA yuzleri bulunamadi"
            fix_id = left_faces[0]["id"]
            load_id = top_faces[0]["id"] if top_faces else right_faces[0]["id"]

            st = await call("fea_create_study", study_name="QA_Static_Test", study_type="static")
            assert st.get("created") or st.get("activated_existing"), st

            fx = await call("fea_add_fixture", study_name="QA_Static_Test", face_ids=[fix_id], fixture_type="fixed")
            assert fx.get("ok"), fx

            ld = await call("fea_add_load", study_name="QA_Static_Test", face_ids=[load_id], load_type="force", magnitude=500.0)
            assert ld.get("ok"), ld

            gr = await call("fea_add_gravity", study_name="QA_Static_Test", direction_ref="top", g_value_m_s2=9.81)
            assert gr.get("ok"), gr

            ms = await call("fea_mesh_and_run", study_name="QA_Static_Test", mesh_quality="high", run_solver=True)
            assert ms.get("ok") and ms.get("solved"), ms

            res = await call("fea_get_detailed_results", study_name="QA_Static_Test")
            vm_max = res.get("von_mises_stress_mpa", {}).get("max_mpa")
            u_max = res.get("displacement_ures_mm", {}).get("max_mm")
            fos = res.get("factor_of_safety_calculated") or res.get("factor_of_safety_api", {}).get("min_fos")
            assert vm_max is not None and u_max is not None, res

            plt = await call("fea_show_result_plot", study_name="QA_Static_Test", plot_type="stress", view="isometric", width=640, height=480)
            ok_plt = isinstance(plt, dict) and plt.get("image_base64_len", 0) > 1000

            record(
                "06_Full_FEA_Static_And_Plot",
                ok_plt,
                f"Nodes={ms['mesh']['nodes']}, MaxVM={vm_max} MPa, MaxDisp={u_max} mm, FOS={fos}, Verdict={res.get('engineering_verdict')}",
            )
        except Exception as e:
            record("06_Full_FEA_Static_And_Plot", False, f"{e}\n{traceback.format_exc(limit=3)}")

    passed = sum(1 for _, ok, _ in results if ok)
    print("=" * 68)
    print(f"OZET KARNE: {passed}/{len(results)} TEST GECTI")
    print("=" * 68)
    return results


if __name__ == "__main__":
    asyncio.run(run_qa_battery())
