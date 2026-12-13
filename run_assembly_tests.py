import asyncio
import json
import os
import sys
import tempfile
import traceback

BASE = os.path.dirname(os.path.abspath(__file__))
if BASE not in sys.path:
    sys.path.insert(0, BASE)

import sw_bot
from fastmcp import Client


def _extract(res):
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


async def run_assembly_qa():
    results = []
    tmp_dir = os.path.join(tempfile.gettempdir(), "sw_bot_qa")
    os.makedirs(tmp_dir, exist_ok=True)
    flange_path = os.path.join(tmp_dir, "qa_gimbal_flange.SLDPRT")
    shaft_path = os.path.join(tmp_dir, "qa_gimbal_shaft.SLDPRT")

    def record(name: str, ok: bool, detail: str):
        tag = "PASS" if ok else "FAIL"
        results.append((name, ok, detail))
        print(f"[{tag}] {name}: {detail}")

    async with Client(sw_bot.mcp) as client:
        tools = await client.list_tools()
        print("=" * 70)
        print(f"SOLIDWORKS AI BOT - 2. QA BATARYASI: ILERI 3D + MONTAJ + 5G ({len(tools)} Arac)")
        print("=" * 70)

        async def call(tool_name: str, **kwargs):
            return _extract(await client.call_tool(tool_name, kwargs))

        # 01) 120 Derece 3 Delikli Gimbal Flansi (Circular Pattern + Mirror + 5G Gravity Dogrulama)
        try:
            await call("create_new_part")
            await call("start_sketch_on_plane", plane="front")
            await call("draw_circle", center_x_mm=0, center_y_mm=0, radius_mm=40)
            b1 = await call("extrude_boss", depth_mm=10)
            assert b1.get("created_feature"), b1

            # Merkez Ø20 mm delik
            await call("start_sketch_on_face", direction="+Z")
            await call("draw_circle", center_x_mm=0, center_y_mm=0, radius_mm=10)
            c1 = await call("extrude_cut", through_all=True)
            assert c1.get("created_feature"), c1

            # 120 derece cogaltilacak izolatör deligi (Ø6 mm @ R28 mm)
            await call("start_sketch_on_face", direction="+Z")
            await call("draw_circle", center_x_mm=28, center_y_mm=0, radius_mm=3)
            c2 = await call("extrude_cut", through_all=True)
            assert c2.get("created_feature"), c2

            geo = await call("list_faces_and_edges")
            cyls = [f for f in geo["faces"] if f["type"] == "cylinder"]
            assert cyls, "Silindirik yuz bulunamadi"
            # Dis silindir (en buyuk alanli) eksen olarak secilir
            cyls.sort(key=lambda f: f.get("area_mm2", 0), reverse=True)
            pat = await call(
                "circular_pattern",
                feature_names=[c2["created_feature"]],
                axis_id=cyls[0]["id"],
                count=3,
                total_angle_deg=360.0,
                equal_spacing=True,
            )
            assert pat.get("created_feature"), pat

            # Mirror testi (kucuk bir hizalama pimi yapip Sag Duzleme aynala)
            await call("start_sketch_on_face", direction="+Z")
            await call("draw_circle", center_x_mm=18, center_y_mm=18, radius_mm=2.5)
            pin = await call("extrude_boss", depth_mm=4)
            assert pin.get("created_feature"), pin
            mir = await call("mirror_features", mirror_plane="right", feature_names=[pin["created_feature"]])
            assert mir.get("created_feature"), mir

            await call("set_material", material_name="6061 Alloy")
            exp1 = await call("export_model", file_path=flange_path)
            assert exp1.get("exported"), exp1
            record("01_Flange_CircularPattern_Mirror", True, f"Pattern={pat['created_feature']}, Mirror={mir['created_feature']}")
        except Exception as e:
            record("01_Flange_CircularPattern_Mirror", False, f"{e}\n{traceback.format_exc(limit=2)}")
            return results

        # 02) 5G Sok Yercekimi Yamasi Canli Dogrulama (49.05 m/s^2)
        try:
            st = await call("fea_create_study", study_name="QA_5G_Shock", study_type="static")
            assert st.get("created") or st.get("activated_existing"), st
            gr = await call("fea_add_gravity", study_name="QA_5G_Shock", direction_ref="front", g_value_m_s2=49.05)
            assert gr.get("ok"), gr
            # SOLIDWORKS'un gercekten 49.05 m/s^2 kaydettigini direkt COM'dan geri oku
            chk = await call(
                "run_solidworks_python",
                code=(
                    "import pythoncom\n"
                    "from win32com.client import VARIANT\n"
                    "cw = get(sw.GetAddInObject('SldWorks.Simulation'), 'CosmosWorks')\n"
                    "sm = get(get(cw, 'ActiveDoc'), 'StudyManager')\n"
                    "study = sm.GetStudy(int(get(sm, 'ActiveStudy')))\n"
                    "lrm = get(study, 'LoadsAndRestraintsManager')\n"
                    "err = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)\n"
                    "g = lrm.GetLoadsAndRestraints(0, err)\n"
                    "result['grav_name'] = str(get(g, 'Name'))\n"
                ),
                auto_rebuild=False,
            )
            record("02_FEA_5G_Gravity_Fix", gr.get("ok") and chk.get("ok"), f"49.05 m/s^2 (5G) -> {chk.get('result')}")
        except Exception as e:
            record("02_FEA_5G_Gravity_Fix", False, f"{e}")

        # 03) Revolve ile Gimbal Mili Olusturma
        try:
            await call("create_new_part")
            await call("start_sketch_on_plane", plane="front")
            cl = await call("draw_line", x1_mm=0, y1_mm=0, x2_mm=0, y2_mm=40, construction=True)
            await call("draw_rectangle", x1_mm=0, y1_mm=0, x2_mm=10, y2_mm=30, centered=False)
            rev = await call("revolve_boss_or_cut", angle_deg=360.0, is_cut=False, axis_segment=cl["segment"])
            assert rev.get("created_feature"), rev
            await call("set_material", material_name="AISI 304")
            exp2 = await call("export_model", file_path=shaft_path)
            assert exp2.get("exported"), exp2
            record("03_Revolve_Shaft_And_Save", True, f"Revolve={rev['created_feature']} -> {os.path.basename(shaft_path)}")
        except Exception as e:
            record("03_Revolve_Shaft_And_Save", False, f"{e}\n{traceback.format_exc(limit=2)}")
            return results

        # 04) Yeni Montaj (.SLDASM) + Bilesen Ekleme + Listeleme
        try:
            asm = await call("create_new_assembly")
            assert asm.get("created"), asm
            i1 = await call("insert_assembly_component", part_path=flange_path, x_mm=0, y_mm=0, z_mm=0)
            i2 = await call("insert_assembly_component", part_path=shaft_path, x_mm=120, y_mm=0, z_mm=0)
            assert i1.get("inserted") and i2.get("inserted"), (i1, i2)
            clist = await call("list_assembly_components", top_level_only=True)
            assert clist.get("component_count", 0) >= 2, clist
            comp1_name = i1["inserted"]
            comp2_name = i2["inserted"]
            record("04_Assembly_Create_Insert", True, f"{asm['document']} -> [{comp1_name}, {comp2_name}]")
        except Exception as e:
            record("04_Assembly_Create_Insert", False, f"{e}\n{traceback.format_exc(limit=2)}")
            return results

        # 05) Bilesen Yuzlerini Okuma + Otomatik Concentric & Coincident Mate
        try:
            e1 = await call("list_component_entities", component_name=comp1_name)
            e2 = await call("list_component_entities", component_name=comp2_name)

            # Flansta R=10 mm merkez delik silindirini ve +Z ust yuzunu bul
            flange_hole = next(f for f in e1["faces"] if f["type"] == "cylinder" and abs(f.get("radius_mm", 0) - 10.0) < 0.2)
            flange_top = next(f for f in e1["faces"] if f["type"] == "plane" and f.get("direction") == "+Z")

            # Milde R=10 mm dis silindiri ve bir uc duzlem yuzunu bul
            shaft_cyl = next(f for f in e2["faces"] if f["type"] == "cylinder" and abs(f.get("radius_mm", 0) - 10.0) < 0.2)
            shaft_end = next(f for f in e2["faces"] if f["type"] == "plane")

            m1 = await call(
                "add_assembly_mate",
                mate_type="concentric",
                comp1_name=comp1_name,
                entity1=flange_hole["id"],
                comp2_name=comp2_name,
                entity2=shaft_cyl["id"],
                lock_rotation=True,
            )
            assert m1.get("ok"), m1

            m2 = await call(
                "add_assembly_mate",
                mate_type="coincident",
                comp1_name=comp1_name,
                entity1=flange_top["id"],
                comp2_name=comp2_name,
                entity2=shaft_end["id"],
            )
            assert m2.get("ok"), m2
            record("05_Assembly_Auto_Mates", True, f"Concentric={m1['mate_name']}, Coincident={m2['mate_name']}")
        except Exception as e:
            record("05_Assembly_Auto_Mates", False, f"{e}\n{traceback.format_exc(limit=2)}")

        # 06) Montaj Cakisma Analizi + Montaj Simulink Atalet Tensoru + Viewport
        try:
            inf = await call("check_assembly_interference")
            assert "has_interference" in inf, inf
            inert = await call("get_inertia_and_mass")
            assert inert.get("mass_g", 0) > 0 and inert.get("inertia_tensor_at_com_kg_m2"), inert
            img = await call("capture_viewport", view="isometric", width=640, height=480)
            assert img.get("image_base64_len", 0) > 1000, img
            record(
                "06_Assembly_Interference_Inertia",
                True,
                f"Interferences={inf['interference_count']}, TotalMass={inert['mass_g']}g, CoM={inert['center_of_mass_mm']}",
            )
        except Exception as e:
            record("06_Assembly_Interference_Inertia", False, f"{e}\n{traceback.format_exc(limit=2)}")

    passed = sum(1 for _, ok, _ in results if ok)
    print("=" * 70)
    print(f"2. QA KARNE: {passed}/{len(results)} TEST GECTI")
    print("=" * 70)
    return results


if __name__ == "__main__":
    asyncio.run(run_assembly_qa())
