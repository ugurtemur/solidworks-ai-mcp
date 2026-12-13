import math
import os
import xml.etree.ElementTree as ET
from typing import Any


def register_advanced_tools(
    mcp: Any,
    lock: Any,
    get: Any,
    mm: Any,
    m: Any,
    connect: Any,
    select_data: Any,
    sw_const: Any,
    collect_geometry: Any,
    plane_index_map: dict[str, int],
) -> None:
    """Gimbal tasarımı, parametrik revizyon ve montaj (.SLDASM) araçlarını MCP sunucusuna kaydeder."""

    def _find_feature_by_name(model: Any, name: str) -> Any:
        target = name.strip().lower()
        feat = get(model, "FirstFeature")
        while feat is not None:
            if str(get(feat, "Name")).strip().lower() == target:
                return feat
            sub = get(feat, "GetFirstSubFeature")
            while sub is not None:
                if str(get(sub, "Name")).strip().lower() == target:
                    return sub
                sub = get(sub, "GetNextSubFeature")
            feat = get(feat, "GetNextFeature")
        return None

    def _find_plane_or_face(model: Any, reference: str) -> tuple[Any, str, bool]:
        """Düzlem adı veya face_X ID'sini çözer -> (nesne, etiket, is_face)."""
        key = reference.strip().lower()
        if key.startswith("face_"):
            _, _, face_objs, _ = collect_geometry(model)
            if key in face_objs:
                return face_objs[key], key, True
            raise ValueError(f"'{reference}' yüzü bulunamadı. Önce list_faces_and_edges çağır.")

        planes = []
        feat = get(model, "FirstFeature")
        while feat is not None:
            if str(get(feat, "GetTypeName2")) == "RefPlane":
                planes.append(feat)
            feat = get(feat, "GetNextFeature")

        if key in plane_index_map and len(planes) > plane_index_map[key]:
            p = planes[plane_index_map[key]]
            return p, str(get(p, "Name")), False

        for p in planes:
            if str(get(p, "Name")).strip().lower() == key:
                return p, str(get(p, "Name")), False

        raise ValueError(
            f"'{reference}' düzlemi bulunamadı. Mevcut düzlemler: {[str(get(p, 'Name')) for p in planes]}"
        )

    def _iter_all_dimensions(model: Any) -> list[dict[str, Any]]:
        seen: set[str] = set()
        results: list[dict[str, Any]] = []

        def _scan_feat(feat: Any) -> None:
            try:
                disp = get(feat, "GetFirstDisplayDimension")
                while disp is not None:
                    dim = disp.GetDimension2(0)
                    if dim is not None:
                        full = str(get(dim, "FullName"))
                        if full not in seen:
                            seen.add(full)
                            dtype = int(get(dim, "GetType"))
                            sys_val = float(get(dim, "SystemValue"))
                            if dtype == 1:
                                val, unit = round(math.degrees(sys_val), 4), "deg"
                            else:
                                val, unit = mm(sys_val), "mm"
                            results.append(
                                {
                                    "full_name": full,
                                    "feature": str(get(feat, "Name")),
                                    "value": val,
                                    "unit": unit,
                                    "driven": bool(get(dim, "DrivenState") == 1),
                                    "_obj": dim,
                                }
                            )
                    disp = feat.GetNextDisplayDimension(disp)
            except Exception:
                pass

        feat = get(model, "FirstFeature")
        while feat is not None:
            _scan_feat(feat)
            sub = get(feat, "GetFirstSubFeature")
            while sub is not None:
                _scan_feat(sub)
                sub = get(sub, "GetNextSubFeature")
            feat = get(feat, "GetNextFeature")
        return results

    def _find_material_in_dbs(sw: Any, query: str) -> tuple[str, str] | None:
        """SOLIDWORKS kurulumundaki .sldmat dosyalarından yerelleştirilmiş malzeme adını bulur."""
        exe_dir = str(get(sw, "GetExecutablePath") or "")
        lang_dir = os.path.join(exe_dir, "lang")
        if not os.path.isdir(lang_dir):
            return None

        q = query.strip().lower()
        tokens = [t for t in q.replace("-", " ").split() if t]
        candidates: list[tuple[int, str, str]] = []

        for root, _, files in os.walk(lang_dir):
            for fname in files:
                if not fname.lower().endswith(".sldmat"):
                    continue
                fpath = os.path.join(root, fname)
                try:
                    tree = ET.parse(fpath)
                    for elem in tree.iter("material"):
                        mname = elem.attrib.get("name", "")
                        if not mname:
                            continue
                        ml = mname.lower()
                        if ml == q:
                            return fpath, mname
                        if q in ml:
                            candidates.append((1, fpath, mname))
                        elif tokens and all(tok in ml for tok in tokens):
                            candidates.append((2, fpath, mname))
                except Exception:
                    continue

        if candidates:
            candidates.sort(key=lambda x: (x[0], len(x[2])))
            return candidates[0][1], candidates[0][2]
        return None

    # -----------------------------------------------------------------------
    # A) HATA KURTARMA & PARAMETRİK REVİZYON
    # -----------------------------------------------------------------------

    @mcp.tool
    def undo_redo(action: str = "undo", steps: int = 1) -> dict:
        """SOLIDWORKS'te son işlemleri geri alır ('undo') veya ileri alır ('redo')."""
        import pythoncom

        act = action.strip().lower()
        if act not in ("undo", "redo"):
            return {"error": "action 'undo' veya 'redo' olmalıdır."}

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                if act == "undo":
                    model.EditUndo2(int(steps))
                else:
                    model.EditRedo2(int(steps))
                return {"action": act, "steps": int(steps), "document": str(get(model, "GetTitle"))}
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def list_dimensions() -> dict:
        """Parçadaki tüm sketch ve unsur ölçülerinin tam adını (örn. D1@Sketch1) ve değerini listeler."""
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                dims = [
                    {k: v for k, v in d.items() if k != "_obj"}
                    for d in _iter_all_dimensions(model)
                ]
                return {"document": str(get(model, "GetTitle")), "dimension_count": len(dims), "dimensions": dims}
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def edit_dimension(dim_full_name: str, new_value: float) -> dict:
        """
        Mevcut bir ölçüyü (örn. 'D1@Sketch1' veya 'D1@Boss-Extrude1') canlı günceller ve modeli yeniden oluşturur.
        Uzunluklar mm, açılar derece cinsinden verilir.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                dim = model.Parameter(dim_full_name)
                if dim is None:
                    target = dim_full_name.strip().lower()
                    for item in _iter_all_dimensions(model):
                        if item["full_name"].strip().lower() == target:
                            dim = item["_obj"]
                            break
                if dim is None:
                    return {"error": f"'{dim_full_name}' bulunamadı. Önce list_dimensions ile tam adlara bak."}

                dtype = int(get(dim, "GetType"))
                old_sys = float(get(dim, "SystemValue"))
                if dtype == 1:
                    old_val, unit = round(math.degrees(old_sys), 4), "deg"
                    dim.SystemValue = math.radians(float(new_value))
                else:
                    old_val, unit = mm(old_sys), "mm"
                    dim.SystemValue = m(float(new_value))

                get(model, "EditRebuild3")
                final_sys = float(get(dim, "SystemValue"))
                final_val = round(math.degrees(final_sys), 4) if dtype == 1 else mm(final_sys)
                return {
                    "dimension": str(get(dim, "FullName")),
                    "old_value": old_val,
                    "new_value": final_val,
                    "unit": unit,
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def manage_feature(feature_name: str, action: str, delete_absorbed: bool = False) -> dict:
        """
        FeatureManager ağacındaki bir unsuru bastırır ('suppress'), açar ('unsuppress') veya siler ('delete').
        """
        import pythoncom

        act = action.strip().lower()
        if act not in ("suppress", "unsuppress", "delete"):
            return {"error": "action 'suppress', 'unsuppress' veya 'delete' olmalıdır."}

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                feat = _find_feature_by_name(model, feature_name)
                if feat is None:
                    return {"error": f"'{feature_name}' isimli unsur bulunamadı."}

                model.ClearSelection2(True)
                feat.Select2(False, 0)
                if act == "suppress":
                    get(model, "EditSuppress2")
                elif act == "unsuppress":
                    get(model, "EditUnsuppress2")
                else:
                    opt = 1 if delete_absorbed else 0  # 1 = swDelete_Absorbed
                    model.Extension.DeleteSelection2(opt)
                model.ClearSelection2(True)
                get(model, "EditRebuild3")
                return {"feature": feature_name, "action": act, "ok": True}
            finally:
                pythoncom.CoUninitialize()

    # -----------------------------------------------------------------------
    # B) İLERİ 3D MODELLEME (OFFSET PLANE, REVOLVE, CIRCULAR PATTERN, MIRROR)
    # -----------------------------------------------------------------------

    @mcp.tool
    def create_offset_plane(reference: str, distance_mm: float, flip: bool = False) -> dict:
        """
        Bir referans düzlemden ('front', 'top', 'right', 'Plane1') veya yüzden ('face_0')
        belirli mesafede (mm) yeni bir çalışma düzlemi (Offset Plane) oluşturur.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                ref_obj, ref_label, is_face = _find_plane_or_face(model, reference)
                model.ClearSelection2(True)
                if is_face:
                    ref_obj.Select4(False, select_data(model, 0))
                else:
                    ref_obj.Select2(False, 0)

                fm = get(model, "FeatureManager")
                flag = sw_const(sw, "swRefPlaneReferenceConstraint_Distance", 8)
                if flip:
                    flag |= sw_const(sw, "swRefPlaneReferenceConstraint_OptionFlip", 256)

                plane_feat = fm.InsertRefPlane(flag, m(distance_mm), 0, 0, 0, 0)
                model.ClearSelection2(True)
                if plane_feat is None:
                    return {"error": "Offset düzlem oluşturulamadı."}
                return {
                    "created_plane": str(get(plane_feat, "Name")),
                    "reference": ref_label,
                    "distance_mm": distance_mm,
                    "flip": flip,
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def revolve_boss_or_cut(
        angle_deg: float = 360.0,
        is_cut: bool = False,
        axis_segment: str | None = None,
        reverse: bool = False,
        merge: bool = True,
    ) -> dict:
        """
        Aktif veya seçili 2D sketch'i eksen çizgisi (centerline) etrafında döndürerek
        katı (Revolve Boss) veya kesme (Revolve Cut) oluşturur. Mil, rulman yatağı ve gövde için idealdir.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                sk_mgr = get(model, "SketchManager")
                active_sk = get(sk_mgr, "ActiveSketch")

                if active_sk is not None and axis_segment:
                    raw_segs = get(active_sk, "GetSketchSegments") or ()
                    seg_map = {str(get(s, "GetName")).strip().lower(): s for s in raw_segs}
                    seg = seg_map.get(axis_segment.strip().lower())
                    if seg is None:
                        return {"error": f"'{axis_segment}' eksen çizgisi aktif sketch'te bulunamadı."}
                    model.ClearSelection2(True)
                    seg.Select4(False, select_data(model, 16))

                fm = get(model, "FeatureManager")
                feat = fm.FeatureRevolve2(
                    True,                      # SingleDir
                    True,                      # IsSolid
                    False,                     # IsThin
                    bool(is_cut),              # IsCut
                    bool(reverse),             # ReverseDir
                    False,                     # BothDirectionUpToSameEntity
                    0,                         # Dir1Type (Blind)
                    0,                         # Dir2Type
                    math.radians(angle_deg),   # Dir1Angle
                    0.0,                       # Dir2Angle
                    False,                     # OffsetReverse1
                    False,                     # OffsetReverse2
                    0.0,                       # OffsetDistance1
                    0.0,                       # OffsetDistance2
                    0,                         # ThinType
                    0.0,                       # ThinThickness1
                    0.0,                       # ThinThickness2
                    bool(merge),               # Merge
                    True,                      # UseFeatScope
                    True,                      # UseAutoSelect
                )
                if feat is None:
                    return {
                        "error": (
                            "Revolve oluşturulamadı. Sketch içinde kapalı profil ve bir eksen çizgisi "
                            "(construction=True) olduğundan emin ol."
                        )
                    }
                get(model, "ViewZoomtofit2")
                return {
                    "created_feature": str(get(feat, "Name")),
                    "type": "revolve_cut" if is_cut else "revolve_boss",
                    "angle_deg": angle_deg,
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def circular_pattern(
        feature_names: list[str],
        axis_id: str,
        count: int,
        total_angle_deg: float = 360.0,
        equal_spacing: bool = True,
        flip: bool = False,
    ) -> dict:
        """
        Seçilen unsurları bir eksen/silindirik yüz/dairesel kenar etrafında dairesel çoğaltır.
        Örn: 120° aralıklı 3 izolatör deliği için count=3, total_angle_deg=360, equal_spacing=True.
        axis_id: 'face_X', 'edge_X' veya referans eksen adı ('Axis1').
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                _, _, face_objs, edge_objs = collect_geometry(model)

                model.ClearSelection2(True)
                for idx, fname in enumerate(feature_names):
                    feat = _find_feature_by_name(model, fname)
                    if feat is None:
                        return {"error": f"'{fname}' unsuru bulunamadı."}
                    feat.Select2(idx > 0, 4)  # Mark 4 = Pattern features

                akey = axis_id.strip().lower()
                sd_axis = select_data(model, mark=1)
                if akey in face_objs:
                    face_objs[akey].Select4(True, sd_axis)
                elif akey in edge_objs:
                    edge_objs[akey].Select4(True, sd_axis)
                else:
                    axis_feat = _find_feature_by_name(model, axis_id)
                    if axis_feat is None:
                        return {"error": f"'{axis_id}' ekseni/yüzü/kenarı bulunamadı."}
                    axis_feat.Select2(True, 1)

                fm = get(model, "FeatureManager")
                pat = fm.FeatureCircularPattern4(
                    int(count),
                    math.radians(float(total_angle_deg)),
                    bool(flip),
                    "NULL",
                    False,
                    bool(equal_spacing),
                    False,
                )
                model.ClearSelection2(True)
                if pat is None:
                    return {"error": "Circular Pattern oluşturulamadı. Eksen ve unsur seçimlerini kontrol et."}
                get(model, "EditRebuild3")
                return {
                    "created_feature": str(get(pat, "Name")),
                    "count": int(count),
                    "total_angle_deg": total_angle_deg,
                    "equal_spacing": equal_spacing,
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def mirror_features(
        mirror_plane: str,
        feature_names: list[str] | None = None,
        mirror_body: bool = False,
        merge: bool = True,
    ) -> dict:
        """
        Seçilen unsurları (veya mirror_body=True ise tüm katı gövdeyi) bir düzlem/yüz etrafında aynalar.
        Simetrik gimbal U-çatalları ve braketler için idealdir.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                plane_obj, plane_label, is_face = _find_plane_or_face(model, mirror_plane)

                model.ClearSelection2(True)
                if is_face:
                    plane_obj.Select4(False, select_data(model, 2))
                else:
                    plane_obj.Select2(False, 2)  # Mark 2 = Mirror plane

                if mirror_body:
                    bodies = model.GetBodies2(0, True) or ()
                    if not bodies:
                        return {"error": "Aynalanacak katı gövde bulunamadı."}
                    sd_body = select_data(model, mark=256)
                    for b in bodies:
                        b.Select2(True, sd_body)
                else:
                    if not feature_names:
                        return {"error": "mirror_body=False iken feature_names listesi verilmelidir."}
                    for fname in feature_names:
                        feat = _find_feature_by_name(model, fname)
                        if feat is None:
                            return {"error": f"'{fname}' unsuru bulunamadı."}
                        feat.Select2(True, 1)  # Mark 1 = Features to mirror

                fm = get(model, "FeatureManager")
                mfeat = fm.InsertMirrorFeature2(bool(mirror_body), False, bool(merge), False, 0)
                model.ClearSelection2(True)
                if mfeat is None:
                    return {"error": "Mirror unsuru oluşturulamadı."}
                get(model, "EditRebuild3")
                return {
                    "created_feature": str(get(mfeat, "Name")),
                    "mirror_plane": plane_label,
                    "mirror_body": mirror_body,
                }
            finally:
                pythoncom.CoUninitialize()

    # -----------------------------------------------------------------------
    # C) MALZEME & SIMULINK/SIMSCAPE ATALET TENSÖRÜ
    # -----------------------------------------------------------------------

    @mcp.tool
    def set_material(material_name: str, database: str = "") -> dict:
        """
        Açık parçaya malzeme atar (örn. '6061 Alloy', '7075-T6', 'AISI 304', 'ABS').
        Türkçe veya İngilizce SOLIDWORKS malzeme veritabanını otomatik tarayıp doğru adı bulur.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                if int(get(model, "GetType")) != 1:
                    return {"error": "Malzeme sadece Parça (.SLDPRT) belgelerine atanabilir."}

                db_to_use = database
                mat_to_use = material_name
                if not db_to_use:
                    found = _find_material_in_dbs(sw, material_name)
                    if found:
                        db_to_use, mat_to_use = found

                model.SetMaterialPropertyName2("", db_to_use, mat_to_use)
                get(model, "EditRebuild3")
                applied = str(get(model, "MaterialIdName") or "")
                return {
                    "requested": material_name,
                    "matched_name": mat_to_use,
                    "database": os.path.basename(db_to_use) if db_to_use else "default",
                    "applied_material_id": applied,
                    "ok": bool(applied),
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def get_inertia_and_mass() -> dict:
        """
        Parça veya montajın kütlesini, ağırlık merkezini (CoM), asal atalet momentlerini
        ve MATLAB/Simulink/Simscape Multibody'ye doğrudan girilebilecek SI (kg*m^2) 3x3 atalet tensörünü döner.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                mp = get(get(model, "Extension"), "CreateMassProperty2")
                if mp is None:
                    return {"error": "Kütle ve atalet özellikleri hesaplanamadı."}
                try:
                    mp.UseSystemUnits = True
                except Exception:
                    pass
                try:
                    get(mp, "Recalculate")
                except Exception:
                    pass

                mass_kg = float(get(mp, "Mass"))
                com = get(mp, "CenterOfMass")
                pmoi = get(mp, "PrincipalMomentsOfInertia")
                moi = mp.GetMomentOfInertia(0)  # Center of Mass, output CS aligned (kg*m^2)

                tensor = None
                if moi and len(moi) >= 9:
                    tensor = {
                        "Ixx": round(float(moi[0]), 9),
                        "Iyy": round(float(moi[4]), 9),
                        "Izz": round(float(moi[8]), 9),
                        "Ixy": round(float(moi[1]), 9),
                        "Ixz": round(float(moi[2]), 9),
                        "Iyz": round(float(moi[5]), 9),
                    }

                return {
                    "document": str(get(model, "GetTitle")),
                    "material": str(get(model, "MaterialIdName") or "unspecified") if int(get(model, "GetType")) == 1 else "assembly",
                    "mass_kg": round(mass_kg, 6),
                    "mass_g": round(mass_kg * 1000.0, 3),
                    "volume_cm3": round(float(get(mp, "Volume")) * 1_000_000.0, 3),
                    "center_of_mass_mm": [mm(com[0]), mm(com[1]), mm(com[2])] if com else None,
                    "principal_moments_kg_m2": [round(float(x), 9) for x in pmoi] if pmoi else None,
                    "inertia_tensor_at_com_kg_m2": tensor,
                }
            finally:
                pythoncom.CoUninitialize()

    # -----------------------------------------------------------------------
    # D) MONTAJ (.SLDASM) ARAÇLARI (ÇAKIŞMA KONTROLÜ & BİLEŞEN YÖNETİMİ)
    # -----------------------------------------------------------------------


    @mcp.tool
    def create_new_assembly() -> dict:
        """SOLIDWORKS i?inde varsay?lan ?ablonla yeni bo? bir Montaj (.SLDASM) belgesi a?ar."""
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, _ = connect(require_doc=False)
                model = get(sw, "NewAssembly")
                if model is None:
                    return {"error": "Yeni montaj olu?turulamad?. Varsay?lan montaj ?ablonu ayarl? m??"}
                return {"created": True, "document": str(get(model, "GetTitle"))}
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def list_assembly_components(top_level_only: bool = False) -> dict:
        """Açık montaj (.SLDASM) içindeki tüm parçaları, dosya yollarını, sabit/yüzer ve bastırılmış durumlarını listeler."""
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                if int(get(model, "GetType")) != 2:
                    return {"error": "Bu araç sadece Montaj (.SLDASM) belgelerinde çalışır."}

                comps = model.GetComponents(bool(top_level_only)) or ()
                items = []
                for c in comps:
                    items.append(
                        {
                            "name": str(get(c, "Name2")),
                            "path": str(get(c, "GetPathName")),
                            "suppressed": bool(get(c, "IsSuppressed")),
                            "fixed": bool(get(c, "IsFixed")),
                            "hidden": bool(c.IsHidden(False)) if hasattr(c, "IsHidden") else False,
                        }
                    )
                return {
                    "assembly": str(get(model, "GetTitle")),
                    "component_count": len(items),
                    "components": items,
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def check_assembly_interference(treat_coincidence_as_interference: bool = False) -> dict:
        """
        Açık montajda (.SLDASM) çakışma analizi (Interference Detection) çalıştırır.
        Gimbal Pitch/Roll hareketlerinde hangi iki parçanın kaç mm^3 çakıştığını raporlar.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                _, model = connect(require_doc=True)
                if int(get(model, "GetType")) != 2:
                    return {"error": "Çakışma analizi sadece Montaj (.SLDASM) belgelerinde çalışır."}

                mgr = get(model, "InterferenceDetectionManager")
                mgr.TreatCoincidenceAsInterference = bool(treat_coincidence_as_interference)
                mgr.TreatSubAssembliesAsComponents = True
                mgr.IncludeMultibodyPartInterferences = True
                try:
                    raw_ints = get(mgr, "GetInterferences") or ()
                    collisions = []
                    for idx, inf in enumerate(raw_ints):
                        vol_mm3 = round(float(get(inf, "Volume")) * 1_000_000_000.0, 4)
                        c_objs = get(inf, "Components") or ()
                        c_names = [str(get(c, "Name2")) for c in c_objs]
                        collisions.append(
                            {
                                "id": idx + 1,
                                "components": c_names,
                                "volume_mm3": vol_mm3,
                            }
                        )
                    return {
                        "assembly": str(get(model, "GetTitle")),
                        "has_interference": len(collisions) > 0,
                        "interference_count": len(collisions),
                        "interferences": collisions,
                    }
                finally:
                    try:
                        get(mgr, "Done")
                    except Exception:
                        pass
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def insert_assembly_component(
        part_path: str,
        x_mm: float = 0.0,
        y_mm: float = 0.0,
        z_mm: float = 0.0,
    ) -> dict:
        """Açık montaja (.SLDASM) verilen dosya yolundaki .SLDPRT veya .SLDASM bileşenini ekler."""
        import pythoncom

        abs_path = os.path.abspath(os.path.expanduser(part_path))
        if not os.path.isfile(abs_path):
            return {"error": f"Dosya bulunamadı: {abs_path}"}

        ext = os.path.splitext(abs_path)[1].lower()
        doc_type = 2 if ext == ".sldasm" else 1

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                if int(get(model, "GetType")) != 2:
                    return {"error": "Bileşen ekleme sadece Montaj (.SLDASM) belgelerinde çalışır."}

                asm_title = str(get(model, "GetTitle"))
                opened_temp = False
                if sw.GetOpenDocumentByName(abs_path) is None:
                    sw.OpenDoc(abs_path, doc_type)
                    opened_temp = True

                sw.ActivateDoc(asm_title)
                comp = model.AddComponent5(
                    abs_path, 0, "", False, "", m(x_mm), m(y_mm), m(z_mm)
                )
                if opened_temp:
                    try:
                        sw.CloseDoc(abs_path)
                    except Exception:
                        pass

                if comp is None:
                    return {"error": "Bileşen montaja eklenemedi."}
                get(model, "ViewZoomtofit2")
                return {
                    "inserted": str(get(comp, "Name2")),
                    "path": abs_path,
                    "position_mm": [x_mm, y_mm, z_mm],
                }
            finally:
                pythoncom.CoUninitialize()


    # -----------------------------------------------------------------------
    # E) MONTAJ B?LE?EN GEOMETR?S? & OTOMAT?K MATE (CONCENTRIC / COINCIDENT / DISTANCE)
    # -----------------------------------------------------------------------

    def _find_assembly_component(model: Any, comp_name: str) -> Any:
        comps = model.GetComponents(False) or ()
        target = comp_name.strip().lower()
        exact = None
        partials = []
        for c in comps:
            cname = str(get(c, "Name2"))
            cl = cname.strip().lower()
            if cl == target:
                exact = c
                break
            if target in cl:
                partials.append((cname, c))
        if exact is not None:
            return exact
        if len(partials) == 1:
            return partials[0][1]
        available = [str(get(c, "Name2")) for c in comps]
        if len(partials) > 1:
            raise ValueError(
                f"'{comp_name}' birden fazla bile?enle e?le?ti: {[p[0] for p in partials]}. Tam ad?n? yaz."
            )
        raise ValueError(f"'{comp_name}' montajda bulunamad?. Mevcut bile?enler: {available}")

    def _transform_point_and_vec(sw: Any, comp: Any, pt: list[float] | None, vec: list[float] | None):
        import pythoncom
        from win32com.client import VARIANT

        out_pt, out_vec = pt, vec
        try:
            xform = get(comp, "Transform2")
            if xform is None:
                return out_pt, out_vec
            math_util = get(sw, "GetMathUtility")
            if pt is not None:
                mp = math_util.CreatePoint(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(pt[0]), float(pt[1]), float(pt[2])]))
                mp = mp.MultiplyTransform(xform)
                arr = get(mp, "ArrayData")
                out_pt = [float(arr[0]), float(arr[1]), float(arr[2])]
            if vec is not None:
                mv = math_util.CreateVector(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(vec[0]), float(vec[1]), float(vec[2])]))
                mv = mv.MultiplyTransform(xform)
                arr = get(mv, "ArrayData")
                out_vec = [float(arr[0]), float(arr[1]), float(arr[2])]
        except Exception:
            pass
        return out_pt, out_vec

    def _axis_str(v: list[float], signed: bool = False) -> str:
        x, y, z = float(v[0]), float(v[1]), float(v[2])
        mag = math.sqrt(x * x + y * y + z * z)
        if mag < 1e-9:
            return "none"
        nx, ny, nz = x / mag, y / mag, z / mag
        if abs(nx) > 0.999:
            return ("+X" if nx > 0 else "-X") if signed else "X"
        if abs(ny) > 0.999:
            return ("+Y" if ny > 0 else "-Y") if signed else "Y"
        if abs(nz) > 0.999:
            return ("+Z" if nz > 0 else "-Z") if signed else "Z"
        return "diagonal"

    def _collect_comp_geometry(sw: Any, comp: Any, include_edges: bool = False):
        faces_info: list[dict[str, Any]] = []
        edges_info: list[dict[str, Any]] = []
        face_objs: dict[str, Any] = {}
        edge_objs: dict[str, Any] = {}
        planes: list[tuple[str, Any]] = []
        axes: list[tuple[str, Any]] = []

        feat = get(comp, "FirstFeature")
        while feat is not None:
            ftype = str(get(feat, "GetTypeName2"))
            fname = str(get(feat, "Name"))
            if ftype == "RefPlane":
                planes.append((fname, feat))
            elif ftype == "RefAxis":
                axes.append((fname, feat))
            feat = get(feat, "GetNextFeature")

        bodies = comp.GetBodies2(0) or ()  # 0 = swSolidBody
        f_idx = 0
        e_idx = 0
        for body in bodies:
            for face in (get(body, "GetFaces") or ()):
                fid = f"face_{f_idx}"
                f_idx += 1
                face_objs[fid] = face

                surf = get(face, "GetSurface")
                is_plane = bool(get(surf, "IsPlane"))
                is_cyl = bool(get(surf, "IsCylinder"))
                stype = "plane" if is_plane else ("cylinder" if is_cyl else "other")

                info: dict[str, Any] = {
                    "id": fid,
                    "type": stype,
                    "area_mm2": round(float(get(face, "GetArea")) * 1_000_000.0, 2),
                }
                try:
                    box = get(face, "GetBox")
                    local_c = [(box[0] + box[3]) / 2.0, (box[1] + box[4]) / 2.0, (box[2] + box[5]) / 2.0]
                    world_c, _ = _transform_point_and_vec(sw, comp, local_c, None)
                    info["center_mm"] = [mm(world_c[0]), mm(world_c[1]), mm(world_c[2])]
                except Exception:
                    pass

                if is_plane:
                    try:
                        norm = get(face, "Normal")
                        _, world_n = _transform_point_and_vec(sw, comp, None, [norm[0], norm[1], norm[2]])
                        info["normal"] = [round(world_n[0], 4), round(world_n[1], 4), round(world_n[2], 4)]
                        info["direction"] = _axis_str(world_n, signed=True)
                    except Exception:
                        pass
                elif is_cyl:
                    try:
                        cp = get(surf, "CylinderParams")
                        origin_pt = [cp[0], cp[1], cp[2]]
                        axis_vec = [cp[3], cp[4], cp[5]]
                        world_o, world_a = _transform_point_and_vec(sw, comp, origin_pt, axis_vec)
                        info["radius_mm"] = mm(cp[6])
                        info["diameter_mm"] = round(mm(cp[6]) * 2.0, 4)
                        info["axis_origin_mm"] = [mm(world_o[0]), mm(world_o[1]), mm(world_o[2])]
                        info["axis_vector"] = [round(world_a[0], 4), round(world_a[1], 4), round(world_a[2], 4)]
                        info["axis"] = _axis_str(world_a, signed=False)
                    except Exception:
                        pass

                faces_info.append(info)

            if include_edges:
                for edge in (get(body, "GetEdges") or ()):
                    eid = f"edge_{e_idx}"
                    e_idx += 1
                    edge_objs[eid] = edge
                    curve = get(edge, "GetCurve")
                    is_circle = bool(get(curve, "IsCircle"))
                    is_line = bool(get(curve, "IsLine"))
                    einfo: dict[str, Any] = {
                        "id": eid,
                        "type": "circle" if is_circle else ("line" if is_line else "curve"),
                    }
                    if is_circle:
                        try:
                            cp = get(curve, "CircleParams")
                            world_c, world_a = _transform_point_and_vec(sw, comp, [cp[0], cp[1], cp[2]], [cp[3], cp[4], cp[5]])
                            einfo["center_mm"] = [mm(world_c[0]), mm(world_c[1]), mm(world_c[2])]
                            einfo["axis"] = _axis_str(world_a, signed=False)
                            einfo["radius_mm"] = mm(cp[6])
                            einfo["diameter_mm"] = round(mm(cp[6]) * 2.0, 4)
                        except Exception:
                            pass
                    edges_info.append(einfo)

        return faces_info, edges_info, face_objs, edge_objs, planes, axes

    def _select_comp_entity_for_mate(sw: Any, model: Any, comp: Any, entity_ref: str, append: bool) -> str:
        import pythoncom
        from win32com.client import VARIANT

        key = entity_ref.strip().lower()
        need_edges = key.startswith("edge_")
        _, _, face_objs, edge_objs, planes, axes = _collect_comp_geometry(sw, comp, include_edges=need_edges)
        sd = select_data(model, mark=1)

        if key in face_objs:
            if not face_objs[key].Select4(append, sd):
                raise RuntimeError(f"'{entity_ref}' y?z? se?ilemedi.")
            return f"{get(comp, 'Name2')}:{key}"

        if key in edge_objs:
            if not edge_objs[key].Select4(append, sd):
                raise RuntimeError(f"'{entity_ref}' kenar? se?ilemedi.")
            return f"{get(comp, 'Name2')}:{key}"

        target_feat = None
        target_name = None
        sel_type = "PLANE"

        if key in plane_index_map and len(planes) > plane_index_map[key]:
            target_name, target_feat = planes[plane_index_map[key]]
            sel_type = "PLANE"
        else:
            for pname, pfeat in planes:
                if pname.strip().lower() == key:
                    target_name, target_feat = pname, pfeat
                    sel_type = "PLANE"
                    break
            if target_feat is None:
                for aname, afeat in axes:
                    if aname.strip().lower() == key:
                        target_name, target_feat = aname, afeat
                        sel_type = "AXIS"
                        break

        if target_feat is None:
            raise ValueError(
                f"'{entity_ref}' eleman? '{get(comp, 'Name2')}' i?inde bulunamad?. "
                f"?nce list_component_entities ile y?z/d?zlem/eksen adlar?n? kontrol et."
            )

        ok = bool(target_feat.Select2(append, 1))
        if not ok:
            asm_title = os.path.splitext(str(get(model, "GetTitle")))[0]
            comp_full = str(get(comp, "Name2"))
            null_callout = VARIANT(pythoncom.VT_DISPATCH, None)
            ok = bool(
                model.Extension.SelectByID2(
                    f"{target_name}@{comp_full}@{asm_title}",
                    sel_type,
                    0.0,
                    0.0,
                    0.0,
                    append,
                    1,
                    null_callout,
                    0,
                )
            )
        if not ok:
            raise RuntimeError(f"'{target_name}' ({sel_type}) mate i?in se?ilemedi.")
        return f"{get(comp, 'Name2')}:{target_name}"

    @mcp.tool
    def list_component_entities(
        component_name: str,
        only_type: str = "all",
        include_edges: bool = False,
    ) -> dict:
        """
        A??k montajdaki (.SLDASM) bir bile?enin d?zlem/silindir y?zlerini (face_0, face_1...),
        referans d?zlemlerini ve referans eksenlerini montaj koordinatlar?yla listeler.
        only_type: 'all', 'plane' veya 'cylinder'. add_assembly_mate ?ncesinde kullan.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                if int(get(model, "GetType")) != 2:
                    return {"error": "Bu ara? sadece Montaj (.SLDASM) belgelerinde ?al???r."}

                comp = _find_assembly_component(model, component_name)
                faces_info, edges_info, _, _, planes, axes = _collect_comp_geometry(
                    sw, comp, include_edges=include_edges
                )
                filt = only_type.strip().lower()
                if filt in ("plane", "cylinder"):
                    faces_info = [f for f in faces_info if f["type"] == filt]

                out: dict[str, Any] = {
                    "component": str(get(comp, "Name2")),
                    "planes": [p[0] for p in planes],
                    "axes": [a[0] for a in axes],
                    "face_count": len(faces_info),
                    "faces": faces_info,
                }
                if include_edges:
                    out["edge_count"] = len(edges_info)
                    out["edges"] = edges_info
                return out
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def add_assembly_mate(
        mate_type: str,
        comp1_name: str,
        entity1: str,
        comp2_name: str,
        entity2: str,
        distance_mm: float = 0.0,
        alignment: str = "closest",
        flip: bool = False,
        lock_rotation: bool = False,
    ) -> dict:
        """
        Kullan?c? onay?yla a??k montajdaki (.SLDASM) iki bile?enin se?ilen y?z, d?zlem veya eksenleri
        aras?na montaj ili?kisi (Mate) ekler.
        mate_type: 'concentric', 'coincident', 'distance' (ayr?ca 'parallel', 'perpendicular').
        entity1 / entity2: list_component_entities ??kt?s?ndan 'face_X', 'edge_X', d?zlem ('front', 'Front Plane') veya eksen ('Axis1').
        alignment: 'closest', 'aligned' veya 'anti_aligned'.
        """
        import pythoncom
        from win32com.client import VARIANT

        mtype_key = mate_type.strip().lower()
        mate_const_map = {
            "coincident": ("swMateCOINCIDENT", 0),
            "concentric": ("swMateCONCENTRIC", 1),
            "perpendicular": ("swMatePERPENDICULAR", 2),
            "parallel": ("swMatePARALLEL", 3),
            "distance": ("swMateDISTANCE", 5),
        }
        if mtype_key not in mate_const_map:
            return {"error": f"Ge?ersiz mate_type '{mate_type}'. Ge?erliler: {sorted(mate_const_map.keys())}"}

        align_key = alignment.strip().lower()
        align_const_map = {
            "aligned": ("swMateAlignALIGNED", 0),
            "anti_aligned": ("swMateAlignANTI_ALIGNED", 1),
            "closest": ("swMateAlignCLOSEST", 2),
        }
        if align_key not in align_const_map:
            return {"error": f"Ge?ersiz alignment '{alignment}'. Ge?erliler: aligned, anti_aligned, closest"}

        mate_err_labels = {
            0: "unknown_or_ok",
            1: "no_error",
            2: "incorrect_mate_type",
            3: "incorrect_alignment",
            4: "incorrect_selections",
            5: "over_defined_assembly",
        }

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                if int(get(model, "GetType")) != 2:
                    return {"error": "Mate ekleme sadece Montaj (.SLDASM) belgelerinde ?al???r."}

                comp1 = _find_assembly_component(model, comp1_name)
                comp2 = _find_assembly_component(model, comp2_name)

                model.ClearSelection2(True)
                lbl1 = _select_comp_entity_for_mate(sw, model, comp1, entity1, append=False)
                lbl2 = _select_comp_entity_for_mate(sw, model, comp2, entity2, append=True)

                sel_mgr = get(model, "SelectionManager")
                sel_count = int(sel_mgr.GetSelectedObjectCount2(-1))
                if sel_count < 2:
                    model.ClearSelection2(True)
                    return {"error": f"Mate i?in 2 eleman se?ilmeli ama {sel_count} eleman se?ilebildi ({lbl1}, {lbl2})."}

                cname, cfb = mate_const_map[mtype_key]
                aname, afb = align_const_map[align_key]
                sw_mtype = sw_const(sw, cname, cfb)
                sw_align = sw_const(sw, aname, afb)

                dist_m = m(distance_mm) if mtype_key == "distance" else 0.0
                err_status = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)

                mate = model.AddMate5(
                    sw_mtype,            # MateTypeFromEnum
                    sw_align,            # AlignFromEnum
                    bool(flip),          # Flip
                    dist_m,              # Distance (m)
                    dist_m,              # DistanceAbsUpperLimit (m)
                    dist_m,              # DistanceAbsLowerLimit (m)
                    1.0,                 # GearRatioNumerator
                    1.0,                 # GearRatioDenominator
                    0.0,                 # Angle (rad)
                    0.0,                 # AngleAbsUpperLimit
                    0.0,                 # AngleAbsLowerLimit
                    False,               # ForPositioningOnly
                    bool(lock_rotation), # LockRotation
                    0,                   # WidthMateOption
                    err_status,          # ErrorStatus (ByRef)
                )
                model.ClearSelection2(True)
                err_code = int(err_status.value)

                if mate is None:
                    return {
                        "ok": False,
                        "error": f"Mate olu?turulamad? ({mate_err_labels.get(err_code, f'code_{err_code}')}).",
                        "error_code": err_code,
                        "entities": [lbl1, lbl2],
                    }

                get(model, "EditRebuild3")
                mate_name = "Mate"
                for attr in ("Name", "GetName"):
                    try:
                        mate_name = str(get(mate, attr))
                        break
                    except Exception:
                        pass
                if mate_name == "Mate":
                    try:
                        mf = get(mate, "MateFeature")
                        if mf is not None:
                            mate_name = str(get(mf, "Name"))
                    except Exception:
                        pass

                return {
                    "ok": True,
                    "mate_name": mate_name,
                    "mate_type": mtype_key,
                    "entities": [lbl1, lbl2],
                    "alignment": align_key,
                    "distance_mm": distance_mm if mtype_key == "distance" else None,
                    "lock_rotation": lock_rotation if mtype_key == "concentric" else None,
                    "status": mate_err_labels.get(err_code, f"code_{err_code}"),
                }
            finally:
                pythoncom.CoUninitialize()
