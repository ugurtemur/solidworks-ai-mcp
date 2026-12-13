import io
import math
import os
import tempfile
import xml.etree.ElementTree as ET
from typing import Any

from fastmcp.utilities.types import Image as McpImage


def register_fea_tools(
    mcp: Any,
    lock: Any,
    get: Any,
    mm: Any,
    m: Any,
    connect: Any,
    collect_geometry: Any,
    plane_index_map: dict[str, int],
    view_id_map: dict[str, int],
) -> None:
    """SOLIDWORKS Simulation (FEA) araçlarını MCP sunucusuna kaydeder."""

    cw_const_cache: dict[str, int] = {}

    def _cw_const(sw: Any, name: str, fallback: int | None = None) -> int:
        """Kurulu SOLIDWORKS Simulation dizinindeki cosworks.tlb/dll dosyasından enum sabitini okur."""
        if name in cw_const_cache:
            return cw_const_cache[name]

        if not cw_const_cache:
            import pythoncom

            exe_dir = str(get(sw, "GetExecutablePath") or "")
            candidates = [
                os.path.join(exe_dir, "Simulation", "cosworks.tlb"),
                os.path.join(exe_dir, "Simulation", "cosworks.dll"),
                os.path.join(exe_dir, "cosworks.tlb"),
            ]
            for cpath in candidates:
                if not os.path.exists(cpath):
                    continue
                try:
                    tlib = pythoncom.LoadTypeLib(cpath)
                    for i in range(tlib.GetTypeInfoCount()):
                        ti = tlib.GetTypeInfo(i)
                        attr = ti.GetTypeAttr()
                        if attr.typekind == 0:  # TKIND_ENUM
                            for v in range(attr.cVars):
                                vd = ti.GetVarDesc(v)
                                var_name = ti.GetNames(vd.memid)[0]
                                cw_const_cache[var_name] = int(vd.value)
                    if cw_const_cache:
                        break
                except Exception:
                    continue

        if name in cw_const_cache:
            return cw_const_cache[name]
        if fallback is not None:
            return fallback
        raise ValueError(f"SOLIDWORKS Simulation sabiti bulunamadı: {name}")

    def _get_cosworks(sw: Any) -> Any:
        addin = sw.GetAddInObject("SldWorks.Simulation")
        if addin is None:
            exe_dir = str(get(sw, "GetExecutablePath") or "")
            for rel in (
                os.path.join("Simulation", "cosworks.dll"),
                os.path.join("Simulation", "cwaddin.dll"),
            ):
                dll = os.path.join(exe_dir, rel)
                if os.path.isfile(dll):
                    try:
                        sw.LoadAddIn(dll)
                    except Exception:
                        pass
            addin = sw.GetAddInObject("SldWorks.Simulation")

        if addin is None:
            raise RuntimeError(
                "SOLIDWORKS Simulation eklentisi aktif değil. SOLIDWORKS içinde "
                "Tools -> Add-Ins (Araçlar -> Eklentiler) menüsünden 'SOLIDWORKS Simulation' "
                "kutucuğunu işaretleyip tekrar dene."
            )
        cw = get(addin, "CosmosWorks")
        if cw is None:
            raise RuntimeError("CosmosWorks API nesnesi alınamadı.")
        return cw

    def _get_study_mgr(sw: Any) -> tuple[Any, Any]:
        cw = _get_cosworks(sw)
        cw_doc = get(cw, "ActiveDoc")
        if cw_doc is None:
            raise RuntimeError("Aktif belge Simulation tarafında açılamadı.")
        sm = get(cw_doc, "StudyManager")
        if sm is None:
            raise RuntimeError("StudyManager alınamadı.")
        return cw_doc, sm

    def _find_study(sm: Any, study_name: str | None = None) -> tuple[int, Any]:
        count = int(get(sm, "StudyCount") or 0)
        if count == 0:
            raise ValueError("Aktif belgede hiç FEA etüdü yok. Önce fea_create_study çağır.")

        if not study_name:
            idx = int(get(sm, "ActiveStudy"))
            if idx < 0 or idx >= count:
                idx = 0
            return idx, sm.GetStudy(idx)

        target = study_name.strip().lower()
        for i in range(count):
            st = sm.GetStudy(i)
            if st is not None and str(get(st, "Name")).strip().lower() == target:
                try:
                    sm.ActiveStudy = i
                except Exception:
                    pass
                return i, st

        names = [str(get(sm.GetStudy(i), "Name")) for i in range(count) if sm.GetStudy(i) is not None]
        raise ValueError(f"'{study_name}' etüdü bulunamadı. Mevcut etütler: {names}")

    def _to_disp_array(objs: list[Any]) -> Any:
        import pythoncom
        from win32com.client import VARIANT

        raw = [o._oleobj_ if hasattr(o, "_oleobj_") else o for o in objs]
        return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, raw)

    def _null_disp() -> Any:
        import pythoncom
        from win32com.client import VARIANT

        return VARIANT(pythoncom.VT_DISPATCH, None)

    def _byref_i4(init: int = 0) -> Any:
        import pythoncom
        from win32com.client import VARIANT

        return VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, init)

    def _resolve_faces_for_fea(
        model: Any,
        face_ids: list[str],
        component_name: str | None = None,
    ) -> list[Any]:
        doc_type = int(get(model, "GetType"))
        if doc_type == 1:
            _, _, face_objs, _ = collect_geometry(model)
            out = []
            for fid in face_ids:
                k = fid.strip().lower()
                if k not in face_objs:
                    raise ValueError(f"'{fid}' yüzü bulunamadı. Önce list_faces_and_edges çağır.")
                out.append(face_objs[k])
            return out

        if doc_type == 2:
            if not component_name:
                raise ValueError("Montajda (.SLDASM) FEA yüzü seçmek için component_name verilmelidir.")
            comps = model.GetComponents(False) or ()
            target = component_name.strip().lower()
            comp = None
            for c in comps:
                if str(get(c, "Name2")).strip().lower() == target or target in str(get(c, "Name2")).strip().lower():
                    comp = c
                    break
            if comp is None:
                raise ValueError(f"'{component_name}' bileşeni montajda bulunamadı.")
            faces = []
            for body in (comp.GetBodies2(0) or ()):
                for f in (get(body, "GetFaces") or ()):
                    faces.append(f)
            face_map = {f"face_{i}": f for i, f in enumerate(faces)}
            out = []
            for fid in face_ids:
                k = fid.strip().lower()
                if k not in face_map:
                    raise ValueError(f"'{fid}' yüzü '{component_name}' içinde bulunamadı.")
                out.append(face_map[k])
            return out

        raise RuntimeError("FEA sadece Parça (.SLDPRT) veya Montaj (.SLDASM) belgelerinde çalışır.")

    def _resolve_direction_ref(model: Any, ref_name: str) -> tuple[int, Any]:
        """Yön referansını çözer -> (RefDirType, COM nesnesi). 2 = face veya plane."""
        key = ref_name.strip().lower()
        if key.startswith("face_"):
            _, _, face_objs, _ = collect_geometry(model)
            if key in face_objs:
                return 2, face_objs[key]
            raise ValueError(f"'{ref_name}' yüzü bulunamadı.")

        planes = []
        feat = get(model, "FirstFeature")
        while feat is not None:
            if str(get(feat, "GetTypeName2")) == "RefPlane":
                planes.append(feat)
            feat = get(feat, "GetNextFeature")

        if key in plane_index_map and len(planes) > plane_index_map[key]:
            return 2, planes[plane_index_map[key]]
        for p in planes:
            if str(get(p, "Name")).strip().lower() == key:
                return 2, p

        raise ValueError(f"'{ref_name}' yön referansı bulunamadı.")

    def _lookup_yield_strength_mpa(sw: Any, model: Any) -> tuple[str, float | None]:
        """Atanmış malzemenin akma dayanımını (.sldmat XML üzerinden MPa cinsinden) bulur."""
        if int(get(model, "GetType")) != 1:
            return "assembly", None
        mat_id = str(get(model, "MaterialIdName") or "")
        if not mat_id:
            return "unspecified", None

        parts = mat_id.split("|")
        mat_name = parts[1].strip() if len(parts) >= 2 else mat_id.strip()
        exe_dir = str(get(sw, "GetExecutablePath") or "")
        lang_dir = os.path.join(exe_dir, "lang")
        if not os.path.isdir(lang_dir):
            return mat_name, None

        for root, _, files in os.walk(lang_dir):
            for fname in files:
                if not fname.lower().endswith(".sldmat"):
                    continue
                fpath = os.path.join(root, fname)
                try:
                    tree = ET.parse(fpath)
                    for elem in tree.iter("material"):
                        if elem.attrib.get("name", "").strip().lower() == mat_name.lower():
                            props = elem.find("physicalproperties")
                            if props is not None:
                                for tag in ("SIGYLD", "SIGXT"):
                                    node = props.find(tag)
                                    if node is not None and "value" in node.attrib:
                                        val_pa = float(node.attrib["value"])
                                        if val_pa > 0:
                                            return mat_name, round(val_pa / 1e6, 3)
                except Exception:
                    continue
        return mat_name, None

    def _study_type_label(code: int) -> str:
        return {
            0: "static",
            1: "frequency",
            2: "buckling",
            3: "thermal",
            4: "drop_test",
            5: "fatigue",
            6: "nonlinear",
            7: "linear_dynamic",
            8: "pressure_vessel",
            13: "topology",
        }.get(code, f"type_{code}")

    # -----------------------------------------------------------------------
    # 1) FEA DURUM & ETÜT YÖNETİMİ
    # -----------------------------------------------------------------------

    @mcp.tool
    def fea_check_status() -> dict:
        """
        SOLIDWORKS Simulation (FEA) eklentisinin aktif olup olmadığını kontrol eder,
        atanmış malzemeyi ve belgedeki mevcut FEA etütlerini listeler.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                cw_doc, sm = _get_study_mgr(sw)
                count = int(get(sm, "StudyCount") or 0)
                active_idx = int(get(sm, "ActiveStudy"))
                studies = []
                for i in range(count):
                    st = sm.GetStudy(i)
                    if st is None:
                        continue
                    has_res = False
                    try:
                        has_res = get(st, "Results") is not None
                    except Exception:
                        pass
                    studies.append(
                        {
                            "index": i,
                            "name": str(get(st, "Name")),
                            "type": _study_type_label(int(get(st, "AnalysisType"))),
                            "is_active": i == active_idx,
                            "has_results": has_res,
                        }
                    )
                mat_name, yield_mpa = _lookup_yield_strength_mpa(sw, model)
                return {
                    "simulation_ready": True,
                    "document": str(get(model, "GetTitle")),
                    "material": mat_name,
                    "yield_strength_mpa": yield_mpa,
                    "study_count": len(studies),
                    "studies": studies,
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def fea_create_study(study_name: str = "Static_AI", study_type: str = "static") -> dict:
        """
        Yeni bir FEA etüdü oluşturur (veya aynı isimde etüt varsa onu aktif eder).
        study_type: 'static', 'frequency', 'buckling' veya 'thermal'.
        """
        import pythoncom

        type_map = {
            "static": ("swsAnalysisStudyTypeStatic", 0),
            "frequency": ("swsAnalysisStudyTypeFrequency", 1),
            "modal": ("swsAnalysisStudyTypeFrequency", 1),
            "buckling": ("swsAnalysisStudyTypeBuckling", 2),
            "thermal": ("swsAnalysisStudyTypeThermal", 3),
        }
        key = study_type.strip().lower()
        if key not in type_map:
            return {"error": f"Geçersiz study_type '{study_type}'. Geçerliler: static, frequency, buckling, thermal"}

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                _, sm = _get_study_mgr(sw)

                # Aynı isimde etüt varsa direkt aktif et
                count = int(get(sm, "StudyCount") or 0)
                for i in range(count):
                    st = sm.GetStudy(i)
                    if st is not None and str(get(st, "Name")).strip().lower() == study_name.strip().lower():
                        sm.ActiveStudy = i
                        return {
                            "created": False,
                            "activated_existing": True,
                            "study_name": str(get(st, "Name")),
                            "study_type": _study_type_label(int(get(st, "AnalysisType"))),
                        }

                cname, cfb = type_map[key]
                sws_type = _cw_const(sw, cname, cfb)
                err = _byref_i4(0)
                study = sm.CreateNewStudy3(study_name, sws_type, 0, err)
                err_code = int(err.value)
                if study is None:
                    return {
                        "created": False,
                        "error": (
                            f"'{study_name}' ({key}) etüdü oluşturulamadı (error_code={err_code}). "
                            "SOLIDWORKS Premium lisansında Static her zaman açıktır; Frequency/Buckling "
                            "için Simulation Professional lisansı gerekebilir."
                        ),
                    }
                new_idx = int(get(sm, "StudyCount")) - 1
                if new_idx >= 0:
                    sm.ActiveStudy = new_idx
                return {
                    "created": True,
                    "study_name": str(get(study, "Name")),
                    "study_type": key,
                    "error_code": err_code,
                }
            finally:
                pythoncom.CoUninitialize()

    # -----------------------------------------------------------------------
    # 2) MESNETLER (FIXTURES) VE YÜKLER (FORCE / PRESSURE / GRAVITY-SHOCK)
    # -----------------------------------------------------------------------

    @mcp.tool
    def fea_add_fixture(
        study_name: str,
        face_ids: list[str],
        fixture_type: str = "fixed",
        component_name: str | None = None,
    ) -> dict:
        """
        Kullanıcı onayıyla FEA etüdündeki seçilen yüzlere mesnet (Fixture) ekler.
        fixture_type: 'fixed' (sabit geometri), 'immovable', 'roller_slider', 'fixed_hinge'.
        """
        import pythoncom

        fix_map = {
            "fixed": ("swsRestraintTypeFixed", 0),
            "immovable": ("swsRestraintTypeImmovable", 1),
            "roller_slider": ("swsRestraintTypeRollerOrSlider", 5),
            "fixed_hinge": ("swsRestraintTypeFixedHinge", 6),
        }
        fkey = fixture_type.strip().lower()
        if fkey not in fix_map:
            return {"error": f"Geçersiz fixture_type '{fixture_type}'. Geçerliler: {sorted(fix_map.keys())}"}

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                _, sm = _get_study_mgr(sw)
                _, study = _find_study(sm, study_name)
                faces = _resolve_faces_for_fea(model, face_ids, component_name)
                lrm = get(study, "LoadsAndRestraintsManager")

                cname, cfb = fix_map[fkey]
                rtype = _cw_const(sw, cname, cfb)
                err = _byref_i4(0)
                restraint = lrm.AddRestraint(rtype, _to_disp_array(faces), _null_disp(), err)
                err_code = int(err.value)
                if restraint is None or err_code != 0:
                    return {"ok": False, "error": f"Mesnet eklenemedi (error_code={err_code})."}
                return {
                    "ok": True,
                    "study_name": str(get(study, "Name")),
                    "fixture_name": str(get(restraint, "Name")),
                    "fixture_type": fkey,
                    "faces": face_ids,
                }
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def fea_add_load(
        study_name: str,
        face_ids: list[str],
        load_type: str = "force",
        magnitude: float = 100.0,
        direction_ref: str | None = None,
        vector_components: list[float] | None = None,
        reverse: bool = False,
        per_item: bool = False,
        component_name: str | None = None,
    ) -> dict:
        """
        Kullan?c? onay?yla se?ilen y?zlere Kuvvet (load_type='force', birim: Newton) veya
        Bas?n? (load_type='pressure', birim: MPa) y?k? ekler.
        Y?ze dik kuvvet i?in direction_ref=None b?rak; belirli d?zlem/y?z y?n?nde bile?enli kuvvet i?in
        direction_ref='top' (veya 'face_0') ve vector_components=[F_dir1, F_dir2, F_normal] ver.
        """
        import pythoncom
        from win32com.client import VARIANT

        lkey = load_type.strip().lower()
        if lkey not in ("force", "pressure"):
            return {"error": "load_type 'force' (Newton) veya 'pressure' (MPa) olmal?d?r."}

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                _, sm = _get_study_mgr(sw)
                _, study = _find_study(sm, study_name)
                faces = _resolve_faces_for_fea(model, face_ids, component_name)
                lrm = get(study, "LoadsAndRestraintsManager")
                err = _byref_i4(0)

                if lkey == "pressure":
                    ptype = _cw_const(sw, "swsPressureTypeNormal", 0)
                    pres = lrm.AddPressure(ptype, _to_disp_array(faces), _null_disp(), err)
                    err_code = int(err.value)
                    if pres is None or err_code != 0:
                        return {"ok": False, "error": f"Bas?n? eklenemedi (error_code={err_code})."}
                    get(pres, "PressureBeginEdit")
                    pres.Unit = _cw_const(sw, "swsStrengthUnitPascal", 0)
                    pres.Value = float(magnitude) * 1e6
                    pres.ReverseDirection = bool(reverse)
                    get(pres, "PressureEndEdit")
                    return {
                        "ok": True,
                        "study_name": str(get(study, "Name")),
                        "load_name": str(get(pres, "Name")),
                        "load_type": "pressure",
                        "magnitude_mpa": magnitude,
                        "faces": face_ids,
                    }

                # FORCE (SOLIDWORKS API: Comps her ForceType icin 6 sifirdan farkli eleman icermelidir)
                sel_type = _cw_const(sw, "swsSelectionFaceEdgeVertexPoint", 0)
                empty_r8 = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [0.0, 0.0])

                if direction_ref and vector_components and len(vector_components) == 3:
                    ref_dir_type, ref_obj = _resolve_direction_ref(model, direction_ref)
                    force_type = _cw_const(sw, "swsForceTypeForceOrMoment", 1)
                    ucode = 0
                    if abs(vector_components[0]) > 1e-12:
                        ucode |= 1
                    if abs(vector_components[1]) > 1e-12:
                        ucode |= 2
                    if abs(vector_components[2]) > 1e-12:
                        ucode |= 4
                    if ucode == 0:
                        ucode = 4
                    vals = [
                        float(v) if abs(float(v)) > 1e-12 else 1.0
                        for v in vector_components
                    ] + [1.0, 1.0, 1.0]
                    comp_arr = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, vals)
                    normal_val = 0.0
                else:
                    ref_dir_type = -1
                    ref_obj = _null_disp()
                    force_type = _cw_const(sw, "swsForceTypeNormal", 0)
                    ucode = 0
                    comp_arr = VARIANT(
                        pythoncom.VT_ARRAY | pythoncom.VT_R8,
                        [1.0, 1.0, 1.0, 1.0, 1.0, 1.0],
                    )
                    normal_val = float(magnitude)

                force = lrm.AddForce3(
                    force_type,          # ForceType
                    sel_type,            # SelectionType
                    ref_dir_type,        # RefDirType (-1 = normal to face, 2 = face/plane)
                    0,                   # InterpolationMode
                    0,                   # DistPercentageOpt
                    0,                   # NumOfRows
                    empty_r8,            # DistValue
                    empty_r8,            # ForceValue
                    False,               # NonUniformLoading
                    False,               # NULoadingOnBeam
                    0,                   # NonUniformLoadDistDef
                    0,                   # NonUniformLoadDistType
                    ucode,               # Ucode (0 for normal force)
                    normal_val,          # TorqueNFVal (N)
                    comp_arr,            # Comps (6 non-zero doubles required)
                    False,               # FlipOrigin
                    False,               # IsCurvedBeam
                    _to_disp_array(faces),
                    ref_obj,
                    False,               # PerUnitLength
                    err,
                )
                err_code = int(err.value)
                if force is None or err_code != 0:
                    return {"ok": False, "error": f"Kuvvet eklenemedi (error_code={err_code})."}

                if reverse or per_item:
                    try:
                        get(force, "ForceBeginEdit")
                        if reverse:
                            force.ReverseDirection = True
                        if per_item:
                            force.PerUnitItem = True
                        get(force, "ForceEndEdit")
                    except Exception:
                        pass

                return {
                    "ok": True,
                    "study_name": str(get(study, "Name")),
                    "load_name": str(get(force, "Name")),
                    "load_type": "force",
                    "magnitude_n": magnitude if ref_dir_type == -1 else vector_components,
                    "direction_ref": direction_ref or "normal_to_face",
                    "reverse": reverse,
                    "faces": face_ids,
                }
            finally:
                pythoncom.CoUninitialize()
    @mcp.tool
    def fea_add_gravity(
        study_name: str,
        direction_ref: str = "top",
        g_value_m_s2: float = 9.81,
        reverse: bool = False,
    ) -> dict:
        """
        Kullanıcı onayıyla yerçekimi veya ivme/şok yükü ekler (örn. 1G = 9.81 m/s^2, 5G araç şoku = 49.05 m/s^2).
        direction_ref: İvmenin dik olacağı düzlem ('top', 'front', 'right' veya 'face_0').
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                _, sm = _get_study_mgr(sw)
                _, study = _find_study(sm, study_name)
                _, ref_obj = _resolve_direction_ref(model, direction_ref)

                lrm = get(study, "LoadsAndRestraintsManager")
                err = _byref_i4(0)
                grav = lrm.AddGravity(ref_obj, err)
                err_code = int(err.value)
                if grav is None or err_code != 0:
                    return {"ok": False, "error": f"Yerçekimi/ivme yükü eklenemedi (error_code={err_code})."}

                get(grav, "GravityBeginEdit")
                grav.Unit = 0  # SI (m/s^2)
                grav.SetGravitationalAcclerationValues(0.0, 0.0, float(g_value_m_s2))
                try:
                    grav.ReverseDirectionNormalToPlane2 = bool(reverse)
                except Exception:
                    try:
                        grav.ReverseDirectionNormalToPlane = bool(reverse)
                    except Exception:
                        pass
                get(grav, "GravityEndEdit")

                return {
                    "ok": True,
                    "study_name": str(get(study, "Name")),
                    "load_name": str(get(grav, "Name")),
                    "g_value_m_s2": g_value_m_s2,
                    "g_factor": round(float(g_value_m_s2) / 9.81, 2),
                    "direction_ref": direction_ref,
                    "reverse": reverse,
                }
            finally:
                pythoncom.CoUninitialize()

    # -----------------------------------------------------------------------
    # 3) MESH ÖRME & ÇÖZÜCÜYÜ ÇALIŞTIRMA
    # -----------------------------------------------------------------------

    @mcp.tool
    def fea_mesh_and_run(
        study_name: str,
        mesh_quality: str = "high",
        element_size_mm: float | None = None,
        tolerance_mm: float | None = None,
        run_solver: bool = True,
    ) -> dict:
        """
        Kullanıcı onayıyla FEA etüdü için katı ağ (mesh) oluşturur, düğüm/eleman sayısını raporlar
        ve run_solver=True ise sonlu elemanlar çözücüsünü çalıştırır.
        """
        import pythoncom
        from win32com.client import VARIANT

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                if int(get(model, "GetType")) == 1 and not str(get(model, "MaterialIdName") or ""):
                    return {
                        "ok": False,
                        "error": "Parçaya malzeme atanmamış. FEA çalıştırmadan önce set_material ile malzeme ata.",
                    }

                _, sm = _get_study_mgr(sw)
                _, study = _find_study(sm, study_name)
                mesh = get(study, "Mesh")
                if mesh is None:
                    return {"ok": False, "error": "Mesh nesnesi alınamadı."}

                try:
                    mesh.Quality = 1 if mesh_quality.strip().lower() == "high" else 0
                except Exception:
                    pass

                if element_size_mm is not None:
                    el_size = float(element_size_mm)
                    tol = float(tolerance_mm) if tolerance_mm is not None else round(el_size * 0.05, 4)
                    unit_flag = 0  # mm
                else:
                    el_ref = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_R8, 0.0)
                    tl_ref = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_R8, 0.0)
                    mesh.GetDefaultElementSizeAndTolerance(0, el_ref, tl_ref)
                    el_size = float(el_ref.value) or 5.0
                    tol = float(tl_ref.value) or round(el_size * 0.05, 4)
                    unit_flag = 0  # mm

                mesh_err = int(study.CreateMesh(unit_flag, el_size, tol))
                if mesh_err != 0:
                    return {
                        "ok": False,
                        "stage": "mesh",
                        "error": f"Mesh oluşturma başarısız (error_code={mesh_err}). Eleman boyutunu küçültmeyi dene.",
                    }

                node_count = int(get(mesh, "NodeCount") or 0)
                elem_count = int(get(mesh, "ElementCount") or 0)

                solve_err = None
                if run_solver:
                    solve_err = int(get(study, "RunAnalysis"))
                    if solve_err != 0:
                        return {
                            "ok": False,
                            "stage": "solve",
                            "error": (
                                f"FEA çözücüsü hata verdi (error_code={solve_err}). "
                                "Mesnetin (Fixture) tüm serbestlik derecelerini kilitlediğinden ve malzeme atandığından emin ol."
                            ),
                            "mesh": {
                                "element_size_mm": round(el_size, 4),
                                "nodes": node_count,
                                "elements": elem_count,
                            },
                        }

                return {
                    "ok": True,
                    "study_name": str(get(study, "Name")),
                    "mesh": {
                        "quality": mesh_quality,
                        "element_size_mm": round(el_size, 4),
                        "tolerance_mm": round(tol, 4),
                        "nodes": node_count,
                        "elements": elem_count,
                    },
                    "solved": bool(run_solver and solve_err == 0),
                }
            finally:
                pythoncom.CoUninitialize()

    # -----------------------------------------------------------------------
    # 4) DETAYLI FEA SONUÇ RAPORU & RENKLİ KONTUR GÖRSELLEŞTİRME
    # -----------------------------------------------------------------------

    @mcp.tool
    def fea_get_detailed_results(
        study_name: str,
        yield_strength_mpa: float | None = None,
    ) -> dict:
        """
        Çözülmüş FEA etüdünün ayrıntılı mühendislik raporunu çıkarır:
        - Static: Von Mises (MPa), Maks. Yer Değiştirme URES (mm) + X/Y/Z bileşenleri,
          Eşdeğer Şekil Değiştirme (ESTRN), Akma Dayanımı ve Emniyet Katsayısı (FOS).
        - Frequency: Rezonans frekansları (Hz) ve X/Y/Z kütle katılım oranları.
        """
        import pythoncom

        with lock:
            pythoncom.CoInitialize()
            try:
                sw, model = connect(require_doc=True)
                _, sm = _get_study_mgr(sw)
                _, study = _find_study(sm, study_name)
                results = get(study, "Results")
                if results is None:
                    return {"error": "Bu etüt için henüz sonuç yok. Önce fea_mesh_and_run ile çöz."}

                stype = _study_type_label(int(get(study, "AnalysisType")))
                mat_name, xml_yield = _lookup_yield_strength_mpa(sw, model)
                effective_yield = yield_strength_mpa if yield_strength_mpa is not None else xml_yield

                plot_names = []
                try:
                    raw_plots = get(results, "GetPlotNames") or ()
                    plot_names = [str(p) for p in raw_plots]
                except Exception:
                    pass

                report: dict[str, Any] = {
                    "document": str(get(model, "GetTitle")),
                    "study_name": str(get(study, "Name")),
                    "study_type": stype,
                    "material": mat_name,
                    "yield_strength_mpa": effective_yield,
                    "available_plots": plot_names,
                }

                if stype == "frequency":
                    err_f = _byref_i4(0)
                    freqs = results.GetResonantFrequencies(err_f) or ()
                    modes = []
                    # GetResonantFrequencies returns [modeNum, rad/s, Hz, period, ...] in groups of 4 or pairs
                    if len(freqs) >= 4 and len(freqs) % 4 == 0:
                        for i in range(0, len(freqs), 4):
                            modes.append(
                                {
                                    "mode": int(freqs[i]),
                                    "frequency_rad_s": round(float(freqs[i + 1]), 3),
                                    "frequency_hz": round(float(freqs[i + 2]), 3),
                                    "period_s": round(float(freqs[i + 3]), 6),
                                }
                            )
                    else:
                        modes = [{"mode": idx + 1, "raw_value": round(float(v), 4)} for idx, v in enumerate(freqs)]

                    err_m = _byref_i4(0)
                    mass_part = None
                    try:
                        mp_raw = results.GetMassParticipation(err_m)
                        if mp_raw:
                            mass_part = [round(float(x), 5) for x in mp_raw]
                    except Exception:
                        pass

                    report["modes"] = modes
                    report["mass_participation_raw"] = mass_part
                    return report

                # STATIC / BUCKLING RESULTS
                unit_pa = _cw_const(sw, "swsStrengthUnitPascal", 0)
                unit_mm = _cw_const(sw, "swsLengthUnitMillimeters", 0)
                comp_von = _cw_const(sw, "swsStressComponentVON", 9)
                comp_p1 = _cw_const(sw, "swsStressComponentP1", 6)
                comp_ures = _cw_const(sw, "swsDisplacementComponentURES", 3)
                comp_ux = _cw_const(sw, "swsDisplacementComponentUX", 0)
                comp_uy = _cw_const(sw, "swsDisplacementComponentUY", 1)
                comp_uz = _cw_const(sw, "swsDisplacementComponentUZ", 2)
                comp_estrn = _cw_const(sw, "swsStrainComponentESTRN", 6)

                # 1) Von Mises Stress
                err_s = _byref_i4(0)
                vm_arr = results.GetMinMaxStress(comp_von, 0, 1, _null_disp(), unit_pa, err_s)
                max_vm_mpa = None
                if vm_arr and len(vm_arr) >= 4:
                    min_vm_mpa = round(float(vm_arr[1]) / 1e6, 4)
                    max_vm_mpa = round(float(vm_arr[3]) / 1e6, 4)
                    report["von_mises_stress_mpa"] = {
                        "min_mpa": min_vm_mpa,
                        "min_node": int(vm_arr[0]),
                        "max_mpa": max_vm_mpa,
                        "max_node": int(vm_arr[2]),
                    }

                # 1b) 1st Principal Stress (P1)
                try:
                    err_p1 = _byref_i4(0)
                    p1_arr = results.GetMinMaxStress(comp_p1, 0, 1, _null_disp(), unit_pa, err_p1)
                    if p1_arr and len(p1_arr) >= 4:
                        report["principal_stress_p1_mpa"] = {
                            "min_mpa": round(float(p1_arr[1]) / 1e6, 4),
                            "max_mpa": round(float(p1_arr[3]) / 1e6, 4),
                        }
                except Exception:
                    pass

                # 2) Displacements (URES + UX/UY/UZ)
                err_d = _byref_i4(0)
                disp_arr = results.GetMinMaxDisplacement(comp_ures, 1, _null_disp(), unit_mm, err_d)
                if disp_arr and len(disp_arr) >= 4:
                    report["displacement_ures_mm"] = {
                        "min_mm": round(float(disp_arr[1]), 5),
                        "min_node": int(disp_arr[0]),
                        "max_mm": round(float(disp_arr[3]), 5),
                        "max_node": int(disp_arr[2]),
                    }

                axis_disp = {}
                for lbl, code in (("ux_mm", comp_ux), ("uy_mm", comp_uy), ("uz_mm", comp_uz)):
                    try:
                        ed = _byref_i4(0)
                        da = results.GetMinMaxDisplacement(code, 1, _null_disp(), unit_mm, ed)
                        if da and len(da) >= 4:
                            axis_disp[lbl] = {"min": round(float(da[1]), 5), "max": round(float(da[3]), 5)}
                    except Exception:
                        pass
                if axis_disp:
                    report["displacement_components"] = axis_disp

                # 3) Equivalent Strain (ESTRN)
                try:
                    err_e = _byref_i4(0)
                    st_arr = results.GetMinMaxStrain(comp_estrn, 0, 1, _null_disp(), err_e)
                    if st_arr and len(st_arr) >= 4:
                        report["equivalent_strain_estrn"] = {
                            "min": float(f"{float(st_arr[1]):.4e}"),
                            "max": float(f"{float(st_arr[3]):.4e}"),
                            "max_node": int(st_arr[2]),
                        }
                except Exception:
                    pass

                # 4) Factor of Safety (FOS) — API + Yield hesabi
                fos_min = None
                try:
                    err_fos = _byref_i4(0)
                    fos_crit = _cw_const(sw, "swsFOS_NonCompositeCriterion_MaxVonMises", 1)
                    fos_arr = results.GetMinMaxFactorOfSafety(True, _null_disp(), fos_crit, 0, 1, err_fos)
                    if fos_arr and len(fos_arr) >= 4:
                        fos_min = round(float(fos_arr[1]), 3)
                        report["factor_of_safety_api"] = {
                            "min_fos": fos_min,
                            "min_node": int(fos_arr[0]),
                            "max_fos": round(float(fos_arr[3]), 3),
                        }
                except Exception:
                    pass

                if effective_yield and max_vm_mpa and max_vm_mpa > 0:
                    calc_fos = round(effective_yield / max_vm_mpa, 3)
                    report["factor_of_safety_calculated"] = calc_fos
                    if fos_min is None:
                        fos_min = calc_fos

                if fos_min is not None:
                    report["engineering_verdict"] = (
                        "SAFE (FOS >= 2.0)" if fos_min >= 2.0
                        else ("MARGINAL (1.2 <= FOS < 2.0)" if fos_min >= 1.2
                              else ("CRITICAL (1.0 <= FOS < 1.2)" if fos_min >= 1.0 else "FAILURE (FOS < 1.0 — Akma Aşıldı!)"))
                    )

                return report
            finally:
                pythoncom.CoUninitialize()

    @mcp.tool
    def fea_show_result_plot(
        study_name: str,
        plot_type: str = "stress",
        view: str = "isometric",
        width: int = 1024,
        height: int = 768,
    ) -> McpImage:
        """
        Çözülmüş FEA etüdündeki renkli kontur haritasını ('stress', 'displacement', 'strain'
        veya tam grafik adını) SOLIDWORKS ekranında aktif eder ve doğrudan incelemen için PNG döner.
        """
        import pythoncom
        from PIL import Image as PILImage

        with lock:
            pythoncom.CoInitialize()
            temp_bmp = os.path.join(tempfile.gettempdir(), f"sw_fea_plot_{os.getpid()}.bmp")
            try:
                sw, model = connect(require_doc=True)
                _, sm = _get_study_mgr(sw)
                _, study = _find_study(sm, study_name)
                results = get(study, "Results")
                if results is None:
                    raise RuntimeError("Bu etütte görüntülenecek sonuç yok.")

                raw_names = [str(p) for p in (get(results, "GetPlotNames") or ())]
                pkey = plot_type.strip().lower()
                keyword_map = {
                    "stress": ("stress", "gerilme", "von"),
                    "displacement": ("displacement", "yer değiştirme", "disp", "ures"),
                    "strain": ("strain", "şekil değiştirme", "estrn"),
                    "fos": ("factor", "safety", "güvenlik", "emniyet", "fos"),
                }

                chosen_plot = None
                for pn in raw_names:
                    if pn.strip().lower() == pkey:
                        chosen_plot = pn
                        break
                if chosen_plot is None and pkey in keyword_map:
                    kws = keyword_map[pkey]
                    for pn in raw_names:
                        if any(k in pn.lower() for k in kws):
                            chosen_plot = pn
                            break
                if chosen_plot is None and raw_names:
                    chosen_plot = raw_names[0]

                if chosen_plot:
                    err_p = _byref_i4(0)
                    plot = results.GetPlot(chosen_plot, err_p)
                    if plot is not None:
                        get(plot, "ActivatePlot")

                vkey = view.strip().lower()
                if vkey in view_id_map:
                    model.ShowNamedView2("", view_id_map[vkey])
                get(model, "ViewZoomtofit2")
                try:
                    get(model, "GraphicsRedraw2")
                except Exception:
                    pass

                ok = bool(model.SaveBMP(temp_bmp, int(width), int(height)))
                if not ok or not os.path.isfile(temp_bmp) or os.path.getsize(temp_bmp) == 0:
                    raise RuntimeError("FEA kontur haritası ekran görüntüsü alınamadı.")

                with PILImage.open(temp_bmp) as im:
                    buf = io.BytesIO()
                    im.convert("RGB").save(buf, format="PNG", optimize=True)
                    png_bytes = buf.getvalue()

                return McpImage(data=png_bytes, format="png")
            finally:
                if os.path.exists(temp_bmp):
                    try:
                        os.remove(temp_bmp)
                    except OSError:
                        pass
                pythoncom.CoUninitialize()
