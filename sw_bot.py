import contextlib
import io
import json
import math
import os
import sys
import threading
import traceback
from typing import Any

from fastmcp import FastMCP
from fastmcp.utilities.types import Image as McpImage

mcp = FastMCP(
    name="solidworks-ai-assistant",
    instructions=(
        "Sen bir SOLIDWORKS mekatronik/makine tasarım asistanısın. "
        "1) Eksik tanımlı (underdefined) sketch analizinde önce inspect_sketch_details ile "
        "tüm segmentleri, mevcut ilişkileri ve ölçüleri oku. "
        "2) Kenar/yüz seçimi gereken işlemlerde (add_fillet, add_chamfer, start_sketch_on_face, "
        "shell_part) önce list_faces_and_edges ile geometriyi incele. "
        "3) Modeli değiştiren HİÇBİR aracı (add_sketch_relation, add_sketch_dimension, "
        "extrude_boss, extrude_cut, add_fillet, add_chamfer, shell_part, add_assembly_mate, manage_feature, edit_dimension, fea_create_study, fea_add_fixture, fea_add_load, fea_add_gravity, fea_mesh_and_run, run_solidworks_python) "
        "KULLANICI ONAYI OLMADAN çağırma. "
        "4) Hazır araçlar arasında olmayan ileri SOLIDWORKS komutları (Mirror, Pattern, Loft, "
        "Sweep, Revolve, Hole Wizard, Material vb.) için kullanıcıya planı anlatıp onay aldıktan "
        "sonra run_solidworks_python aracını kullan."
    ),
)

_LOCK = threading.Lock()
_SAFE_MODE = ("--safe-mode" in sys.argv) or (os.getenv("SW_SAFE_MODE", "").lower() in ("1", "true", "yes"))
_CONST_CACHE: dict[str, int] = {}

SW_INPUT_DIM_VAL_ON_CREATE = 10

STATUS_MAP = {
    1: "unknown",
    2: "underdefined",
    3: "fully_defined",
    4: "overdefined",
    5: "no_solution",
    6: "invalid_solution",
    7: "autosolve_off",
}

SEG_TYPE_MAP = {
    0: "line",
    1: "arc",
    2: "ellipse",
    3: "spline",
    4: "text",
    5: "parabola",
}

CONSTRAINT_CODE_MAP = {
    1: "distance",
    2: "angle",
    3: "radius",
    4: "horizontal",
    5: "vertical",
    6: "tangent",
    7: "parallel",
    8: "perpendicular",
    9: "coincident",
    10: "concentric",
    11: "symmetric",
    12: "midpoint",
    13: "intersection",
    14: "pierce",
    15: "fixed",
    16: "collinear",
    17: "coradial",
    18: "equal",
    19: "offset_edge",
    20: "snap_grid",
    21: "diameter",
    22: "horizontal_points",
    23: "vertical_points",
    24: "along_x",
    25: "along_y",
    26: "along_z",
    30: "normal",
    31: "merge_points",
}

ADD_RELATION_MAP = {
    "horizontal": "sgHORIZONTAL2D",
    "vertical": "sgVERTICAL2D",
    "collinear": "sgCOLINEAR",
    "coradial": "sgCORADIAL",
    "perpendicular": "sgPERPENDICULAR",
    "parallel": "sgPARALLEL",
    "tangent": "sgTANGENT",
    "concentric": "sgCONCENTRIC",
    "coincident": "sgCOINCIDENT",
    "symmetric": "sgSYMMETRIC",
    "midpoint": "sgATMIDDLE",
    "equal": "sgSAMELENGTH",
    "fixed": "sgFIXED",
}

PLANE_INDEX_MAP = {
    "front": 0,
    "front plane": 0,
    "on": 0,
    "ön": 0,
    "ön düzlem": 0,
    "xy": 0,
    "top": 1,
    "top plane": 1,
    "ust": 1,
    "üst": 1,
    "üst düzlem": 1,
    "xz": 1,
    "right": 2,
    "right plane": 2,
    "sag": 2,
    "sağ": 2,
    "sağ düzlem": 2,
    "yz": 2,
}


# ---------------------------------------------------------------------------
# COM, Birim ve Geometri Yardımcıları
# ---------------------------------------------------------------------------


def _get(obj: Any, attr: str) -> Any:
    """pywin32 late-binding farklarını (property vs method) güvenle çözer."""
    val = getattr(obj, attr)
    return val() if (callable(val) and not hasattr(val, "_oleobj_")) else val


def _mm(meters: float) -> float:
    return round(float(meters) * 1000.0, 4)


def _m(millimeters: float) -> float:
    return float(millimeters) / 1000.0


def _point(sw_pt: Any) -> dict | None:
    if sw_pt is None:
        return None
    return {"x_mm": _mm(_get(sw_pt, "X")), "y_mm": _mm(_get(sw_pt, "Y"))}


def _connect(require_doc: bool = True) -> tuple[Any, Any]:
    import win32com.client

    try:
        sw = win32com.client.GetActiveObject("SldWorks.Application")
    except Exception as exc:
        raise RuntimeError("Açık SOLIDWORKS oturumu bulunamadı. Önce SOLIDWORKS'ü aç.") from exc

    model = _get(sw, "ActiveDoc")
    if require_doc and model is None:
        raise RuntimeError("SOLIDWORKS açık ama aktif bir parça belgesi yok.")
    return sw, model


def _select_data(model: Any, mark: int = 0) -> Any:
    sel_mgr = _get(model, "SelectionManager")
    sd = _get(sel_mgr, "CreateSelectData")
    sd.Mark = mark
    return sd


def _sw_const(sw: Any, name: str, fallback: int | None = None) -> int:
    """Kurulu SOLIDWORKS dizinindeki swconst.tlb dosyasından API enum sabitini okur."""
    if name in _CONST_CACHE:
        return _CONST_CACHE[name]

    if not _CONST_CACHE:
        import pythoncom

        exe_dir = str(_get(sw, "GetExecutablePath") or "")
        tlb_path = os.path.join(exe_dir, "swconst.tlb")
        if os.path.exists(tlb_path):
            try:
                tlib = pythoncom.LoadTypeLib(tlb_path)
                for i in range(tlib.GetTypeInfoCount()):
                    ti = tlib.GetTypeInfo(i)
                    attr = ti.GetTypeAttr()
                    if attr.typekind == 0:  # TKIND_ENUM
                        for v in range(attr.cVars):
                            vd = ti.GetVarDesc(v)
                            var_name = ti.GetNames(vd.memid)[0]
                            _CONST_CACHE[var_name] = int(vd.value)
            except Exception:
                pass

    if name in _CONST_CACHE:
        return _CONST_CACHE[name]
    if fallback is not None:
        return fallback
    raise ValueError(f"SOLIDWORKS sabiti bulunamadı: {name}")


def _axis_label(vec: tuple[float, float, float], signed: bool = False) -> str:
    x, y, z = vec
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


def _collect_geometry(model: Any) -> tuple[list[dict], list[dict], dict[str, Any], dict[str, Any]]:
    """Tüm görünür katı gövdelerdeki yüzleri ve kenarları ID'li olarak toplar."""
    bodies = model.GetBodies2(0, True) or ()
    faces_info: list[dict] = []
    edges_info: list[dict] = []
    face_objs: dict[str, Any] = {}
    edge_objs: dict[str, Any] = {}

    f_idx = 0
    e_idx = 0
    for body in bodies:
        for face in (_get(body, "GetFaces") or ()):
            fid = f"face_{f_idx}"
            f_idx += 1
            face_objs[fid] = face

            surf = _get(face, "GetSurface")
            is_plane = bool(_get(surf, "IsPlane"))
            is_cyl = bool(_get(surf, "IsCylinder"))
            stype = "plane" if is_plane else ("cylinder" if is_cyl else "other")

            info: dict[str, Any] = {
                "id": fid,
                "type": stype,
                "area_mm2": round(float(_get(face, "GetArea")) * 1_000_000.0, 2),
            }
            try:
                box = _get(face, "GetBox")
                info["center_mm"] = [
                    _mm((box[0] + box[3]) / 2.0),
                    _mm((box[1] + box[4]) / 2.0),
                    _mm((box[2] + box[5]) / 2.0),
                ]
            except Exception:
                pass
            if is_plane:
                try:
                    norm = _get(face, "Normal")
                    info["normal"] = [round(float(norm[0]), 4), round(float(norm[1]), 4), round(float(norm[2]), 4)]
                    info["direction"] = _axis_label((norm[0], norm[1], norm[2]), signed=True)
                except Exception:
                    pass
            faces_info.append(info)

        for edge in (_get(body, "GetEdges") or ()):
            eid = f"edge_{e_idx}"
            e_idx += 1
            edge_objs[eid] = edge

            curve = _get(edge, "GetCurve")
            is_line = bool(_get(curve, "IsLine"))
            is_circle = bool(_get(curve, "IsCircle"))
            etype = "line" if is_line else ("circle" if is_circle else "curve")

            info = {"id": eid, "type": etype}
            sv = _get(edge, "GetStartVertex")
            ev = _get(edge, "GetEndVertex")
            if sv is not None and ev is not None:
                p1 = _get(sv, "GetPoint")
                p2 = _get(ev, "GetPoint")
                info["start_mm"] = [_mm(p1[0]), _mm(p1[1]), _mm(p1[2])]
                info["end_mm"] = [_mm(p2[0]), _mm(p2[1]), _mm(p2[2])]
                dx, dy, dz = p2[0] - p1[0], p2[1] - p1[1], p2[2] - p1[2]
                if is_line:
                    info["length_mm"] = _mm(math.sqrt(dx * dx + dy * dy + dz * dz))
                    info["axis"] = _axis_label((dx, dy, dz), signed=False)
            if is_circle:
                try:
                    cp = _get(curve, "CircleParams")
                    info["center_mm"] = [_mm(cp[0]), _mm(cp[1]), _mm(cp[2])]
                    info["axis"] = _axis_label((cp[3], cp[4], cp[5]), signed=False)
                    info["radius_mm"] = _mm(cp[6])
                except Exception:
                    pass
            edges_info.append(info)

    return faces_info, edges_info, face_objs, edge_objs


def _iter_sketches(model: Any):
    seen: set[str] = set()
    feat = _get(model, "FirstFeature")
    while feat is not None:
        if str(_get(feat, "GetTypeName2")) in ("ProfileFeature", "3DProfileFeature"):
            name = str(_get(feat, "Name"))
            if name not in seen:
                seen.add(name)
                yield feat
        sub = _get(feat, "GetFirstSubFeature")
        while sub is not None:
            if str(_get(sub, "GetTypeName2")) in ("ProfileFeature", "3DProfileFeature"):
                name = str(_get(sub, "Name"))
                if name not in seen:
                    seen.add(name)
                    yield sub
            sub = _get(sub, "GetNextSubFeature")
        feat = _get(feat, "GetNextFeature")


def _find_sketch_feature(model: Any, sketch_name: str) -> Any:
    target = sketch_name.strip().lower()
    for feat in _iter_sketches(model):
        if str(_get(feat, "Name")).strip().lower() == target:
            return feat
    raise ValueError(f"'{sketch_name}' isimli sketch aktif belgede bulunamadı.")


def _find_origin_name(model: Any) -> str:
    feat = _get(model, "FirstFeature")
    while feat is not None:
        if str(_get(feat, "GetTypeName2")) == "OriginProfileFeature":
            return str(_get(feat, "Name"))
        feat = _get(feat, "GetNextFeature")
    return "Origin"


def _parse_segment(seg: Any) -> dict[str, Any]:
    raw_type = int(_get(seg, "GetType"))
    seg_type = SEG_TYPE_MAP.get(raw_type, f"type_{raw_type}")
    status = STATUS_MAP.get(int(_get(seg, "Status")), "unknown")

    info: dict[str, Any] = {
        "name": str(_get(seg, "GetName")),
        "type": seg_type,
        "status": status,
        "is_construction": bool(_get(seg, "ConstructionGeometry")),
    }
    try:
        info["length_mm"] = _mm(_get(seg, "GetLength"))
    except Exception:
        pass
    try:
        if raw_type == 0:
            info["start"] = _point(_get(seg, "GetStartPoint2"))
            info["end"] = _point(_get(seg, "GetEndPoint2"))
        elif raw_type == 1:
            is_circle = bool(_get(seg, "IsCircle"))
            if is_circle:
                info["type"] = "circle"
            info["center"] = _point(_get(seg, "GetCenterPoint2"))
            info["radius_mm"] = _mm(_get(seg, "GetRadius"))
            if not is_circle:
                info["start"] = _point(_get(seg, "GetStartPoint2"))
                info["end"] = _point(_get(seg, "GetEndPoint2"))
    except Exception:
        pass
    try:
        raw_constraints = _get(seg, "GetConstraints")
        info["constraints"] = (
            [CONSTRAINT_CODE_MAP.get(int(c), f"code_{int(c)}") for c in raw_constraints]
            if raw_constraints
            else []
        )
    except Exception:
        info["constraints"] = []
    return info


def _parse_dimensions(feat: Any) -> list[dict[str, Any]]:
    dims: list[dict[str, Any]] = []
    try:
        disp_dim = _get(feat, "GetFirstDisplayDimension")
        while disp_dim is not None:
            dim = disp_dim.GetDimension2(0)
            if dim is not None:
                dim_type = int(_get(dim, "GetType"))
                sys_val = float(_get(dim, "SystemValue"))
                if dim_type == 1:
                    val, unit = round(math.degrees(sys_val), 3), "deg"
                else:
                    val, unit = _mm(sys_val), "mm"
                dims.append(
                    {
                        "name": str(_get(dim, "Name")),
                        "full_name": str(_get(dim, "FullName")),
                        "value": val,
                        "unit": unit,
                        "driven": bool(_get(dim, "DrivenState") == 1),
                    }
                )
            disp_dim = feat.GetNextDisplayDimension(disp_dim)
    except Exception:
        pass
    return dims


def _parse_relations(sketch: Any) -> list[dict[str, Any]]:
    relations: list[dict[str, Any]] = []
    try:
        rel_mgr = _get(sketch, "RelationManager")
        for rel in (rel_mgr.GetRelations(0) or ()):
            rel_code = int(_get(rel, "GetRelationType"))
            rel_name = CONSTRAINT_CODE_MAP.get(rel_code, f"relation_{rel_code}")
            entity_names: list[str] = []
            try:
                for ent in (_get(rel, "GetEntities") or ()):
                    try:
                        entity_names.append(str(_get(ent, "GetName")))
                    except Exception:
                        try:
                            pt = _point(ent)
                            if pt:
                                entity_names.append(f"Point({pt['x_mm']}, {pt['y_mm']})")
                        except Exception:
                            entity_names.append("ExternalEntity")
            except Exception:
                pass
            relations.append({"type": rel_name, "entities": entity_names})
    except Exception:
        pass
    return relations


def _enter_sketch_edit(model: Any, sketch_name: str) -> Any:
    sk_mgr = _get(model, "SketchManager")
    if _get(sk_mgr, "ActiveSketch") is not None:
        sk_mgr.InsertSketch(True)
    feat = _find_sketch_feature(model, sketch_name)
    model.ClearSelection2(True)
    feat.Select2(False, 0)
    _get(model, "EditSketch")
    active = _get(sk_mgr, "ActiveSketch")
    if active is None:
        raise RuntimeError(f"'{sketch_name}' düzenleme moduna alınamadı.")
    return active


def _select_sketch_targets(model: Any, active_sketch: Any, names: list[str]) -> list[dict]:
    import pythoncom
    from win32com.client import VARIANT

    null_callout = VARIANT(pythoncom.VT_DISPATCH, None)
    sel_data = _select_data(model, 0)
    raw_segs = _get(active_sketch, "GetSketchSegments") or ()
    seg_by_name = {str(_get(s, "GetName")).strip().lower(): s for s in raw_segs}
    origin_feat_name = _find_origin_name(model)

    model.ClearSelection2(True)
    selected_meta: list[dict] = []

    for idx, raw_name in enumerate(names):
        append = idx > 0
        key = raw_name.strip().lower()

        if key in ("origin", "orijin", "point1@origin"):
            ok = model.Extension.SelectByID2(
                f"Point1@{origin_feat_name}", "EXTSKETCHPOINT", 0.0, 0.0, 0.0, append, 0, null_callout, 0
            )
            if not ok:
                feat = _get(model, "FirstFeature")
                while feat is not None:
                    if str(_get(feat, "GetTypeName2")) == "OriginProfileFeature":
                        ok = bool(feat.Select2(append, 0))
                        break
                    feat = _get(feat, "GetNextFeature")
            if not ok:
                raise RuntimeError("Origin (Orijin) noktası seçilemedi.")
            selected_meta.append({"name": "Origin", "x_mm": 0.0, "y_mm": 0.0})
            continue

        seg = seg_by_name.get(key)
        if seg is None:
            available = [str(_get(s, "GetName")) for s in raw_segs]
            raise ValueError(f"'{raw_name}' bulunamadı. Mevcut segmentler: {available}")

        if not seg.Select4(append, sel_data):
            raise RuntimeError(f"'{raw_name}' segmenti seçilemedi.")

        parsed = _parse_segment(seg)
        if parsed.get("center"):
            cx, cy = parsed["center"]["x_mm"], parsed["center"]["y_mm"]
        elif parsed.get("start") and parsed.get("end"):
            cx = (parsed["start"]["x_mm"] + parsed["end"]["x_mm"]) / 2.0
            cy = (parsed["start"]["y_mm"] + parsed["end"]["y_mm"]) / 2.0
        else:
            cx, cy = 0.0, 0.0
        selected_meta.append({"name": parsed["name"], "x_mm": cx, "y_mm": cy})

    return selected_meta


def _sketch_status_summary(model: Any, sketch_name: str) -> dict[str, Any]:
    feat = _find_sketch_feature(model, sketch_name)
    sketch = _get(feat, "GetSpecificFeature2")
    status = STATUS_MAP.get(int(_get(sketch, "GetConstrainedStatus")), "unknown")
    segs = [_parse_segment(s) for s in (_get(sketch, "GetSketchSegments") or ())]
    under = [s["name"] for s in segs if s["status"] == "underdefined"]
    return {
        "sketch_name": str(_get(feat, "Name")),
        "status": status,
        "underdefined_count": len(under),
        "underdefined_segment_names": under,
    }


def _resolve_edges_or_faces(
    model: Any,
    edge_ids: list[str] | None = None,
    face_ids: list[str] | None = None,
    axis_filter: str | None = None,
    length_mm: float | None = None,
) -> tuple[list[Any], list[str]]:
    _, edges_info, face_objs, edge_objs = _collect_geometry(model)
    targets: list[Any] = []
    labels: list[str] = []

    if edge_ids:
        for eid in edge_ids:
            if eid not in edge_objs:
                raise ValueError(f"'{eid}' bulunamadı. Önce list_faces_and_edges çağır.")
            targets.append(edge_objs[eid])
            labels.append(eid)

    if face_ids:
        for fid in face_ids:
            if fid not in face_objs:
                raise ValueError(f"'{fid}' bulunamadı. Önce list_faces_and_edges çağır.")
            targets.append(face_objs[fid])
            labels.append(fid)

    if axis_filter and not targets:
        ax = axis_filter.strip().upper()
        for einfo in edges_info:
            if einfo.get("type") == "line" and einfo.get("axis") == ax:
                if length_mm is None or abs(einfo.get("length_mm", -1) - length_mm) <= 0.1:
                    targets.append(edge_objs[einfo["id"]])
                    labels.append(einfo["id"])

    return targets, labels


# ---------------------------------------------------------------------------
# 1) OKUMA, SKETCH DENETİMİ & 3D GEOMETRİ KEŞFİ
# ---------------------------------------------------------------------------


@mcp.tool
def get_model_overview() -> dict:
    """Açık belgenin adını, FeatureManager ağacını ve aktif sketch durumunu döner."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            features = []
            feat = _get(model, "FirstFeature")
            while feat is not None:
                ftype = str(_get(feat, "GetTypeName2"))
                if ftype not in ("HistoryFolder", "SensorFolder", "DetailCabinet", "SolidBodyFolder"):
                    features.append(
                        {
                            "name": str(_get(feat, "Name")),
                            "type": ftype,
                            "suppressed": bool(_get(feat, "IsSuppressed")),
                        }
                    )
                feat = _get(feat, "GetNextFeature")
            active_sk = _get(_get(model, "SketchManager"), "ActiveSketch")
            return {
                "document": str(_get(model, "GetTitle")),
                "in_sketch_edit_mode": active_sk is not None,
                "feature_count": len(features),
                "features": features,
            }
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def list_faces_and_edges() -> dict:
    """
    Katı parçadaki tüm yüzleri (face_0, face_1...; yön +Z/-Z, merkez, alan)
    ve kenarları (edge_0, edge_1...; uzunluk, eksen X/Y/Z) listeler.
    add_fillet, add_chamfer, start_sketch_on_face veya shell_part öncesinde kullan.
    """
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            faces_info, edges_info, _, _ = _collect_geometry(model)
            return {
                "document": str(_get(model, "GetTitle")),
                "face_count": len(faces_info),
                "edge_count": len(edges_info),
                "faces": faces_info,
                "edges": edges_info,
            }
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def audit_underdefined_sketches(only_underdefined: bool = True) -> dict:
    """Açık parçadaki eksik tanımlı sketch'leri, ölçüleri ve eksik segmentleri tarar."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sketches = []
            for feat in _iter_sketches(model):
                sketch = _get(feat, "GetSpecificFeature2")
                sk_status = STATUS_MAP.get(int(_get(sketch, "GetConstrainedStatus")), "unknown")
                segs = [_parse_segment(s) for s in (_get(sketch, "GetSketchSegments") or ())]
                under = [s for s in segs if s["status"] == "underdefined"]
                if not only_underdefined or sk_status == "underdefined":
                    sketches.append(
                        {
                            "sketch_name": str(_get(feat, "Name")),
                            "status": sk_status,
                            "total_segments": len(segs),
                            "underdefined_count": len(under),
                            "dimensions": _parse_dimensions(feat),
                            "relations_count": len(_parse_relations(sketch)),
                            "underdefined_segments": under,
                        }
                    )
            return {
                "document": str(_get(model, "GetTitle")),
                "matched_sketch_count": len(sketches),
                "sketches": sketches,
            }
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def inspect_sketch_details(sketch_name: str) -> dict:
    """Belirli bir sketch'teki TÜM segmentleri, ilişkileri ve Smart Dimension ölçülerini döner."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            feat = _find_sketch_feature(model, sketch_name)
            sketch = _get(feat, "GetSpecificFeature2")
            sk_status = STATUS_MAP.get(int(_get(sketch, "GetConstrainedStatus")), "unknown")
            segs = [_parse_segment(s) for s in (_get(sketch, "GetSketchSegments") or ())]
            return {
                "document": str(_get(model, "GetTitle")),
                "sketch_name": str(_get(feat, "Name")),
                "status": sk_status,
                "total_segments": len(segs),
                "underdefined_count": sum(1 for s in segs if s["status"] == "underdefined"),
                "dimensions": _parse_dimensions(feat),
                "relations": _parse_relations(sketch),
                "all_segments": segs,
            }
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def get_mass_properties() -> dict:
    """Aktif parçanın kütle (g), hacim (cm^3), yüzey alanı (cm^2) ve ağırlık merkezini (mm) döner."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            mp = _get(_get(model, "Extension"), "CreateMassProperty2")
            if mp is None:
                return {"error": "Kütle özellikleri hesaplanamadı (katı gövde var mı?)."}
            com = _get(mp, "CenterOfMass")
            return {
                "document": str(_get(model, "GetTitle")),
                "mass_g": round(float(_get(mp, "Mass")) * 1000.0, 3),
                "volume_cm3": round(float(_get(mp, "Volume")) * 1_000_000.0, 3),
                "surface_area_cm2": round(float(_get(mp, "SurfaceArea")) * 10_000.0, 3),
                "center_of_mass_mm": [_mm(com[0]), _mm(com[1]), _mm(com[2])] if com else None,
            }
        finally:
            pythoncom.CoUninitialize()


# ---------------------------------------------------------------------------
# 2) SKETCH DÜZELTME ARAÇLARI
# ---------------------------------------------------------------------------


@mcp.tool
def add_sketch_relation(
    sketch_name: str,
    relation: str,
    segment_names: list[str],
    exit_sketch: bool = True,
) -> dict:
    """Kullanıcı onayıyla hedef sketch'teki segmentlere geometrik ilişki ekler."""
    import pythoncom

    rel_key = relation.strip().lower()
    sw_rel = ADD_RELATION_MAP.get(rel_key)
    if sw_rel is None:
        return {"error": f"Geçersiz ilişki '{relation}'. Geçerliler: {sorted(ADD_RELATION_MAP.keys())}"}

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            active_sk = _enter_sketch_edit(model, sketch_name)
            selected = _select_sketch_targets(model, active_sk, segment_names)
            model.SketchAddConstraints(sw_rel)
            model.ClearSelection2(True)
            if exit_sketch:
                _get(model, "SketchManager").InsertSketch(True)
                _get(model, "EditRebuild3")
            return {
                "applied": {"relation": rel_key, "targets": [s["name"] for s in selected]},
                "updated_status": _sketch_status_summary(model, sketch_name),
            }
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def add_sketch_dimension(
    sketch_name: str,
    segment_names: list[str],
    value_mm: float | None = None,
    offset_x_mm: float = 15.0,
    offset_y_mm: float = 15.0,
    exit_sketch: bool = True,
) -> dict:
    """Kullanıcı onayıyla 1 segment veya 2 eleman arasına Smart Dimension ekler."""
    import pythoncom

    if not segment_names or len(segment_names) > 2:
        return {"error": "segment_names 1 veya 2 eleman içermelidir."}

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            sw, model = _connect(require_doc=True)
            prev_popup = bool(sw.GetUserPreferenceToggle(SW_INPUT_DIM_VAL_ON_CREATE))
            sw.SetUserPreferenceToggle(SW_INPUT_DIM_VAL_ON_CREATE, False)
            try:
                active_sk = _enter_sketch_edit(model, sketch_name)
                selected = _select_sketch_targets(model, active_sk, segment_names)
                avg_x = sum(s["x_mm"] for s in selected) / len(selected) + offset_x_mm
                avg_y = sum(s["y_mm"] for s in selected) / len(selected) + offset_y_mm

                disp_dim = model.AddDimension2(_m(avg_x), _m(avg_y), 0.0)
                if disp_dim is None:
                    return {"error": "SOLIDWORKS bu elemanlar arasına ölçü oluşturamadı."}

                dim = disp_dim.GetDimension2(0)
                dim_name = str(_get(dim, "FullName")) if dim is not None else "unknown"
                if value_mm is not None and dim is not None:
                    dim.SystemValue = _m(value_mm)
                final_val = _mm(float(_get(dim, "SystemValue"))) if dim is not None else value_mm

                model.ClearSelection2(True)
                if exit_sketch:
                    _get(model, "SketchManager").InsertSketch(True)
                    _get(model, "EditRebuild3")

                return {
                    "applied_dimension": {
                        "name": dim_name,
                        "targets": [s["name"] for s in selected],
                        "value_mm": final_val,
                    },
                    "updated_status": _sketch_status_summary(model, sketch_name),
                }
            finally:
                sw.SetUserPreferenceToggle(SW_INPUT_DIM_VAL_ON_CREATE, prev_popup)
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def add_sketch_fillet(
    sketch_name: str,
    segment_names: list[str],
    radius_mm: float,
    exit_sketch: bool = True,
) -> dict:
    """2D sketch içinde kesişen 2 çizginin köşesine radyus (Sketch Fillet) ekler."""
    import pythoncom

    if len(segment_names) != 2:
        return {"error": "Sketch radyusu için kesişen tam 2 segment adı ver."}

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            active_sk = _enter_sketch_edit(model, sketch_name)
            selected = _select_sketch_targets(model, active_sk, segment_names)
            sk_mgr = _get(model, "SketchManager")
            arc = sk_mgr.CreateFillet(_m(radius_mm), 1)
            model.ClearSelection2(True)
            if exit_sketch:
                sk_mgr.InsertSketch(True)
                _get(model, "EditRebuild3")
            return {
                "created_arc": str(_get(arc, "GetName")) if arc is not None else None,
                "radius_mm": radius_mm,
                "targets": [s["name"] for s in selected],
            }
        finally:
            pythoncom.CoUninitialize()


# ---------------------------------------------------------------------------
# 3) 2D ÇİZİM & YÜZ/DÜZLEM SEÇİM ARAÇLARI
# ---------------------------------------------------------------------------


@mcp.tool
def create_new_part() -> dict:
    """Varsayılan şablonla yeni boş parça (.SLDPRT) oluşturur."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            sw, _ = _connect(require_doc=False)
            model = _get(sw, "NewPart")
            if model is None:
                return {"error": "Yeni parça oluşturulamadı."}
            return {"created": True, "document": str(_get(model, "GetTitle"))}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def start_sketch_on_plane(plane: str = "front") -> dict:
    """Belirtilen referans düzlemde ('front', 'top', 'right' veya Türkçe adı) yeni 2D sketch açar."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is not None:
                sk_mgr.InsertSketch(True)

            planes = []
            feat = _get(model, "FirstFeature")
            while feat is not None:
                if str(_get(feat, "GetTypeName2")) == "RefPlane":
                    planes.append(feat)
                feat = _get(feat, "GetNextFeature")

            key = plane.strip().lower()
            target = None
            if key in PLANE_INDEX_MAP and len(planes) > PLANE_INDEX_MAP[key]:
                target = planes[PLANE_INDEX_MAP[key]]
            else:
                for p in planes:
                    if str(_get(p, "Name")).strip().lower() == key:
                        target = p
                        break

            if target is None:
                return {"error": f"'{plane}' bulunamadı.", "available_planes": [str(_get(p, "Name")) for p in planes]}

            model.ClearSelection2(True)
            target.Select2(False, 0)
            sk_mgr.InsertSketch(True)
            return {"opened_sketch_on": str(_get(target, "Name"))}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def start_sketch_on_face(face_id: str | None = None, direction: str | None = None) -> dict:
    """
    Katı parçanın düzlemsel bir yüzünde yeni 2D sketch açar.
    Ya face_id (örn. 'face_0') ya da yön ('+Z', '-Z', '+Y', '-Y', '+X', '-X') verilebilir.
    """
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is not None:
                sk_mgr.InsertSketch(True)

            faces_info, _, face_objs, _ = _collect_geometry(model)
            chosen_id = face_id

            if chosen_id is None and direction:
                d = direction.strip().upper()
                candidates = [f for f in faces_info if f.get("type") == "plane" and f.get("direction") == d]
                if candidates:
                    axis_i = {"X": 0, "Y": 1, "Z": 2}[d[1]]
                    sign = 1 if d[0] == "+" else -1
                    candidates.sort(key=lambda f: sign * f["center_mm"][axis_i], reverse=True)
                    chosen_id = candidates[0]["id"]

            if not chosen_id or chosen_id not in face_objs:
                return {"error": "Uygun düzlemsel yüz bulunamadı. Önce list_faces_and_edges ile yüzleri kontrol et."}

            model.ClearSelection2(True)
            face_objs[chosen_id].Select4(False, _select_data(model, 0))
            sk_mgr.InsertSketch(True)
            return {"opened_sketch_on_face": chosen_id, "direction": direction}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def draw_rectangle(x1_mm: float, y1_mm: float, x2_mm: float, y2_mm: float, centered: bool = False) -> dict:
    """Aktif sketch'te köşe veya merkez dikdörtgen çizer."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is None:
                return {"error": "Aktif sketch yok."}
            if centered:
                segs = sk_mgr.CreateCenterRectangle(_m(x1_mm), _m(y1_mm), 0.0, _m(x2_mm), _m(y2_mm), 0.0)
            else:
                segs = sk_mgr.CreateCornerRectangle(_m(x1_mm), _m(y1_mm), 0.0, _m(x2_mm), _m(y2_mm), 0.0)
            _get(model, "ViewZoomtofit2")
            return {"drawn": "center_rectangle" if centered else "corner_rectangle", "segments": [str(_get(s, "GetName")) for s in (segs or ())]}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def draw_circle(center_x_mm: float, center_y_mm: float, radius_mm: float) -> dict:
    """Aktif sketch'te daire çizer."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is None:
                return {"error": "Aktif sketch yok."}
            seg = sk_mgr.CreateCircleByRadius(_m(center_x_mm), _m(center_y_mm), 0.0, _m(radius_mm))
            _get(model, "ViewZoomtofit2")
            return {"drawn": "circle", "segment": str(_get(seg, "GetName")) if seg is not None else None, "radius_mm": radius_mm}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def draw_line(x1_mm: float, y1_mm: float, x2_mm: float, y2_mm: float, construction: bool = False) -> dict:
    """Aktif sketch'te çizgi veya yardımcı eksen çizgisi çizer."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is None:
                return {"error": "Aktif sketch yok."}
            if construction:
                seg = sk_mgr.CreateCenterLine(_m(x1_mm), _m(y1_mm), 0.0, _m(x2_mm), _m(y2_mm), 0.0)
            else:
                seg = sk_mgr.CreateLine(_m(x1_mm), _m(y1_mm), 0.0, _m(x2_mm), _m(y2_mm), 0.0)
            _get(model, "ViewZoomtofit2")
            return {"drawn": "centerline" if construction else "line", "segment": str(_get(seg, "GetName")) if seg is not None else None}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def draw_arc(
    center_x_mm: float,
    center_y_mm: float,
    start_x_mm: float,
    start_y_mm: float,
    end_x_mm: float,
    end_y_mm: float,
    ccw: bool = True,
) -> dict:
    """Aktif sketch'te merkez, başlangıç ve bitiş noktalarıyla yay (arc) çizer."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is None:
                return {"error": "Aktif sketch yok."}
            seg = sk_mgr.CreateArc(
                _m(center_x_mm), _m(center_y_mm), 0.0,
                _m(start_x_mm), _m(start_y_mm), 0.0,
                _m(end_x_mm), _m(end_y_mm), 0.0,
                1 if ccw else -1,
            )
            _get(model, "ViewZoomtofit2")
            return {"drawn": "arc", "segment": str(_get(seg, "GetName")) if seg is not None else None}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def draw_polygon(
    center_x_mm: float,
    center_y_mm: float,
    radius_mm: float,
    sides: int = 6,
    inscribed: bool = True,
) -> dict:
    """Aktif sketch'te düzgün çokgen (altıgen, sekizgen vb.) çizer."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is None:
                return {"error": "Aktif sketch yok."}
            segs = sk_mgr.CreatePolygon(
                _m(center_x_mm), _m(center_y_mm), 0.0,
                _m(center_x_mm + radius_mm), _m(center_y_mm), 0.0,
                int(sides), bool(inscribed),
            )
            _get(model, "ViewZoomtofit2")
            return {"drawn": "polygon", "sides": sides, "segments": [str(_get(s, "GetName")) for s in (segs or ())]}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def draw_slot(x1_mm: float, y1_mm: float, x2_mm: float, y2_mm: float, width_mm: float) -> dict:
    """Aktif sketch'te merkezden merkeze düz kanal (straight slot) çizer."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            sk_mgr = _get(model, "SketchManager")
            if _get(sk_mgr, "ActiveSketch") is None:
                return {"error": "Aktif sketch yok."}
            sk_mgr.CreateSketchSlot(
                0, 0, _m(width_mm),
                _m(x1_mm), _m(y1_mm), 0.0,
                _m(x2_mm), _m(y2_mm), 0.0,
                0.0, 0.0, 0.0,
                1, False,
            )
            _get(model, "ViewZoomtofit2")
            return {"drawn": "straight_slot", "p1_mm": [x1_mm, y1_mm], "p2_mm": [x2_mm, y2_mm], "width_mm": width_mm}
        finally:
            pythoncom.CoUninitialize()


# ---------------------------------------------------------------------------
# 4) 3D KATI MODELLEME ARAÇLARI (EXTRUDE, CUT, FILLET, CHAMFER, SHELL)
# ---------------------------------------------------------------------------


@mcp.tool
def extrude_boss(depth_mm: float, mid_plane: bool = False, reverse: bool = False, merge: bool = True) -> dict:
    """Aktif veya seçili 2D sketch'ten katı oluşturur (Boss-Extrude)."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            fm = _get(model, "FeatureManager")
            feat = fm.FeatureExtrusion2(
                True, False, reverse, 6 if mid_plane else 0, 0, _m(depth_mm), 0.0,
                False, False, False, False, 0.0, 0.0,
                False, False, False, False, merge, True, True, 0, 0.0, False,
            )
            if feat is None:
                return {"error": "Boss-Extrude oluşturulamadı. Kapalı profil olduğundan emin ol."}
            _get(model, "ViewZoomtofit2")
            return {"created_feature": str(_get(feat, "Name")), "depth_mm": depth_mm, "mid_plane": mid_plane}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def extrude_cut(
    depth_mm: float = 10.0,
    through_all: bool = False,
    mid_plane: bool = False,
    reverse: bool = False,
) -> dict:
    """Aktif veya seçili 2D sketch ile parçadan kesme yapar (Cut-Extrude)."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            fm = _get(model, "FeatureManager")
            end_cond = 1 if through_all else (6 if mid_plane else 0)
            feat = fm.FeatureCut4(
                True, False, reverse, end_cond, 0, _m(depth_mm), 0.0,
                False, False, False, False, 0.0, 0.0,
                False, False, False, False, False, True, True, True, True, False,
                0, 0.0, False, False,
            )
            if feat is None:
                return {"error": "Cut-Extrude oluşturulamadı. Kesme yönünü (reverse=True) kontrol et."}
            _get(model, "ViewZoomtofit2")
            return {"created_feature": str(_get(feat, "Name")), "through_all": through_all, "depth_mm": None if through_all else depth_mm}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def add_fillet(
    radius_mm: float,
    edge_ids: list[str] | None = None,
    face_ids: list[str] | None = None,
    axis_filter: str | None = None,
    length_mm: float | None = None,
    tangent_propagation: bool = True,
) -> dict:
    """
    Seçilen kenar veya yüzlere sabit yarıçaplı 3D radyus (Fillet) ekler.
    Örn: 4 dikey köşe kenarı için axis_filter='Z' veya list_faces_and_edges'ten alınan edge_ids verilebilir.
    """
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            sw, model = _connect(require_doc=True)
            targets, labels = _resolve_edges_or_faces(model, edge_ids, face_ids, axis_filter, length_mm)
            if not targets:
                return {"error": "Radyus uygulanacak kenar veya yüz bulunamadı."}

            sd = _select_data(model, mark=1)
            model.ClearSelection2(True)
            for idx, ent in enumerate(targets):
                ent.Select4(idx > 0, sd)

            fm = _get(model, "FeatureManager")
            sw_fm_fillet = _sw_const(sw, "swFmFillet")
            fdata = fm.CreateDefinition(sw_fm_fillet)
            fdata.Initialize(0)  # swConstRadiusFillet
            fdata.ConicTypeForCrossSectionProfile = 0  # swFeatureFilletCircular
            fdata.DefaultRadius = _m(radius_mm)
            fdata.PropagateToTangentFaces = bool(tangent_propagation)
            feat = fm.CreateFeature(fdata)
            model.ClearSelection2(True)

            if feat is None:
                return {"error": "Fillet oluşturulamadı. Yarıçap kenar kalınlığına göre çok büyük olabilir."}
            _get(model, "EditRebuild3")
            return {"created_feature": str(_get(feat, "Name")), "radius_mm": radius_mm, "targets": labels}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def add_chamfer(
    width_mm: float,
    angle_deg: float = 45.0,
    edge_ids: list[str] | None = None,
    face_ids: list[str] | None = None,
    axis_filter: str | None = None,
    flip: bool = False,
) -> dict:
    """Seçilen kenar veya yüzlere 3D pah (Chamfer) kırar."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            targets, labels = _resolve_edges_or_faces(model, edge_ids, face_ids, axis_filter)
            if not targets:
                return {"error": "Pah uygulanacak kenar veya yüz bulunamadı."}

            sd = _select_data(model, mark=1)
            model.ClearSelection2(True)
            for idx, ent in enumerate(targets):
                ent.Select4(idx > 0, sd)

            model.FeatureChamfer(_m(width_mm), math.radians(angle_deg), bool(flip))
            model.ClearSelection2(True)
            _get(model, "EditRebuild3")
            return {"applied": "chamfer", "width_mm": width_mm, "angle_deg": angle_deg, "targets": labels}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def shell_part(thickness_mm: float, remove_face_ids: list[str]) -> dict:
    """Belirtilen yüzleri kaldırarak parçaya kabuk (Shell) kalınlığı verir."""
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            _, _, face_objs, _ = _collect_geometry(model)
            sd = _select_data(model, mark=1)
            model.ClearSelection2(True)
            for idx, fid in enumerate(remove_face_ids):
                if fid not in face_objs:
                    return {"error": f"'{fid}' yüzü bulunamadı."}
                face_objs[fid].Select4(idx > 0, sd)

            model.InsertFeatureShell(_m(thickness_mm), False)
            model.ClearSelection2(True)
            _get(model, "EditRebuild3")
            return {"applied": "shell", "thickness_mm": thickness_mm, "removed_faces": remove_face_ids}
        finally:
            pythoncom.CoUninitialize()


@mcp.tool
def export_model(file_path: str) -> dict:
    """
    Açık parçayı verilen dosya yoluna kaydeder/dışa aktarır.
    Uzantıya göre .STEP, .STL, .IGES, .PDF, .SLDPRT veya .BMP (ekran görüntüsü) destekler.
    """
    import pythoncom

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            _, model = _connect(require_doc=True)
            abs_path = os.path.abspath(os.path.expanduser(file_path))
            os.makedirs(os.path.dirname(abs_path), exist_ok=True)
            ext = os.path.splitext(abs_path)[1].lower()
            prev_mtime = os.path.getmtime(abs_path) if os.path.exists(abs_path) else 0.0
            if ext == ".bmp":
                api_ok = bool(model.SaveBMP(abs_path, 1280, 720))
            else:
                res = model.SaveAs(abs_path)
                api_ok = res if isinstance(res, bool) else (res in (0, 1))
            exists_now = os.path.isfile(abs_path) and os.path.getmtime(abs_path) >= prev_mtime
            ok = bool(api_ok and exists_now) or (exists_now and os.path.getsize(abs_path) > 0)
            return {
                "exported": ok,
                "path": abs_path,
                "size_bytes": os.path.getsize(abs_path) if os.path.isfile(abs_path) else 0,
            }
        finally:
            pythoncom.CoUninitialize()


# ---------------------------------------------------------------------------
# 5) OMNIBRIDGE TARZI EVRENSEL SOLIDWORKS API KÖPRÜSÜ
# ---------------------------------------------------------------------------


@mcp.tool
def run_solidworks_python(code: str, auto_rebuild: bool = True) -> dict:
    """
    Hazır araçlarda bulunmayan ileri SOLIDWORKS API komutları (Mirror, Pattern, Loft,
    Sweep, Revolve, Hole Wizard, Material, Equations vb.) için KULLANICI ONAYIYLA
    canlı Python/COM kodu çalıştırır.

    Kod içinde hazır gelen değişkenler:
      sw, model, sk_mgr, fm, sel_mgr, get (safe getattr), mm, m, math,
      sw_const(name), select_data(mark=0), get_geometry(), VARIANT, pythoncom,
      result (çıktı eklemek için dict).
    """
    import pythoncom
    from win32com.client import VARIANT

    if _SAFE_MODE:
        return {"ok": False, "error": "Safe mode aktif (--safe-mode). Serbest Python ?al??t?rma kapal?."}

    with _LOCK:
        pythoncom.CoInitialize()
        try:
            sw, model = _connect(require_doc=False)
            out_buf = io.StringIO()
            result_dict: dict[str, Any] = {}

            env: dict[str, Any] = {
                "sw": sw,
                "model": model,
                "sk_mgr": _get(model, "SketchManager") if model is not None else None,
                "fm": _get(model, "FeatureManager") if model is not None else None,
                "sel_mgr": _get(model, "SelectionManager") if model is not None else None,
                "get": _get,
                "mm": _mm,
                "m": _m,
                "math": math,
                "sw_const": lambda name, fb=None: _sw_const(sw, name, fb),
                "select_data": lambda mark=0: _select_data(model, mark),
                "get_geometry": lambda: _collect_geometry(model),
                "VARIANT": VARIANT,
                "pythoncom": pythoncom,
                "result": result_dict,
            }

            with contextlib.redirect_stdout(out_buf):
                exec(code, env, env)

            if auto_rebuild and model is not None:
                try:
                    _get(model, "EditRebuild3")
                except Exception:
                    pass

            return {
                "ok": True,
                "stdout": out_buf.getvalue().strip(),
                "result": result_dict,
            }
        except Exception as exc:
            return {
                "ok": False,
                "error": str(exc),
                "traceback": traceback.format_exc(limit=4),
            }
        finally:
            pythoncom.CoUninitialize()




VIEW_ID_MAP = {
    "front": 1, "?n": 1, "on": 1,
    "back": 2, "arka": 2,
    "left": 3, "sol": 3,
    "right": 4, "sa?": 4, "sag": 4,
    "top": 5, "?st": 5, "ust": 5,
    "bottom": 6, "alt": 6,
    "isometric": 7, "izometrik": 7,
    "trimetric": 8, "trimetrik": 8,
    "dimetric": 9, "dimetrik": 9,
}


@mcp.tool
def capture_viewport(
    view: str = "current",
    width: int = 1024,
    height: int = 768,
    zoom_to_fit: bool = True,
) -> McpImage:
    """
    A??k SOLIDWORKS ekran?n?n g?r?nt?s?n? PNG olarak yakalar ve do?rudan yapay zek?n?n
    g?rsel olarak incelemesi i?in d?ner.
    view: 'current' (mevcut a??), 'isometric', 'front', 'top', 'right', 'left', 'back', 'bottom', 'trimetric'.
    """
    import pythoncom
    import tempfile
    from PIL import Image as PILImage

    with _LOCK:
        pythoncom.CoInitialize()
        temp_bmp = os.path.join(tempfile.gettempdir(), f"sw_viewport_{os.getpid()}.bmp")
        try:
            _, model = _connect(require_doc=True)
            vkey = view.strip().lower()
            if vkey in VIEW_ID_MAP:
                model.ShowNamedView2("", VIEW_ID_MAP[vkey])
            if zoom_to_fit:
                _get(model, "ViewZoomtofit2")
            try:
                _get(model, "GraphicsRedraw2")
            except Exception:
                pass

            ok = bool(model.SaveBMP(temp_bmp, int(width), int(height)))
            if not ok or not os.path.isfile(temp_bmp) or os.path.getsize(temp_bmp) == 0:
                raise RuntimeError("SOLIDWORKS ekran g?r?nt?s? (SaveBMP) al?namad?.")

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



# --- v0.4 Gelismis & Montaj Araclari ---
_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
if _THIS_DIR not in sys.path:
    sys.path.insert(0, _THIS_DIR)
from sw_advanced import register_advanced_tools

register_advanced_tools(
    mcp=mcp,
    lock=_LOCK,
    get=_get,
    mm=_mm,
    m=_m,
    connect=_connect,
    select_data=_select_data,
    sw_const=_sw_const,
    collect_geometry=_collect_geometry,
    plane_index_map=PLANE_INDEX_MAP,
)



# --- v0.5 FEA (SOLIDWORKS Simulation) Araclari ---
from sw_fea import register_fea_tools

register_fea_tools(
    mcp=mcp,
    lock=_LOCK,
    get=_get,
    mm=_mm,
    m=_m,
    connect=_connect,
    collect_geometry=_collect_geometry,
    plane_index_map=PLANE_INDEX_MAP,
    view_id_map=VIEW_ID_MAP,
)


if __name__ == "__main__":
    if "--mcp" in sys.argv:
        mcp.run(show_banner=False)
    else:
        print(json.dumps(audit_underdefined_sketches(), indent=2, ensure_ascii=False))