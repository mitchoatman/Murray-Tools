#! python3
# -*- coding: utf-8 -*-
# DRAFT. Items marked [CONFIRM] need a test in Revit before field use.
# Hanger QC: modeless WebView2 window. Rules on the left, audit results on the right.
# CPython 3 (pyRevit), same engine and WebView2 loading approach as the Bulk BOM tool.
# Self-contained: this file, ui.html and an optional webview2 folder, all inside this pushbutton folder.
import os
import re
import sys
import json
import copy
import math
import time
import shutil
import tempfile
import traceback
import collections

import clr
clr.AddReference('System.Windows.Forms')
clr.AddReference('System.Drawing')
import System
from System import Uri, Environment
from System.Windows.Forms import (Form, DockStyle, FormStartPosition, MessageBox,
                                  Application, Screen, NativeWindow)
from System.Drawing import Size, Icon
from System.Diagnostics import Process
from System.Collections.Generic import List

from Autodesk.Revit.UI import IExternalEventHandler, ExternalEvent
from Autodesk.Revit.DB import (
    FilteredElementCollector,
    BuiltInCategory,
    BuiltInParameter,
    ElementId,
    FabricationPart,
    LocationPoint
)
from pyrevit import revit, forms

try:
    HERE = os.path.dirname(os.path.abspath(__file__))
except NameError:
    from pyrevit import script as _script
    HERE = os.path.dirname(_script.get_script_path())     # [CONFIRM] __file__ is normally set for CPython scripts
UI_PAGE = os.path.join(HERE, 'ui.html')
LOCAL_WEBVIEW2 = os.path.join(HERE, 'webview2')           # optional: the three WebView2 files, if Revit does not already load them
KEEP = '_murray_hanger_qc_window'                         # one window at a time; keeps every object alive after the command returns

# ==============================================================================
# CONFIG FILE STORAGE & DEFAULTS
# ==============================================================================
CONFIG_DIR = r"C:\Temp"
CONFIG_FILE = os.path.join(CONFIG_DIR, "Ribbon_HangerQC.json")
CONFIG_BACKUP_V1 = os.path.join(CONFIG_DIR, "Ribbon_HangerQC_v1_backup.json")
CATCH_ALL_SIZE = 999.0
NEW_GROUP_SPACING_FT = 10.0   # starting value for a material with no recognized rule; also the audit fallback
CAST_IRON_SPACING_FT = 8.0    # project default for cast iron, all sizes (differs from Table 313.3, which shows 5 ft / 10 ft)

# JSON layout (version 2):
#   rod_breaks      : [{"max_size": <pipe in>, "rod_size": <rod in>}, ...]   pipe <= max_size uses that rod
#   spacing_groups  : [{"material": "<name>", "breaks": [{"max_size", "spacing"}, ...]}, ...]
DEFAULT_SPECS = {
    "version": 2,
    "show_passing_details": False,
    "rod_breaks": [
        {"max_size": 4.0, "rod_size": 0.375},
        {"max_size": 8.0, "rod_size": 0.5},
        {"max_size": CATCH_ALL_SIZE, "rod_size": 0.625}
    ],
    "spacing_groups": []
}


def parse_pipe_size(size_str):
    if not size_str:
        return 0.0
    cleaned = str(size_str).replace('"', '').strip()
    try:
        if '/' in cleaned:
            parts = cleaned.split()
            if len(parts) == 2:
                num, denom = parts[1].split('/')
                return float(parts[0]) + (float(num) / float(denom))
            else:
                num, denom = cleaned.split('/')
                return float(num) / float(denom)
        return float(cleaned)
    except:
        return 0.0


def fmt_num(value):
    return "{:.4f}".format(value).rstrip("0").rstrip(".")


def _valid_breaks(breaks, value_key):
    """True if breaks is a non-empty list of dicts with numeric max_size and value_key."""
    if not isinstance(breaks, list) or not breaks:
        return False
    for b in breaks:
        try:
            float(b["max_size"])
            float(b[value_key])
        except:
            return False
    return True


def migrate_v1(data):
    """Convert the old per-size / per-key config into the range-based layout."""
    new = copy.deepcopy(DEFAULT_SPECS)
    new["show_passing_details"] = bool(data.get("show_passing_details", False))

    old_rods = sorted(data.get("rod_specs", []), key=lambda x: x["pipe_size"])
    breaks = []
    for item in old_rods:
        if breaks and abs(breaks[-1]["rod_size"] - item["rod_size"]) < 1e-9:
            breaks[-1]["max_size"] = float(item["pipe_size"])
        else:
            breaks.append({"max_size": float(item["pipe_size"]), "rod_size": float(item["rod_size"])})
    if breaks:
        breaks[-1]["max_size"] = CATCH_ALL_SIZE
        new["rod_breaks"] = breaks

    # Old material spacing rules matched by substring and cannot be mapped to exact model
    # material names, so spacing is not carried over. Groups are created from the model.
    return new


def normalize_specs(data):
    """Fill anything missing or malformed from defaults so the audit never sees a bad shape."""
    specs = copy.deepcopy(DEFAULT_SPECS)
    specs["show_passing_details"] = bool(data.get("show_passing_details", False))
    if _valid_breaks(data.get("rod_breaks"), "rod_size"):
        specs["rod_breaks"] = data["rod_breaks"]
    groups = []
    for g in data.get("spacing_groups", []):
        try:
            if g.get("material") and _valid_breaks(g.get("breaks"), "spacing"):
                groups.append({"material": g["material"], "breaks": g["breaks"], "note": g.get("note", "")})
        except:
            pass
    specs["spacing_groups"] = groups
    return specs


def _tokens(name):
    return re.sub(r"[^a-z0-9]+", " ", (name or "").lower()).split()


def _br(*pairs):
    return [{"max_size": float(a), "spacing": float(b)} for a, b in pairs]


def seed_rule_for_material(material_name):
    """Starting spacing rule for a material name. Returns (breaks, note) or None.
    Values are horizontal spacing from Table 313.3 (Hangers and Supports) as supplied by the user,
    except cast iron, which uses the project default. Names are matched by whole words, and these
    rules only pre-fill a new group: the audit itself still matches group names exactly.
    [CONFIRM] code edition and local amendments for Table 313.3, and that these keyword rules
    recognize your actual material names."""
    t = set(_tokens(material_name))

    if "cast" in t or "hubless" in t:
        return (_br((CATCH_ALL_SIZE, CAST_IRON_SPACING_FT)),
                "Cast iron default: {:g} ft, all sizes".format(CAST_IRON_SPACING_FT))
    if "al" in t and ("pex" in t or "pe" in t):
        return (_br((CATCH_ALL_SIZE, 98.0 / 12.0)),
                "Table 313.3 PEX-AL-PEX / PE-AL-PE: 98 in, all sizes")
    if ("pe" in t and "rt" in t) or "pert" in t:
        return (_br((1.0, 32.0 / 12.0), (CATCH_ALL_SIZE, 4.0)),
                "Table 313.3 PE-RT: 32 in up to 1\", 4 ft above")
    if "pex" in t:
        return (_br((1.0, 32.0 / 12.0), (CATCH_ALL_SIZE, 4.0)),
                "Table 313.3 PEX: 32 in up to 1\", 4 ft above")
    if "cpvc" in t:
        return (_br((1.0, 3.0), (CATCH_ALL_SIZE, 4.0)),
                "Table 313.3 CPVC: 3 ft up to 1\", 4 ft above")
    if "pvc" in t or "abs" in t:
        return (_br((CATCH_ALL_SIZE, 4.0)),
                "Table 313.3 Sch 40 PVC and ABS DWV: 4 ft, all sizes")
    if "polypropylene" in t or "pp" in t:
        return (_br((1.0, 32.0 / 12.0), (CATCH_ALL_SIZE, 4.0)),
                "Table 313.3 Polypropylene: 32 in up to 1\", 4 ft above")
    if t & set(["copper", "brass", "bronze"]):
        return (_br((1.5, 6.0), (CATCH_ALL_SIZE, 10.0)),
                "Table 313.3 Copper and copper alloys: 6 ft up to 1-1/2\", 10 ft at 2\" and larger")
    if "stainless" not in t and (t & set(["steel", "galvanized"]) or ("black" in t and "iron" in t)):
        return (_br((0.75, 10.0), (CATCH_ALL_SIZE, 12.0)),
                "Table 313.3 Steel pipe for water or DWV: 10 ft up to 3/4\", 12 ft at 1\" and larger. Gas steel differs, set manually")
    return None


def default_group_for(material_name):
    seed = seed_rule_for_material(material_name)
    if seed:
        return {"material": material_name, "breaks": seed[0], "note": seed[1]}
    return {
        "material": material_name,
        "breaks": _br((CATCH_ALL_SIZE, NEW_GROUP_SPACING_FT)),
        "note": "No Table 313.3 rule recognized for this name. Placeholder {:g} ft, set it manually".format(NEW_GROUP_SPACING_FT)
    }


def merge_model_materials(specs, materials):
    """Add a pre-filled group for every model material that has none. Existing groups are left alone."""
    have = set(g["material"] for g in specs["spacing_groups"])
    for m in materials:
        if m not in have:
            specs["spacing_groups"].append(default_group_for(m))
    specs["spacing_groups"].sort(key=lambda g: g["material"].lower())
    return specs


def load_specs():
    if not os.path.exists(CONFIG_DIR):
        try:
            os.makedirs(CONFIG_DIR)
        except:
            pass
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r') as f:
                data = json.load(f)
            if "rod_specs" in data and "rod_breaks" not in data:
                # Old format: keep a copy once, then convert.
                try:
                    if not os.path.exists(CONFIG_BACKUP_V1):
                        shutil.copy2(CONFIG_FILE, CONFIG_BACKUP_V1)
                except:
                    pass
                data = migrate_v1(data)
            return normalize_specs(data)
        except:
            pass
    return copy.deepcopy(DEFAULT_SPECS)


def save_specs(specs):
    try:
        with open(CONFIG_FILE, 'w') as f:
            json.dump(specs, f, indent=4)
    except Exception as e:
        print("Could not save config file: {}".format(e))




# ==============================================================================
# REVIT HELPERS
# ==============================================================================
def get_id_value(eid):
    try:
        return int(eid.Value)            # Revit 2024+
    except AttributeError:
        return int(eid.IntegerValue)     # older


def make_element_id(val, revit_ver):
    """Fallback only (the window normally reuses the ElementId objects it read). Revit 2024+ takes a 64-bit
    value, 2022 and 2023 take a 32-bit int, so the constructor is chosen by version, not by trial and error."""
    if revit_ver >= 2024:
        return ElementId(System.Int64(val))
    return ElementId(int(val))


def collect_model_materials(doc):
    """Unique Part Material names on Fabrication straights in the whole model.
    Uses the same get_host_pipe_material() as the audit so names match exactly.
    [CONFIRM] Speed on large models, and that straights carry the material you expect."""
    mats = set()
    try:
        collector = FilteredElementCollector(doc) \
            .OfCategory(BuiltInCategory.OST_FabricationPipework) \
            .WhereElementIsNotElementType()
        for p in collector:
            if isinstance(p, FabricationPart) and is_pipe(p):
                name = get_host_pipe_material(p)
                if name:
                    mats.add(name.strip())
    except Exception:
        pass
    return sorted(mats, key=lambda m: m.lower())


def pick_by_size(breaks, pipe_size_in, value_key):
    """First range (smallest 'Up To Size') that covers the pipe. Larger than all ranges uses the largest."""
    ordered = sorted(breaks, key=lambda b: b["max_size"])
    for b in ordered:
        if pipe_size_in <= b["max_size"] + 0.0001:
            return b[value_key]
    return ordered[-1][value_key]


def get_required_rod_size(pipe_size_in, rod_breaks):
    return pick_by_size(rod_breaks, pipe_size_in, "rod_size")


def get_max_allowed_spacing(material_name, pipe_size_in, specs):
    """Returns (max spacing ft, used_fallback). Material match is exact (trimmed), no fuzzy matching."""
    key = (material_name or "").strip()
    for g in specs["spacing_groups"]:
        if g["material"] == key:
            return pick_by_size(g["breaks"], pipe_size_in, "spacing"), False
    return NEW_GROUP_SPACING_FT, True


def get_host_pipe_material(host_elem):
    if not host_elem:
        return "Steel"

    p_mat = host_elem.get_Parameter(BuiltInParameter.FABRICATION_PART_MATERIAL)
    if p_mat and p_mat.HasValue:
        val_str = p_mat.AsValueString() or p_mat.AsString()
        if val_str:
            return val_str.split(':')[0].strip()

    p_pm = host_elem.LookupParameter("Part Material")
    if p_pm and p_pm.HasValue:
        val_str = p_pm.AsValueString() or p_pm.AsString()
        if val_str:
            return val_str.split(':')[0].strip()

    if hasattr(host_elem, "MaterialName") and host_elem.MaterialName:
        return host_elem.MaterialName.split(':')[0].strip()

    return "Steel"


def get_actual_rod_diameter(hanger):
    try:
        for anc in hanger.GetPartAncillaryUsage():
            if anc.AncillaryWidthOrDiameter > 0:
                return anc.AncillaryWidthOrDiameter * 12.0
    except Exception:
        pass

    p_rod = hanger.LookupParameter('FP_Rod Size')
    if p_rod and p_rod.HasValue:
        val = p_rod.AsDouble()
        if val > 0:
            return val * 12.0
        val_str = p_rod.AsString() or p_rod.AsValueString()
        if val_str:
            return parse_pipe_size(val_str)

    return 0.0


def is_trapeze(hanger):
    p = hanger.LookupParameter("Family")
    if p and p.HasValue:
        fam = (p.AsValueString() or p.AsString() or "").lower()
        return "trapeze" in fam
    return False


def get_hanger_location(hanger):
    loc = hanger.Location
    if isinstance(loc, LocationPoint):
        return loc.Point
    elif hasattr(loc, "Point"):
        return loc.Point

    conn_mgr = hanger.ConnectorManager
    if conn_mgr and conn_mgr.Connectors.Size > 0:
        for c in conn_mgr.Connectors:
            return c.Origin

    return None


def planar_distance(pt1, pt2):
    return math.sqrt((pt2.X - pt1.X) ** 2 + (pt2.Y - pt1.Y) ** 2)


def is_pipe(element):
    try:
        p = element.LookupParameter('Part Pattern Number')
        if p and p.HasValue:
            return p.AsInteger() == 2041
    except Exception:
        pass
    return False


def vertical_fab(element):
    """True if the pipe vector angle from horizontal exceeds 22.5 degrees (riser check)."""
    try:
        pts = [c.Origin for c in element.ConnectorManager.Connectors]
        if len(pts) >= 2:
            v = pts[1].Subtract(pts[0])
            if v.GetLength() < 0.0001:
                return False
            v = v.Normalize()
            angle_from_horizontal = math.asin(abs(v.Z))
            return angle_from_horizontal > math.radians(22.5)
    except Exception:
        pass
    return False


def get_pipe_centerline_elevation(pipe_elem):
    try:
        conn_mgr = pipe_elem.ConnectorManager
        if conn_mgr and conn_mgr.Connectors.Size >= 2:
            conns = [c for c in conn_mgr.Connectors]
            return (conns[0].Origin.Z + conns[1].Origin.Z) / 2.0
    except Exception:
        pass
    loc = pipe_elem.Location
    if isinstance(loc, LocationPoint):
        return loc.Point.Z
    elif hasattr(loc, "Point"):
        return loc.Point.Z
    return 0.0


def is_pipe_supported_by_trapeze(pipe_elem, trapeze_boxes):
    """True if the pipe centerline falls inside any trapeze bounding box."""
    try:
        conn_mgr = pipe_elem.ConnectorManager
        if not conn_mgr or conn_mgr.Connectors.Size < 2:
            return False
        conns = [c.Origin for c in conn_mgr.Connectors]
        p1, p2 = conns[0], conns[1]

        for bbox in trapeze_boxes:
            # Expand bounding box height slightly (+/- 0.5 ft) to account for pipe centerline elevation
            min_z = bbox.Min.Z - 0.5
            max_z = bbox.Max.Z + 0.5
            if (p1.Z < min_z and p2.Z < min_z) or (p1.Z > max_z and p2.Z > max_z):
                continue

            min_x, max_x = min(bbox.Min.X, bbox.Max.X), max(bbox.Min.X, bbox.Max.X)
            min_y, max_y = min(bbox.Min.Y, bbox.Max.Y), max(bbox.Min.Y, bbox.Max.Y)
            pipe_min_x, pipe_max_x = min(p1.X, p2.X), max(p1.X, p2.X)
            pipe_min_y, pipe_max_y = min(p1.Y, p2.Y), max(p1.Y, p2.Y)

            if (pipe_max_x >= min_x and pipe_min_x <= max_x) and \
               (pipe_max_y >= min_y and pipe_min_y <= max_y):
                return True
    except Exception:
        pass
    return False


# ==============================================================================
# AUDIT: same checks as the dialog version, returns data for the page instead of printing
# ==============================================================================
def run_audit(doc, specs, id_map):
    """id_map receives {int id value: ElementId} for every id sent to the page, so a click can select
    the real ElementId object without rebuilding it (version proof for Revit 2022 to 2027)."""
    def vid(eid):
        v = get_id_value(eid)
        id_map[v] = eid
        return v

    t0 = time.time()
    view = doc.ActiveView
    view_name = view.Name if view else ""
    try:
        hangers = [h for h in FilteredElementCollector(doc, view.Id)
                   .OfCategory(BuiltInCategory.OST_FabricationHangers)
                   .WhereElementIsNotElementType() if isinstance(h, FabricationPart)]
        all_pipes = [p for p in FilteredElementCollector(doc, view.Id)
                     .OfCategory(BuiltInCategory.OST_FabricationPipework)
                     .WhereElementIsNotElementType() if isinstance(p, FabricationPart) and is_pipe(p)]
    except Exception as ex:
        return {"error": "The active view '{}' cannot be audited. Activate a plan, section or 3D view and run again. ({})".format(view_name, ex)}

    rod_breaks = specs["rod_breaks"]
    show_details = bool(specs.get("show_passing_details", False))

    unhosted = []
    failed_rows = []
    passed_by_group = collections.defaultdict(list)
    fallback_materials = set()
    rod_fail_count = 0
    space_fail_count = 0
    passed_count = 0

    # 1. Separate trapeze hangers and collect bounding boxes; gather hosted hangers per host pipe
    trapeze_boxes = []
    host_to_hangers = collections.defaultdict(list)
    hosted_pipe_ids = set()

    for hanger in hangers:
        if is_trapeze(hanger):
            bbox = hanger.get_BoundingBox(view)
            if bbox:
                trapeze_boxes.append(bbox)
            continue

        hosted_info = hanger.GetHostedInfo()
        host_eid = hosted_info.HostId if hosted_info else None
        if host_eid is None or vid(host_eid) == -1:
            unhosted.append(vid(hanger.Id))
            continue

        host_elem = doc.GetElement(host_eid)
        if not host_elem or not isinstance(host_elem, FabricationPart):
            unhosted.append(vid(hanger.Id))
            continue

        h_loc = get_hanger_location(hanger)
        if not h_loc:
            unhosted.append(vid(hanger.Id))
            continue

        host_id = vid(host_eid)
        hosted_pipe_ids.add(host_id)

        size_param = host_elem.LookupParameter("Size")
        size_str = size_param.AsString() if size_param else ""
        pipe_size_in = parse_pipe_size(size_str)
        material_str = get_host_pipe_material(host_elem)

        actual_rod_in = round(get_actual_rod_diameter(hanger), 3)
        req_rod_in = get_required_rod_size(pipe_size_in, rod_breaks)
        is_rod_ok = (actual_rod_in + 0.001) >= req_rod_in
        if not is_rod_ok:
            rod_fail_count += 1

        host_to_hangers[host_id].append({
            "hanger_id": vid(hanger.Id),
            "host_elem": host_elem,
            "loc": h_loc,
            "size": pipe_size_in,
            "material": material_str,
            "actual_rod": actual_rod_in,
            "req_rod": req_rod_in,
            "is_rod_ok": is_rod_ok
        })

    # 2. Missing hangers: horizontal, longer than 10 ft, higher than 5 ft, no hosted hanger, not on a trapeze
    missing = []
    for pipe_elem in all_pipes:
        if vertical_fab(pipe_elem):
            continue
        p_length = pipe_elem.CenterlineLength
        p_elev = get_pipe_centerline_elevation(pipe_elem)
        if p_length > 10.0 and p_elev > 5.0:
            if vid(pipe_elem.Id) not in hosted_pipe_ids:
                if is_pipe_supported_by_trapeze(pipe_elem, trapeze_boxes):
                    continue
                size_param = pipe_elem.LookupParameter("Size")
                size_str = size_param.AsString() if size_param else ""
                missing.append({
                    "id": vid(pipe_elem.Id),
                    "size": "{:.2f}\"".format(parse_pipe_size(size_str)),
                    "material": get_host_pipe_material(pipe_elem),
                    "length": "{:.2f}'".format(p_length),
                    "elev": "{:.2f}'".format(p_elev)
                })

    # 3. Spacing per host pipe segment
    for host_id, hanger_list in host_to_hangers.items():
        host_pipe = hanger_list[0]["host_elem"]
        conn_mgr = host_pipe.ConnectorManager
        if conn_mgr and conn_mgr.Connectors.Size >= 2:
            try:
                conns = [c for c in conn_mgr.Connectors]
                dir_vec = conns[1].Origin.Subtract(conns[0].Origin).Normalize()
                hanger_list.sort(key=lambda item: item["loc"].DotProduct(dir_vec))
            except Exception:
                pass

        for i, item in enumerate(hanger_list):
            pipe_size_in = item["size"]
            material_str = item["material"]
            max_allowed, used_fallback = get_max_allowed_spacing(material_str, pipe_size_in, specs)
            if used_fallback:
                fallback_materials.add(material_str)

            if i > 0:
                spacing_ft = planar_distance(item["loc"], hanger_list[i - 1]["loc"])
                is_spacing_ok = spacing_ft <= (max_allowed + 0.15)
                spacing_str = "{:.2f}'".format(spacing_ft)
            else:
                spacing_str = "N/A (Single Hanger)" if len(hanger_list) == 1 else "N/A (First)"
                is_spacing_ok = True

            if not is_spacing_ok:
                space_fail_count += 1

            row = {
                "hanger": item["hanger_id"],
                "host": host_id,
                "size": "{:.2f}\"".format(pipe_size_in),
                "material": material_str,
                "rod": "{:.3f}\" / {:.3f}\"".format(item["actual_rod"], item["req_rod"]),
                "rod_ok": item["is_rod_ok"],
                "spacing": spacing_str,
                "max": "{:.1f}'".format(max_allowed),
                "spacing_ok": is_spacing_ok
            }
            if not item["is_rod_ok"] or not is_spacing_ok:
                failed_rows.append(row)
            else:
                passed_count += 1
                passed_by_group["{:.2f}\" {}".format(pipe_size_in, material_str)].append(row)

    passed_groups = []
    for grp_name, rows in sorted(passed_by_group.items()):
        passed_groups.append({
            "group": grp_name, "size": rows[0]["size"], "material": rows[0]["material"],
            "rod": rows[0]["rod"], "count": len(rows), "max": rows[0]["max"]
        })

    passed_detail = []
    if show_details:
        for rows in passed_by_group.values():
            passed_detail.extend(rows)

    return {
        "view": view_name,
        "seconds": round(time.time() - t0, 1),
        "summary": {
            "passed": passed_count, "missing": len(missing), "rod_fail": rod_fail_count,
            "space_fail": space_fail_count, "total": len(hangers)
        },
        "missing": missing,
        "unhosted": unhosted,
        "violations": failed_rows,
        "passed_groups": passed_groups,
        "passed_detail": passed_detail,
        "fallback_materials": sorted(fallback_materials),
        "fallback_ft": NEW_GROUP_SPACING_FT
    }


# ==============================================================================
# SPEC VALIDATION (page already validates; this protects the JSON file)
# ==============================================================================
def validate_specs(raw):
    """Returns (specs, error). Sorts ranges and groups."""
    def clean(breaks, key, label):
        out = []
        for b in breaks or []:
            s = float(b["max_size"])
            v = float(b[key])
            if s <= 0 or v <= 0:
                raise ValueError("{}: every value must be greater than 0.".format(label))
            out.append((s, v))
        if not out:
            raise ValueError("{}: add at least one range.".format(label))
        if len(set(s for s, v in out)) != len(out):
            raise ValueError("{}: two rows have the same 'Up To Size'.".format(label))
        out.sort()
        return [{"max_size": s, key: v} for s, v in out]
    try:
        specs = {
            "version": 2,
            "show_passing_details": bool(raw.get("show_passing_details", False)),
            "rod_breaks": clean(raw.get("rod_breaks"), "rod_size", "Rod sizes"),
            "spacing_groups": []
        }
        seen = set()
        for g in raw.get("spacing_groups", []):
            m = str(g["material"]).strip()
            if not m or m in seen:
                raise ValueError("Duplicate or empty material group name.")
            seen.add(m)
            specs["spacing_groups"].append({
                "material": m,
                "breaks": clean(g.get("breaks"), "spacing", "Spacing for {}".format(m)),
                "note": str(g.get("note", ""))
            })
        specs["spacing_groups"].sort(key=lambda g: g["material"].lower())
        return specs, None
    except Exception as ex:
        return None, str(ex)


# ==============================================================================
# WEBVIEW2 LOADING (same approach as the Bulk BOM tool)
# ==============================================================================
def load_webview2():
    """Loads the WebView2 WinForms control. Tries what pyRevit/Revit already has, then the local webview2 folder."""
    def attempt():
        clr.AddReference('Microsoft.Web.WebView2.Core')
        clr.AddReference('Microsoft.Web.WebView2.WinForms')
    try:
        attempt()
        return True
    except Exception:
        pass
    for asm in System.AppDomain.CurrentDomain.GetAssemblies():
        if asm.GetName().Name.startswith('Microsoft.Web.WebView2'):
            d = os.path.dirname(asm.Location)
            if d and d not in sys.path:
                sys.path.append(d)
    try:
        attempt()
        return True
    except Exception:
        pass
    if os.path.isdir(LOCAL_WEBVIEW2):
        sys.path.append(LOCAL_WEBVIEW2)
        os.environ['PATH'] = LOCAL_WEBVIEW2 + os.pathsep + os.environ.get('PATH', '')
        try:
            clr.AddReference(os.path.join(LOCAL_WEBVIEW2, 'Microsoft.Web.WebView2.Core.dll'))
            clr.AddReference(os.path.join(LOCAL_WEBVIEW2, 'Microsoft.Web.WebView2.WinForms.dll'))
            return True
        except Exception:
            pass
    return False


def webview2_versions():
    out = []
    for asm in System.AppDomain.CurrentDomain.GetAssemblies():
        n = asm.GetName()
        if n.Name.startswith('Microsoft.Web.WebView2'):
            try:
                loc = asm.Location
            except Exception:
                loc = ''
            out.append('%s %s (%s)' % (n.Name, n.Version, loc))
    return '\n'.join(out) or 'no WebView2 assemblies loaded'


def make_environment(user_dir, timeout=30):
    """Creates the WebView2 environment through the Core assembly directly (see the Bulk BOM tool for why)."""
    from Microsoft.Web.WebView2.Core import CoreWebView2Environment
    task = CoreWebView2Environment.CreateAsync(None, user_dir, None)
    t0 = time.time()
    while not task.IsCompleted:
        Application.DoEvents()
        time.sleep(0.01)
        if time.time() - t0 > timeout:
            raise Exception('WebView2 environment creation timed out')
    if task.IsFaulted:
        raise task.Exception
    return task.Result


def revit_icon():
    try:
        return Icon.ExtractAssociatedIcon(Process.GetCurrentProcess().MainModule.FileName)
    except Exception:
        return None


def handler_class():
    """The ExternalEvent handler class, made once per Revit session (a .NET type cannot be defined twice)."""
    holder = sys.modules.setdefault(KEEP + '_cls', type(sys)(KEEP + '_cls'))
    if not hasattr(holder, 'PumpHandler'):
        class PumpHandler(IExternalEventHandler):
            __namespace__ = 'MurrayHangerQC'

            def __init__(self, fn):
                self.fn = fn

            def Execute(self, uiapp):
                self.fn()

            def GetName(self):
                return 'Murray Hanger QC'
        holder.PumpHandler = PumpHandler
    return holder.PumpHandler


# ==============================================================================
# WINDOW
# ==============================================================================
def main():
    old = sys.modules.get(KEEP)
    if old is not None:
        try:
            if not old.form.IsDisposed:
                old.form.Activate()
                return
        except Exception:
            pass

    doc = revit.doc
    uidoc = revit.uidoc
    if doc is None or doc.IsFamilyDocument:
        forms.alert('Open a Revit project first.', exitscript=True)

    if not os.path.exists(UI_PAGE):
        forms.alert('ui.html was not found next to this script:\n' + UI_PAGE, exitscript=True)

    if not load_webview2():
        forms.alert(
            'The WebView2 control could not be loaded.\n\n'
            'Copy Microsoft.Web.WebView2.Core.dll, Microsoft.Web.WebView2.WinForms.dll and WebView2Loader.dll '
            'into:\n' + LOCAL_WEBVIEW2 + '\n\nThe WebView2 Runtime must also be installed on this PC.',
            exitscript=True)

    from Microsoft.Web.WebView2.WinForms import WebView2

    pi = doc.ProjectInformation
    project = ((getattr(pi, 'Number', '') or '') + ' ' + (getattr(pi, 'Name', '') or '')).strip() or doc.Title

    form = Form()
    form.Text = 'Murray Company | Hanger QC'
    icon = revit_icon()
    if icon is not None:
        form.Icon = icon
    form.StartPosition = FormStartPosition.CenterScreen
    wa = Screen.PrimaryScreen.WorkingArea
    form.Size = Size(min(1500, wa.Width), min(950, wa.Height))
    form.MinimumSize = Size(1000, 560)

    wv = WebView2()
    wv.Dock = DockStyle.Fill
    form.Controls.Add(wv)
    user_dir = os.path.join(tempfile.gettempdir(), 'MurrayHangerQC_WebView2')
    try:
        env = make_environment(user_dir)
    except Exception as ex:
        forms.alert('WebView2 could not create its environment:\n%s\n\nLoaded:\n%s' % (ex, webview2_versions()),
                    exitscript=True)

    state = {'ext': None, 'owner': None, 'materials': [], 'tasks': collections.deque(), 'ids': {}}
    revit_ver = int(doc.Application.VersionNumber)

    def reply(obj):
        try:
            wv.CoreWebView2.PostWebMessageAsString(json.dumps(obj))
        except Exception:
            pass

    def queue(name, payload=None):
        state['tasks'].append((name, payload))
        state['ext'].Raise()

    # ---- Tasks that run inside a Revit API context (ExternalEvent) ----
    def task_init(_):
        state['materials'] = collect_model_materials(doc)
        specs = merge_model_materials(load_specs(), state['materials'])
        reply({'type': 'specs', 'specs': specs, 'project': project, 'view': doc.ActiveView.Name,
               'materials': len(state['materials'])})

    def task_rescan(raw):
        specs, err = validate_specs(raw)
        if err:
            reply({'type': 'error', 'message': err})
            return
        before = set(g['material'] for g in specs['spacing_groups'])
        state['materials'] = collect_model_materials(doc)
        merge_model_materials(specs, state['materials'])
        added = [g['material'] for g in specs['spacing_groups'] if g['material'] not in before]
        reply({'type': 'specs', 'specs': specs, 'project': project, 'view': doc.ActiveView.Name,
               'materials': len(state['materials']), 'added': added})

    def task_audit(specs):
        state['ids'] = {}
        result = run_audit(doc, specs, state['ids'])
        result['type'] = 'error' if 'error' in result else 'results'
        if 'error' in result:
            result['message'] = result['error']
        result['project'] = project
        reply(result)

    def task_select(ids):
        try:
            col = List[ElementId]()
            for v in ids:
                v = int(v)
                eid = state['ids'].get(v)
                if eid is None:
                    eid = make_element_id(v, revit_ver)
                if doc.GetElement(eid) is not None:
                    col.Add(eid)
            if col.Count == 0:
                reply({'type': 'error', 'message': 'Those elements were not found. They may have been deleted since the audit ran.'})
                return
            uidoc.Selection.SetElementIds(col)
            if col.Count == 1:
                uidoc.ShowElements(col)       # [CONFIRM] zoom behavior on a hanger in the current view
        except Exception as ex:
            reply({'type': 'error', 'message': 'Could not select: %s' % ex})

    task_map = {'init': task_init, 'rescan': task_rescan, 'audit': task_audit, 'select': task_select}

    def pump_once():
        """Runs inside a Revit API context."""
        while state['tasks']:
            name, payload = state['tasks'].popleft()
            try:
                task_map[name](payload)
            except Exception as ex:
                reply({'type': 'error', 'message': '%s' % ex})
                sys.stderr.write(traceback.format_exc())

    # ---- Messages from the page (window thread, no Revit API context) ----
    def on_message(sender, args):
        try:
            msg = json.loads(args.TryGetWebMessageAsString())
            cmd = msg.get('cmd')
            if cmd == 'ready':
                reply({'type': 'busy', 'what': 'Reading model materials'})
                queue('init')
            elif cmd == 'run':
                specs, err = validate_specs(msg.get('specs') or {})
                if err:
                    reply({'type': 'error', 'message': err})
                    return
                save_specs(specs)
                reply({'type': 'busy', 'what': 'Running audit on the active view'})
                queue('audit', specs)
            elif cmd == 'defaults':
                fresh = merge_model_materials(copy.deepcopy(DEFAULT_SPECS), state['materials'])
                fresh['show_passing_details'] = bool((msg.get('specs') or {}).get('show_passing_details', False))
                reply({'type': 'specs', 'specs': fresh, 'project': project, 'materials': len(state['materials']),
                       'defaults': True})
            elif cmd == 'rescan':
                reply({'type': 'busy', 'what': 'Reading model materials'})
                queue('rescan', msg.get('specs') or {})
            elif cmd == 'select':
                ids = msg.get('ids') or []
                if ids:
                    queue('select', ids)
        except Exception as ex:
            reply({'type': 'error', 'message': '%s' % ex})
            sys.stderr.write(traceback.format_exc())

    def on_init_done(sender, args):
        if not args.IsSuccess:
            MessageBox.Show('WebView2 failed to start: %s\n\nLoaded:\n%s' % (args.InitializationException, webview2_versions()))
            return
        wv.CoreWebView2.WebMessageReceived += on_message
        wv.CoreWebView2.Navigate(Uri(UI_PAGE).AbsoluteUri)

    wv.CoreWebView2InitializationCompleted += on_init_done
    wv.EnsureCoreWebView2Async(env)

    try:
        state['ext'] = ExternalEvent.Create(handler_class()(pump_once))
    except Exception as ex:
        forms.alert('ExternalEvent could not be created:\n%s' % ex, exitscript=True)

    def on_closed(sender, args):
        try:
            if state['ext'] is not None:
                state['ext'].Dispose()
            if state['owner'] is not None:
                state['owner'].ReleaseHandle()
        except Exception:
            pass
        try:
            if icon is not None:
                icon.Dispose()
        except Exception:
            pass
        sys.modules.pop(KEEP, None)

    form.FormClosed += on_closed
    keep = type(sys)(KEEP)
    keep.form, keep.wv, keep.state, keep.handlers = form, wv, state, (on_message, on_init_done, on_closed, pump_once)
    sys.modules[KEEP] = keep

    owner = NativeWindow()
    owner.AssignHandle(Process.GetCurrentProcess().MainWindowHandle)    # keeps the window above Revit
    state['owner'] = owner
    keep.owner = owner
    form.Show(owner)


main()
