# -*- coding: UTF-8 -*-
# DRAFT. Items marked [CONFIRM] need a test in Revit before field use.
#
# Place Duct Hangers: one dialog with the hanger settings and the selection preview side by side.
#   Left pane  : round and rectangular hanger, spacing, distance from ends, attach to structure
#   Right pane : selection summary and a live preview of what Place Hangers will do
# Settings are still stored in C:\Temp\Ribbon_Duct-Hanger-Config.json (same file and keys as the old
# config script). The placement code below is unchanged from the previous script, except for:
#   - couplers (CID 522): they stay in the run so length and spacing continue across them, but no
#     hanger is placed on a coupler.  [CONFIRM] test couplers in Revit before field use.
#   - elbows and bends: same treatment. An elbow between two straights keeps the run continuous, so
#     hangers are spaced from one end of the whole run to the other. The end distance applies at the
#     true ends of the run and on each side of every elbow (one hanger each side, none on the elbow).
#     From each of those fixed hangers the spacing steps at the full maximum, so only the last hanger
#     before the next fixed one is closer than the maximum.
#     Elbows next to the selected duct are picked up automatically even if they were not selected.
#     [CONFIRM] test elbows in Revit before field use.
#   - reducers (CID 51): carried through the run like couplers, so the run does not stop and start at a
#     reducer. No hanger is placed on a reducer. A reducer next to the selected duct is picked up
#     automatically. [CONFIRM] test reducers in Revit before field use.
#   - the default round duct hanger is "Hanger Strap Round 1pt" (used when no saved hanger is found).
# Modeless: the dialog stays open while you work in Revit. Revit calls (pick, selection, save, place) run
# through an ExternalEvent. Settings are saved automatically on Pick, Use Current Selection, Place Hangers
# and Close. Target: Revit 2022 to 2027, IronPython 2.7, plain WPF (no WebView2).
# Keeps the IronPython engine alive after the click so the dialog's event handlers keep working.
__persistentengine__ = True

import Autodesk
import clr
import json
import math
import os
import sys
import traceback
import System

clr.AddReference("PresentationFramework")
clr.AddReference("PresentationCore")
clr.AddReference("WindowsBase")
clr.AddReference("System.Windows.Forms")
clr.AddReference("WindowsFormsIntegration")

from System import Array, TimeSpan
from System.Windows import (
    Window, WindowState, WindowStyle, ResizeMode, Thickness, WindowStartupLocation, HorizontalAlignment, VerticalAlignment,
    GridLength, GridUnitType, FontWeights, CornerRadius, TextWrapping, Visibility
)
from System.Windows.Controls import (
    TextBox, Button, Grid, RowDefinition, ColumnDefinition, ComboBox, ScrollViewer,
    StackPanel, ScrollBarVisibility, TextBlock, Orientation, CheckBox, Border
)
from System.Windows.Interop import WindowInteropHelper
from System.Windows.Markup import XamlReader
from System.Windows.Threading import DispatcherTimer
from System.Windows.Forms.Integration import ElementHost
from System.Windows.Media import FontFamily, SolidColorBrush, Color, Brushes

from Autodesk.Revit.DB import (
    Transaction, FabricationConfiguration, FabricationPart, ConnectorProfileType
)
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI import (
    TaskDialog, TaskDialogCommonButtons, TaskDialogResult, TaskDialogCommandLinkId,
    IExternalEventHandler, ExternalEvent
)
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType

RevitVersion = __revit__.Application.VersionNumber
RevitINT = float(RevitVersion)

CONFIG_FOLDER = r"C:\Temp"
CONFIG_PATH = os.path.join(CONFIG_FOLDER, "Ribbon_Duct-Hanger-Config.json")
CONNECT_TOL = 0.1

COUPLER_CID = 522
REDUCER_CID = 51
DEFAULT_ROUND_HANGER = "Hanger Strap Round 1pt"


def is_coupler(elem):
    try:
        return int(elem.ItemCustomId) == COUPLER_CID
    except:
        return False


def is_reducer(elem):
    """Reducer (CID 51) with two connectors: carried through the run like a coupler."""
    try:
        if not isinstance(elem, FabricationPart): return False
        if int(elem.ItemCustomId) != REDUCER_CID: return False
        return len(get_connectors(elem)) == 2
    except:
        return False


def is_carried(elem):
    """Parts that stay in the run for length and spacing but never get a hanger."""
    return is_coupler(elem) or is_turn_fitting(elem) or is_reducer(elem)


# Words in the part name that mark a turn fitting (elbow type). A turn fitting with exactly two
# connectors is carried through the run like a coupler so the run stays one continuous run.
TURN_WORDS = ["elbow", "bend", "gored", "radius", "miter", "stamped", "offset", "45"]


def is_turn_fitting(elem):
    if not isinstance(elem, FabricationPart): return False
    if is_coupler(elem): return False
    try:
        if len(get_connectors(elem)) != 2: return False
    except:
        return False
    name = get_param_text(elem, ["Item Name", "Item Description", "Description", "Family", "Type Name"]) or ""
    name = name.lower()
    return any(x in name for x in TURN_WORDS)


def gather_members(elements):
    """Returns (hosts, members). hosts are the straight duct parts that get hangers. members are the hosts
    plus the couplers, elbows and reducers that were selected or that sit next to the selected duct, so a
    run stays continuous through them."""
    hosts = []
    members = []
    ids = set()
    for e in elements:
        try:
            if is_supported_hanger_host(e):
                if not is_carried(e):
                    hosts.append(e)
                members.append(e)
                ids.add(e.Id)
            elif is_turn_fitting(e) or is_reducer(e):
                members.append(e)
                ids.add(e.Id)
        except:
            pass

    frontier = list(members)
    guard = 0
    while frontier and guard < 5000:
        guard += 1
        cur = frontier.pop()
        for c in get_connectors(cur):
            try:
                for r in c.AllRefs:
                    o = r.Owner
                    if o is None or o.Id in ids: continue
                    if is_turn_fitting(o) or is_reducer(o):
                        ids.add(o.Id)
                        members.append(o)
                        frontier.append(o)
            except:
                pass
    return hosts, members


DEFAULTS = {
    "ROUND_HANGER": DEFAULT_ROUND_HANGER,
    "RECT_HANGER": "",
    "END_DIST_IN": "12",
    "ROUND_MAX_SPACING_FT": "8",
    "RECT_MAX_SPACING_FT": "8",
    "ATTACH_TO_STRUCTURE": True,
}
DOMAIN_KEY = "Murray.PlaceDuctHangers.Window"


class FabricationPartSelectionFilter(ISelectionFilter):
    def AllowElement(self, element):
        return isinstance(element, FabricationPart)

    def AllowReference(self, reference, point):
        return False


def get_connectors(element):
    try: return list(element.ConnectorManager.Connectors)
    except: return []


def get_param_double(elem, names):
    for name in names:
        try:
            p = elem.LookupParameter(name)
            if p and p.HasValue: return p.AsDouble()
        except: pass
    return None


def get_param_text(elem, names):
    for name in names:
        try:
            p = elem.LookupParameter(name)
            if not p: continue
            s = p.AsString()
            if s and s.strip(): return s.strip()
            s = p.AsValueString()
            if s and s.strip(): return s.strip()
        except: pass
    return None


def get_service_name(elem):
    return get_param_text(elem, ["Fabrication Service", "Fabrication Service Name", "Service Name"])


def vertical_fab(element):
    conns = get_connectors(element)
    if len(conns) < 2: return False
    v = conns[1].Origin.Subtract(conns[0].Origin)
    length = v.GetLength()
    if length < 0.0001: return False
    angle = math.asin(abs(v.Z / length))
    return angle > math.radians(85)


def get_shape_info(elem):
    conns = get_connectors(elem)
    for c in conns:
        try:
            if c.Shape == ConnectorProfileType.Round:
                dia = c.Radius * 2.0
                if dia > 0: return {"shape": "ROUND", "diameter": dia}
            elif c.Shape == ConnectorProfileType.Rectangular:
                w, h = c.Width, c.Height
                if w > 0 and h > 0: return {"shape": "RECT", "width": w, "height": h}
        except: pass

    diameter = get_param_double(elem, ["Main Diameter", "Diameter", "Item Diameter", "Overall Diameter"])
    if diameter and diameter > 0: return {"shape": "ROUND", "diameter": diameter}

    width = get_param_double(elem, ["Main Primary Width", "Width", "Item Width", "Overall Width"])
    height = get_param_double(elem, ["Depth", "Main Secondary Depth", "Height", "Item Height", "Overall Height"])
    if width and height and width > 0 and height > 0:
        return {"shape": "RECT", "width": width, "height": height}

    return None


def get_main_connectors(elem):
    conns = get_connectors(elem)
    if len(conns) <= 2: return conns

    try:
        L = elem.CenterlineLength
    except:
        L = 0.0

    if L <= 0:
        return conns[:2]

    best_pair = (conns[0], conns[1])
    min_diff = float('inf')

    for i in range(len(conns)):
        for j in range(i+1, len(conns)):
            d = conns[i].Origin.DistanceTo(conns[j].Origin)
            diff = abs(d - L)
            if diff < min_diff:
                min_diff = diff
                best_pair = (conns[i], conns[j])
    return list(best_pair)


def is_supported_hanger_host(elem):
    if not isinstance(elem, FabricationPart): return False
    if is_reducer(elem): return False
    if vertical_fab(elem): return False

    try:
        if hasattr(elem, "IsStraight") and not elem.IsStraight: return False
    except: pass
    try:
        if hasattr(elem, "IsStraightSegment") and not elem.IsStraightSegment(): return False
    except: pass

    coupler = is_coupler(elem)

    if not coupler:
        try:
            if elem.CenterlineLength <= 0: return False
        except: return False

    m_conns = get_main_connectors(elem)
    if len(m_conns) < 2: return False

    # GEOMETRIC VECTOR CHECK: Ignores elbows, 45s, and offsets based on connector vectors
    try:
        z1 = m_conns[0].CoordinateSystem.BasisZ
        z2 = m_conns[1].CoordinateSystem.BasisZ
        if z1.DotProduct(z2) > -0.98:
            return False
    except: pass

    if not coupler:
        name = get_param_text(elem, ["Item Name", "Item Description", "Description", "Family", "Type Name"]) or ""
        name = name.lower()
        exclusions = [
            "tee", "cross", "wye", "elbow", "bend", "transition", "taper",
            "shoe", "gored", "stamped", "radius", "offset", "takeoff",
            "cap", "end", "plug", "spud", "reducer", "branch", "collar", "tap", "45", "drop", "rise", "miter"
        ]
        if any(x in name for x in exclusions):
            return False

    return get_shape_info(elem) is not None


def get_spacing_for_element(elem, cfg):
    si = get_shape_info(elem)
    if not si: return float(cfg["ROUND_MAX_SPACING_FT"])
    if si["shape"] == "ROUND":
        return float(cfg["ROUND_MAX_SPACING_FT"])
    else:
        return float(cfg["RECT_MAX_SPACING_FT"])


def build_loaded_service_map(doc):
    out = {}
    try:
        config = FabricationConfiguration.GetFabricationConfiguration(doc)
        for svc in config.GetAllLoadedServices():
            out[svc.Name] = svc
    except: pass
    return out


def get_hanger_button(elem, cfg, service_map):
    si = get_shape_info(elem)
    if not si: return None

    button_name = str(cfg["ROUND_HANGER"] if si["shape"] == "ROUND" else cfg["RECT_HANGER"]).strip()
    svc_name = get_service_name(elem)

    if not svc_name or svc_name not in service_map:
        return None

    svc = service_map[svc_name]
    grp_count = svc.PaletteCount if RevitINT > 2022 else svc.GroupCount

    for gi in range(grp_count):
        for bi in range(svc.GetButtonCount(gi)):
            try:
                bt = svc.GetButton(gi, bi)
                if bt.IsAHanger and bt.Name and bt.Name.strip() == button_name:
                    return bt
            except: pass
    return None


def group_into_runs(valid_hosts):
    host_dict = {e.Id: e for e in valid_hosts}
    adj = {e.Id: [] for e in valid_hosts}
    mains = {e.Id: get_main_connectors(e) for e in valid_hosts}
    coupler_ids = set(e.Id for e in valid_hosts if is_coupler(e))

    # every pair of main connectors that touch
    cands = []
    for idx, e1 in enumerate(valid_hosts):
        for e2 in valid_hosts[idx+1:]:
            for c1 in mains[e1.Id]:
                for c2 in mains[e2.Id]:
                    d = c1.Origin.DistanceTo(c2.Origin)
                    if d < CONNECT_TOL:
                        pri = 0 if (e1.Id in coupler_ids or e2.Id in coupler_ids) else 1
                        cands.append((round(d, 4), pri, e1.Id, c1, e2.Id, c2))
    cands.sort(key=lambda x: (x[0], x[1]))

    # closest first, one link per connector, one link per pair of parts
    used = set()
    linked = set()
    for d, pri, id1, c1, id2, c2 in cands:
        k1 = (id1, c1.Id)
        k2 = (id2, c2.Id)
        if k1 in used or k2 in used: continue
        if (id1, id2) in linked or (id2, id1) in linked: continue
        used.add(k1)
        used.add(k2)
        linked.add((id1, id2))
        adj[id1].append((id2, c1, c2))
        adj[id2].append((id1, c2, c1))

    runs = []
    unvisited = set(host_dict.keys())

    while unvisited:
        start_id = unvisited.pop()
        comp = [start_id]
        queue = [start_id]

        while queue:
            curr = queue.pop(0)
            for nxt, _, _ in adj[curr]:
                if nxt in unvisited:
                    unvisited.remove(nxt)
                    queue.append(nxt)
                    comp.append(nxt)

        sub_adj = {nid: [x for x in adj[nid] if x[0] in comp] for nid in comp}
        endpoints = [nid for nid in comp if len(sub_adj[nid]) <= 1]
        start_node = endpoints[0] if endpoints else comp[0]

        m_conns = get_main_connectors(host_dict[start_node])
        if len(sub_adj[start_node]) == 1:
            shared_c = sub_adj[start_node][0][1]
            entry_conn = m_conns[0] if m_conns[1].Id == shared_c.Id else m_conns[1]
        else:
            entry_conn = m_conns[0]

        ordered = []
        seen = set()
        curr = start_node
        while curr is not None and curr not in seen:
            seen.add(curr)
            ordered.append((host_dict[curr], entry_conn))
            next_step = None
            for nxt, my_conn, their_conn in sub_adj[curr]:
                if nxt not in seen:
                    next_step = (nxt, their_conn)
                    break
            if next_step:
                curr = next_step[0]
                entry_conn = next_step[1]
            else:
                curr = None

        # An elbow or reducer at the start or end of a run leads nowhere (or to unselected duct): drop it so
        # the end distance is measured from the last straight duct. Those between straights stay.
        while ordered and (is_turn_fitting(ordered[0][0]) or is_reducer(ordered[0][0])):
            ordered.pop(0)
        while ordered and (is_turn_fitting(ordered[-1][0]) or is_reducer(ordered[-1][0])):
            ordered.pop()
        if ordered:
            runs.append(ordered)

    return runs


# ==============================================================================
# PLACEMENT (body unchanged from the previous script, wrapped in a function;
# couplers, elbows and reducers are carried in the run but never hosted)
# ==============================================================================

def run_placement(doc, valid_hosts, cfg):
    service_map = build_loaded_service_map(doc)
    dist_from_end = float(cfg["END_DIST_IN"]) / 12.0

    atos_val = cfg.get("ATTACH_TO_STRUCTURE", True)
    if isinstance(atos_val, bool):
        atos = atos_val
    else:
        atos = str(atos_val).lower() == "true"

    runs = group_into_runs(valid_hosts)

    t = Transaction(doc, "Place Duct Hangers")
    t.Start()
    try:
        placed_count = 0

        for run in runs:
            spacing = get_spacing_for_element(run[0][0], cfg)
            if spacing <= 0: spacing = 8.0

            run_length = 0.0
            part_spans = []

            for i in range(len(run)):
                part, entry_conn = run[i]
                m_conns = get_main_connectors(part)
                exit_conn = m_conns[1] if m_conns[0].Id == entry_conn.Id else m_conns[0]

                L = entry_conn.Origin.DistanceTo(exit_conn.Origin)
                if L <= 0: L = 0.1

                start_dist = run_length
                end_dist = run_length + L
                part_spans.append({
                    "part": part,
                    "entry_conn": entry_conn,
                    "exit_conn": exit_conn,
                    "start": start_dist,
                    "end": end_dist,
                    "L": L,
                    "coupler": is_carried(part),   # couplers, elbows and reducers: carried, never hosted
                    "turn": is_turn_fitting(part)
                })

                run_length += L
                if i < len(run) - 1:
                    next_part, next_entry = run[i+1]
                    gap = exit_conn.Origin.DistanceTo(next_entry.Origin)
                    run_length += gap

            # Map all tap/branch connectors in the run to avoid them
            tap_zones = []
            coupler_zones = []
            for span in part_spans:
                if span["coupler"]:
                    zone = (span["start"] - 0.25, span["end"] + 0.25)
                    coupler_zones.append(zone)
                    tap_zones.append(zone)   # spacing steps also avoid couplers and elbows

            for span in part_spans:
                conns = get_connectors(span["part"])
                main_ids = {span["entry_conn"].Id, span["exit_conn"].Id}
                if span["exit_conn"].Origin.IsAlmostEqualTo(span["entry_conn"].Origin): continue
                direction = span["exit_conn"].Origin.Subtract(span["entry_conn"].Origin).Normalize()

                for c in conns:
                    if c.Id not in main_ids:
                        v = c.Origin.Subtract(span["entry_conn"].Origin)
                        tap_loc = span["start"] + v.DotProduct(direction)

                        tap_width = 1.0
                        try:
                            if c.Shape == ConnectorProfileType.Rectangular: tap_width = max(c.Width, c.Height)
                            elif c.Shape == ConnectorProfileType.Round: tap_width = c.Radius * 2.0
                        except: pass

                        half_w = tap_width / 2.0
                        # Create an exclusion zone representing the tap + a 6 inch buffer on both sides
                        tap_zones.append((tap_loc - half_w - 0.5, tap_loc + half_w + 0.5))

            # Dynamic Strict Target Generation
            targets = []
            start_target = dist_from_end
            end_target = run_length - dist_from_end
            gap_length = end_target - start_target

            # One hanger on each side of every elbow, the end distance away from the elbow
            elbow_anchors = []
            for span in part_spans:
                if span["turn"]:
                    elbow_anchors.append(span["start"] - dist_from_end)
                    elbow_anchors.append(span["end"] + dist_from_end)

            if run_length <= dist_from_end * 2.0 or gap_length < 1.0:
                targets.append(run_length / 2.0)
            else:
                # Fixed hangers: both ends of the run and both sides of each elbow (a run with no elbow
                # has just the two ends). From each fixed hanger the spacing steps forward at the full
                # maximum spacing, and only the last hanger before the next fixed one is closer.
                anchors = [start_target]
                for a in sorted(elbow_anchors):
                    if start_target + 1.0 < a < end_target - 1.0 and a - anchors[-1] > 1.0:
                        anchors.append(a)
                anchors.append(end_target)

                targets.append(anchors[0])
                for k in range(len(anchors) - 1):
                    seg_end = anchors[k + 1]
                    current_pos = anchors[k] + spacing

                    loop_guard = 0
                    while current_pos < seg_end - 0.5 and loop_guard < 500:
                        loop_guard += 1

                        # Check if current step lands in a tap zone
                        adjusted = False
                        for z_start, z_end in tap_zones:
                            if z_start <= current_pos <= z_end:
                                # Attempt to pull it back slightly outside the tap zone
                                shifted_pos = z_start - 0.25
                                # If pulling it back puts it too close to the previous hanger, push it forward instead
                                if shifted_pos < targets[-1] + 1.0:
                                    shifted_pos = z_end + 0.25

                                current_pos = shifted_pos
                                adjusted = True
                                break

                        # If adjustment pushes it beyond the segment end, break the loop
                        if current_pos >= seg_end - 0.5:
                            break

                        targets.append(current_pos)

                        # Next hanger is strictly 'spacing' distance from the newly adjusted position
                        current_pos += spacing

                    targets.append(seg_end)

            # Move any hanger (start, end or midpoint included) off a coupler or elbow
            if coupler_zones:
                targets.sort()
                fixed = []
                for tpos in targets:
                    for zs, ze in coupler_zones:
                        if zs <= tpos <= ze:
                            lo = zs - 0.05
                            hi = ze + 0.05
                            if lo <= 0.1:
                                tpos = hi
                            elif hi >= run_length - 0.1:
                                tpos = lo
                            else:
                                tpos = lo if (tpos - zs) <= (ze - tpos) else hi
                            break
                    tpos = max(0.1, min(tpos, run_length - 0.1))
                    if not fixed or tpos - fixed[-1] > 1.0:
                        fixed.append(tpos)
                targets = fixed

            # Place hangers
            for t_abs in targets:
                for span in part_spans:
                    if span["start"] - CONNECT_TOL <= t_abs <= span["end"] + CONNECT_TOL:
                        if span["coupler"]:
                            continue
                        local_pos = t_abs - span["start"]
                        # Provide tiny safe clamping to prevent placing exactly on the connector face
                        local_pos = max(0.1, min(local_pos, span["L"] - 0.1))

                        try:
                            bt = get_hanger_button(span["part"], cfg, service_map)
                            if bt:
                                FabricationPart.CreateHanger(doc, bt, span["part"].Id, span["entry_conn"], local_pos, atos)
                                placed_count += 1
                        except: pass
                        break

        t.Commit()
    except:
        try:
            t.RollBack()
        except:
            pass
        raise
    return placed_count


# ==============================================================================
# CONFIG FILE (same file and keys as the old config script)
# ==============================================================================

def load_saved_config():
    data = dict(DEFAULTS)
    try:
        if os.path.exists(CONFIG_PATH):
            with open(CONFIG_PATH, "r") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                data.update(loaded)
    except Exception:
        log_error(traceback.format_exc())
    return data


def write_config(data):
    """Returns (ok, message)."""
    try:
        if not os.path.exists(CONFIG_FOLDER):
            os.makedirs(CONFIG_FOLDER)
        with open(CONFIG_PATH, "w") as f:
            json.dump(data, f, indent=4)
        return True, ""
    except Exception as ex:
        return False, str(ex)


def collect_hanger_data(doc):
    """Returns (sorted hanger names across all loaded services, {service name: set of hanger names})."""
    names = set()
    by_service = {}
    try:
        config = FabricationConfiguration.GetFabricationConfiguration(doc)
        for svc in config.GetAllLoadedServices():
            mine = set()
            try:
                grp_count = svc.PaletteCount if RevitINT > 2022 else svc.GroupCount
                for gi in range(grp_count):
                    for bi in range(svc.GetButtonCount(gi)):
                        try:
                            bt = svc.GetButton(gi, bi)
                            if bt.IsAHanger and bt.Name and bt.Name.strip():
                                mine.add(bt.Name.strip())
                        except:
                            pass
            except:
                pass
            by_service[svc.Name] = mine
            names |= mine
    except:
        pass
    result = sorted(list(names))
    if not result:
        result = [""]
    return result, by_service


# ==============================================================================
# STATE AND PREVIEW LOGIC (no UI)
# ==============================================================================

YELLOW = GRAY = MID = BLACK = WHITE = None   # set by init_brushes() (Murray Yellow is fill only)


def init_brushes():
    global YELLOW, GRAY, MID, BLACK, WHITE
    YELLOW = SolidColorBrush(Color.FromRgb(255, 231, 22))
    GRAY = SolidColorBrush(Color.FromRgb(244, 244, 244))
    MID = SolidColorBrush(Color.FromRgb(107, 107, 107))
    BLACK = Brushes.Black
    WHITE = Brushes.White


def fmt_num(v):
    try:
        f = float(v)
        return str(int(f)) if f == int(f) else str(round(f, 3))
    except Exception:
        return str(v)


def to_bool(v):
    if isinstance(v, bool):
        return v
    return str(v).lower() == "true"


def make_state(doc, file_name):
    names, by_service = collect_hanger_data(doc)
    saved = load_saved_config()
    real = [n for n in names if n]
    cfg = {}
    for key in ("ROUND_HANGER", "RECT_HANGER"):
        v = str(saved.get(key, "")).strip()
        if v in names and v:
            cfg[key] = v
        elif key == "ROUND_HANGER" and DEFAULT_ROUND_HANGER in names:
            cfg[key] = DEFAULT_ROUND_HANGER
        else:
            cfg[key] = names[0]
    cfg["END_DIST_IN"] = str(saved.get("END_DIST_IN", DEFAULTS["END_DIST_IN"]))
    cfg["ROUND_MAX_SPACING_FT"] = str(saved.get("ROUND_MAX_SPACING_FT", DEFAULTS["ROUND_MAX_SPACING_FT"]))
    cfg["RECT_MAX_SPACING_FT"] = str(saved.get("RECT_MAX_SPACING_FT", DEFAULTS["RECT_MAX_SPACING_FT"]))
    cfg["ATTACH_TO_STRUCTURE"] = to_bool(saved.get("ATTACH_TO_STRUCTURE", True))
    S = {"project": file_name, "revit": RevitVersion, "names": names, "have_hangers": bool(real),
         "by_service": by_service, "cfg": cfg, "selection_ids": [], "sel": None, "total": 0,
         "msg": "", "baseline": None}
    S["baseline"] = signature(S)
    return S


def signature(S):
    return json.dumps(S["cfg"], sort_keys=True)


def parse_values(cfg):
    """Returns (dist_in, round_sp, rect_sp, bad_fields). Distance 0 or more, spacing above 0."""
    bad = []
    out = []
    for key, label, allow_zero in (("END_DIST_IN", "Distance From End", True),
                                   ("ROUND_MAX_SPACING_FT", "Round Max Spacing", False),
                                   ("RECT_MAX_SPACING_FT", "Rectangular Max Spacing", False)):
        try:
            v = float(cfg[key])
            ok = v >= 0 if allow_zero else v > 0
        except Exception:
            v = 0.0
            ok = False
        if not ok:
            bad.append(label)
        out.append(v)
    return out[0], out[1], out[2], bad


def cfg_for_save(S):
    c = dict(S["cfg"])
    for k in ("END_DIST_IN", "ROUND_MAX_SPACING_FT", "RECT_MAX_SPACING_FT"):
        c[k] = str(c[k]).strip()
    return c


def build_selection(doc, elements):
    """Revit context. Classifies the selection with the same test the placement uses."""
    hosts, members = gather_members(elements)
    host_ids = set(e.Id for e in hosts)
    vertical = 0
    other = 0
    for e in elements:
        try:
            if e.Id in host_ids:
                continue
            if vertical_fab(e):
                vertical += 1
            else:
                other += 1
        except:
            other += 1
    parts = {}
    for e in hosts:
        try:
            svc = get_service_name(e) or "UNASSIGNED"
            shape = get_shape_info(e)["shape"]
        except:
            svc, shape = "UNASSIGNED", "ROUND"
        parts[(svc, shape)] = parts.get((svc, shape), 0) + 1
    run_shapes = {"ROUND": 0, "RECT": 0}
    try:
        runs = group_into_runs(members)
        for run in runs:
            si = get_shape_info(run[0][0])
            run_shapes["RECT" if (si and si["shape"] == "RECT") else "ROUND"] += 1
    except:
        runs = []
    return {"hosts": len(hosts), "vertical": vertical, "other": other, "parts": parts,
            "runs": len(runs), "run_shapes": run_shapes}


def set_selection(S, doc, elements):
    elements = [e for e in elements if e is not None and isinstance(e, FabricationPart)]
    S["selection_ids"] = [e.Id for e in elements]
    S["sel"] = build_selection(doc, elements)
    S["total"] = len(elements)
    S["msg"] = "{} parts selected.".format(len(elements))


def clear_selection(S):
    S["selection_ids"] = []
    S["sel"] = None
    S["total"] = 0


def build_model(S):
    """Pure logic. One row per (service, shape) of the straight duct that would be hung."""
    sel = S["sel"]
    rows = []
    place = skip = 0
    if sel:
        cfg = S["cfg"]
        for (svc, shape), n in sorted(sel["parts"].items(), key=lambda kv: (kv[0][0].lower(), kv[0][1])):
            hanger = str(cfg["ROUND_HANGER"] if shape == "ROUND" else cfg["RECT_HANGER"]).strip()
            kind = "round" if shape == "ROUND" else "rectangular"
            avail = S["by_service"].get(svc)
            if not hanger:
                act, why = False, "No {} hanger is selected.".format(kind)
            elif avail is None:
                act, why = False, "Service \"{}\" is not loaded in this model.".format(svc)
            elif hanger not in avail:
                act, why = False, "Hanger \"{}\" is not available in service \"{}\". Pick a hanger from that service.".format(hanger, svc)
            else:
                act, why = True, ""
            if act:
                place += n
            else:
                skip += n
            rows.append({"svc": svc, "shape": shape, "kind": kind, "count": n, "hanger": hanger, "act": act, "why": why})
    return {"rows": rows, "place": place, "skip": skip}


def why_no_place(S, m):
    if not S["total"]:
        return "Pick duct parts to enable Place Hangers."
    if not S["sel"]["hosts"]:
        return "Place Hangers is off: the selection has no straight duct that can be hung."
    reasons = []
    for r in m["rows"]:
        if not r["act"] and r["why"] not in reasons:
            reasons.append(r["why"])
    return "Place Hangers is off: " + " ".join(reasons)


def log_error(text):
    try:
        p = os.path.join(System.IO.Path.GetTempPath(), "PlaceDuctHangers_log.txt")
        with open(p, "a") as f:
            f.write(text + "\n")
    except Exception:
        pass


# ==============================================================================
# DIALOG
# ==============================================================================

# On/off switch look (track turns Murray Yellow when on, knob slides right)
SWITCH_XAML = """
<Style xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
       xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="CheckBox">
  <Setter Property="Cursor" Value="Hand"/>
  <Setter Property="Template">
    <Setter.Value>
      <ControlTemplate TargetType="CheckBox">
        <StackPanel Orientation="Horizontal" Background="Transparent">
          <Grid Width="42" Height="22" Margin="0,0,8,0">
            <Border x:Name="Track" CornerRadius="11" Background="#D9D9D9" BorderBrush="Black" BorderThickness="1"/>
            <Ellipse x:Name="Knob" Width="16" Height="16" Fill="White" Stroke="Black" StrokeThickness="1"
                     HorizontalAlignment="Left" Margin="3,0,0,0"/>
          </Grid>
          <ContentPresenter VerticalAlignment="Center"/>
        </StackPanel>
        <ControlTemplate.Triggers>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="Track" Property="Background" Value="#FFE716"/>
            <Setter TargetName="Knob" Property="HorizontalAlignment" Value="Right"/>
            <Setter TargetName="Knob" Property="Margin" Value="0,0,3,0"/>
            <Setter TargetName="Knob" Property="Fill" Value="Black"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate>
    </Setter.Value>
  </Setter>
</Style>
"""


def tb(text, bold=False, size=None, brush=None, margin=None):
    t = TextBlock()
    t.Text = text
    t.TextWrapping = TextWrapping.Wrap
    if bold:
        t.FontWeight = FontWeights.Bold
    if size:
        t.FontSize = size
    if brush is not None:
        t.Foreground = brush
    if margin is not None:
        t.Margin = margin
    return t


def btn(text, width=None, height=26):
    b = Button()
    b.Content = text
    b.Height = height
    b.Padding = Thickness(10, 0, 10, 0)
    b.Margin = Thickness(0, 0, 6, 0)
    if width:
        b.Width = width
    return b


class PlaceHangersHandler(IExternalEventHandler):
    def __init__(self, form):
        self.form = form

    def Execute(self, uiapp):
        self.form.execute(uiapp)

    def GetName(self):
        return "Murray Place Duct Hangers"


class HangerForm(Window):
    def __init__(self, S, doc, uidoc):
        self.S = S
        self.doc = doc
        self.uidoc = uidoc
        self.building = True
        self.doc_title = doc.Title
        self.doc_path = doc.PathName
        self.busy = False
        self.request = None
        self.force_close = False

        self.FontFamily = FontFamily("Arial")
        self.FontSize = 12
        self.Title = "Place Duct Hangers ({})".format(S["project"])
        self.Background = WHITE
        # No Windows title bar: the yellow header is the title bar (drag it to move, buttons at the right)
        setattr(self, "WindowStyle", getattr(WindowStyle, "None"))
        self.ResizeMode = ResizeMode.CanResize
        self.BorderBrush = BLACK
        self.BorderThickness = Thickness(1)
        self.MinWidth = 460
        self.MinHeight = 600
        self.WindowStartupLocation = WindowStartupLocation.CenterScreen
        self.Width = 560
        self.Height = 780
        try:
            WindowInteropHelper(self).Owner = __revit__.MainWindowHandle
        except Exception:
            pass

        root = Grid()
        self.Content = root
        for h in (GridLength.Auto, GridLength(1, GridUnitType.Star), GridLength.Auto):
            rd = RowDefinition()
            rd.Height = h
            root.RowDefinitions.Add(rd)

        # ---- header bar (Murray Yellow fill, black text)
        head = Border()
        head.Background = YELLOW
        head.BorderBrush = BLACK
        head.BorderThickness = Thickness(0, 0, 0, 2)
        head.Padding = Thickness(14, 8, 14, 8)
        hp = StackPanel()
        hp.Orientation = Orientation.Horizontal
        hp.Children.Add(tb("Place Duct Hangers", bold=True, size=18))
        sub = tb("{}   |   Revit {}".format(S["project"], S["revit"]), margin=Thickness(14, 0, 0, 0))
        sub.VerticalAlignment = VerticalAlignment.Bottom
        hp.Children.Add(sub)

        hg = Grid()
        hc0 = ColumnDefinition()
        hc0.Width = GridLength(1, GridUnitType.Star)
        hc1 = ColumnDefinition()
        hc1.Width = GridLength.Auto
        hg.ColumnDefinitions.Add(hc0)
        hg.ColumnDefinitions.Add(hc1)
        hg.Children.Add(hp)
        wb = StackPanel()
        wb.Orientation = Orientation.Horizontal
        Grid.SetColumn(wb, 1)
        for text, tip, action in (("_", "Minimize", self.minimize_clicked), ("X", "Close", self.close_clicked)):
            b = Button()
            b.Content = text
            b.ToolTip = tip
            b.Width = 34
            b.Height = 26
            b.FontWeight = FontWeights.Bold
            b.Background = Brushes.Transparent
            b.BorderThickness = Thickness(0)
            b.Click += action
            wb.Children.Add(b)
        hg.Children.Add(wb)
        head.Child = hg
        head.MouseLeftButtonDown += self.header_drag
        Grid.SetRow(head, 0)
        root.Children.Add(head)

        # ---- one column: settings on top, selection and preview below
        body = Grid()
        br0 = RowDefinition()
        br0.Height = GridLength.Auto
        br1 = RowDefinition()
        br1.Height = GridLength(1, GridUnitType.Star)
        body.RowDefinitions.Add(br0)
        body.RowDefinitions.Add(br1)
        Grid.SetRow(body, 1)
        root.Children.Add(body)

        body.Children.Add(self.build_left())
        right = Border()
        right.BorderBrush = MID
        right.BorderThickness = Thickness(0, 1, 0, 0)
        right.Child = self.build_right()
        Grid.SetRow(right, 1)
        body.Children.Add(right)

        # ---- footer
        foot = Border()
        foot.BorderBrush = BLACK
        foot.BorderThickness = Thickness(0, 2, 0, 0)
        foot.Padding = Thickness(14, 8, 14, 8)
        fg = Grid()
        fc0 = ColumnDefinition()
        fc0.Width = GridLength(1, GridUnitType.Star)
        fc1 = ColumnDefinition()
        fc1.Width = GridLength.Auto
        fg.ColumnDefinitions.Add(fc0)
        fg.ColumnDefinitions.Add(fc1)
        self.status_tb = tb("")
        self.status_tb.VerticalAlignment = VerticalAlignment.Center
        self.status_tb.Margin = Thickness(0, 0, 12, 0)
        fg.Children.Add(self.status_tb)
        bp = StackPanel()
        bp.Orientation = Orientation.Horizontal
        Grid.SetColumn(bp, 1)
        self.defaults_btn = btn("Defaults", 80, 30)
        self.place_btn = btn("Place Hangers", 170, 30)
        self.place_btn.FontWeight = FontWeights.Bold
        self.place_btn.Background = YELLOW
        self.place_btn.BorderBrush = BLACK
        self.place_btn.BorderThickness = Thickness(2)
        self.close_btn = btn("Close", 80, 30)
        for b in (self.defaults_btn, self.place_btn, self.close_btn):
            bp.Children.Add(b)
        fg.Children.Add(bp)
        foot.Child = fg
        Grid.SetRow(foot, 2)
        root.Children.Add(foot)

        self.defaults_btn.Click += self.defaults_clicked
        self.place_btn.Click += self.place_clicked
        self.close_btn.Click += self.close_clicked
        self.Closing += self.on_closing
        self.Closed += self.on_closed

        self.ext_event = ExternalEvent.Create(PlaceHangersHandler(self))
        self.timer = DispatcherTimer()
        self.timer.Interval = TimeSpan.FromMilliseconds(250)
        self.timer.Tick += self.on_tick
        self.timer.Start()

        self.load_controls()
        self.building = False
        self.refresh_all()

    # ---------------------------------------------------------------- left pane
    def field_row(self, parent, label, control, hint_attr=None, tip=None):
        sp = StackPanel()
        sp.Margin = Thickness(0, 0, 0, 8)
        sp.Children.Add(tb(label, bold=True, margin=Thickness(0, 0, 0, 3)))
        sp.Children.Add(control)
        if hint_attr:
            h = tb("", size=11, brush=MID, margin=Thickness(0, 3, 0, 0))
            setattr(self, hint_attr, h)
            sp.Children.Add(h)
        if tip:
            sp.Children.Add(tb(tip, size=11, brush=MID, margin=Thickness(0, 3, 0, 0)))
        parent.Children.Add(sp)

    def make_combo(self):
        cb = ComboBox()
        cb.Height = 26
        cb.ItemsSource = Array[object](self.S["names"])
        cb.SelectionChanged += self.combo_changed
        return cb

    def make_text(self):
        t = TextBox()
        t.Height = 26
        t.VerticalContentAlignment = VerticalAlignment.Center
        t.TextChanged += self.text_changed
        return t

    def build_left(self):
        p = StackPanel()
        p.Margin = Thickness(14, 10, 14, 8)
        p.Children.Add(tb("1. Hanger settings", bold=True, size=14, margin=Thickness(0, 0, 0, 8)))

        self.cb_round = self.make_combo()
        self.field_row(p, "Round Duct Hanger", self.cb_round, "round_hint")
        self.cb_rect = self.make_combo()
        self.field_row(p, "Rectangular Duct Hanger", self.cb_rect, "rect_hint")

        # distance and both spacings share one row
        grid = Grid()
        grid.Margin = Thickness(0, 0, 0, 4)
        for i in range(3):
            cd = ColumnDefinition()
            cd.Width = GridLength(1, GridUnitType.Star)
            grid.ColumnDefinitions.Add(cd)
        self.tb_end = self.make_text()
        self.tb_round_sp = self.make_text()
        self.tb_rect_sp = self.make_text()
        cells = (("End Distance (in)", self.tb_end),
                 ("Round Spacing (ft)", self.tb_round_sp),
                 ("Rect. Spacing (ft)", self.tb_rect_sp))
        for i, (label, ctl) in enumerate(cells):
            cell = StackPanel()
            cell.Margin = Thickness(0 if i == 0 else 6, 0, 6 if i < 2 else 0, 0)
            cell.Children.Add(tb(label, bold=True, margin=Thickness(0, 0, 0, 3)))
            cell.Children.Add(ctl)
            Grid.SetColumn(cell, i)
            grid.Children.Add(cell)
        p.Children.Add(grid)
        p.Children.Add(tb("First and last hanger of each run sit the end distance from the end. "
                          "Spacing is the maximum between hangers.", size=11, brush=MID, margin=Thickness(0, 0, 0, 10)))

        self.chk_atos = CheckBox()
        self.chk_atos.Content = "Attach to Structure"
        self.chk_atos.VerticalContentAlignment = VerticalAlignment.Center
        self.chk_atos.Margin = Thickness(0, 0, 0, 6)
        try:
            self.chk_atos.Style = XamlReader.Parse(SWITCH_XAML)
        except Exception:
            log_error(traceback.format_exc())
        self.chk_atos.Checked += self.atos_changed
        self.chk_atos.Unchecked += self.atos_changed
        p.Children.Add(self.chk_atos)

        self.names_hint = tb("", size=11, brush=MID)
        p.Children.Add(self.names_hint)
        return p

    def load_controls(self):
        cfg = self.S["cfg"]
        self.cb_round.SelectedItem = cfg["ROUND_HANGER"]
        self.cb_rect.SelectedItem = cfg["RECT_HANGER"]
        self.tb_end.Text = str(cfg["END_DIST_IN"])
        self.tb_round_sp.Text = str(cfg["ROUND_MAX_SPACING_FT"])
        self.tb_rect_sp.Text = str(cfg["RECT_MAX_SPACING_FT"])
        self.chk_atos.IsChecked = bool(cfg["ATTACH_TO_STRUCTURE"])

    def read_controls(self):
        cfg = self.S["cfg"]
        cfg["ROUND_HANGER"] = self.cb_round.SelectedItem or ""
        cfg["RECT_HANGER"] = self.cb_rect.SelectedItem or ""
        cfg["END_DIST_IN"] = self.tb_end.Text
        cfg["ROUND_MAX_SPACING_FT"] = self.tb_round_sp.Text
        cfg["RECT_MAX_SPACING_FT"] = self.tb_rect_sp.Text
        cfg["ATTACH_TO_STRUCTURE"] = bool(self.chk_atos.IsChecked)

    def combo_changed(self, sender, args):
        self.on_change()

    def text_changed(self, sender, args):
        self.on_change()

    def atos_changed(self, sender, args):
        self.on_change()

    def on_change(self):
        if self.building:
            return
        self.read_controls()
        self.refresh_all()

    # ---------------------------------------------------------------- right pane
    def build_right(self):
        g = Grid()
        r0 = RowDefinition()
        r0.Height = GridLength.Auto
        r1 = RowDefinition()
        r1.Height = GridLength(1, GridUnitType.Star)
        g.RowDefinitions.Add(r0)
        g.RowDefinitions.Add(r1)

        top = StackPanel()
        top.Margin = Thickness(14, 10, 14, 8)
        top.Children.Add(tb("2. Selection and preview", bold=True, size=14, margin=Thickness(0, 0, 0, 6)))
        row = StackPanel()
        row.Orientation = Orientation.Horizontal
        self.pick_btn = btn("Pick Parts in Revit", None, 26)
        self.use_btn = btn("Use Current Revit Selection", None, 26)
        self.clear_btn = btn("Clear", 60, 26)
        for b in (self.pick_btn, self.use_btn, self.clear_btn):
            row.Children.Add(b)
        top.Children.Add(row)
        self.summary_tb = tb("", bold=True, margin=Thickness(0, 8, 0, 0))
        top.Children.Add(self.summary_tb)
        g.Children.Add(top)

        sc = ScrollViewer()
        sc.VerticalScrollBarVisibility = ScrollBarVisibility.Auto
        sc.HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled
        sc.Margin = Thickness(14, 0, 14, 8)
        Grid.SetRow(sc, 1)
        self.preview_panel = StackPanel()
        sc.Content = self.preview_panel
        g.Children.Add(sc)

        self.pick_btn.Click += self.pick_clicked
        self.use_btn.Click += self.use_clicked
        self.clear_btn.Click += self.clear_clicked
        return g

    def preview_row(self, parent, act, title, detail):
        g = Grid()
        g.Margin = Thickness(0, 0, 0, 1)
        c0 = ColumnDefinition()
        c0.Width = GridLength(58)
        c1 = ColumnDefinition()
        c1.Width = GridLength(1, GridUnitType.Star)
        g.ColumnDefinitions.Add(c0)
        g.ColumnDefinitions.Add(c1)

        tag = Border()
        tag.Height = 20
        tag.VerticalAlignment = VerticalAlignment.Top
        tag.Margin = Thickness(8, 8, 0, 0)
        tag.Width = 48
        tag.BorderThickness = Thickness(1)
        tag.CornerRadius = CornerRadius(3)
        t = tb("PLACE" if act else "SKIP", bold=True, size=10, brush=BLACK if act else MID)
        t.HorizontalAlignment = HorizontalAlignment.Center
        t.VerticalAlignment = VerticalAlignment.Center
        tag.Child = t
        tag.Background = YELLOW if act else WHITE
        tag.BorderBrush = BLACK if act else MID
        g.Children.Add(tag)

        sp = StackPanel()
        sp.Margin = Thickness(0, 6, 8, 6)
        sp.Children.Add(tb(title, bold=True))
        if detail:
            sp.Children.Add(tb(detail, size=11, brush=MID))
        Grid.SetColumn(sp, 1)
        g.Children.Add(sp)
        parent.Children.Add(g)

    def refresh_preview(self, m, vals):
        S = self.S
        sel = S["sel"]
        p = self.preview_panel
        p.Children.Clear()
        ign = (sel["vertical"] + sel["other"]) if sel else 0
        self.summary_tb.Text = "{0} duct parts to hang   |   {1} skipped   |   {2} parts ignored   |   {3} parts selected".format(
            m["place"], m["skip"], ign, S["total"])
        if not sel:
            p.Children.Add(tb("Nothing selected yet. Click Pick Parts in Revit, or select parts in Revit first and click "
                              "Use Current Revit Selection. This pane then shows what Place Hangers will do with the "
                              "settings on the left.", brush=MID, margin=Thickness(0, 10, 0, 0)))
            return
        p.Children.Add(tb("PLACE = hangers will be placed. SKIP = nothing is placed for those parts. This updates as you "
                          "edit the settings.", size=10, brush=MID, margin=Thickness(0, 0, 0, 8)))
        dist, rsp, qsp, bad = vals
        card = Border()
        card.BorderBrush = MID
        card.BorderThickness = Thickness(1)
        card.CornerRadius = CornerRadius(4)
        card.Margin = Thickness(0, 0, 0, 10)
        sp = StackPanel()
        card.Child = sp
        hd = tb("Straight duct    ({0} parts in {1} continuous runs)".format(sel["hosts"], sel["runs"]), bold=True)
        hd.Background = GRAY
        hd.Padding = Thickness(8, 5, 8, 5)
        sp.Children.Add(hd)
        atos = "attached to structure" if S["cfg"]["ATTACH_TO_STRUCTURE"] else "not attached to structure"
        for r in m["rows"]:
            title = "{0} {1} duct, {2}".format(r["count"], r["kind"], r["svc"])
            if r["act"]:
                spacing = rsp if r["shape"] == "ROUND" else qsp
                self.preview_row(sp, True, "{0}  :  {1}".format(title, r["hanger"]),
                                 "Every {0} ft at most, {1} in from each end, {2}.".format(
                                     fmt_num(spacing), fmt_num(dist), atos))
            else:
                self.preview_row(sp, False, title, r["why"])
        if sel["vertical"]:
            self.preview_row(sp, False, "{} vertical duct parts".format(sel["vertical"]),
                             "Duct steeper than 85 degrees from horizontal is not hung.")
        if sel["other"]:
            self.preview_row(sp, False, "{} fittings or other parts".format(sel["other"]),
                             "Hangers are placed on straight duct only. Couplers, elbows and reducers between straight "
                             "duct keep the run continuous: spacing is measured along the whole run, with one hanger "
                             "on each side of an elbow and none on the elbow, coupler or reducer itself.")
        p.Children.Add(card)
        rs = sel["run_shapes"]
        p.Children.Add(tb("Each run uses the spacing of its first duct: {0} runs use round spacing, {1} use rectangular "
                          "spacing. The hanger for each part comes from that part's own shape and service.".format(
                              rs["ROUND"], rs["RECT"]), size=10, brush=MID))

    # ------------------------------------------------------------------ refresh
    def is_dirty(self):
        return signature(self.S) != self.S["baseline"]

    def refresh_all(self):
        S = self.S
        m = build_model(S)
        dist, rsp, qsp, bad = parse_values(S["cfg"])

        round_n = sum(r["count"] for r in m["rows"] if r["shape"] == "ROUND")
        rect_n = sum(r["count"] for r in m["rows"] if r["shape"] == "RECT")
        self.round_hint.Text = "{} round duct parts in selection".format(round_n) if S["sel"] else ""
        self.rect_hint.Text = "{} rectangular duct parts in selection".format(rect_n) if S["sel"] else ""
        self.names_hint.Text = "" if S["have_hangers"] else "No hanger buttons were found in the loaded services of this model."

        self.refresh_preview(m, (dist, rsp, qsp, bad))

        parts = []
        if bad:
            parts.append("Invalid: {}. Distance must be 0 or more, spacing above 0.".format(", ".join(bad)))
        elif self.is_dirty():
            parts.append("Unsaved changes. They are saved when you pick, use the selection, place or close.")
        if not bad and m["place"] == 0:
            parts.append(why_no_place(S, m))
        if S["msg"]:
            parts.append(S["msg"])
        if self.busy:
            parts.insert(0, "Working in Revit. If you are picking, finish or cancel the pick in the Revit window.")
        self.status_tb.Text = "   |   ".join(parts) if parts else "Settings are saved in C:\\Temp\\Ribbon_Duct-Hanger-Config.json."

        can = (not bad) and not self.busy
        self.place_btn.IsEnabled = can and m["place"] > 0
        self.place_btn.Content = "Place Hangers ({} parts)".format(m["place"]) if m["place"] else "Place Hangers"
        self.pick_btn.IsEnabled = can
        self.use_btn.IsEnabled = can
        self.clear_btn.IsEnabled = S["total"] > 0 and not self.busy
        self.defaults_btn.IsEnabled = not self.busy

    # ------------------------------------------------------------------ actions
    def has_bad(self):
        return len(parse_values(self.S["cfg"])[3]) > 0

    def pick_clicked(self, sender, args):
        self.send({"type": "pick"})

    def use_clicked(self, sender, args):
        self.send({"type": "use"})

    def place_clicked(self, sender, args):
        if not self.has_bad():
            self.send({"type": "place"})

    def clear_clicked(self, sender, args):
        clear_selection(self.S)
        self.S["msg"] = ""
        self.refresh_all()

    def send(self, req):
        """Queues a request for Revit. It runs in execute() when Revit is idle."""
        if self.busy:
            return
        self.busy = True
        self.request = req
        self.S["msg"] = ""
        self.refresh_all()
        try:
            self.ext_event.Raise()
        except Exception as ex:
            log_error(traceback.format_exc())
            self.busy = False
            self.request = None
            self.S["msg"] = "Could not queue the request: {}".format(ex)
            self.refresh_all()

    def on_tick(self, sender, args):
        """Revit runs an ExternalEvent only when it is idle. While a request waits, raise it again
        every tick so it runs without touching the Revit window."""
        try:
            if self.request is not None:
                self.ext_event.Raise()
        except Exception:
            pass

    def execute(self, uiapp):
        """Revit API context (called by the ExternalEvent handler)."""
        req = self.request
        self.request = None
        if req is None:
            return
        log_error("Execute: {}".format(req["type"]))
        try:
            self.run_request(uiapp, req)
        except Exception as ex:
            log_error(traceback.format_exc())
            self.S["msg"] = "Error: {}".format(ex)
        finally:
            self.busy = False
            try:
                self.refresh_all()
                if not self.force_close:
                    self.Activate()
            except Exception:
                pass

    def run_request(self, uiapp, req):
        S = self.S
        uidoc = uiapp.ActiveUIDocument
        doc = uidoc.Document if uidoc else None
        if doc is None or doc.Title != self.doc_title or doc.PathName != self.doc_path:
            S["msg"] = "The active project changed. Close this window and reopen it in the project you want."
            return

        t = req["type"]
        extra = ""
        # Settings are saved on every request, so they are always in the file before parts are picked or placed
        if self.is_dirty():
            if self.has_bad():
                S["msg"] = "Fix the invalid values first."
                return
            ok, message = write_config(cfg_for_save(S))
            if ok:
                S["baseline"] = signature(S)
            elif t == "close":
                TaskDialog.Show("Place Duct Hangers", "Save failed: {}".format(message))
                return
            else:
                extra = " Settings could not be saved: {}".format(message)

        if t == "close":
            self.force_close = True
            self.Close()
            return

        if t == "pick":
            try:
                refs = uidoc.Selection.PickObjects(
                    ObjectType.Element, FabricationPartSelectionFilter(),
                    "Select fabrication ductwork to hang")
            except OperationCanceledException:
                S["msg"] = "Pick cancelled." + extra
                return
            set_selection(S, doc, [doc.GetElement(r) for r in refs])
            S["msg"] += extra

        elif t == "use":
            elems = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
            elems = [e for e in elems if e is not None and isinstance(e, FabricationPart)]
            if not elems:
                S["msg"] = "No Fabrication parts in the current Revit selection." + extra
            else:
                set_selection(S, doc, elems)
                S["msg"] += extra

        elif t == "place":
            elements = [doc.GetElement(i) for i in S["selection_ids"]]
            elements = [e for e in elements if e is not None and isinstance(e, FabricationPart)]
            hosts, members = gather_members(elements)
            if not hosts:
                S["msg"] = "No valid straight duct parts found in selection." + extra
                return
            cfg = dict(DEFAULTS)
            cfg.update(cfg_for_save(S))
            try:
                placed = run_placement(doc, members, cfg)
            except Exception as ex:
                log_error(traceback.format_exc())
                S["msg"] = "Placement failed and was rolled back: {}".format(ex)
                return
            clear_selection(S)
            S["msg"] = "Placed {} hangers. Use Revit Undo to reverse it.{}".format(placed, extra)

    def defaults_clicked(self, sender, args):
        td = TaskDialog("Place Duct Hangers")
        td.MainInstruction = "Reset the settings to the defaults?"
        td.MainContent = ("Round hanger \"{}\" (when it is in this model), distance from end 12 in, round and "
                          "rectangular spacing 8 ft, attach to structure on. The rectangular hanger stays as it is. "
                          "The new settings are saved the next time you pick, use the selection, place or close.".format(
                              DEFAULT_ROUND_HANGER))
        td.CommonButtons = TaskDialogCommonButtons.Yes | TaskDialogCommonButtons.No
        if td.Show() != TaskDialogResult.Yes:
            return
        cfg = self.S["cfg"]
        cfg["END_DIST_IN"] = DEFAULTS["END_DIST_IN"]
        cfg["ROUND_MAX_SPACING_FT"] = DEFAULTS["ROUND_MAX_SPACING_FT"]
        cfg["RECT_MAX_SPACING_FT"] = DEFAULTS["RECT_MAX_SPACING_FT"]
        cfg["ATTACH_TO_STRUCTURE"] = True
        if DEFAULT_ROUND_HANGER in self.S["names"]:
            cfg["ROUND_HANGER"] = DEFAULT_ROUND_HANGER
        self.building = True
        self.load_controls()
        self.building = False
        self.refresh_all()

    def close_clicked(self, sender, args):
        self.Close()

    def minimize_clicked(self, sender, args):
        self.WindowState = WindowState.Minimized

    def header_drag(self, sender, args):
        try:
            self.DragMove()
        except Exception:
            pass

    def on_closing(self, sender, args):
        if self.force_close or not self.is_dirty():
            return
        td = TaskDialog("Hanger Settings")
        td.Title = "Hanger Settings"
        td.MainInstruction = "Save hanger settings before closing?"
        td.MainContent = "Changes to the hanger settings have not been saved."
        td.AddCommandLink(TaskDialogCommandLinkId.CommandLink1, "Save Settings")
        td.AddCommandLink(TaskDialogCommandLinkId.CommandLink2, "Don't Save")
        td.CommonButtons = TaskDialogCommonButtons.Cancel
        result = td.Show()
        if result == TaskDialogResult.CommandLink2:
            self.force_close = True
            return
        args.Cancel = True      # Cancel, or Save (the window closes after the save succeeds)
        if result == TaskDialogResult.CommandLink1:
            if self.has_bad():
                TaskDialog.Show("Place Duct Hangers",
                                "Some values are invalid. Fix them, or choose Don't Save when closing.")
            elif self.busy:
                TaskDialog.Show("Place Duct Hangers", "Revit is busy with the last request. Try closing again in a moment.")
            else:
                self.send({"type": "close"})

    def on_closed(self, sender, args):
        try:
            self.timer.Stop()
        except Exception:
            pass
        try:
            self.ext_event.Dispose()
        except Exception:
            pass
        try:
            System.AppDomain.CurrentDomain.SetData(DOMAIN_KEY, None)
        except Exception:
            pass


# ==============================================================================
# MAIN
# ==============================================================================

def main():
    init_brushes()
    uidoc = __revit__.ActiveUIDocument
    doc = uidoc.Document

    # One window at a time. The app domain holds it, which also keeps it alive after the command returns.
    existing = System.AppDomain.CurrentDomain.GetData(DOMAIN_KEY)
    if existing is not None:
        try:
            if existing.doc_title != doc.Title or existing.doc_path != doc.PathName:
                existing.Close()
                if System.AppDomain.CurrentDomain.GetData(DOMAIN_KEY) is not None:
                    return      # the user cancelled the close prompt
            else:
                if existing.WindowState == WindowState.Minimized:
                    existing.WindowState = WindowState.Normal
                existing.Activate()
                return
        except Exception:
            pass

    file_name = System.IO.Path.GetFileNameWithoutExtension(doc.PathName)
    if not file_name:
        file_name = doc.Title

    S = make_state(doc, file_name)
    form = HangerForm(S, doc, uidoc)
    try:
        # Required for a modeless WPF window in Revit: sends typing to the window's text boxes
        # instead of Revit (without it, keys act as Revit shortcuts and can crash Revit).
        ElementHost.EnableModelessKeyboardInterop(form)
    except Exception:
        log_error(traceback.format_exc())
    System.AppDomain.CurrentDomain.SetData(DOMAIN_KEY, form)
    form.Show()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        TaskDialog.Show("Place Duct Hangers", traceback.format_exc())