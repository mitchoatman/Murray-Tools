# -*- coding: UTF-8 -*-
# DRAFT. Items marked [CONFIRM] need a test in Revit before field use.
#
# Place Pipe Hangers: one dialog with the hanger settings and the selection preview side by side.
#   Top    : hanger settings per service (Enabled switch, size breaks, hanger, spacing, joints). Scrolls on its own.
#   Bottom : 2. Selection (fixed): Pick Parts, Use Current Selection, Clear
# Settings are still stored per project in Extensible Storage (same schema GUID and DataStorage name
# as before). The placement code below is unchanged from the previous script.
# Modeless: the dialog stays open while you work in Revit. Revit calls (pick, selection, save, place) run
# through an ExternalEvent. Settings are saved to the project automatically on Pick, Use Current Selection,
# Place Hangers and Close. Target: Revit 2022 to 2027, IronPython 2.7, plain WPF (no WebView2).
# Keeps the IronPython engine alive after the click so the dialog's event handlers keep working.
__persistentengine__ = True

import Autodesk
import clr
import json
import math
import os
import re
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
    GridLength, GridUnitType, TextAlignment, FontWeights, CornerRadius, TextWrapping, Visibility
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
    Transaction, FabricationConfiguration, FabricationPart, XYZ,
    ConnectorProfileType, FilteredElementCollector, BuiltInCategory
)
from Autodesk.Revit.DB.ExtensibleStorage import (
    Schema, SchemaBuilder, Entity, AccessLevel, DataStorage
)
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI import (
    TaskDialog, TaskDialogCommonButtons, TaskDialogResult, TaskDialogCommandLinkId,
    IExternalEventHandler, ExternalEvent
)
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType

RevitVersion = __revit__.Application.VersionNumber
RevitINT = float(RevitVersion)

DIRECTION_DOT_THRESHOLD = 0.999
MARGIN = 0.01
DIST_FROM_END = 1.0  # Default 1ft (12") from end since new UI omits this parameter
ATOS = True

# Unique GUID for our Extensible Storage Schema (must match the old config script)
SCHEMA_GUID = System.Guid("7B3F8A12-4C9E-4D21-8F6B-1E9A3C5D7F8E")
DATA_STORAGE_NAME = "PipeHangerConfigData"

NONE_HANGER = "--- NONE ---"
# Extra payload line that stores which services are switched off. Old versions of the
# scripts ignore it (no rule fields), so project data stays backward compatible.
DISABLED_KEY = "#DISABLED"
DOMAIN_KEY = "Murray.PlacePipeHangers.Window"


class FabricationPartSelectionFilter(ISelectionFilter):
    def AllowElement(self, element):
        return isinstance(element, FabricationPart)
    def AllowReference(self, reference, point):
        return False


def safe_param_string(elem, param_name):
    try:
        p = elem.LookupParameter(param_name)
        if p:
            val = p.AsString()
            if val and val.strip(): return val.strip()
            val = p.AsValueString()
            if val and val.strip(): return val.strip()
    except: pass
    return None


def get_service_name(elem):
    for p_name in ["Fabrication Service Name", "Service Name", "Fabrication Service"]:
        val = safe_param_string(elem, p_name)
        if val: return val
    try:
        return elem.LookupParameter('Fabrication Service').AsValueString()
    except:
        pass
    return "UNASSIGNED"


# ------------------------------------------------------------------------------
# STRICT SERVICE MATCHING (same rules as the config script: ServiceId first,
# then exact normalized name. No substring or fuzzy matching.)
# ------------------------------------------------------------------------------
def normalize_service_name(name):
    if not name:
        return ""
    return re.sub(r"\s+", " ", name).strip().lower()


def try_get_int_id(value):
    try:
        return value.IntegerValue
    except:
        try:
            return int(value)
        except:
            return None


def get_element_service_id(elem):
    try:
        if hasattr(elem, "ServiceId"):
            sid = try_get_int_id(elem.ServiceId)
            if sid is not None and sid >= 0:
                return sid
    except:
        pass
    return None


def get_loaded_service_id(svc):
    for attr_name in ["ServiceId", "Id"]:
        try:
            if hasattr(svc, attr_name):
                sid = try_get_int_id(getattr(svc, attr_name))
                if sid is not None and sid >= 0:
                    return sid
        except:
            pass
    return None


def get_pipe_size(elem):
    try:
        conns = list(elem.ConnectorManager.Connectors)
        for c in conns:
            if c.Shape == ConnectorProfileType.Round:
                return c.Radius * 2.0 * 12.0
            elif c.Shape == ConnectorProfileType.Rectangular:
                return max(c.Width, c.Height) * 12.0
    except: pass
    return 999.0


def is_disabled_hanger(hanger_name):
    if not hanger_name: return True
    h = hanger_name.strip().upper()
    return h == "" or h == "--- NONE ---" or "NONE" in h


def are_all_settings_none(settings):
    """Returns True if every rule across all services points to 'NONE'."""
    if not settings:
        return True
    
    for svc, rules in settings.items():
        for r in rules:
            if not is_disabled_hanger(r.get("hanger", "")):
                return False  # Found at least one active hanger rule
    return True


def get_rule_for_element(elem, settings):
    svc_key = normalize_service_name(get_service_name(elem))
    size_inches = get_pipe_size(elem)

    # Strict: exact normalized service name only. An unconfigured service is skipped.
    rules = None
    for k, v in settings.items():
        if normalize_service_name(k) == svc_key:
            rules = v
            break

    if not rules:
        return "--- NONE ---", 10.0, 1.0, True
    
    for rule in rules:
        if size_inches <= rule["size"]:
            return (
                rule["hanger"],
                rule["spacing"],
                rule.get("dist_from_end", 1.0),
                rule["joints"]
            )
            
    last_rule = rules[-1]
    return (
        last_rule["hanger"],
        last_rule["spacing"],
        last_rule.get("dist_from_end", 1.0),
        last_rule["joints"]
    )


def get_hanger_button(doc, elem, hanger_name):
    if is_disabled_hanger(hanger_name): return None
    try:
        config = FabricationConfiguration.GetFabricationConfiguration(doc)
        if not config: return None

        target_name = normalize_service_name(get_service_name(elem))
        elem_sid = get_element_service_id(elem)
        target_hanger = hanger_name.strip().lower()

        for svc in config.GetAllLoadedServices():
            # Same match logic as the config script
            loaded_id = get_loaded_service_id(svc)
            if elem_sid is not None and loaded_id is not None:
                is_match = (loaded_id == elem_sid)
            else:
                is_match = (normalize_service_name(svc.Name) == target_name)

            if not is_match:
                continue

            grp_count = svc.PaletteCount if RevitINT > 2022 else svc.GroupCount
            for gi in range(grp_count):
                for bi in range(svc.GetButtonCount(gi)):
                    bt = svc.GetButton(gi, bi)
                    if bt and bt.IsAHanger and bt.Name:
                        if bt.Name.strip().lower() == target_hanger:
                            return bt
            break
    except: pass
    return None


def is_cid_2875(element):
    try:
        return element.ItemCustomId in (2875, 875)
    except:
        return False


def vertical_fab(element):
    pts = [c.Origin for c in element.ConnectorManager.Connectors]
    if len(pts) >= 2:
        v = pts[1].Subtract(pts[0])
        if v.GetLength() < 0.0001:
            return False
        v = v.Normalize()
        angle_from_horizontal = math.asin(abs(v.Z))
        threshold = math.radians(22.5)
        return angle_from_horizontal > threshold
    return False


def is_pipe(element):
    try:
        return element.LookupParameter('Part Pattern Number').AsInteger() == 2041
    except:
        return False


def get_pipe_direction(entry_xyz, exit_xyz):
    v = exit_xyz.Subtract(entry_xyz)
    if v.GetLength() < 0.0001:
        return None
    return v.Normalize()


# ==============================================================================
# WALKING CHAINS & PLACING HANGERS
# ==============================================================================

def walk_chain(selected_elements, start_element, start_connector):
    selected_ids = {e.Id: e for e in selected_elements}
    ordered = [start_element]
    entry_conns = {start_element.Id: start_connector}
    visited = {start_element.Id}

    all_start_conns = list(start_element.ConnectorManager.Connectors)
    exit_conns_of_start = [c for c in all_start_conns if c.Id != start_connector.Id]
    if not exit_conns_of_start:
        leftovers = [e for e in selected_elements if e.Id not in visited]
        return ordered, entry_conns, leftovers

    current_exit_conn = exit_conns_of_start[0]

    last_pipe_dir = None
    if is_pipe(start_element) and not vertical_fab(start_element) and not is_cid_2875(start_element):
        last_pipe_dir = get_pipe_direction(start_connector.Origin, current_exit_conn.Origin)

    while True:
        candidates = []
        for eid, e in selected_ids.items():
            if eid in visited:
                continue
            for c in e.ConnectorManager.Connectors:
                if current_exit_conn.Origin.DistanceTo(c.Origin) < 0.1:
                    candidates.append((e, c))
                    break

        if not candidates:
            break

        found_elem = candidates[0][0]
        found_entry = candidates[0][1]

        if len(candidates) > 1 and last_pipe_dir is not None:
            best_dot = -2.0
            for cand_elem, cand_entry in candidates:
                other_conns = [c for c in cand_elem.ConnectorManager.Connectors if c.Id != cand_entry.Id]
                if other_conns:
                    d = get_pipe_direction(cand_entry.Origin, other_conns[0].Origin)
                    if d is not None:
                        dot = last_pipe_dir.DotProduct(d)
                        if dot > best_dot:
                            best_dot = dot
                            found_elem = cand_elem
                            found_entry = cand_entry

        ordered.append(found_elem)
        entry_conns[found_elem.Id] = found_entry
        visited.add(found_elem.Id)

        all_conns = list(found_elem.ConnectorManager.Connectors)
        exits = [c for c in all_conns if c.Id != found_entry.Id]
        if not exits:
            break

        if is_pipe(found_elem) and not vertical_fab(found_elem) and not is_cid_2875(found_elem):
            last_pipe_dir = get_pipe_direction(found_entry.Origin, exits[0].Origin)

        if is_cid_2875(found_elem):
            current_exit_conn = exits[0]
        elif len(exits) == 1:
            current_exit_conn = exits[0]
        else:
            best_exit = exits[0]
            if last_pipe_dir is not None:
                best_dot = -2.0
                for ex in exits:
                    d = get_pipe_direction(current_exit_conn.Origin, ex.Origin)
                    if d is not None:
                        dot = last_pipe_dir.DotProduct(d)
                        if dot > best_dot:
                            best_dot = dot
                            best_exit = ex
            current_exit_conn = best_exit

    leftovers = [e for e in selected_elements if e.Id not in visited]
    return ordered, entry_conns, leftovers


def chain_to_segments(ordered_chain, entry_conns):
    pipe_dicts = []
    for e in ordered_chain:
        if not is_pipe(e) or vertical_fab(e):
            continue
        entry_conn = entry_conns.get(e.Id)
        if entry_conn is None:
            entry_conn = next(iter(e.ConnectorManager.Connectors), None)
        if entry_conn is None:
            continue
        exit_conn = None
        for c in e.ConnectorManager.Connectors:
            if c.Id != entry_conn.Id:
                exit_conn = c
                break
        if exit_conn is None:
            continue
        direction = get_pipe_direction(entry_conn.Origin, exit_conn.Origin)
        pipe_dicts.append({
            'element':    e,
            'length':     e.CenterlineLength,
            'entry_xyz':  entry_conn.Origin,
            'exit_xyz':   exit_conn.Origin,
            'entry_conn': entry_conn,
            'direction':  direction,
        })

    if not pipe_dicts:
        return []

    segments = []
    current_seg = [pipe_dicts[0]]
    for i in range(1, len(pipe_dicts)):
        prev_dir = pipe_dicts[i-1]['direction']
        curr_dir = pipe_dicts[i]['direction']
        if prev_dir is not None and curr_dir is not None:
            dot = prev_dir.DotProduct(curr_dir)
        else:
            dot = 1.0
        if dot < DIRECTION_DOT_THRESHOLD:
            segments.append(current_seg)
            current_seg = [pipe_dicts[i]]
        else:
            current_seg.append(pipe_dicts[i])
    segments.append(current_seg)
    return segments


def place_segment(pipe_list, fab_btn, distancefromend, spacing, atos, force_end_hanger, doc):
    placed_count = 0
    def walk(start_idx, start_xyz, distance):
        idx = start_idx
        remaining = distance
        cur_xyz = start_xyz
        while idx < len(pipe_list):
            pd = pipe_list[idx]
            dist_to_exit = cur_xyz.DistanceTo(pd['exit_xyz'])
            if remaining <= dist_to_exit + MARGIN:
                direction = pd['exit_xyz'].Subtract(cur_xyz).Normalize()
                landing = cur_xyz.Add(direction.Multiply(remaining))
                local = pd['entry_xyz'].DistanceTo(landing)
                return (idx, landing, local)
            remaining -= dist_to_exit
            next_idx = idx + 1
            if next_idx >= len(pipe_list):
                return None
            gap = pd['exit_xyz'].DistanceTo(pipe_list[next_idx]['entry_xyz'])
            remaining -= gap
            if remaining < 0:
                remaining = 0.0
            cur_xyz = pipe_list[next_idx]['entry_xyz']
            idx = next_idx
        return None

    first = pipe_list[0]
    first_local = first['length'] / 2.0 if first['length'] < 2 * distancefromend else distancefromend
    unit_dir = first['exit_xyz'].Subtract(first['entry_xyz']).Normalize()
    cur_hanger_xyz = first['entry_xyz'].Add(unit_dir.Multiply(first_local))
    cur_pipe_idx = 0

    try:
        FabricationPart.CreateHanger(doc, fab_btn, first['element'].Id, first['entry_conn'], first_local, atos)
        placed_count += 1
    except: pass

    last_pipe = pipe_list[-1]
    last_exit_xyz = last_pipe['exit_xyz']
    end_local = last_pipe['length'] / 2.0 if last_pipe['length'] < 2 * distancefromend else last_pipe['length'] - distancefromend

    while True:
        result = walk(cur_pipe_idx, cur_hanger_xyz, spacing)
        if result is None:
            break
        next_idx, next_xyz, local_offset = result
        if force_end_hanger:
            dist_to_end = next_xyz.DistanceTo(last_exit_xyz)
            if dist_to_end < distancefromend - MARGIN:
                break
        pd = pipe_list[next_idx]
        local_offset = max(MARGIN, min(local_offset, pd['length'] - MARGIN))
        
        try:
            FabricationPart.CreateHanger(doc, fab_btn, pd['element'].Id, pd['entry_conn'], local_offset, atos)
            placed_count += 1
        except: pass
        
        cur_hanger_xyz = next_xyz
        cur_pipe_idx = next_idx

    if force_end_hanger:
        try:
            FabricationPart.CreateHanger(doc, fab_btn, last_pipe['element'].Id, last_pipe['entry_conn'], end_local, atos)
            placed_count += 1
        except: pass
        
    return placed_count


def process_run(ordered_chain, entry_conns, settings, doc, atos):
    run_placed = 0
    segments = chain_to_segments(ordered_chain, entry_conns)
    for i, seg in enumerate(segments):
        is_last = (i == len(segments) - 1)
        
        first_pipe = seg[0]['element']
        hanger_name, spacing, dist_from_end, _ = get_rule_for_element(first_pipe, settings)
        
        if is_disabled_hanger(hanger_name): 
            continue
            
        fab_btn = get_hanger_button(doc, first_pipe, hanger_name)
        if not fab_btn: 
            continue

        run_placed += place_segment(seg, fab_btn, dist_from_end, spacing, atos, is_last, doc)
        
    return run_placed


def group_leftovers(leftovers):
    if not leftovers:
        return []
    remaining = list(leftovers)
    groups = []
    while remaining:
        group = [remaining.pop(0)]
        changed = True
        while changed:
            changed = False
            still_out = []
            for e in remaining:
                connected = False
                for ge in group:
                    for gc in ge.ConnectorManager.Connectors:
                        for ec in e.ConnectorManager.Connectors:
                            if gc.Origin.DistanceTo(ec.Origin) < 0.1:
                                connected = True
                                break
                        if connected:
                            break
                    if connected:
                        break
                if connected:
                    group.append(e)
                    changed = True
                else:
                    still_out.append(e)
            remaining = still_out
        groups.append(group)
    return groups


def find_best_start(network):
    if not network: return None, None
    if len(network) == 1:
        conns = list(network[0].ConnectorManager.Connectors)
        return network[0], conns[0] if conns else None
        
    for e in network:
        connected_count = 0
        open_conn = None
        for c in e.ConnectorManager.Connectors:
            is_connected = False
            for other in network:
                if other.Id == e.Id: continue
                for oc in other.ConnectorManager.Connectors:
                    if c.Origin.DistanceTo(oc.Origin) < 0.1:
                        is_connected = True
                        break
                if is_connected: break
            
            if is_connected:
                connected_count += 1
            else:
                open_conn = c
        
        if open_conn and connected_count >= 0:
            return e, open_conn
            
    conns = list(network[0].ConnectorManager.Connectors)
    return network[0], conns[0] if conns else None


# ==============================================================================
# SETTINGS STORAGE (Extensible Storage, same schema and format as before)
# ==============================================================================

def get_or_create_schema():
    schema = Schema.Lookup(SCHEMA_GUID)
    if schema is not None:
        return schema

    builder = SchemaBuilder(SCHEMA_GUID)
    builder.SetReadAccessLevel(AccessLevel.Public)
    builder.SetWriteAccessLevel(AccessLevel.Public)
    builder.SetVendorId("BIMTools")
    builder.SetSchemaName("PipeHangerConfigSchema")
    builder.AddSimpleField("ConfigPayload", System.String)
    return builder.Finish()


def find_data_storage(doc):
    for ds in FilteredElementCollector(doc).OfClass(DataStorage):
        if ds.Name == DATA_STORAGE_NAME:
            return ds
    return None


def read_payload(doc):
    try:
        schema = Schema.Lookup(SCHEMA_GUID)
        if not schema:
            return ""
        target_ds = find_data_storage(doc)
        if not target_ds:
            return ""
        entity = target_ds.GetEntity(schema)
        if not entity.IsValid():
            return ""
        return entity.Get[System.String]("ConfigPayload") or ""
    except:
        return ""


def parse_rule_block(rule_block):
    """Parses one service line. Handles the current 5 field format and the older
    3, 4 field and 4 field per-rule formats (same as the previous script)."""
    rules = []
    if ":" not in rule_block:
        vals = rule_block.split("|")
        if len(vals) == 3:
            try:
                rules.append({
                    "size": 999.0,
                    "hanger": vals[0].strip(),
                    "spacing": float(vals[1].strip()),
                    "dist_from_end": 1.0,
                    "joints": vals[2].strip().lower() == "true"
                })
            except:
                pass
        elif len(vals) == 4:
            try:
                rules.append({
                    "size": 999.0,
                    "hanger": vals[0].strip(),
                    "spacing": float(vals[1].strip()),
                    "dist_from_end": float(vals[2].strip()),
                    "joints": vals[3].strip().lower() == "true"
                })
            except:
                pass
    else:
        for rs in rule_block.split("|"):
            r_parts = rs.split(":")
            if len(r_parts) == 4:
                try:
                    rules.append({
                        "size": float(r_parts[0].strip()),
                        "hanger": r_parts[1].strip(),
                        "spacing": float(r_parts[2].strip()),
                        "dist_from_end": 1.0,
                        "joints": r_parts[3].strip().lower() == "true"
                    })
                except:
                    pass
            elif len(r_parts) == 5:
                try:
                    rules.append({
                        "size": float(r_parts[0].strip()),
                        "hanger": r_parts[1].strip(),
                        "spacing": float(r_parts[2].strip()),
                        "dist_from_end": float(r_parts[3].strip()),
                        "joints": r_parts[4].strip().lower() == "true"
                    })
                except:
                    pass
    return rules


def parse_payload(payload):
    """Returns (settings, disabled_names). disabled_names is None when the payload has
    no #DISABLED line (project saved by the old scripts)."""
    settings = {}
    disabled = None
    for line in (payload or "").split("\n"):
        line = line.strip()
        if "=" not in line:
            continue
        parts = line.split("=", 1)
        if len(parts) != 2:
            continue
        key = parts[0].strip()
        rule_block = parts[1].strip()
        if key == DISABLED_KEY:
            disabled = [n.strip() for n in rule_block.split("|") if n.strip()]
            continue
        rules = parse_rule_block(rule_block)
        if rules:
            rules.sort(key=lambda x: x["size"])
            settings[key] = rules
    return settings, disabled


def load_config(doc):
    return parse_payload(read_payload(doc))


def rules_from_json(rules_json):
    out = []
    for r in rules_json:
        out.append({
            "size": float(r["size"]),
            "hanger": r["hanger"].strip() if r.get("hanger") else NONE_HANGER,
            "spacing": float(r["spacing"]),
            "dist_from_end": float(r["dist_from_end"]),
            "joints": bool(r["joints"])
        })
    out.sort(key=lambda x: x["size"])
    return out


def build_payload(services_cfg):
    lines = []
    disabled = []
    for s in sorted(services_cfg, key=lambda x: x["name"]):
        rules = rules_from_json(s.get("rules") or [])
        if not rules:
            continue
        rule_strings = []
        for r in rules:
            rule_strings.append(u"{0}:{1}:{2}:{3}:{4}".format(
                r["size"], r["hanger"], r["spacing"], r["dist_from_end"], r["joints"]))
        lines.append(u"{0}={1}".format(s["name"], u" | ".join(rule_strings)))
        if not s.get("enabled"):
            disabled.append(s["name"])
    lines.append(u"{0}={1}".format(DISABLED_KEY, u"|".join(disabled)))
    return u"\n".join(lines)


def save_config(doc, services_cfg):
    """Returns (ok, message)."""
    try:
        combined_text = build_payload(services_cfg)
    except Exception as ex:
        return False, "Invalid settings: {}".format(ex)

    t = Transaction(doc, "Save Pipe Hanger Configurations")
    t.Start()
    try:
        schema = get_or_create_schema()
        target_ds = find_data_storage(doc)
        if not target_ds:
            target_ds = DataStorage.Create(doc)
            target_ds.Name = DATA_STORAGE_NAME

        entity = Entity(schema)
        entity.Set("ConfigPayload", combined_text)
        target_ds.SetEntity(entity)
        t.Commit()
        return True, ""
    except Exception as ex:
        try:
            t.RollBack()
        except:
            pass
        return False, str(ex)


# ==============================================================================
# MODEL QUERIES FOR THE UI
# ==============================================================================

def collect_services_from_model(doc):
    services = {}
    try:
        elems = (
            FilteredElementCollector(doc)
            .OfCategory(BuiltInCategory.OST_FabricationPipework)
            .WhereElementIsNotElementType()
            .ToElements()
        )
        for elem in elems:
            svc_name = get_service_name(elem)
            if svc_name == "UNASSIGNED":
                continue
            svc_id = get_element_service_id(elem)
            if svc_name not in services:
                services[svc_name] = {"name": svc_name, "id": svc_id}
            elif services[svc_name]["id"] is None and svc_id is not None:
                services[svc_name]["id"] = svc_id
    except:
        pass
    return [services[k] for k in sorted(services.keys())]


def get_hangers_for_service(doc, service_id, service_name):
    """Hanger buttons from the matching fabrication service only (strict match)."""
    names = set()
    try:
        config = FabricationConfiguration.GetFabricationConfiguration(doc)
        if config:
            target_name = normalize_service_name(service_name)
            for svc in config.GetAllLoadedServices():
                loaded_id = get_loaded_service_id(svc)
                if service_id is not None and loaded_id is not None:
                    is_match = (loaded_id == service_id)
                else:
                    is_match = (normalize_service_name(svc.Name) == target_name)
                if not is_match:
                    continue

                grp_count = svc.PaletteCount if RevitINT > 2022 else svc.GroupCount
                for gi in range(grp_count):
                    for bi in range(svc.GetButtonCount(gi)):
                        bt = svc.GetButton(gi, bi)
                        if bt and bt.IsAHanger and bt.Name:
                            names.add(bt.Name.strip())
                break
    except:
        pass

    result = sorted(list(names))
    if NONE_HANGER not in result:
        result.insert(0, NONE_HANGER)
    return result


def build_init_payload(doc, file_name):
    """Everything the UI needs at start. Runs inside a valid Revit API context."""
    services = collect_services_from_model(doc)
    if not services:
        return None

    settings, disabled = load_config(doc)
    settings_by_norm = {}
    for k, v in settings.items():
        settings_by_norm[normalize_service_name(k)] = v
    disabled_norm = set(normalize_service_name(n) for n in (disabled or []))

    out = []
    for rec in services:
        name = rec["name"]
        hangers = get_hangers_for_service(doc, rec["id"], name)
        rules = settings_by_norm.get(normalize_service_name(name))

        if not rules:
            enabled = False
            rules = [{"size": 999.0, "hanger": hangers[0], "spacing": 8.0,
                      "dist_from_end": 1.0, "joints": False}]
        else:
            if disabled is not None:
                enabled = normalize_service_name(name) not in disabled_norm
            else:
                # Project saved by the old scripts: on if any size range has a real hanger
                enabled = any(not is_disabled_hanger(r["hanger"]) for r in rules)

        clean = []
        for r in rules:
            r = dict(r)
            if r["hanger"] not in hangers:
                r["missing"] = r["hanger"]
                r["hanger"] = hangers[0]
            clean.append(r)

        out.append({"name": name, "enabled": enabled, "hangers": hangers, "rules": clean})

    return {"type": "init", "project": file_name, "revit": RevitVersion, "services": out}


def build_facts(elements):
    """Aggregates the selection by (service, kind, size) for the preview. Sizes are the
    same raw inch values used by get_rule_for_element, so the preview matches placement."""
    agg = {}
    for e in elements:
        try:
            svc = get_service_name(e)
            if is_pipe(e):
                kind = "vertical" if vertical_fab(e) else "pipe"
                size = get_pipe_size(e)
            else:
                kind = "other"
                size = None
        except:
            svc, kind, size = "UNASSIGNED", "other", None
        key = (svc, kind, size)
        agg[key] = agg.get(key, 0) + 1

    facts = []
    for (svc, kind, size), count in agg.items():
        facts.append({"service": svc, "kind": kind, "size": size, "count": count})
    facts.sort(key=lambda f: (f["service"].lower(), f["kind"], f["size"] if f["size"] is not None else -1))
    return facts


def effective_settings(services_cfg):
    """Enabled services only. A disabled service is simply absent, so
    get_rule_for_element returns NONE and its parts are skipped."""
    eff = {}
    for s in services_cfg:
        if not s.get("enabled"):
            continue
        rules = rules_from_json(s.get("rules") or [])
        if rules:
            eff[s["name"]] = rules
    return eff


# ==============================================================================
# PLACEMENT (body unchanged from the previous script, wrapped in a function)
# ==============================================================================

def run_placement(doc, selected_elements, settings):
    t = Transaction(doc, 'Place Hangers')
    t.Start()
    try:
        placed_count = 0

        elements_by_service = {}
        for e in selected_elements:
            svc_name = get_service_name(e)
            if svc_name not in elements_by_service:
                elements_by_service[svc_name] = []
            elements_by_service[svc_name].append(e)

        for svc_name, svc_elements in elements_by_service.items():
            joints_elements = []
            chain_elements = []
        
            for e in svc_elements:
                hanger_name, _, _, joints = get_rule_for_element(e, settings)
                if is_disabled_hanger(hanger_name): 
                    continue
            
                if joints:
                    joints_elements.append(e)
                else:
                    chain_elements.append(e)

            for e in joints_elements:
                if not is_pipe(e) or vertical_fab(e): continue
            
                h_name, sp, dist_from_end, _ = get_rule_for_element(e, settings)
                if is_disabled_hanger(h_name): continue
            
                btn = get_hanger_button(doc, e, h_name)
                if not btn: continue
            
                pipelen = e.CenterlineLength
                pipe_connectors = list(e.ConnectorManager.Connectors)
                if not pipe_connectors: continue
            
                if pipelen < 2 * dist_from_end:
                    try: 
                        FabricationPart.CreateHanger(doc, btn, e.Id, pipe_connectors[0], pipelen / 2.0, ATOS)
                        placed_count += 1
                    except: 
                        pass
                else:
                    try:
                        for c in pipe_connectors:
                            FabricationPart.CreateHanger(doc, btn, e.Id, c, dist_from_end, ATOS)
                            placed_count += 1
                        if pipelen > sp + 2 * dist_from_end:
                            pos = dist_from_end
                            for _ in range(int((math.floor(pipelen) - 2 * dist_from_end) / sp)):
                                pos += sp
                                FabricationPart.CreateHanger(doc, btn, e.Id, pipe_connectors[0], pos, ATOS)
                                placed_count += 1
                    except: 
                        pass

            if chain_elements:
                networks = group_leftovers(chain_elements)
            
                for network in networks:
                    start_element, start_connector = find_best_start(network)
                    if not start_element or not start_connector: continue
                
                    main_chain, main_entry_conns, leftovers = walk_chain(network, start_element, start_connector)
                    placed_count += process_run(main_chain, main_entry_conns, settings, doc, ATOS)

                    branch_groups = group_leftovers(leftovers)
                    for branch_elems in branch_groups:
                        branch_start = branch_elems[0]
                        branch_start_conn = next(iter(branch_start.ConnectorManager.Connectors), None)
                    
                        for be in branch_elems:
                            for bc in be.ConnectorManager.Connectors:
                                for me in main_chain:
                                    for mc in me.ConnectorManager.Connectors:
                                        if bc.Origin.DistanceTo(mc.Origin) < 0.1:
                                            branch_start = be
                                            branch_start_conn = bc
                                            break
                                    if branch_start_conn == bc: break
                                if branch_start_conn == bc: break
                    
                        branch_chain, branch_entry_conns, _ = walk_chain(branch_elems, branch_start, branch_start_conn)
                        placed_count += process_run(branch_chain, branch_entry_conns, settings, doc, ATOS)
        t.Commit()
    except:
        try:
            t.RollBack()
        except:
            pass
        raise
    return placed_count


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


def make_state(doc, file_name):
    payload = build_init_payload(doc, file_name)
    if payload is None:
        return None
    services = []
    for s in payload["services"]:
        rules = []
        missing = []
        for r in s["rules"]:
            if r.get("missing"):
                missing.append(r["missing"])
            rules.append({
                "size": fmt_num(r["size"]), "hanger": r["hanger"], "spacing": fmt_num(r["spacing"]),
                "dist": fmt_num(r["dist_from_end"]), "joints": bool(r["joints"])
            })
        services.append({"name": s["name"], "enabled": bool(s["enabled"]), "hangers": s["hangers"],
                         "rules": rules, "missing": missing, "open": bool(s["enabled"])})
    S = {"project": file_name, "revit": RevitVersion, "services": services, "selection_ids": [],
         "facts": [], "total": 0, "msg": "", "clip": None, "clip_from": None, "geom": None,
         "baseline": None, "filter": "", "only_on": False}
    S["baseline"] = signature(S)
    return S


def signature(S):
    return json.dumps([[s["name"], s["enabled"], s["rules"]] for s in S["services"]], sort_keys=True)


def parse_size(text):
    t = str(text).strip().upper()
    if t in ("ANY", "MAX", "ALL"):
        return 999.0
    return float(t)


def parsed_rules(svc):
    out = []
    for i, r in enumerate(svc["rules"]):
        try:
            size = parse_size(r["size"])
            sp = float(r["spacing"])
            d = float(r["dist"])
            valid = size > 0 and sp > 0 and d >= 0
        except Exception:
            size = sp = d = 0.0
            valid = False
        out.append({"idx": i, "size": size, "hanger": r["hanger"], "spacing": sp, "dist": d,
                    "joints": bool(r["joints"]), "valid": valid})
    return out


def invalid_count(S):
    n = 0
    for s in S["services"]:
        for p in parsed_rules(s):
            if not p["valid"]:
                n += 1
    return n


def cfg_for_save(S):
    cfg = []
    for s in S["services"]:
        rules = [{"size": p["size"], "hanger": p["hanger"], "spacing": p["spacing"],
                  "dist_from_end": p["dist"], "joints": p["joints"]} for p in parsed_rules(s)]
        cfg.append({"name": s["name"], "enabled": s["enabled"], "rules": rules})
    return cfg


def find_service(S, name):
    n = normalize_service_name(name)
    for s in S["services"]:
        if normalize_service_name(s["name"]) == n:
            return s
    return None


def rule_for(prs, size):
    valid = sorted([p for p in prs if p["valid"]], key=lambda p: (p["size"], p["idx"]))
    if not valid:
        return None
    for p in valid:
        if size <= p["size"]:
            return p
    return valid[-1]


def outcome(svc, size):
    """Mirrors get_rule_for_element: first size range with size <= limit, else the last range."""
    if svc is None:
        return False, "No settings for this service.", None
    if not svc["enabled"]:
        return False, "Service is disabled (Enabled box is off).", None
    p = rule_for(parsed_rules(svc), size)
    if p is None:
        return False, "No valid size range. Check the values for this service.", None
    if is_disabled_hanger(p["hanger"]):
        return False, "Hanger type is NONE for this size range.", p
    return True, "", p


def build_model(S):
    groups = {}
    order = []
    tot = {"place": 0, "skip": 0, "vertical": 0, "other": 0}
    for f in S["facts"]:
        k = normalize_service_name(f["service"])
        if k not in groups:
            groups[k] = {"name": f["service"], "svc": find_service(S, f["service"]), "rows": [],
                         "parts": 0, "vertical": 0, "other": 0}
            order.append(k)
        g = groups[k]
        g["parts"] += f["count"]
        if f["kind"] == "pipe":
            act, why, p = outcome(g["svc"], f["size"])
            g["rows"].append({"size": f["size"], "count": f["count"], "act": act, "why": why, "rule": p})
            if act:
                tot["place"] += f["count"]
            else:
                tot["skip"] += f["count"]
        elif f["kind"] == "vertical":
            g["vertical"] += f["count"]
            tot["vertical"] += f["count"]
        else:
            g["other"] += f["count"]
            tot["other"] += f["count"]
    order.sort()
    return {"groups": [groups[k] for k in order], "tot": tot}


def describe_rule(p):
    d = fmt_num(p["dist"])
    sp = fmt_num(p["spacing"])
    if p["joints"]:
        return ("Hangers {0} ft from each end of every pipe, then every {1} ft along pipes longer than {2} ft. "
                "One hanger at mid-length if a pipe is under {3} ft.").format(
                    d, sp, fmt_num(p["spacing"] + 2 * p["dist"]), fmt_num(2 * p["dist"]))
    return ("Continuous run: first hanger {0} ft from the start, then every {1} ft, last hanger {0} ft "
            "from the end. A run is split at each change of direction.").format(d, sp)


def why_no_place(S, m):
    if not S["total"]:
        return "Pick parts to enable Place Hangers."
    reasons = []
    pipes = 0
    for g in m["groups"]:
        for r in g["rows"]:
            pipes += 1
            if r["why"] and r["why"] not in reasons:
                reasons.append(r["why"])
    if not pipes:
        return "Place Hangers is off: the selection has no straight horizontal pipe."
    return "Place Hangers is off: " + " ".join(reasons)


def set_selection(S, elements):
    elements = [e for e in elements if e is not None and isinstance(e, FabricationPart)]
    S["selection_ids"] = [e.Id for e in elements]
    S["facts"] = build_facts(elements)
    S["total"] = len(elements)
    S["msg"] = "{} parts selected.".format(len(elements))


def clear_selection(S):
    S["selection_ids"] = []
    S["facts"] = []
    S["total"] = 0


def log_error(text):
    try:
        p = os.path.join(System.IO.Path.GetTempPath(), "PlacePipeHangers_log.txt")
        with open(p, "a") as f:
            f.write(text + "\n")
    except Exception:
        pass


# ==============================================================================
# DIALOG
# ==============================================================================

# On/off switch look for the Enabled checkbox (track turns Murray Yellow when on, knob slides right)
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
        return "Murray Place Pipe Hangers"


class HangerForm(Window):
    def __init__(self, S, doc, uidoc):
        self.S = S
        self.doc = doc
        self.uidoc = uidoc
        self.action = None
        self.silent_close = False
        self.building = True
        self.cards = {}
        self.doc_title = doc.Title
        self.doc_path = doc.PathName
        self.busy = False
        self.request = None
        self.force_close = False

        self.FontFamily = FontFamily("Arial")
        self.FontSize = 12
        self.Title = "Place Pipe Hangers ({})".format(S["project"])
        self.Background = WHITE
        # No Windows title bar: the yellow header is the title bar (drag it to move, buttons at the right)
        setattr(self, "WindowStyle", getattr(WindowStyle, "None"))
        self.ResizeMode = ResizeMode.CanResize
        self.BorderBrush = BLACK
        self.BorderThickness = Thickness(1)
        self.MinWidth = 700
        self.MinHeight = 520
        if S["geom"]:
            self.WindowStartupLocation = WindowStartupLocation.Manual
            self.Left, self.Top, self.Width, self.Height = S["geom"]
        else:
            self.WindowStartupLocation = WindowStartupLocation.CenterScreen
            self.Width = 760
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
        hp.Children.Add(tb("Place Pipe Hangers", bold=True, size=18))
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

        # ---- body: service list (scrolls) above a fixed Selection section
        left = self.build_left()
        Grid.SetRow(left, 1)
        root.Children.Add(left)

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

        self.build_cards()
        self.building = False
        self.refresh_all()

    # ---------------------------------------------------------------- left pane
    def build_left(self):
        S = self.S
        g = Grid()
        r0 = RowDefinition()
        r0.Height = GridLength.Auto
        r1 = RowDefinition()
        r1.Height = GridLength(1, GridUnitType.Star)
        r2 = RowDefinition()
        r2.Height = GridLength.Auto
        g.RowDefinitions.Add(r0)
        g.RowDefinitions.Add(r1)
        g.RowDefinitions.Add(r2)

        top = StackPanel()
        top.Margin = Thickness(14, 10, 14, 8)
        top.Children.Add(tb("1. Hanger settings by service", bold=True, size=14, margin=Thickness(0, 0, 0, 6)))
        row = StackPanel()
        row.Orientation = Orientation.Horizontal
        self.filter_box = TextBox()
        self.filter_box.Width = 180
        self.filter_box.Height = 24
        self.filter_box.Margin = Thickness(0, 0, 10, 0)
        self.filter_box.ToolTip = "Filter services by name"
        self.filter_box.TextChanged += self.filter_changed
        row.Children.Add(self.filter_box)
        self.only_on = CheckBox()
        self.only_on.Content = "Enabled only"
        self.only_on.VerticalAlignment = VerticalAlignment.Center
        self.only_on.Margin = Thickness(0, 0, 10, 0)
        self.only_on.Click += self.filter_changed
        row.Children.Add(self.only_on)
        eb = btn("Expand all", None, 24)
        eb.Click += lambda s, a: self.set_all_open(True)
        cb = btn("Collapse all", None, 24)
        cb.Click += lambda s, a: self.set_all_open(False)
        row.Children.Add(eb)
        row.Children.Add(cb)
        self.count_tb = tb("", brush=MID)
        self.count_tb.VerticalAlignment = VerticalAlignment.Center
        row.Children.Add(self.count_tb)
        top.Children.Add(row)
        g.Children.Add(top)

        sc = ScrollViewer()
        sc.VerticalScrollBarVisibility = ScrollBarVisibility.Auto
        sc.HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled
        sc.Margin = Thickness(14, 0, 4, 0)
        Grid.SetRow(sc, 1)
        self.main_panel = StackPanel()
        sc.Content = self.main_panel
        g.Children.Add(sc)

        sel = self.build_selection()
        Grid.SetRow(sel, 2)
        g.Children.Add(sel)
        return g

    def build_selection(self):
        """Fixed section under the scrolling service list."""
        box = Border()
        box.BorderBrush = BLACK
        box.BorderThickness = Thickness(0, 2, 0, 0)
        box.Padding = Thickness(14, 10, 14, 10)
        sp = StackPanel()
        box.Child = sp
        sp.Children.Add(tb("2. Selection", bold=True, size=14, margin=Thickness(0, 0, 0, 6)))
        row = StackPanel()
        row.Orientation = Orientation.Horizontal
        self.pick_btn = btn("Pick Parts in Revit", None, 28)
        self.use_btn = btn("Use Current Revit Selection", None, 28)
        self.clear_btn = btn("Clear", 60, 28)
        for b in (self.pick_btn, self.use_btn, self.clear_btn):
            row.Children.Add(b)
        sp.Children.Add(row)
        self.pick_btn.Click += self.pick_clicked
        self.use_btn.Click += self.use_clicked
        self.clear_btn.Click += self.clear_clicked
        return box

    def build_cards(self):
        self.main_panel.Children.Clear()
        self.cards = {}
        for svc in self.S["services"]:
            self.main_panel.Children.Add(self.build_card(svc))
        self.apply_filter()

    def build_card(self, svc):
        name = svc["name"]
        card = {"svc": svc, "rows": []}
        self.cards[name] = card

        border = Border()
        border.BorderBrush = MID
        border.BorderThickness = Thickness(1)
        border.CornerRadius = CornerRadius(4)
        border.Margin = Thickness(0, 0, 10, 10)
        border.Padding = Thickness(8)
        border.Background = GRAY
        card["border"] = border

        outer = StackPanel()
        border.Child = outer

        head = Grid()
        for w in (GridLength.Auto, GridLength(1, GridUnitType.Star), GridLength.Auto, GridLength.Auto,
                  GridLength.Auto, GridLength.Auto):
            cd = ColumnDefinition()
            cd.Width = w
            head.ColumnDefinitions.Add(cd)

        chk = CheckBox()
        try:
            chk.Style = XamlReader.Parse(SWITCH_XAML)
        except Exception:
            log_error(traceback.format_exc())      # falls back to a plain checkbox
        chk.Content = "Enabled" if svc["enabled"] else "Disabled"
        chk.IsChecked = svc["enabled"]
        chk.VerticalAlignment = VerticalAlignment.Center
        chk.FontWeight = FontWeights.Bold
        chk.Margin = Thickness(0, 0, 10, 0)
        chk.ToolTip = "Turn hangers on or off for this service. Turning it off keeps the settings."
        chk.Click += self.make_enable_handler(svc)
        head.Children.Add(chk)
        card["chk"] = chk

        name_btn = Button()
        name_btn.Content = name
        name_btn.FontWeight = FontWeights.Bold
        name_btn.FontSize = 13
        name_btn.Background = Brushes.Transparent
        name_btn.BorderThickness = Thickness(0)
        name_btn.HorizontalContentAlignment = HorizontalAlignment.Left
        name_btn.ToolTip = "Show or hide the size breaks"
        Grid.SetColumn(name_btn, 1)
        head.Children.Add(name_btn)

        badge = tb("")
        badge.Background = BLACK
        badge.Foreground = YELLOW
        badge.FontWeight = FontWeights.Bold
        badge.Padding = Thickness(6, 1, 6, 1)
        badge.Margin = Thickness(0, 0, 8, 0)
        badge.VerticalAlignment = VerticalAlignment.Center
        badge.Visibility = Visibility.Collapsed
        Grid.SetColumn(badge, 2)
        head.Children.Add(badge)
        card["badge"] = badge

        copy_b = btn("Copy", 55, 22)
        paste_b = btn("Paste", 55, 22)
        add_b = btn("+ Add Break", 92, 22)
        add_b.Margin = Thickness(0)
        Grid.SetColumn(copy_b, 3)
        Grid.SetColumn(paste_b, 4)
        Grid.SetColumn(add_b, 5)
        for b in (copy_b, paste_b, add_b):
            head.Children.Add(b)
        outer.Children.Add(head)

        body = StackPanel()
        body.Margin = Thickness(0, 8, 0, 0)
        body.Visibility = Visibility.Visible if svc["open"] else Visibility.Collapsed
        card["body"] = body
        outer.Children.Add(body)

        hint = tb("Enabled, but every size range is set to NONE. Choose a hanger type or nothing will be placed.")
        hint.Background = YELLOW
        hint.Padding = Thickness(6, 3, 6, 3)
        hint.Margin = Thickness(0, 0, 0, 6)
        hint.Visibility = Visibility.Collapsed
        body.Children.Add(hint)
        card["hint"] = hint

        body.Children.Add(self.rule_header())
        rows_panel = StackPanel()
        body.Children.Add(rows_panel)
        card["rows_panel"] = rows_panel

        if svc["missing"]:
            body.Children.Add(tb("Saved hanger not found in this service, reset to NONE: " + ", ".join(svc["missing"]),
                                 size=10, brush=MID, margin=Thickness(0, 4, 0, 0)))

        def toggle(sender, args):
            svc["open"] = not svc["open"]
            body.Visibility = Visibility.Visible if svc["open"] else Visibility.Collapsed
        name_btn.Click += toggle

        def add(sender, args):
            r = {"size": "999", "hanger": svc["hangers"][0] if svc["hangers"] else NONE_HANGER,
                 "spacing": "8", "dist": "1", "joints": False}
            svc["rules"].append(r)
            self.rebuild_rows(svc)
            self.on_change()
        add_b.Click += add

        def copy(sender, args):
            self.S["clip"] = [dict(r) for r in svc["rules"]]
            self.S["clip_from"] = svc["name"]
            self.S["msg"] = "Copied size breaks from {}. Use Paste on another service.".format(svc["name"])
            self.refresh_all()
        copy_b.Click += copy

        def paste(sender, args):
            if not self.S["clip"]:
                self.S["msg"] = "Nothing copied yet. Click Copy on a service first."
                self.refresh_all()
                return
            rules = []
            for r in self.S["clip"]:
                r = dict(r)
                if r["hanger"] not in svc["hangers"]:
                    r["hanger"] = svc["hangers"][0] if svc["hangers"] else NONE_HANGER
                rules.append(r)
            svc["rules"] = rules
            self.rebuild_rows(svc)
            self.S["msg"] = "Pasted size breaks into {}. Hanger types not in this service were set to NONE.".format(svc["name"])
            self.on_change()
        paste_b.Click += paste

        self.rebuild_rows(svc)
        return border

    def rule_header(self):
        g = Grid()
        g.Margin = Thickness(0, 0, 0, 3)
        self.set_rule_columns(g)
        labels = ("Up to size (in)", "Hanger type", "Spacing (ft)", "Dist. end (ft)", "Joints", "In selection")
        for i, text in enumerate(labels):
            t = tb(text, bold=True, size=10)
            if i in (2, 3, 4, 5):
                t.HorizontalAlignment = HorizontalAlignment.Center
            Grid.SetColumn(t, i)
            g.Children.Add(t)
        return g

    def set_rule_columns(self, g):
        for w in (GridLength(80), GridLength(1, GridUnitType.Star), GridLength(70), GridLength(80),
                  GridLength(46), GridLength(70), GridLength(26)):
            cd = ColumnDefinition()
            cd.Width = w
            g.ColumnDefinitions.Add(cd)

    def rebuild_rows(self, svc):
        card = self.cards[svc["name"]]
        card["rows_panel"].Children.Clear()
        card["rows"] = []
        for rule in svc["rules"]:
            self.add_rule_row(svc, card, rule)

    def add_rule_row(self, svc, card, rule):
        g = Grid()
        g.Margin = Thickness(0, 1, 0, 1)
        self.set_rule_columns(g)

        def cell(ctrl, col, margin=Thickness(0, 0, 8, 0)):
            ctrl.Margin = margin
            Grid.SetColumn(ctrl, col)
            g.Children.Add(ctrl)

        size_tb = TextBox()
        size_tb.Text = rule["size"]
        size_tb.Height = 22
        size_tb.TextAlignment = TextAlignment.Center
        size_tb.ToolTip = "Applies to pipe up to this size (inches). Use 999 for all larger sizes."
        size_tb.TextChanged += self.make_text_handler(rule, "size")
        cell(size_tb, 0)

        cb = ComboBox()
        cb.ItemsSource = Array[object](svc["hangers"])
        cb.SelectedItem = rule["hanger"] if rule["hanger"] in svc["hangers"] else (svc["hangers"][0] if svc["hangers"] else None)
        cb.Height = 22
        cb.SelectionChanged += self.make_combo_handler(rule)
        cell(cb, 1)

        sp_tb = TextBox()
        sp_tb.Text = rule["spacing"]
        sp_tb.Height = 22
        sp_tb.TextAlignment = TextAlignment.Center
        sp_tb.ToolTip = "Maximum spacing along the run (ft)"
        sp_tb.TextChanged += self.make_text_handler(rule, "spacing")
        cell(sp_tb, 2)

        d_tb = TextBox()
        d_tb.Text = rule["dist"]
        d_tb.Height = 22
        d_tb.TextAlignment = TextAlignment.Center
        d_tb.ToolTip = "Distance from the end of the pipe or run (ft)"
        d_tb.TextChanged += self.make_text_handler(rule, "dist")
        cell(d_tb, 3)

        chk = CheckBox()
        chk.IsChecked = rule["joints"]
        chk.HorizontalAlignment = HorizontalAlignment.Center
        chk.VerticalAlignment = VerticalAlignment.Center
        chk.ToolTip = "On: hangers at the joints of every pipe. Off: continuous run spacing."
        chk.Click += self.make_joints_handler(rule)
        cell(chk, 4)

        use = tb("", bold=True, size=10)
        use.HorizontalAlignment = HorizontalAlignment.Center
        use.VerticalAlignment = VerticalAlignment.Center
        cell(use, 5)

        x = Button()
        x.Content = "X"
        x.Height = 22
        x.Width = 22
        x.FontWeight = FontWeights.Bold
        x.ToolTip = "Remove this size break"
        Grid.SetColumn(x, 6)
        g.Children.Add(x)

        def delete(sender, args):
            if len(svc["rules"]) > 1:
                for i, r in enumerate(svc["rules"]):
                    if r is rule:
                        del svc["rules"][i]
                        break
                self.rebuild_rows(svc)
                self.on_change()
        x.Click += delete

        holder = Border()
        holder.Padding = Thickness(2)
        holder.Child = g
        card["rows_panel"].Children.Add(holder)
        card["rows"].append({"holder": holder, "use": use, "size": size_tb, "spacing": sp_tb, "dist": d_tb})

    # ------------------------------------------------------------ edit handlers
    def make_text_handler(self, rule, key):
        def handler(sender, args):
            if self.building:
                return
            rule[key] = sender.Text
            self.on_change()
        return handler

    def make_combo_handler(self, rule):
        def handler(sender, args):
            if self.building:
                return
            if sender.SelectedItem is not None:
                rule["hanger"] = str(sender.SelectedItem)
                self.on_change()
        return handler

    def make_joints_handler(self, rule):
        def handler(sender, args):
            rule["joints"] = bool(sender.IsChecked)
            self.on_change()
        return handler

    def make_enable_handler(self, svc):
        def handler(sender, args):
            svc["enabled"] = bool(sender.IsChecked)
            if svc["enabled"]:
                svc["open"] = True
                self.cards[svc["name"]]["body"].Visibility = Visibility.Visible
            self.apply_filter()
            self.on_change()
        return handler

    def filter_changed(self, sender, args):
        if self.building:
            return
        self.S["filter"] = self.filter_box.Text
        self.S["only_on"] = bool(self.only_on.IsChecked)
        self.apply_filter()

    def apply_filter(self):
        f = normalize_service_name(self.S["filter"])
        for name, card in self.cards.items():
            svc = card["svc"]
            show = (not f or f in normalize_service_name(name)) and (not self.S["only_on"] or svc["enabled"])
            card["border"].Visibility = Visibility.Visible if show else Visibility.Collapsed

    def set_all_open(self, value):
        for svc in self.S["services"]:
            svc["open"] = value
            self.cards[svc["name"]]["body"].Visibility = Visibility.Visible if value else Visibility.Collapsed

    def on_change(self):
        if self.building:
            return
        self.refresh_all()

    # ------------------------------------------------------------------ refresh
    def is_dirty(self):
        return signature(self.S) != self.S["baseline"]

    def refresh_all(self):
        S = self.S
        m = build_model(S)

        used = {}
        for g in m["groups"]:
            if g["svc"] is None:
                continue
            for r in g["rows"]:
                if r["rule"] is not None:
                    key = (g["svc"]["name"], r["rule"]["idx"])
                    used[key] = used.get(key, 0) + r["count"]

        enabled_n = 0
        for svc in S["services"]:
            card = self.cards.get(svc["name"])
            if card is None:
                continue
            card["chk"].Content = "Enabled" if svc["enabled"] else "Disabled"
            if svc["enabled"]:
                enabled_n += 1
            total = 0
            for j, row in enumerate(card["rows"]):
                n = used.get((svc["name"], j), 0)
                total += n
                row["use"].Text = "{} pipes".format(n) if n else ""
                row["holder"].Background = YELLOW if (n and svc["enabled"]) else Brushes.Transparent
            card["badge"].Text = "{} pipes selected".format(total) if total else ""
            card["badge"].Visibility = Visibility.Visible if total else Visibility.Collapsed
            all_none = all(is_disabled_hanger(r["hanger"]) for r in svc["rules"])
            card["hint"].Visibility = Visibility.Visible if (svc["enabled"] and all_none) else Visibility.Collapsed
        self.count_tb.Text = "   {} of {} enabled".format(enabled_n, len(S["services"]))

        bad = invalid_count(S)
        dirty = self.is_dirty()
        parts = []
        if bad:
            parts.append("{} invalid values. Size and spacing must be above 0, distance 0 or more.".format(bad))
        elif dirty:
            parts.append("Unsaved changes. They are saved when you pick, use the selection, place or close.")
        if not bad and m["tot"]["place"] == 0:
            parts.append(why_no_place(S, m))
        if S["msg"]:
            parts.append(S["msg"])
        if self.busy:
            parts.insert(0, "Working in Revit. If you are picking, finish or cancel the pick in the Revit window.")
        self.status_tb.Text = "   |   ".join(parts) if parts else "Settings are saved in this project."

        can = (bad == 0) and not self.busy
        self.place_btn.IsEnabled = can and m["tot"]["place"] > 0
        self.place_btn.Content = "Place Hangers ({} pipes)".format(m["tot"]["place"]) if m["tot"]["place"] else "Place Hangers"
        self.pick_btn.IsEnabled = can
        self.use_btn.IsEnabled = can
        self.clear_btn.IsEnabled = S["total"] > 0 and not self.busy
        self.defaults_btn.IsEnabled = not self.busy

    # ------------------------------------------------------------------ actions
    def pick_clicked(self, sender, args):
        self.send({"type": "pick"})

    def use_clicked(self, sender, args):
        self.send({"type": "use"})

    def place_clicked(self, sender, args):
        if invalid_count(self.S) == 0:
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
        every tick (same idea as the Bulk BOM timer) so it runs without touching the Revit window."""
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
        # Settings are saved on every request, so they are always in the project before parts are picked or placed
        if self.is_dirty():
            if invalid_count(S):
                S["msg"] = "Fix the invalid values first."
                return
            ok, message = save_config(doc, cfg_for_save(S))
            if ok:
                S["baseline"] = signature(S)
            elif t == "close":
                TaskDialog.Show("Place Hangers", "Save failed: {}".format(message))
                return
            else:
                extra = " Settings could not be saved to the project: {}".format(message)

        if t == "close":
            self.force_close = True
            self.Close()
            return

        if t == "pick":
            try:
                refs = uidoc.Selection.PickObjects(
                    ObjectType.Element, FabricationPartSelectionFilter(),
                    "Select Fabrication Parts for Hanger Placement")
            except OperationCanceledException:
                S["msg"] = "Pick cancelled." + extra
                return
            set_selection(S, [doc.GetElement(r) for r in refs])
            S["msg"] += extra

        elif t == "use":
            elems = [doc.GetElement(i) for i in uidoc.Selection.GetElementIds()]
            elems = [e for e in elems if e is not None and isinstance(e, FabricationPart)]
            if not elems:
                S["msg"] = "No Fabrication parts in the current Revit selection." + extra
            else:
                set_selection(S, elems)
                S["msg"] += extra

        elif t == "place":
            elements = [doc.GetElement(i) for i in S["selection_ids"]]
            elements = [e for e in elements if e is not None and isinstance(e, FabricationPart)]
            if not elements:
                S["msg"] = "Nothing selected. Pick parts first." + extra
                return
            try:
                placed = run_placement(doc, elements, effective_settings(cfg_for_save(S)))
            except Exception as ex:
                log_error(traceback.format_exc())
                S["msg"] = "Placement failed and was rolled back: {}".format(ex)
                return
            clear_selection(S)
            S["msg"] = "Placed {} hangers. Use Revit Undo to reverse it.{}".format(placed, extra)

    def defaults_clicked(self, sender, args):
        td = TaskDialog("Place Hangers")
        td.MainInstruction = "Reset all services to the defaults?"
        td.MainContent = ("Every service becomes disabled with one size range (999), hanger NONE, 8 ft spacing, "
                          "1 ft from ends, joints off. The new settings are saved the next time you pick, use the selection, place or close.")
        td.CommonButtons = TaskDialogCommonButtons.Yes | TaskDialogCommonButtons.No
        if td.Show() != TaskDialogResult.Yes:
            return
        for svc in self.S["services"]:
            svc["enabled"] = False
            svc["missing"] = []
            svc["rules"] = [{"size": "999", "hanger": svc["hangers"][0] if svc["hangers"] else NONE_HANGER,
                             "spacing": "8", "dist": "1", "joints": False}]
        self.building = True
        self.build_cards()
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
            if invalid_count(self.S):
                TaskDialog.Show("Place Hangers",
                                "Some values are invalid. Fix them, or choose Don't Save when closing.")
            elif self.busy:
                TaskDialog.Show("Place Hangers", "Revit is busy with the last request. Try closing again in a moment.")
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
    if S is None:
        TaskDialog.Show("Pipe Hangers", "No fabrication piping services found in the current model.")
        return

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
        TaskDialog.Show("Place Hangers", traceback.format_exc())