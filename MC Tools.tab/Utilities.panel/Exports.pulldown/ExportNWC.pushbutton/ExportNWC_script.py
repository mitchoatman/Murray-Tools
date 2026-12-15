# -*- coding: UTF-8 -*-
# DRAFT. Items marked [CONFIRM] need a test in Revit before field use.
"""
Export NWC with per-filter material colors on Fabrication parts.

Same workflow as before (FP_Material per part, one material per view filter,
NavisworksExportOptions from C:\\Temp\\Ribbon_NavisworksExportOptions.txt).

Changes from the previous version:
- Filters are read in view priority order. Disabled and hidden filters are
  skipped. If a part passes several filters, the first (top) filter wins,
  which matches what the view draws. [CONFIRM top of list = highest priority]
- Read-only planning pass first. Only parts whose FP_Material actually differs
  are written, so a repeat run writes almost nothing.
- No whole-workset checkout. Ownership is checked per changed part only.
  Parts that cannot be edited are skipped and reported, never fatal.
- One transaction per view (materials, part assignments, insulation). A part
  or material that fails is reported and the rest still commits.
- The NWC export always runs, even if some or all colors could not be applied.
- One summary dialog at the end instead of a dialog per error.
"""
from pyrevit import revit, DB
from Autodesk.Revit.DB import NavisworksExportOptions, FilteredElementCollector, Transaction, Material, FabricationPart, ElementId, BuiltInCategory, WorksharingUtils, CheckoutStatus, SharedParameterElement
from Autodesk.Revit.UI import TaskDialog
from System.Collections.Generic import List
from System.Windows.Forms import SaveFileDialog, DialogResult, FolderBrowserDialog
from Parameters.Add_SharedParameters import Shared_Params
import os
import json
import sys
import io

Shared_Params()

doc = revit.doc

# Get selected views
uidoc = __revit__.ActiveUIDocument
selected_ids = uidoc.Selection.GetElementIds()
selected_views = []
for element_id in selected_ids:
    element = doc.GetElement(element_id)
    if isinstance(element, DB.View) and element.ViewType in [
        DB.ViewType.FloorPlan, DB.ViewType.CeilingPlan, DB.ViewType.ThreeD,
        DB.ViewType.Section, DB.ViewType.Elevation, DB.ViewType.Detail
    ] and not element.IsTemplate:
        selected_views.append(element)

# If no valid views are selected, use active view
if not selected_views:
    active_view = doc.ActiveView
    if not active_view or active_view.ViewType not in [
        DB.ViewType.FloorPlan, DB.ViewType.CeilingPlan, DB.ViewType.ThreeD,
        DB.ViewType.Section, DB.ViewType.Elevation, DB.ViewType.Detail
    ] or active_view.IsTemplate:
        TaskDialog.Show("Error", "No valid views selected, and the active view is not valid for export. Please select graphical views or activate one.")
        sys.exit()
    selected_views = [active_view]

# File save dialog for NWC export
folder_name = "C:\\Temp"
filepath = os.path.join(folder_name, "Ribbon_NWC-Export.txt")

if not os.path.exists(folder_name):
    os.makedirs(folder_name)

default_desktop_path = os.path.expandvars("%USERPROFILE%\\Desktop")

if os.path.exists(filepath):
    with open(filepath, 'r') as f:
        last_save_path = f.read().strip()
    if not os.path.exists(last_save_path):
        last_save_path = default_desktop_path
else:
    last_save_path = default_desktop_path

folder_path = None
if len(selected_views) == 1:
    save_dialog = SaveFileDialog()
    save_dialog.Title = "Save NWC File"
    save_dialog.Filter = "Navisworks Files (*.nwc)|*.nwc"
    save_dialog.DefaultExt = "nwc"
    save_dialog.InitialDirectory = last_save_path
    save_dialog.FileName = selected_views[0].Name

    if save_dialog.ShowDialog() != DialogResult.OK:
        TaskDialog.Show("Error", "Export cancelled by user. Please select a valid file path.")
        sys.exit()

    full_file_path = save_dialog.FileName
    folder_path = os.path.dirname(full_file_path)
    view_file_mapping = [(selected_views[0], os.path.basename(full_file_path))]
else:
    folder_dialog = FolderBrowserDialog()
    folder_dialog.Description = "Select Folder to Save NWC Files"
    folder_dialog.SelectedPath = last_save_path
    folder_dialog.ShowNewFolderButton = True

    if folder_dialog.ShowDialog() != DialogResult.OK:
        TaskDialog.Show("Error", "Export cancelled by user. Please select a valid folder path.")
        sys.exit()

    folder_path = folder_dialog.SelectedPath
    view_file_mapping = [(view, view.Name + ".nwc") for view in selected_views]

# Save the folder path
with open(filepath, 'w') as f:
    f.write(folder_path)


# ============================================================
# CONSTANTS AND SMALL HELPERS
# ============================================================

SHARED_PARAM_NAME = "FP_Material"
INSULATION_NAMES = ['insulation_material', 'fp_insulation', 'insulation', 'mp insulation']
SKIPPED_LOG = os.path.join(folder_name, "Ribbon_NWC-Export_skipped.txt")
OPTIONS_FILE = r"C:\Temp\Ribbon_NavisworksExportOptions.txt"


def get_id_value(eid):
    try:
        return eid.Value          # Revit 2024+
    except Exception:
        return eid.IntegerValue   # older


def u(value):
    try:
        return unicode(value)
    except Exception:
        return repr(value)


def color_equal(a, b):
    try:
        return a.IsValid and a.Red == b.Red and a.Green == b.Green and a.Blue == b.Blue
    except Exception:
        return False


def find_param_guid(name):
    """Shared parameter GUID, so parts can be read with get_Parameter(guid)
    instead of a slow name lookup on every part."""
    try:
        for sp in FilteredElementCollector(doc).OfClass(SharedParameterElement):
            if sp.Name == name:
                return sp.GuidValue
    except Exception:
        pass
    return None


FP_GUID = find_param_guid(SHARED_PARAM_NAME)


def get_fp_param(element):
    if FP_GUID is not None:
        p = element.get_Parameter(FP_GUID)
        if p is not None:
            return p
    return element.LookupParameter(SHARED_PARAM_NAME)


_workset_cache = {}


def workset_label(element):
    try:
        wid = element.WorksetId
        key = wid.IntegerValue
        if key not in _workset_cache:
            ws = doc.GetWorksetTable().GetWorkset(wid)
            if ws.Owner:
                _workset_cache[key] = u"{0} (owner: {1})".format(u(ws.Name), u(ws.Owner))
            else:
                _workset_cache[key] = u(ws.Name)
        return _workset_cache[key]
    except Exception:
        return u"unknown workset"


def load_options():
    defaults = {
        "ExportScope": "View",
        "Coordinates": "Shared",
        "FindMissingMaterials": True,
        "DivideFileIntoLevels": False,
        "ConvertElementProperties": True,
        "ExportUrls": False,
        "ConvertLinkedCADFormats": False,
        "ExportLinks": False,
        "SuccessMessage": True
    }
    note = None
    if os.path.exists(OPTIONS_FILE):
        try:
            with open(OPTIONS_FILE, 'r') as f:
                defaults.update(json.load(f))
        except Exception as ex:
            note = u"Export options file could not be read, defaults used: {0}".format(u(ex))
    return defaults, note


# ============================================================
# PLANNING (READ ONLY)
# ============================================================

def new_stats():
    return {
        "filters_used": 0,
        "filters_skipped": [],
        "parts_matched": 0,
        "already_ok": 0,
        "assigned": 0,
        "locked": [],
        "failed": [],
        "missing_param": 0,
        "materials_created": 0,
        "materials_updated": 0,
        "material_problems": [],
        "notes": []
    }


def plan_view(view, stats):
    """Read the view's filters in priority order.
    Returns (filter_colors, filter_order, assign).
    assign maps part id value -> (part, filter name). First filter wins."""
    filter_colors = {}
    filter_order = []
    assign = {}

    for filter_id in view.GetOrderedFilters():
        filter_element = doc.GetElement(filter_id)
        if filter_element is None:
            continue
        name = filter_element.Name
        if name.lower() in INSULATION_NAMES:
            continue
        if not view.GetIsFilterEnabled(filter_id):
            stats["filters_skipped"].append((name, "disabled"))
            continue
        if not view.GetFilterVisibility(filter_id):
            stats["filters_skipped"].append((name, "hidden"))
            continue

        overrides = view.GetFilterOverrides(filter_id)
        color = overrides.SurfaceForegroundPatternColor
        if not color.IsValid:
            color = overrides.ProjectionLineColor
        if not color.IsValid:
            stats["filters_skipped"].append((name, "no color override"))
            continue

        rules = filter_element.GetElementFilter()
        if rules is None:
            stats["filters_skipped"].append((name, "no rules"))
            continue

        filter_colors[name] = color
        filter_order.append(name)
        stats["filters_used"] += 1

        parts = FilteredElementCollector(doc, view.Id).OfClass(FabricationPart).WherePasses(rules).ToElements()
        for part in parts:
            key = get_id_value(part.Id)
            if key not in assign:
                assign[key] = (part, name)

    return filter_colors, filter_order, assign


def split_by_ownership(items):
    """items: list of (part, filter name). Returns (editable, locked).
    Checks and checks out only the parts that need a change. Never raises."""
    if not doc.IsWorkshared:
        return list(items), []

    editable = []
    locked = []
    needs_checkout = []

    for item in items:
        try:
            status = WorksharingUtils.GetCheckoutStatus(doc, item[0].Id)
        except Exception:
            editable.append(item)   # cannot tell, let the write decide
            continue
        if status == CheckoutStatus.OwnedByCurrentUser:
            editable.append(item)
        elif status == CheckoutStatus.OwnedByOtherUser:
            locked.append(item)
        else:
            needs_checkout.append(item)

    if needs_checkout:
        got = None
        try:
            ids = List[ElementId]([i[0].Id for i in needs_checkout])
            # [CONFIRM] CheckoutElements returns the ids actually checked out
            got = set(get_id_value(x) for x in WorksharingUtils.CheckoutElements(doc, ids))
        except Exception:
            got = None
        for item in needs_checkout:
            if got is None or get_id_value(item[0].Id) in got:
                editable.append(item)   # checkout call failed: let the write decide
            else:
                locked.append(item)

    return editable, locked


# ============================================================
# MATERIALS (call inside a transaction)
# ============================================================

def ensure_material(name, color, materials, stats):
    """Create or update the material. Returns its ElementId or None.
    A failed color update still returns the existing id (old color)."""
    is_insulation = name.lower() in INSULATION_NAMES
    mat = materials.get(name)

    if mat is not None:
        needs_update = (not color_equal(mat.Color, color)) or (is_insulation and mat.Transparency != 50)
        if needs_update:
            try:
                mat.Color = color
                if is_insulation:
                    mat.Transparency = 50
                stats["materials_updated"] += 1
            except Exception as ex:
                stats["material_problems"].append(u"{0}: color not updated ({1})".format(u(name), u(ex)))
        return mat.Id

    try:
        new_id = Material.Create(doc, name)
        mat = doc.GetElement(new_id)
        mat.Color = color
        if is_insulation:
            mat.Transparency = 50
        mat.SurfaceForegroundPatternId = DB.ElementId.InvalidElementId
        mat.SurfaceBackgroundPatternId = DB.ElementId.InvalidElementId
        materials[name] = mat
        stats["materials_created"] += 1
        return new_id
    except Exception as ex:
        stats["material_problems"].append(u"{0}: not created ({1})".format(u(name), u(ex)))
        return None


# ============================================================
# COLOR ONE VIEW
# ============================================================

def color_view(view, stats):
    filter_colors, filter_order, assign = plan_view(view, stats)

    if not filter_order:
        stats["notes"].append("No enabled, visible filters with a color override were found.")

    materials = dict((m.Name, m) for m in FilteredElementCollector(doc).OfClass(Material))

    # Work out which parts actually need a write (read only).
    to_change = []
    for key, pair in assign.items():
        part, filter_name = pair
        stats["parts_matched"] += 1
        param = get_fp_param(part)
        if param is None:
            stats["missing_param"] += 1
            continue
        try:
            current = get_id_value(param.AsElementId())
        except Exception:
            current = None
        mat = materials.get(filter_name)
        if mat is not None and current == get_id_value(mat.Id):
            stats["already_ok"] += 1
            continue
        to_change.append((part, filter_name))

    if doc.IsReadOnly:
        stats["notes"].append("Document is read-only. Colors were not applied.")
        for part, filter_name in to_change:
            stats["failed"].append((get_id_value(part.Id), "document read-only"))
        return

    editable, locked = split_by_ownership(to_change)
    for part, filter_name in locked:
        stats["locked"].append((get_id_value(part.Id), workset_label(part)))

    t = Transaction(doc, "NWC Colors: " + view.Name)
    try:
        t.Start()

        material_ids = {}
        for filter_name in filter_order:
            mid = ensure_material(filter_name, filter_colors[filter_name], materials, stats)
            if mid is not None:
                material_ids[filter_name] = mid

        for part, filter_name in editable:
            pid = get_id_value(part.Id)
            mid = material_ids.get(filter_name)
            if mid is None:
                stats["failed"].append((pid, "no material for filter " + u(filter_name)))
                continue
            try:
                param = get_fp_param(part)
                if param is None or param.IsReadOnly:
                    stats["failed"].append((pid, "parameter missing or read-only"))
                    continue
                param.Set(mid)
                stats["assigned"] += 1
            except Exception as ex:
                stats["failed"].append((pid, u(ex)))

        # Insulation category materials (same behavior as before)
        try:
            ins_id = ensure_material("Insulation_Material", DB.Color(128, 128, 128), materials, stats)
            if ins_id is not None:
                cats = doc.Settings.Categories
                for bic in (BuiltInCategory.OST_FabricationPipeworkInsulation,
                            BuiltInCategory.OST_FabricationDuctworkInsulation):
                    try:
                        cat = cats.get_Item(bic)
                        if cat is not None:
                            cur = cat.Material
                            if cur is None or get_id_value(cur.Id) != get_id_value(ins_id):
                                cat.Material = doc.GetElement(ins_id)
                    except Exception as ex:
                        stats["material_problems"].append(u"Insulation category material not set ({0})".format(u(ex)))
        except Exception as ex:
            stats["material_problems"].append(u"Insulation material step failed ({0})".format(u(ex)))

        t.Commit()
    except Exception as ex:
        stats["notes"].append(u"Color transaction failed and was rolled back: {0}".format(u(ex)))
        try:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
        except Exception:
            pass
        # Nothing was applied, so report the planned parts as not colored.
        stats["assigned"] = 0
        stats["failed"].append((0, "transaction rolled back, no colors applied in this view"))


# ============================================================
# MAIN LOOP: COLOR, THEN ALWAYS EXPORT
# ============================================================

export_defaults, options_note = load_options()
options = export_defaults
coordinates_map = {"Shared": DB.NavisworksCoordinates.Shared, "Project Internal": DB.NavisworksCoordinates.Internal}

results = []

for view, file_name in view_file_mapping:
    stats = new_stats()

    try:
        color_view(view, stats)
    except Exception as ex:
        stats["notes"].append(u"Color step failed: {0}".format(u(ex)))

    export_ok = False
    export_error = None
    try:
        export_options = NavisworksExportOptions()
        export_options.ExportScope = getattr(DB.NavisworksExportScope, options["ExportScope"])
        export_options.ViewId = view.Id
        export_options.Coordinates = coordinates_map.get(options["Coordinates"], DB.NavisworksCoordinates.Shared)
        export_options.FindMissingMaterials = options["FindMissingMaterials"]
        export_options.DivideFileIntoLevels = options["DivideFileIntoLevels"]
        export_options.ConvertElementProperties = options["ConvertElementProperties"]
        export_options.ExportUrls = options["ExportUrls"]
        export_options.ConvertLinkedCADFormats = options["ConvertLinkedCADFormats"]
        export_options.ExportLinks = options["ExportLinks"]

        file_name_no_ext = os.path.splitext(file_name)[0]
        doc.Export(folder_path, file_name_no_ext, export_options)
        export_ok = True
    except Exception as ex:
        export_error = u(ex)

    results.append((view, file_name, stats, export_ok, export_error))


# ============================================================
# SUMMARY AND LOG
# ============================================================

def summarize():
    lines = []
    has_issue = False
    log_lines = []

    if options_note:
        lines.append(options_note)
        has_issue = True

    for view, file_name, stats, export_ok, export_error in results:
        lines.append(u"VIEW: {0}".format(u(view.Name)))
        if export_ok:
            lines.append(u"  Exported: {0}".format(u(os.path.join(folder_path, file_name))))
        else:
            has_issue = True
            lines.append(u"  EXPORT FAILED: {0}".format(export_error))

        lines.append(u"  Colors: {0} assigned, {1} already set, {2} locked, {3} failed, {4} missing {5}".format(
            stats["assigned"], stats["already_ok"], len(stats["locked"]),
            len(stats["failed"]), stats["missing_param"], SHARED_PARAM_NAME))

        if stats["locked"] or stats["failed"] or stats["missing_param"] or stats["material_problems"] or stats["notes"]:
            has_issue = True

        if stats["locked"]:
            by_ws = {}
            for pid, label in stats["locked"]:
                by_ws[label] = by_ws.get(label, 0) + 1
            for label in sorted(by_ws.keys(), key=lambda k: -by_ws[k])[:5]:
                lines.append(u"  Locked in {0}: {1} parts".format(label, by_ws[label]))
        for note in stats["notes"]:
            lines.append(u"  " + u(note))
        for prob in stats["material_problems"][:5]:
            lines.append(u"  Material: " + prob)
        if stats["filters_skipped"]:
            names = u", ".join(u"{0} ({1})".format(u(n), r) for n, r in stats["filters_skipped"][:8])
            lines.append(u"  Filters skipped: " + names)

        for pid, label in stats["locked"]:
            log_lines.append(u"{0}\t{1}\tLOCKED\t{2}".format(u(view.Name), pid, label))
        for pid, reason in stats["failed"]:
            log_lines.append(u"{0}\t{1}\tFAILED\t{2}".format(u(view.Name), pid, u(reason)))

    log_text = None
    if log_lines:
        try:
            with io.open(SKIPPED_LOG, "w", encoding="utf-8") as stream:
                stream.write(u"View\tElementId\tStatus\tDetail\n")
                stream.write(u"\n".join(log_lines))
            log_text = SKIPPED_LOG
        except Exception:
            log_text = None
    if log_text:
        lines.append(u"Full list of locked and failed parts: " + u(log_text))

    return u"\n".join(lines), has_issue


summary_text, has_issue = summarize()
if has_issue or options.get("SuccessMessage", True):
    TaskDialog.Show("NWC Export", summary_text)