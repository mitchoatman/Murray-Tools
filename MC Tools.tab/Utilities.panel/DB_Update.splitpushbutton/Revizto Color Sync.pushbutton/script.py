# -*- coding: utf-8 -*-
"""
Revizto Color Sync
Version 1.0.2

Target environment:
Revit 2022-2026
pyRevit 7.0
IronPython 2.7

Run from the dedicated 3D Revizto export view.

Synchronizes filter projection line colors
to solid-fill surface foreground colors for
the filters the user selects.

Protects shared view templates. If the active
view's template controls filters and is not
dedicated to this view, a native view template
is created from the active view and assigned
to it. The original template is not modified.

All modifications occur inside a single
transaction. Any failed verification rolls
the transaction back and the rollback is
verified and reported.

Does not modify fabrication parts or
individual model element parameters.
"""

# Keep the IronPython engine alive for the modeless WPF timer callback.
__persistentengine__ = True

from pyrevit import revit, DB, forms

from System.Collections.Generic import List

import traceback
import os
import tempfile
import io
import datetime
import re


# ============================================================
# CONFIGURATION
# ============================================================

VERSION = "1.0.2"
TITLE = "Revizto Color Sync"

TEMPLATE_SUFFIX = "_Revizto Export"

doc = revit.doc
uidoc = revit.uidoc


FILTER_PARAMETER = DB.ElementId(
    DB.BuiltInParameter.VIS_GRAPHICS_FILTERS
)

# Known FloorPlan-to-ThreeD template parameter
# differences (built-in parameter ids).
# Only used when a FloorPlan source template
# is converted to a ThreeD template.

KNOWN_PLAN_ONLY_IDS = set([

    -1133900,  # System Color Schemes
    -1005183,  # Color Scheme Location
    -1005181,  # Depth Clipping
    -1005177,  # Underlay Orientation
    -1005168,  # Plan Orientation
    -1005162,  # View Range
    -1005161,  # Display Model
    -1005148   # Color Scheme

])


# ============================================================
# GENERAL HELPERS
# ============================================================

def log_error(details):
    try:
        path = os.path.join(tempfile.gettempdir(), "Revizto_Color_Sync_errors.log")
        with io.open(path, "a", encoding="utf-8") as stream:
            stream.write(u"\n{0} | v{1}\n{2}\n".format(datetime.datetime.now(), VERSION, details))
        return u"Error log: {0}".format(path)
    except Exception:
        return u"Unable to write local error log."


def notify(message):
    """Show an in-process WPF notification; no external process or script."""
    window = None
    timer = None
    try:
        import clr
        clr.AddReference("PresentationFramework")
        clr.AddReference("PresentationCore")
        clr.AddReference("WindowsBase")
        from System import TimeSpan
        from System.Windows import (Window, WindowStyle, ResizeMode,
                                    WindowStartupLocation, Thickness,
                                    TextWrapping, SystemParameters)
        from System.Windows.Controls import StackPanel, TextBlock
        from System.Windows.Media import Brushes
        from System.Windows.Interop import WindowInteropHelper
        from System.Windows.Threading import DispatcherTimer

        window = Window()
        window.Title = TITLE
        window.Width = 350
        window.Height = 115
        window.WindowStyle = getattr(WindowStyle, "None")
        window.ResizeMode = ResizeMode.NoResize
        window.ShowInTaskbar = False
        window.ShowActivated = False
        window.Topmost = False
        window.Background = Brushes.WhiteSmoke
        window.WindowStartupLocation = WindowStartupLocation.Manual
        WindowInteropHelper(window).Owner = uidoc.Application.MainWindowHandle

        panel = StackPanel()
        panel.Margin = Thickness(16, 12, 16, 10)
        heading = TextBlock()
        heading.Text = TITLE
        heading.FontSize = 16
        heading.Foreground = Brushes.DarkGreen
        heading.Margin = Thickness(0, 0, 0, 8)
        body = TextBlock()
        body.Text = message
        body.FontSize = 13
        body.Foreground = Brushes.Black
        body.TextWrapping = TextWrapping.Wrap
        panel.Children.Add(heading)
        panel.Children.Add(body)
        window.Content = panel

        area = SystemParameters.WorkArea
        window.Left = area.Right - window.Width - 16
        window.Top = area.Bottom - window.Height - 16

        timer = DispatcherTimer()
        timer.Interval = TimeSpan.FromSeconds(5)

        def dismiss(sender, args):
            timer.Stop()
            window.Close()

        def cleanup(sender, args):
            timer.Stop()
            timer.Tick -= dismiss
            window.Closed -= cleanup

        timer.Tick += dismiss
        window.Closed += cleanup
        window.Show()
        timer.Start()
    except Exception:
        # A notification failure is not a transaction failure.
        log_error(traceback.format_exc())
        try:
            if timer is not None:
                timer.Stop()
            if window is not None:
                window.Close()
        except Exception:
            pass
        try:
            forms.alert(message, title=TITLE, warn_icon=False)
        except Exception:
            log_error(traceback.format_exc())


def id_value(element_id):

    try:
        return int(element_id.Value)

    except AttributeError:
        return int(element_id.IntegerValue)


def valid_id(element_id):

    return (

        element_id is not None

        and

        element_id != DB.ElementId.InvalidElementId

    )


def safe_text(value):

    if value is None:
        return ""

    return (

        unicode(value)

        .replace("&", "&amp;")

        .replace("<", "&lt;")

        .replace(">", "&gt;")

    )


def require(condition, message):

    if not condition:
        raise Exception(message)


def rgb(color):

    if color is None:
        return None

    if not color.IsValid:
        return None

    return (

        int(color.Red),

        int(color.Green),

        int(color.Blue)

    )


def rgb_text(color):

    if color is None:
        return "Not Assigned"

    return "{0}, {1}, {2}".format(

        color[0],

        color[1],

        color[2]

    )


def xyz_tuple(point):

    return (

        round(point.X, 9),

        round(point.Y, 9),

        round(point.Z, 9)

    )


# ============================================================
# VIEW COLLECTION
# ============================================================

def collect_views():

    return list(

        DB.FilteredElementCollector(doc)

        .OfClass(DB.View)

        .WhereElementIsNotElementType()

    )


def template_users(template_id, views):

    return [

        view

        for view in views

        if not view.IsTemplate

        and view.ViewTemplateId == template_id

    ]


def assignment_snapshot(views):

    return dict(

        (

            id_value(view.Id),

            id_value(view.ViewTemplateId)

        )

        for view in views

        if not view.IsTemplate

    )


# ============================================================
# TEMPLATE NAMING
# ============================================================

def is_revizto_template(name):

    return re.search(

        r"[-_]Revizto Export(?: \(\d+\))?$",

        name,

        re.IGNORECASE

    ) is not None


def normalize_template_name(name):

    base = re.sub(

        r"[-_]Revizto Export(?: \(\d+\))?$",

        "",

        name,

        flags=re.IGNORECASE

    )

    return base + TEMPLATE_SUFFIX


def unique_template_name(source_name, views):

    existing_names = set(

        view.Name.lower()

        for view in views

    )

    base = normalize_template_name(
        source_name
    )

    name = base

    counter = 2

    while name.lower() in existing_names:

        name = "{0} ({1})".format(

            base,

            counter

        )

        counter += 1

    return name


# ============================================================
# TEMPLATE PARAMETER CONTROLS
# ============================================================

def template_state(view):

    available = dict(

        (id_value(x), x)

        for x in view.GetTemplateParameterIds()

    )

    uncontrolled = set(

        id_value(x)

        for x in view.GetNonControlledTemplateParameterIds()

    )

    available_ids = set(
        available.keys()
    )

    return {

        "available": available,

        "available_ids": available_ids,

        "raw_uncontrolled": uncontrolled,

        "uncontrolled": (

            uncontrolled & available_ids

        ),

        "controlled": (

            available_ids - uncontrolled

        )

    }


def template_controls_filters(template):

    state = template_state(
        template
    )

    return (

        id_value(FILTER_PARAMETER)

        in state["controlled"]

    )


# ============================================================
# SOLID FILL PATTERN
# ============================================================

def find_solid_fill():

    collector = (

        DB.FilteredElementCollector(doc)

        .OfClass(DB.FillPatternElement)

    )

    for element in collector:

        pattern = element.GetFillPattern()

        if (

            pattern.IsSolidFill

            and

            pattern.Target == DB.FillPatternTarget.Drafting

        ):

            return element.Id

    raise Exception(

        "No drafting solid fill pattern was found."

    )


# ============================================================
# GRAPHIC OVERRIDE SNAPSHOT
# ============================================================

def override_snapshot(ogs):

    return {

        "projection_color":

            rgb(ogs.ProjectionLineColor),

        "projection_pattern":

            id_value(ogs.ProjectionLinePatternId),

        "projection_weight":

            ogs.ProjectionLineWeight,

        "surface_foreground_color":

            rgb(ogs.SurfaceForegroundPatternColor),

        "surface_foreground_pattern":

            id_value(ogs.SurfaceForegroundPatternId),

        "surface_foreground_visible":

            ogs.IsSurfaceForegroundPatternVisible,

        "surface_background_color":

            rgb(ogs.SurfaceBackgroundPatternColor),

        "surface_background_pattern":

            id_value(ogs.SurfaceBackgroundPatternId),

        "surface_background_visible":

            ogs.IsSurfaceBackgroundPatternVisible,

        "cut_line_color":

            rgb(ogs.CutLineColor),

        "cut_line_pattern":

            id_value(ogs.CutLinePatternId),

        "cut_line_weight":

            ogs.CutLineWeight,

        "cut_foreground_color":

            rgb(ogs.CutForegroundPatternColor),

        "cut_foreground_pattern":

            id_value(ogs.CutForegroundPatternId),

        "cut_foreground_visible":

            ogs.IsCutForegroundPatternVisible,

        "cut_background_color":

            rgb(ogs.CutBackgroundPatternColor),

        "cut_background_pattern":

            id_value(ogs.CutBackgroundPatternId),

        "cut_background_visible":

            ogs.IsCutBackgroundPatternVisible,

        "transparency":

            ogs.Transparency,

        "halftone":

            ogs.Halftone,

        "detail_level":

            str(ogs.DetailLevel)

    }


# ============================================================
# FILTER SNAPSHOT
# ============================================================

def filter_snapshot(view):

    result = []

    for filter_id in view.GetOrderedFilters():

        result.append({

            "id": id_value(filter_id),

            "enabled":

                view.GetIsFilterEnabled(filter_id),

            "visible":

                view.GetFilterVisibility(filter_id),

            "overrides":

                override_snapshot(

                    view.GetFilterOverrides(filter_id)

                )

        })

    return result


# ============================================================
# VIEW PARAMETER SNAPSHOT
# ============================================================

def parameter_value(parameter):

    if not parameter.HasValue:
        return ("NoValue", None)

    storage = parameter.StorageType

    if storage == DB.StorageType.String:

        return (

            "String",

            parameter.AsString()

        )

    if storage == DB.StorageType.Integer:

        return (

            "Integer",

            parameter.AsInteger()

        )

    if storage == DB.StorageType.Double:

        return (

            "Double",

            round(parameter.AsDouble(), 10)

        )

    if storage == DB.StorageType.ElementId:

        return (

            "ElementId",

            id_value(parameter.AsElementId())

        )

    return ("Unsupported", None)


def view_parameter_snapshot(view, parameter_ids):

    result = {}

    for parameter in view.Parameters:

        key = id_value(parameter.Id)

        if key not in parameter_ids:
            continue

        result[key] = parameter_value(
            parameter
        )

    return result


# ============================================================
# CATEGORY VISIBILITY SNAPSHOT
# ============================================================

def category_snapshot(view):

    result = {}

    skipped = []

    def inspect_category(category):

        category_id = category.Id

        key = id_value(category_id)

        try:

            if view.CanCategoryBeHidden(category_id):

                hidden = view.GetCategoryHidden(
                    category_id
                )

            else:

                hidden = "NotHideable"

            overrides = view.GetCategoryOverrides(
                category_id
            )

            result[key] = (

                hidden,

                override_snapshot(overrides)

            )

        except Exception:

            skipped.append(key)

        for subcategory in category.SubCategories:

            inspect_category(subcategory)

    for category in doc.Settings.Categories:

        inspect_category(category)

    return {

        "values": result,

        "skipped": sorted(set(skipped))

    }


# ============================================================
# WORKSET VISIBILITY SNAPSHOT
# ============================================================

def workset_snapshot(view):

    result = {}

    if not doc.IsWorkshared:

        return result

    worksets = (

        DB.FilteredWorksetCollector(doc)

        .OfKind(DB.WorksetKind.UserWorkset)

    )

    for workset in worksets:

        result[id_value(workset.Id)] = str(

            view.GetWorksetVisibility(workset.Id)

        )

    return result


# ============================================================
# REVIT LINK GRAPHICS SNAPSHOT
# ============================================================

def link_snapshot(view, links):

    result = {}

    skipped = []

    for link in links:

        key = id_value(link.Id)

        try:

            settings = view.GetLinkOverrides(
                link.Id
            )

            if settings is None:

                result[key] = None

                continue

            values = {

                "VisibilityType":

                    str(settings.LinkVisibilityType),

                "LinkedViewId":

                    id_value(settings.LinkedViewId)

            }

            result[key] = values

        except Exception:

            skipped.append(key)

    return {

        "values": result,

        "skipped": sorted(set(skipped))

    }


# ============================================================
# 3D VIEW GEOMETRY SETTINGS
# ============================================================

def section_box_snapshot(view):

    if not isinstance(view, DB.View3D):
        return None

    box = view.GetSectionBox()

    transform = box.Transform

    return {

        "active":

            view.IsSectionBoxActive,

        "min":

            xyz_tuple(box.Min),

        "max":

            xyz_tuple(box.Max),

        "origin":

            xyz_tuple(transform.Origin),

        "basis_x":

            xyz_tuple(transform.BasisX),

        "basis_y":

            xyz_tuple(transform.BasisY),

        "basis_z":

            xyz_tuple(transform.BasisZ)

    }


def orientation_snapshot(view):

    orientation = view.GetOrientation()

    return {

        "eye":

            xyz_tuple(orientation.EyePosition),

        "up":

            xyz_tuple(orientation.UpDirection),

        "forward":

            xyz_tuple(orientation.ForwardDirection)

    }


# ============================================================
# ACTIVE VIEW SAFETY SNAPSHOT
# ============================================================

def active_view_snapshot(
    view,
    parameter_ids,
    links
):

    return {

        "view_id":

            id_value(view.Id),

        "view_name":

            view.Name,

        "view_type":

            str(view.ViewType),

        "detail_level":

            str(view.DetailLevel),

        "display_style":

            str(view.DisplayStyle),

        "discipline":

            str(view.Discipline),

        "scale":

            view.Scale,

        "parts_visibility":

            str(view.PartsVisibility),

        "section_box":

            section_box_snapshot(view),

        "orientation":

            orientation_snapshot(view),

        "parameters":

            view_parameter_snapshot(

                view,

                parameter_ids

            ),

        "categories":

            category_snapshot(view),

        "worksets":

            workset_snapshot(view),

        "links":

            link_snapshot(view, links),

        "filters":

            filter_snapshot(view)

    }


def compare_view_snapshots(
    before,
    after,
    ignore_filters=False
):

    differences = []

    for key in sorted(before.keys()):

        if ignore_filters and key == "filters":

            continue

        if before[key] != after[key]:

            differences.append(key)

    return differences


# ============================================================
# FILTER SELECTION ITEM
# ============================================================

class FilterItem(forms.TemplateListItem):

    @property

    def name(self):

        item = self.item

        return "{0} | RGB: {1}".format(

            item["name"],

            rgb_text(item["projection_color"])

        )


# ============================================================
# FILTER ANALYSIS
# ============================================================

def analyze_filters(target, solid_fill_id):

    eligible = []

    synchronized = []

    skipped = []

    for filter_id in target.GetOrderedFilters():

        element = doc.GetElement(filter_id)

        name = (

            element.Name

            if element is not None

            else str(id_value(filter_id))

        )

        ogs = target.GetFilterOverrides(
            filter_id
        )

        projection = rgb(
            ogs.ProjectionLineColor
        )

        item = {

            "id": filter_id,

            "name": name,

            "projection_color": projection

        }

        if not target.GetIsFilterEnabled(filter_id):

            skipped.append([

                name,

                "Filter disabled"

            ])

            continue

        if not target.GetFilterVisibility(filter_id):

            skipped.append([

                name,

                "Filter hidden"

            ])

            continue

        if projection is None:

            skipped.append([

                name,

                "No projection line color"

            ])

            continue

        already_synced = (

            ogs.SurfaceForegroundPatternId

            == solid_fill_id

            and

            rgb(ogs.SurfaceForegroundPatternColor)

            == projection

            and

            ogs.IsSurfaceForegroundPatternVisible

        )

        if already_synced:

            synchronized.append(item)

        else:

            eligible.append(item)

    return eligible, synchronized, skipped


# ============================================================
# CREATE NATIVE DEDICATED TEMPLATE
# ============================================================

def create_dedicated_template(
    active_view,
    source,
    new_name
):


    original_state = template_state(
        source
    )

    original_filters = filter_snapshot(
        source
    )

    require(

        active_view.IsViewValidForTemplateCreation(),

        "Active view cannot create a view template."

    )

    new_template = active_view.CreateViewTemplate()

    require(

        new_template is not None

        and isinstance(new_template, DB.View)

        and new_template.IsTemplate,

        "CreateViewTemplate returned an invalid template."

    )

    new_template.Name = new_name

    doc.Regenerate()



    require(

        active_view.IsValidViewTemplate(new_template.Id),

        "New template is not valid for the active view."

    )

    new_state = template_state(
        new_template
    )

    source_ids = original_state[
        "available_ids"
    ]

    new_ids = new_state[
        "available_ids"
    ]

    shared_ids = source_ids & new_ids

    missing_ids = source_ids - new_ids

    additional_ids = new_ids - source_ids

    missing_controlled = (

        missing_ids

        & original_state["controlled"]

    )

    # Same-type templates should not lose
    # controlled parameters.

    if source.ViewType == new_template.ViewType:

        require(

            not missing_controlled,

            "Same-type template lost controlled parameters."

        )

    else:

        # Only permit the specific FloorPlan to
        # ThreeD conversion with known differences.

        require(

            source.ViewType == DB.ViewType.FloorPlan

            and

            new_template.ViewType == DB.ViewType.ThreeD,

            "Unvalidated cross-type template conversion."

        )

        unexpected_missing = (

            missing_ids

            - KNOWN_PLAN_ONLY_IDS

        )

        require(

            not unexpected_missing,

            "Unexpected missing template parameters: {0}"

            .format(sorted(unexpected_missing))

        )


    # Native creation captures the active view
    # settings.
    #
    # Do not apply all source template settings
    # indiscriminately. That could overwrite
    # values that the original template did
    # not control.

    require(

        filter_snapshot(new_template)

        == original_filters,

        "Native template creation changed filter settings."

    )

    # Restore shared parameter controls.
    #
    # Make every additional parameter uncontrolled
    # to avoid introducing new template restrictions.

    desired_uncontrolled = (

        original_state["uncontrolled"]

        & shared_ids

    )

    desired_uncontrolled |= additional_ids

    noncontrolled_ids = List[DB.ElementId]()

    for key in sorted(desired_uncontrolled):

        noncontrolled_ids.Add(

            new_state["available"][key]

        )

    new_template.SetNonControlledTemplateParameterIds(

        noncontrolled_ids

    )

    doc.Regenerate()

    final_state = template_state(
        new_template
    )

    require(

        final_state["uncontrolled"]

        == desired_uncontrolled,

        "New template control configuration does not match."

    )

    for key in shared_ids:

        require(

            (

                key in original_state["controlled"]

            )

            ==

            (

                key in final_state["controlled"]

            ),

            "Shared parameter control mismatch: {0}"

            .format(key)

        )

    require(

        template_controls_filters(new_template),

        "New template does not control filters."

    )

    require(

        filter_snapshot(new_template)

        == original_filters,

        "Restoring parameter controls changed filters."

    )




    return new_template


# ============================================================
# EXPECTED FILTER SNAPSHOT
# ============================================================

def expected_filter_snapshot(
    target,
    selected,
    solid_fill_id
):

    expected = filter_snapshot(
        target
    )

    selected_ids = set(

        id_value(item["id"])

        for item in selected

    )

    for item in expected:

        if item["id"] not in selected_ids:

            continue

        overrides = item["overrides"]

        overrides["surface_foreground_color"] = (

            overrides["projection_color"]

        )

        overrides["surface_foreground_pattern"] = (

            id_value(solid_fill_id)

        )

        overrides["surface_foreground_visible"] = True

    return expected


# ============================================================
# SYNCHRONIZE FILTER COLORS
# ============================================================

def synchronize_filters(
    target,
    selected,
    solid_fill_id
):

    rows = []

    for item in selected:

        filter_id = item["id"]

        ogs = target.GetFilterOverrides(
            filter_id
        )

        color = ogs.ProjectionLineColor

        require(

            color.IsValid,

            "Projection color became invalid: {0}"

            .format(item["name"])

        )

        old_color = rgb(

            ogs.SurfaceForegroundPatternColor

        )

        ogs.SetSurfaceForegroundPatternId(
            solid_fill_id
        )

        ogs.SetSurfaceForegroundPatternColor(
            color
        )

        ogs.SetSurfaceForegroundPatternVisible(
            True
        )

        target.SetFilterOverrides(

            filter_id,

            ogs

        )

        rows.append([

            safe_text(item["name"]),

            rgb_text(old_color),

            rgb_text(rgb(color)),

            "Synchronized"

        ])

    return rows


# ============================================================
# VERIFY OTHER VIEW ASSIGNMENTS
# ============================================================

def verify_assignments(
    original,
    active_view_id,
    expected_template_id
):

    current = assignment_snapshot(
        collect_views()
    )

    expected = dict(original)

    expected[active_view_id] = expected_template_id

    require(

        current == expected,

        "Unexpected view template assignment change."

    )


# ============================================================
# MAIN
# ============================================================

def main():


    if doc is None or uidoc is None:

        forms.alert(

            "No active Revit document.",

            title=TITLE

        )

        return

    if doc.IsReadOnly:

        forms.alert(

            "The document is read-only.",

            title=TITLE

        )

        return

    active_view = doc.ActiveView

    if (

        not isinstance(active_view, DB.View3D)

        or active_view.IsTemplate

    ):

        forms.alert(

            "Open the dedicated 3D Revizto export view.",

            title=TITLE

        )

        return





    views = collect_views()

    original_assignments = assignment_snapshot(
        views
    )

    original_template_id = active_view.ViewTemplateId

    source = None

    source_state = None

    source_filters = None

    users = []

    create_template = False

    new_name = None

    target = active_view

    if valid_id(original_template_id):

        source = doc.GetElement(
            original_template_id
        )

        require(

            source is not None

            and source.IsTemplate,

            "Unable to resolve assigned template."

        )

        source_state = template_state(source)

        source_filters = filter_snapshot(source)

        users = template_users(

            source.Id,

            views

        )

        if template_controls_filters(source):

            target = source

            exclusive_revizto = (

                is_revizto_template(source.Name)

                and

                len(users) == 1

                and

                users[0].Id == active_view.Id

            )

            if not exclusive_revizto:

                create_template = True

                new_name = unique_template_name(

                    source.Name,

                    views

                )

    solid_fill_id = find_solid_fill()

    eligible, synchronized, skipped = analyze_filters(

        target,

        solid_fill_id

    )



    if not eligible:
        notify("No filters require synchronization. Already synchronized: {0}. Skipped: {1}.".format(len(synchronized), len(skipped)))
        return

    # --------------------------------------------------------
    # SHARED TEMPLATE PROTECTION
    # --------------------------------------------------------

    if create_template:

        user_names = "\n".join(

            view.Name

            for view in users[:10]

        )

        if len(users) > 10:

            user_names += "\n... additional views"

        choice = forms.alert(

            "The active view uses a template that "

            "controls its filters.\n\n"

            "Current Template:\n{0}\n\n"

            "Assigned Views: {1}\n{2}\n\n"

            "Proposed Dedicated Template:\n{3}\n\n"

            "The original template and other views "

            "will not be modified."

            .format(

                source.Name,

                len(users),

                user_names,

                new_name

            ),

            title=TITLE,

            options=[

                "Create Dedicated Template",

                "Cancel"

            ]

        )

        if choice != "Create Dedicated Template":


            return

    # --------------------------------------------------------
    # FILTER SELECTION
    # --------------------------------------------------------

    items = [

        FilterItem(item, checked=True)

        for item in eligible

    ]

    selected = forms.SelectFromList.show(

        items,

        title="Select Filters to Synchronize",

        button_name="Synchronize",

        multiselect=True,

        width=850,

        height=650

    )

    if not selected:


        return

    selected = [

        item.item

        if isinstance(item, FilterItem)

        else item

        for item in selected

    ]

    destination = (

        new_name

        if create_template

        else target.Name

    )

    if create_template:
        confirmed = forms.alert(

            "REVIZTO COLOR SYNC\n\n"

            "Active View:\n{0}\n\n"

            "Destination:\n{1}\n\n"

            "Selected Filters: {2}\n\n"

            "Create Dedicated Template: {3}\n\n"

            "Only selected filter surface foreground "

            "colors, patterns and pattern visibility "

            "will be synchronized.\n\n"

            "Continue?"

            .format(

                active_view.Name,

                destination,

                len(selected),

                "Yes" if create_template else "No"

            ),

            title=TITLE,

            yes=True,

            no=True

        )

        if not confirmed:


            return

    # --------------------------------------------------------
    # PRE-TRANSACTION SAFETY SNAPSHOTS
    # --------------------------------------------------------

    parameter_ids = set(

        id_value(x)

        for x in active_view.GetTemplateParameterIds()

    )

    if source_state is not None:

        parameter_ids |= source_state[
            "available_ids"
        ]

    links = list(

        DB.FilteredElementCollector(doc)

        .OfClass(DB.RevitLinkInstance)

    )

    active_before = active_view_snapshot(

        active_view,

        parameter_ids,

        links

    )

    original_target_filters = filter_snapshot(
        target
    )

    expected_filters = expected_filter_snapshot(

        target,

        selected,

        solid_fill_id

    )

    original_view_id = id_value(active_view.Id)

    new_template_id = None

    changed_rows = []

    transaction = DB.Transaction(

        doc,

        "Revizto Color Sync"

    )

    transaction_status = None

    failure_message = None

    # --------------------------------------------------------
    # SINGLE ATOMIC TRANSACTION
    # --------------------------------------------------------

    try:

        require(

            transaction.Start()

            == DB.TransactionStatus.Started,

            "Unable to start transaction."

        )

        if create_template:

            target = create_dedicated_template(

                active_view,

                source,

                new_name

            )

            new_template_id = target.Id

            active_view.ViewTemplateId = target.Id

            doc.Regenerate()


            assigned_snapshot = active_view_snapshot(

                active_view,

                parameter_ids,

                links

            )

            differences = compare_view_snapshots(

                active_before,

                assigned_snapshot

            )

            require(

                not differences,

                "Assigning the new template changed "

                "active view settings: {0}"

                .format(", ".join(differences))

            )


        # Confirm the target still matches its
        # original filter configuration.

        require(

            filter_snapshot(target)

            == original_target_filters,

            "Target filter configuration changed unexpectedly."

        )

        # ----------------------------------------------------
        # COLOR SYNCHRONIZATION
        # ----------------------------------------------------

        changed_rows = synchronize_filters(

            target,

            selected,

            solid_fill_id

        )

        doc.Regenerate()

        # ----------------------------------------------------
        # FILTER VERIFICATION
        # ----------------------------------------------------

        require(

            filter_snapshot(target)

            == expected_filters,

            "Filter verification failed. Unexpected "

            "override changes were detected."

        )


        # ----------------------------------------------------
        # ORIGINAL TEMPLATE PROTECTION
        # ----------------------------------------------------

        if source is not None and target.Id != source.Id:

            require(

                filter_snapshot(source)

                == source_filters,

                "Original template filter overrides changed."

            )

            current_source_state = template_state(
                source
            )

            require(

                current_source_state["available_ids"]

                == source_state["available_ids"]

                and

                current_source_state["raw_uncontrolled"]

                == source_state["raw_uncontrolled"],

                "Original template controls changed."

            )


        # ----------------------------------------------------
        # FINAL ACTIVE VIEW VERIFICATION
        # ----------------------------------------------------

        active_after = active_view_snapshot(

            active_view,

            parameter_ids,

            links

        )

        differences = compare_view_snapshots(

            active_before,

            active_after,

            ignore_filters=True

        )

        require(

            not differences,

            "Unexpected active view setting changes: {0}"

            .format(", ".join(differences))

        )

        require(

            active_after["filters"]

            == expected_filters,

            "Active view filters do not match expected results."

        )

        expected_template_id = (

            id_value(target.Id)

            if create_template

            else id_value(original_template_id)

        )

        verify_assignments(

            original_assignments,

            original_view_id,

            expected_template_id

        )



        # ----------------------------------------------------
        # COMMIT
        # ----------------------------------------------------

        transaction_status = transaction.Commit()

        require(

            transaction_status

            == DB.TransactionStatus.Committed,

            "Transaction did not commit."

        )

    except Exception as ex:

        failure_message = str(ex)


        failure_trace = traceback.format_exc()

        if (

            transaction.GetStatus()

            == DB.TransactionStatus.Started

        ):

            transaction_status = transaction.RollBack()

        else:

            transaction_status = transaction.GetStatus()

    finally:

        transaction.Dispose()

    # --------------------------------------------------------
    # FAILURE REPORT
    # --------------------------------------------------------

    if failure_message is not None:


        temporary_removed = (

            new_template_id is None

            or doc.GetElement(new_template_id) is None

        )

        assignment_restored = (

            active_view.ViewTemplateId

            == original_template_id

        )

        assignments_restored = (

            assignment_snapshot(collect_views())

            == original_assignments

        )

        original_source_restored = True

        if source is not None:

            original_source_restored = (

                filter_snapshot(source)

                == source_filters

                and

                template_state(source)["raw_uncontrolled"]

                == source_state["raw_uncontrolled"]

            )

        restored_snapshot = active_view_snapshot(

            active_view,

            parameter_ids,

            links

        )

        active_restored = (

            restored_snapshot == active_before

        )

        rollback_passed = (

            transaction_status

            == DB.TransactionStatus.RolledBack

            and temporary_removed

            and assignment_restored

            and assignments_restored

            and original_source_restored

            and active_restored

        )


        details = u"\n".join([
            unicode(failure_trace),
            u"Transaction status: {0}".format(transaction_status),
            u"Temporary template removed: {0}".format(temporary_removed),
            u"Original assignment restored: {0}".format(assignment_restored),
            u"All assignments restored: {0}".format(assignments_restored),
            u"Original template restored: {0}".format(original_source_restored),
            u"Active view restored: {0}".format(active_restored),
            u"Rollback verification: {0}".format("PASS" if rollback_passed else "FAIL")
        ])
        log_result = log_error(details)
        forms.alert(
            u"Revizto Color Sync could not complete.\n\n{0}\n\nRollback verification: {1}\n\n{2}".format(
                failure_message, "PASS" if rollback_passed else "FAIL - inspect model before continuing", log_result),
            title=TITLE
        )

        return

    # --------------------------------------------------------
    # SUCCESS NOTIFICATION
    # --------------------------------------------------------
    count = len(changed_rows)
    message = "{0} filter{1} synchronized.".format(count, "" if count == 1 else "s")
    if create_template:
        message += " Dedicated export template created."
    notify(message)


# ============================================================
# EXECUTION
# ============================================================

try:
    main()
except Exception:
    details = traceback.format_exc()
    log_result = log_error(details)
    forms.alert(u"Revizto Color Sync encountered an error.\n\n{0}\n\n{1}\nVerify model state before retrying.".format(details, log_result), title=TITLE)
