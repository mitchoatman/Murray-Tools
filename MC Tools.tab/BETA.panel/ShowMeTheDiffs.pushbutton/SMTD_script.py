# -*- coding: UTF-8 -*-
# DRAFT. Items marked [CONFIRM] need a test in Revit before field use.
# Show Difs: pick two Fabrication parts and list only the compare fields that differ.
# Replacement for the AutoCAD Fabrication "showmethedifs" command.
# Written for Revit 2022 to 2027, IronPython 2.7. Read only: no model edits, no transactions.
import clr
import os, sys, json
import System
from System.Collections.Generic import List
from Autodesk.Revit.DB.Fabrication import FabricationPartCompareType
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from Autodesk.Revit.UI import TaskDialog
from Autodesk.Revit.Exceptions import OperationCanceledException

clr.AddReference('PresentationFramework')
clr.AddReference('PresentationCore')
clr.AddReference('WindowsBase')
from System.Windows import Window, Thickness, ResizeMode, HorizontalAlignment, GridLength, GridUnitType
from System.Windows.Controls import TextBox, Button, Grid, RowDefinition, StackPanel, ScrollBarVisibility, Orientation
from System.Windows.Media import FontFamily

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument

fabrication_categories = ["MEP Fabrication Hangers", "MEP Fabrication Pipework", "MEP Fabrication Ductwork"]

# Same file the FabRenumber tool writes, so "ignored" status matches what the renumber tool uses.
ignore_filepath = os.path.join(r"c:\Temp", 'Ribbon_FabRenumberOPS.json')


def read_ignore_names(path):
    if os.path.exists(path):
        try:
            with open(path, 'r') as f:
                data = json.load(f)
                if isinstance(data, list):
                    return [str(x) for x in data]
        except Exception:
            pass
    return []


class FabPartFilter(ISelectionFilter):
    def AllowElement(self, e):
        return e.Category is not None and e.Category.Name in fabrication_categories

    def AllowReference(self, ref, point):
        return True


def pick_part(prompt):
    ref = uidoc.Selection.PickObject(ObjectType.Element, FabPartFilter(), prompt)
    return doc.GetElement(ref.ElementId)


def get_id_text(el):
    try:
        return str(el.Id.Value)          # Revit 2024+
    except Exception:
        return str(el.Id.IntegerValue)   # older


# All compare fields from the API itself, so none are missed if the enum has more than the 28 in the renumber tool.
ALL_FIELDS = [f for f in System.Enum.GetValues(FabricationPartCompareType)]


def make_list(fields):
    lst = List[FabricationPartCompareType]()
    for f in fields:
        lst.Add(f)
    return lst


def same_ignoring(a, b, ignored_fields):
    """True/False from IsSameAs, or None if the API call fails."""
    try:
        return a.IsSameAs(b, make_list(ignored_fields))
    except Exception:
        return None


# Best-effort display values. [CONFIRM] property and parameter names per Revit version and Fabrication config.
ATTR_ALIASES = {
    'Service': ['ServiceName'],
    'Alias': ['Alias'],
    'Notes': ['Notes'],
    'Specification': ['Specification'],
    'InsulationSpecification': ['InsulationSpecification'],
    'Material': ['Material'],
    'Description': ['Description'],
    'Spool': ['SpoolName'],
}


def safe_text(v):
    try:
        if v is None:
            return ''
        return u"{}".format(v)
    except Exception:
        try:
            return str(v)
        except Exception:
            return '?'


def get_field_value(part, name):
    # 1) .NET property on FabricationPart
    for attr in ATTR_ALIASES.get(name, [name]):
        try:
            v = getattr(part, attr)
            if v is not None and not callable(v):
                return safe_text(v)
        except Exception:
            pass
    # 2) Revit parameter, exact names only
    for pname in ['Fabrication ' + name, name]:
        try:
            p = part.LookupParameter(pname)
            if p is not None:
                s = p.AsValueString()
                if s is None:
                    s = p.AsString()
                if s is not None:
                    return safe_text(s)
        except Exception:
            pass
    return '(value not readable, see Fabrication properties)'


def get_dimension_map(part):
    """Dimension name -> value in inches. [CONFIRM] GetDimensions / GetDimensionValue and internal unit of feet."""
    result = {}
    try:
        for dim in part.GetDimensions():
            try:
                val = part.GetDimensionValue(dim)
                result[safe_text(dim.Name)] = round(float(val) * 12.0, 4)
            except Exception:
                pass
    except Exception:
        pass
    return result


NOT_READABLE = '(value not readable'
# Revit parameters that always differ between two parts and say nothing about why IsSameAs fails.
PARAM_SKIP_EXACT = ['Item Number', 'STRATUS Item Number']
PARAM_SKIP_CONTAINS = ['Elevation', 'Offset', 'Start', 'End', 'Level']  # [CONFIRM] adjust to your parameters


def get_param_map(part):
    """Parameter name -> displayed value, for every readable parameter on the part."""
    result = {}
    try:
        for p in part.Parameters:
            try:
                name = safe_text(p.Definition.Name)
                if name in PARAM_SKIP_EXACT:
                    continue
                if any(s in name for s in PARAM_SKIP_CONTAINS):
                    continue
                val = p.AsValueString()
                if val is None:
                    val = p.AsString()
                if val is None:
                    continue
                result[name] = safe_text(val)
            except Exception:
                pass
    except Exception:
        pass
    return result


def build_report(a, b, ignore_names):
    lines = []
    sep = '-' * 78
    lines.append('SHOW DIFS: Part A id {}  vs  Part B id {}'.format(get_id_text(a), get_id_text(b)))
    lines.append('A: {} | {}'.format(a.Category.Name, safe_text(a.Name)))
    lines.append('B: {} | {}'.format(b.Category.Name, safe_text(b.Name)))
    lines.append(sep)

    counting = []
    ignored_diffs = []
    errors = []

    # Baseline: ignore every compare field. False means the parts differ in something that is not a
    # compare field (size, dimensions, geometry, connectors), and then testing one field at a time
    # would report every field as different. So the one-field test only runs when the baseline is True.
    baseline = same_ignoring(a, b, ALL_FIELDS)

    if baseline is True:
        for f in ALL_FIELDS:
            others = [x for x in ALL_FIELDS if x != f]
            r = same_ignoring(a, b, others)
            if r is None:
                errors.append(str(f))
            elif r is False:
                if str(f) in ignore_names:
                    ignored_diffs.append(f)
                else:
                    counting.append(f)
    else:
        # Fallback: compare the values that can be read and list only the ones that differ.
        for f in ALL_FIELDS:
            n = str(f)
            va = get_field_value(a, n)
            vb = get_field_value(b, n)
            if va.startswith(NOT_READABLE) or vb.startswith(NOT_READABLE):
                continue
            if va != vb:
                if n in ignore_names:
                    ignored_diffs.append(f)
                else:
                    counting.append(f)

    def field_block(title, fields):
        lines.append(title)
        for f in fields:
            n = str(f)
            lines.append('  {}'.format(n))
            lines.append('      A: {}'.format(get_field_value(a, n)))
            lines.append('      B: {}'.format(get_field_value(b, n)))
        lines.append('')

    found = False
    if counting:
        found = True
        field_block('DIFFERENT (counts, not in your Ignore Fields):', counting)
    if ignored_diffs:
        found = True
        field_block('DIFFERENT (in your Ignore Fields, no effect on numbering):', ignored_diffs)

    if baseline is False:
        found = True
        lines.append('DIFFERENT (outside the compare fields, cannot be ignored):')
        shown = 0
        if safe_text(a.Name) != safe_text(b.Name):
            lines.append('  Part name:  A = {}   B = {}'.format(safe_text(a.Name), safe_text(b.Name)))
            shown += 1
        da = get_dimension_map(a)
        db = get_dimension_map(b)
        for k in sorted(set(da.keys()) | set(db.keys())):
            if da.get(k) != db.get(k):
                lines.append('  Dimension {} (in):  A = {}   B = {}'.format(k, da.get(k), db.get(k)))
                shown += 1
        pa = get_param_map(a)
        pb = get_param_map(b)
        for k in sorted(set(pa.keys()) | set(pb.keys())):
            if pa.get(k) != pb.get(k):
                lines.append('  Parameter {}:  A = {}   B = {}'.format(k, pa.get(k), pb.get(k)))
                shown += 1
        if shown == 0:
            lines.append('  IsSameAs reports a difference but no part name, dimension or parameter differs.')
            lines.append('  Check connectors, size or geometry in Fabrication properties.')
        lines.append('')
    elif baseline is None:
        lines.append('Could not test the parts: IsSameAs raised an error.')
        lines.append('')

    if errors:
        lines.append('Fields that could not be tested: {}'.format(', '.join(errors)))
        lines.append('')

    if not found and not errors and baseline is not None:
        lines.append('No differences found.')
    return u'\r\n'.join(lines)


class ReportWindow(Window):
    def __init__(self, text):
        self.Title = 'Show Difs'
        self.Width = 760
        self.Height = 620
        self.MinWidth = 500
        self.MinHeight = 300
        self.ResizeMode = ResizeMode.CanResize
        self.WindowStartupLocation = System.Windows.WindowStartupLocation.CenterScreen

        grid = Grid()
        grid.Margin = Thickness(8)
        r0 = RowDefinition()
        r0.Height = GridLength(1, GridUnitType.Star)
        r1 = RowDefinition()
        r1.Height = GridLength.Auto
        grid.RowDefinitions.Add(r0)
        grid.RowDefinitions.Add(r1)

        tb = TextBox()
        tb.Text = text
        tb.IsReadOnly = True
        tb.FontFamily = FontFamily('Consolas')
        tb.FontSize = 12
        tb.TextWrapping = System.Windows.TextWrapping.NoWrap
        tb.VerticalScrollBarVisibility = ScrollBarVisibility.Auto
        tb.HorizontalScrollBarVisibility = ScrollBarVisibility.Auto
        Grid.SetRow(tb, 0)
        grid.Children.Add(tb)

        panel = StackPanel()
        panel.Orientation = Orientation.Horizontal
        panel.HorizontalAlignment = HorizontalAlignment.Center
        panel.Margin = Thickness(0, 8, 0, 0)

        again = Button()
        again.Content = 'Compare Another Pair'
        again.Width = 160
        again.Height = 28
        again.Margin = Thickness(0, 0, 12, 0)
        again.Click += self.on_again
        panel.Children.Add(again)

        close = Button()
        close.Content = 'Close'
        close.Width = 100
        close.Height = 28
        close.Click += self.on_close
        panel.Children.Add(close)

        Grid.SetRow(panel, 1)
        grid.Children.Add(panel)
        self.Content = grid

    def on_again(self, sender, args):
        self.DialogResult = True
        self.Close()

    def on_close(self, sender, args):
        self.DialogResult = False
        self.Close()


def main():
    while True:
        try:
            a = pick_part('Select the FIRST Fabrication part')
            b = pick_part('Select the SECOND Fabrication part')
        except OperationCanceledException:
            return
        if a is None or b is None:
            TaskDialog.Show('Show Difs', 'Could not read one of the selected elements.')
            return
        if a.Id == b.Id:
            TaskDialog.Show('Show Difs', 'The same part was picked twice. Pick two different parts.')
            continue
        try:
            report = build_report(a, b, read_ignore_names(ignore_filepath))
        except Exception as ex:
            TaskDialog.Show('Show Difs', 'Comparison failed: {}'.format(ex))
            return
        if ReportWindow(report).ShowDialog() != True:
            return


main()
