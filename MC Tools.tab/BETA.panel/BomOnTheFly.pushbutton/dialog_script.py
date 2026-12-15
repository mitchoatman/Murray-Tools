# -*- coding: UTF-8 -*-

import io
import clr
import System

from Autodesk.Revit.DB import (
    FilteredElementCollector, Element, ElementType, ElementTypeGroup, ElementId,
    BuiltInParameter, StorageType, CategoryType, ViewFamilyType, ViewFamily,
    ViewDrafting, ViewSheet, ViewSchedule, TextNote, XYZ, Line, Transaction,
    FamilyInstance, ViewType, GroupType, TextNoteType, FormatOptions,
    FormatValueOptions, UnitFormatUtils
)
try:
    from Autodesk.Revit.DB import SpecTypeId      # Revit 2022+
except ImportError:
    SpecTypeId = None
try:
    from Autodesk.Revit.DB import UnitType        # Revit 2021 only
except ImportError:
    UnitType = None
import json
import os
from Autodesk.Revit.DB import (SubTransaction, WorksharingUtils, WorksetId, CheckoutStatus, Group,
                               IFailuresPreprocessor, FailureSeverity, FailureProcessingResult,
                               TransactionStatus)
from Autodesk.Revit.DB.ExtensibleStorage import (Schema, SchemaBuilder, Entity, AccessLevel,
                                                 DataStorage)
from Autodesk.Revit.Exceptions import OperationCanceledException
from pyrevit import forms, script

try:
    unicode
except NameError:
    unicode = str

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument
app = doc.Application
RevitINT = float(app.VersionNumber)
output = script.get_output()


# ---------------------------------------------------------------- helpers
def get_id_value(eid):
    try:
        return eid.Value          # Revit 2024+
    except:
        return eid.IntegerValue   # older


def el_name(el):
    try:
        return el.Name
    except:
        return Element.Name.GetValue(el)


def to_u(s):
    if s is None:
        return u""
    try:
        return unicode(s)
    except:
        return u"?"


def is_builtin(p):
    try:
        return p.Definition.BuiltInParameter != BuiltInParameter.INVALID
    except:
        return False


def is_family_only(p):
    """Family-defined parameter: not built-in and not shared."""
    try:
        return (not is_builtin(p)) and (not p.IsShared)
    except:
        return False


LEN_OVERRIDE = None     # None = project units as is, else dict of format flags
LEN_FORMAT_FAILED = [False]


def is_length_param(p):
    try:
        if RevitINT >= 2022:
            return p.Definition.GetDataType() == SpecTypeId.Length
        return p.Definition.UnitType == UnitType.UT_Length
    except:
        return False


def project_length_options(units):
    if RevitINT >= 2022:
        return units.GetFormatOptions(SpecTypeId.Length)
    return units.GetFormatOptions(UnitType.UT_Length)


def fmt_length(value):
    """Format a length with the project's length format plus the chosen
    overrides. Returns None if the API call fails (caller falls back)."""
    try:
        units = doc.GetUnits()
        fo = FormatOptions(project_length_options(units))   # [CONFIRM] copy constructor
        fo.SuppressLeadingZeros = LEN_OVERRIDE["feet0"]     # [CONFIRM] maps to "Suppress 0 feet"
        fo.SuppressTrailingZeros = LEN_OVERRIDE["inch0"]    # [CONFIRM] maps to "Suppress 0 inches"
        fo.SuppressSpaces = LEN_OVERRIDE["spaces"]
        fvo = FormatValueOptions()
        fvo.SetFormatOptions(fo)
        if RevitINT >= 2022:
            return UnitFormatUtils.Format(units, SpecTypeId.Length, value, False, fvo)   # [CONFIRM] overload
        return UnitFormatUtils.Format(units, UnitType.UT_Length, value, False, False, fvo)
    except:
        LEN_FORMAT_FAILED[0] = True
        return None


def param_text(p):
    """Display text of a parameter, formatted in project units."""
    if p is None:
        return u""
    try:
        if not p.HasValue:
            return u""
        st = p.StorageType
        if st == StorageType.String:
            return to_u(p.AsString())
        if st == StorageType.Double and LEN_OVERRIDE is not None and is_length_param(p):
            fs = fmt_length(p.AsDouble())
            if fs is not None:
                return to_u(fs)
        s = p.AsValueString()
        if s is not None:
            return to_u(s)
        if st == StorageType.Integer:
            return to_u(p.AsInteger())
        if st == StorageType.Double:
            return to_u(round(p.AsDouble(), 4))
        if st == StorageType.ElementId:
            return to_u(get_id_value(p.AsElementId()))
    except:
        pass
    return u""


class WarningSwallower(IFailuresPreprocessor):
    """Deletes warnings raised during our own transaction (for example the
    empty group notice when a table is rebuilt). Errors are never touched."""
    def PreprocessFailures(self, fa):
        try:
            for f in list(fa.GetFailureMessages()):
                if f.GetSeverity() == FailureSeverity.Warning:
                    fa.DeleteWarning(f)
        except:
            pass
        return FailureProcessingResult.Continue


def swallow_warnings(trans):
    """Attach WarningSwallower to a started or new Transaction. [CONFIRM] on your Revit version."""
    try:
        opts = trans.GetFailureHandlingOptions()
        opts.SetFailuresPreprocessor(WarningSwallower())
        trans.SetFailureHandlingOptions(opts)
    except Exception as ex:
        dbg("could not attach warning handler: {}".format(ex))


def get_type_element(el):
    tid = el.GetTypeId()
    if tid is None or tid == ElementId.InvalidElementId:
        return None
    return doc.GetElement(tid)


# ------------------------------------------------------- 1. collect elements
def filter_model_elements(elems):
    good = []
    for e in elems:
        if e is None or e.Category is None:
            continue
        if e.Category.CategoryType != CategoryType.Model:
            continue
        if get_type_element(e) is None:
            continue
        # skip nested shared subcomponents, keep the parent only
        if isinstance(e, FamilyInstance):
            try:
                if e.SuperComponent is not None:
                    continue
            except:
                pass
        good.append(e)
    return good


def family_label(e):
    t = get_type_element(e)
    try:
        fam = t.FamilyName
    except:
        fam = "-"
    return u"{} | {}".format(to_u(e.Category.Name), to_u(fam))


def collect_elements():
    sel_ids = uidoc.Selection.GetElementIds()
    if sel_ids.Count > 0:
        elems = [doc.GetElement(i) for i in sel_ids]
        scope = "selection"
    else:
        view = doc.ActiveView
        if isinstance(view, (ViewSheet, ViewSchedule)):
            forms.alert("Open a plan, section or 3D view, or select elements first.",
                        title="Family Param Table", exitscript=True)
        try:
            elems = list(FilteredElementCollector(doc, view.Id).WhereElementIsNotElementType())
        except:
            forms.alert("This view type cannot be read. Select elements instead.",
                        title="Family Param Table", exitscript=True)
        scope = "view '{}'".format(el_name(view))
    return filter_model_elements(elems), scope


elements, scope_text = collect_elements()

# ----------------------------------------------- 2. group elements by family
groups = {}   # label -> list of elements
for e in elements:
    t = get_type_element(e)
    try:
        fam = t.FamilyName
    except:
        fam = "-"
    label = u"{} | {}".format(to_u(e.Category.Name), to_u(fam))
    groups.setdefault(label, []).append(e)
labels = sorted(groups.keys())


def col_label(key):
    return key[1] if key[0] == "I" else u"{} (Type)".format(key[1])


def param_class(p):
    if is_builtin(p):
        return "builtin"
    try:
        if p.IsShared:
            return "shared"
    except:
        pass
    return "fam"


_catalog = {}


def group_catalog(label):
    """Parameters found on one family group: {(scope, name): class}.
    scope is "I" for instance or "T" for type. Cached per group."""
    if label in _catalog:
        return _catalog[label]
    cat = {}
    seen_types = set()
    for e in groups[label]:
        for p in e.Parameters:
            try:
                nm = p.Definition.Name
            except:
                continue
            cat.setdefault(("I", nm), param_class(p))
        t = get_type_element(e)
        if t is not None:
            tid = get_id_value(t.Id)
            if tid not in seen_types:
                seen_types.add(tid)
                for p in t.Parameters:
                    try:
                        nm = p.Definition.Name
                    except:
                        continue
                    cat.setdefault(("T", nm), param_class(p))
    _catalog[label] = cat
    return cat


# ------------------------------------------------- 3. one page options dialog
clr.AddReference('PresentationFramework')
clr.AddReference('PresentationCore')
clr.AddReference('WindowsBase')
from System.Windows import (Window, Thickness, HorizontalAlignment, VerticalAlignment,
                            GridLength, GridUnitType, WindowStartupLocation,
                            FontWeights, MessageBox, Visibility)
from System.Windows.Controls import (Grid, StackPanel, TextBlock, CheckBox, RadioButton,
                                     Button, ComboBox, ScrollViewer, GroupBox, DockPanel,
                                     Dock, Orientation, RowDefinition, ColumnDefinition,
                                     ScrollBarVisibility, TextBox, ListBox)
from System.Windows.Media import SolidColorBrush, Color, FontFamily, Brushes

_SETTINGS_DIR = os.path.join(os.environ.get("APPDATA") or os.environ.get("TEMP") or ".", "Murray")
_SETTINGS_PATH = os.path.join(_SETTINGS_DIR, "FamilyParamTable_settings.json")
_settings = {}
try:
    with open(_SETTINGS_PATH, "r") as _f:
        _settings.update(json.loads(_f.read()))
except:
    pass


def cfg_raw(name, default=None):
    v = _settings.get(name, default)
    return default if v is None else v


def cfg_get(name, default=""):
    return to_u(cfg_raw(name, default))


def cfg_set(name, value):
    _settings[name] = value


def save_settings():
    try:
        if not os.path.isdir(_SETTINGS_DIR):
            os.makedirs(_SETTINGS_DIR)
        with open(_SETTINGS_PATH, "w") as f:
            f.write(json.dumps(_settings))
    except:
        pass


def dbg(msg):
    """Append one line to %TEMP%\\FamilyParamTable_log.txt (update diagnostics)."""
    try:
        with open(os.path.join(os.environ.get("TEMP") or ".", "FamilyParamTable_log.txt"), "a") as f:
            f.write((to_u(msg) + u"\n").encode("utf-8"))
    except:
        pass


def yn(b):
    return "y" if b else "n"


MODE_TEXT = ["Family parameters only (not shared, not built-in)",
             "Family and shared parameters",
             "Include built-in parameters"]
OUT_TEXT = ["Output window", "CSV file", "Drafting view", "Active view (text notes)"]


def show_dialog():
    """One page dialog, built in code (no XAML). Returns a dict or None."""
    loading = [True]
    checked_keys = set()
    order = []     # column order, all checked keys including ones hidden by the family choice
    for pair in cfg_raw("params", []):
        try:
            kk = (pair[0], pair[1])
        except:
            continue
        if kk not in checked_keys:
            checked_keys.add(kk)
            order.append(kk)
    saved_label_set = set(cfg_raw("families", []))
    if not (saved_label_set & set(labels)):
        saved_label_set = set()      # nothing saved matches this scope, start with all checked

    # text styles
    default_tid = doc.GetDefaultElementTypeId(ElementTypeGroup.TextNoteType)
    tmap = {}
    for tt in FilteredElementCollector(doc).OfClass(TextNoteType):
        nm = el_name(tt)
        if tt.Id == default_tid:
            nm = u"{}  (default)".format(nm)
        tmap[nm] = tt.Id
    tnames = sorted(tmap.keys(), key=lambda n: (0 if n.endswith("(default)") else 1, n.lower()))

    win = Window()
    win.Title = "Family Param Table"
    win.Width = 880
    win.Height = 700
    win.WindowStartupLocation = WindowStartupLocation.CenterScreen
    win.FontFamily = FontFamily("Arial")
    win.FontSize = 12
    win.Background = Brushes.White

    def pad(el, l=0, t=0, r=0, b=0):
        el.Margin = Thickness(l, t, r, b)
        return el

    def small_btn(text, handler):
        b = Button()
        b.Content = text
        b.Width = 52
        b.Margin = Thickness(0, 0, 6, 0)
        b.Click += handler
        return b

    def group(title, content):
        g = GroupBox()
        g.Header = title
        g.Padding = Thickness(6)
        g.Margin = Thickness(0, 0, 0, 8)
        g.Content = content
        return g

    root = DockPanel()
    root.Margin = Thickness(12)
    win.Content = root

    # top: scope line
    scope_tb = TextBlock()
    scope_tb.Text = u"Scope: {}   ({} elements)".format(to_u(scope_text), len(elements))
    scope_tb.FontWeight = FontWeights.Bold
    scope_tb.Margin = Thickness(0, 0, 0, 8)
    DockPanel.SetDock(scope_tb, Dock.Top)
    root.Children.Add(scope_tb)

    # bottom: buttons
    btn_row = StackPanel()
    btn_row.Orientation = Orientation.Horizontal
    btn_row.HorizontalAlignment = HorizontalAlignment.Right
    btn_row.Margin = Thickness(0, 6, 0, 0)
    DockPanel.SetDock(btn_row, Dock.Bottom)
    root.Children.Add(btn_row)

    build_btn = Button()
    build_btn.Content = "Build Table"
    build_btn.Width = 110
    build_btn.Height = 28
    build_btn.FontWeight = FontWeights.Bold
    build_btn.Foreground = Brushes.Black
    build_btn.Background = SolidColorBrush(Color.FromRgb(0xFF, 0xE7, 0x16))   # Murray Yellow, fill only
    build_btn.Margin = Thickness(0, 0, 8, 0)
    cancel_btn = Button()
    cancel_btn.Content = "Cancel"
    cancel_btn.Width = 80
    cancel_btn.Height = 28
    update_btn = Button()
    update_btn.Content = "Update Table..."
    update_btn.Width = 130
    update_btn.Height = 28
    update_btn.Margin = Thickness(0, 0, 24, 0)
    update_btn.ToolTip = ("Pick a table this tool placed earlier and rebuild it from "
                          "the settings saved with that table.")
    btn_row.Children.Add(update_btn)
    btn_row.Children.Add(build_btn)
    btn_row.Children.Add(cancel_btn)

    # main two column grid
    main = Grid()
    c1 = ColumnDefinition()
    c1.Width = GridLength(1, GridUnitType.Star)
    c2 = ColumnDefinition()
    c2.Width = GridLength(1, GridUnitType.Star)
    main.ColumnDefinitions.Add(c1)
    main.ColumnDefinitions.Add(c2)
    root.Children.Add(main)

    left = Grid()
    left.Margin = Thickness(0, 0, 6, 0)
    Grid.SetColumn(left, 0)
    lr = [RowDefinition(), RowDefinition(), RowDefinition(), RowDefinition(), RowDefinition()]
    lr[0].Height = GridLength(1, GridUnitType.Star)
    for r in lr[1:]:
        r.Height = GridLength.Auto
    for r in lr:
        left.RowDefinitions.Add(r)
    main.Children.Add(left)

    right = Grid()
    right.Margin = Thickness(6, 0, 0, 0)
    Grid.SetColumn(right, 1)
    rr = [RowDefinition(), RowDefinition(), RowDefinition()]
    rr[0].Height = GridLength.Auto
    rr[1].Height = GridLength(3, GridUnitType.Star)
    rr[2].Height = GridLength(2, GridUnitType.Star)
    for r in rr:
        right.RowDefinitions.Add(r)
    main.Children.Add(right)

    # ---- families (left, row 0)
    fam_panel = StackPanel()
    fam_boxes = []
    for l in labels:
        cb = CheckBox()
        cb.Content = u"{}  ({})".format(l, len(groups[l]))
        cb.Margin = Thickness(0, 2, 0, 2)
        cb.IsChecked = (l in saved_label_set) if saved_label_set else True
        fam_boxes.append((l, cb))
        fam_panel.Children.Add(cb)
    fam_scroll = ScrollViewer()
    fam_scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto
    fam_scroll.Content = fam_panel
    fam_dock = DockPanel()
    fam_btns = StackPanel()
    fam_btns.Orientation = Orientation.Horizontal
    fam_btns.Margin = Thickness(0, 0, 0, 4)
    DockPanel.SetDock(fam_btns, Dock.Top)

    fam_search = TextBox()
    fam_search.Width = 170
    fam_search.Margin = Thickness(8, 0, 6, 0)
    fam_count = TextBlock()
    fam_count.VerticalAlignment = VerticalAlignment.Center

    def update_fam_count():
        fam_count.Text = "{} of {} checked".format(
            len([1 for l, cb in fam_boxes if cb.IsChecked]), len(fam_boxes))

    def apply_fam_filter(*a):
        q = (fam_search.Text or "").lower()
        for l, cb in fam_boxes:
            cb.Visibility = Visibility.Visible if (not q or q in l.lower()) else Visibility.Collapsed

    def set_all_fams(state):
        loading[0] = True
        for l, cb in fam_boxes:
            if cb.Visibility == Visibility.Visible:
                cb.IsChecked = state
        loading[0] = False
        update_fam_count()
        refresh_params()

    fam_btns.Children.Add(small_btn("All", lambda s, e: set_all_fams(True)))
    fam_btns.Children.Add(small_btn("None", lambda s, e: set_all_fams(False)))
    search_lbl = TextBlock()
    search_lbl.Text = "Search:"
    search_lbl.VerticalAlignment = VerticalAlignment.Center
    fam_btns.Children.Add(search_lbl)
    fam_btns.Children.Add(fam_search)
    fam_btns.Children.Add(fam_count)
    fam_search.TextChanged += apply_fam_filter
    fam_dock.Children.Add(fam_btns)
    fam_dock.Children.Add(fam_scroll)
    fam_group = group("1. Families to include", fam_dock)
    Grid.SetRow(fam_group, 0)
    left.Children.Add(fam_group)

    # ---- row layout (left, row 1)
    rb_group = RadioButton()
    rb_group.Content = "Group identical rows (BOM with Qty)"
    rb_group.GroupName = "layout"
    rb_one = RadioButton()
    rb_one.Content = "One row per element"
    rb_one.GroupName = "layout"
    if cfg_get("layout", "group") == "one":
        rb_one.IsChecked = True
    else:
        rb_group.IsChecked = True
    lay_panel = StackPanel()
    lay_panel.Children.Add(rb_group)
    lay_panel.Children.Add(pad(rb_one, 0, 3, 0, 0))
    g = group("3. Row layout", lay_panel)
    Grid.SetRow(g, 1)
    left.Children.Add(g)

    # ---- length format (left, row 2)
    rb_proj = RadioButton()
    rb_proj.Content = "Project units as is (Manage > Project Units)"
    rb_proj.GroupName = "lenfmt"
    rb_over = RadioButton()
    rb_over.Content = "Override length format:"
    rb_over.GroupName = "lenfmt"
    cb_f0 = CheckBox()
    cb_f0.Content = "Suppress 0 feet"
    cb_i0 = CheckBox()
    cb_i0.Content = "Suppress 0 inches"
    cb_sp = CheckBox()
    cb_sp.Content = "Suppress spaces"
    cb_f0.IsChecked = (cfg_get("f0", "y") == "y")
    cb_i0.IsChecked = (cfg_get("i0", "n") == "y")
    cb_sp.IsChecked = (cfg_get("sp", "n") == "y")
    flag_panel = StackPanel()
    flag_panel.Orientation = Orientation.Horizontal
    flag_panel.Margin = Thickness(20, 3, 0, 0)
    for c in (cb_f0, cb_i0, cb_sp):
        c.Margin = Thickness(0, 0, 12, 0)
        flag_panel.Children.Add(c)
    len_panel = StackPanel()
    len_panel.Children.Add(rb_proj)
    len_panel.Children.Add(pad(rb_over, 0, 3, 0, 0))
    len_panel.Children.Add(flag_panel)

    def sync_len(*a):
        flag_panel.IsEnabled = bool(rb_over.IsChecked)

    rb_over.Checked += sync_len
    rb_proj.Checked += sync_len
    if cfg_get("lenfmt", "proj") == "over":
        rb_over.IsChecked = True
    else:
        rb_proj.IsChecked = True
    sync_len()
    g = group("4. Length format", len_panel)
    Grid.SetRow(g, 2)
    left.Children.Add(g)

    # ---- output (left, row 3)
    saved_outs = set(cfg_raw("outs", ["Active view (text notes)"]))
    out_boxes = []
    out_panel = StackPanel()
    for o in OUT_TEXT:
        cb = CheckBox()
        cb.Content = o
        cb.Margin = Thickness(0, 2, 0, 2)
        cb.IsChecked = (o in saved_outs)
        out_boxes.append((o, cb))
        out_panel.Children.Add(cb)
    style_lbl = TextBlock()
    style_lbl.Text = "Text style (drafting view and active view):"
    style_lbl.Margin = Thickness(0, 8, 0, 2)
    style_combo = ComboBox()
    for n in tnames:
        style_combo.Items.Add(n)
    saved_style = cfg_get("style", "")
    pick_idx = 0
    for i, n in enumerate(tnames):
        if n == saved_style:
            pick_idx = i
    if tnames:
        style_combo.SelectedIndex = pick_idx
    out_panel.Children.Add(style_lbl)
    out_panel.Children.Add(style_combo)

    def sync_style(*a):
        on = False
        for o, cb in out_boxes:
            if o in ("Drafting view", "Active view (text notes)") and cb.IsChecked:
                on = True
        style_combo.IsEnabled = on
        style_lbl.IsEnabled = on

    for o, cb in out_boxes:
        cb.Checked += sync_style
        cb.Unchecked += sync_style
    sync_style()
    g = group("5. Output", out_panel)
    Grid.SetRow(g, 3)
    left.Children.Add(g)

    # ---- parameter filter (right, row 0)
    rb_modes = []
    mode_panel = StackPanel()
    saved_mode = cfg_get("mode", "0")
    for i, txt in enumerate(MODE_TEXT):
        rb = RadioButton()
        rb.Content = txt
        rb.GroupName = "pmode"
        rb.Margin = Thickness(0, 2, 0, 2)
        rb.IsChecked = (str(i) == saved_mode)
        rb_modes.append(rb)
        mode_panel.Children.Add(rb)
    if not any([bool(r.IsChecked) for r in rb_modes]):
        rb_modes[0].IsChecked = True
    g = group("2. Which parameters to offer", mode_panel)
    Grid.SetRow(g, 0)
    right.Children.Add(g)

    # ---- parameter list (right, row 1)
    param_panel = StackPanel()
    param_boxes = []   # (key, checkbox)
    param_scroll = ScrollViewer()
    param_scroll.VerticalScrollBarVisibility = ScrollBarVisibility.Auto
    param_scroll.Content = param_panel
    p_dock = DockPanel()
    p_btns = StackPanel()
    p_btns.Orientation = Orientation.Horizontal
    p_btns.Margin = Thickness(0, 0, 0, 4)
    DockPanel.SetDock(p_btns, Dock.Top)

    param_search = TextBox()
    param_search.Width = 170
    param_search.Margin = Thickness(8, 0, 0, 0)

    def apply_param_filter(*a):
        q = (param_search.Text or "").lower()
        for k, cb in param_boxes:
            cb.Visibility = Visibility.Visible if (not q or q in col_label(k).lower()) else Visibility.Collapsed

    def set_all_params(state):
        for k, cb in list(param_boxes):
            if cb.Visibility == Visibility.Visible:
                cb.IsChecked = state

    p_btns.Children.Add(small_btn("All", lambda s, e: set_all_params(True)))
    p_btns.Children.Add(small_btn("None", lambda s, e: set_all_params(False)))
    psl = TextBlock()
    psl.Text = "Search:"
    psl.VerticalAlignment = VerticalAlignment.Center
    p_btns.Children.Add(psl)
    p_btns.Children.Add(param_search)
    param_search.TextChanged += apply_param_filter
    p_dock.Children.Add(p_btns)
    p_dock.Children.Add(param_scroll)
    g = group("Parameters (columns)", p_dock)
    Grid.SetRow(g, 1)
    right.Children.Add(g)

    # ---- column order (right, row 2)
    order_list = ListBox()
    order_dock = DockPanel()
    order_btns = StackPanel()
    order_btns.Margin = Thickness(6, 0, 0, 0)
    DockPanel.SetDock(order_btns, Dock.Right)

    def visible_order():
        vis = set([k for k, cb in param_boxes])
        return [k for k in order if k in vis and k in checked_keys]

    def refresh_order(select=None):
        order_list.Items.Clear()
        vo = visible_order()
        for k in vo:
            order_list.Items.Add(col_label(k))
        if select is not None and select in vo:
            order_list.SelectedIndex = vo.index(select)

    def move(delta):
        idx = order_list.SelectedIndex
        vo = visible_order()
        j = idx + delta
        if idx < 0 or j < 0 or j >= len(vo):
            return
        a, b = vo[idx], vo[j]
        ia, ib = order.index(a), order.index(b)
        order[ia], order[ib] = order[ib], order[ia]
        refresh_order(select=a)

    up_btn = Button()
    up_btn.Content = "Up"
    up_btn.Width = 56
    up_btn.Margin = Thickness(0, 0, 0, 4)
    up_btn.Click += (lambda s, e: move(-1))
    dn_btn = Button()
    dn_btn.Content = "Down"
    dn_btn.Width = 56
    dn_btn.Click += (lambda s, e: move(1))
    order_btns.Children.Add(up_btn)
    order_btns.Children.Add(dn_btn)
    order_dock.Children.Add(order_btns)
    order_dock.Children.Add(order_list)
    g = group("Column order (Qty, Family and Type always come first)", order_dock)
    Grid.SetRow(g, 2)
    right.Children.Add(g)

    def current_mode():
        for i, rb in enumerate(rb_modes):
            if rb.IsChecked:
                return i
        return 0

    def class_ok(cls, m):
        if m == 0:
            return cls == "fam"
        if m == 1:
            return cls in ("fam", "shared")
        return True

    def refresh_params():
        if loading[0]:
            return
        m = current_mode()
        avail = {}
        for l, cb in fam_boxes:
            if cb.IsChecked:
                for k, cls in group_catalog(l).items():
                    if class_ok(cls, m) and k not in avail:
                        avail[k] = cls
        keys = sorted(avail.keys(), key=lambda k: (k[1].lower(), k[0]))
        param_panel.Children.Clear()
        del param_boxes[:]
        for k in keys:
            cb = CheckBox()
            cb.Content = col_label(k)
            cb.Margin = Thickness(0, 2, 0, 2)
            cb.IsChecked = (k in checked_keys)
            if k in checked_keys and k not in order:
                order.append(k)

            def on_check(s, e, k=k):
                checked_keys.add(k)
                if k not in order:
                    order.append(k)
                refresh_order()

            def on_uncheck(s, e, k=k):
                checked_keys.discard(k)
                if k in order:
                    order.remove(k)
                refresh_order()

            cb.Checked += on_check
            cb.Unchecked += on_uncheck
            param_boxes.append((k, cb))
            param_panel.Children.Add(cb)
        apply_param_filter()
        refresh_order()

    def fam_changed(s, e):
        update_fam_count()
        refresh_params()

    for l, cb in fam_boxes:
        cb.Checked += fam_changed
        cb.Unchecked += fam_changed
    for rb in rb_modes:
        rb.Checked += (lambda s, e: refresh_params())

    result = {}

    def save_state():
        """Remember the dialog choices in a JSON file under APPDATA."""
        cfg_set("mode", current_mode())
        cfg_set("layout", "group" if rb_group.IsChecked else "one")
        cfg_set("lenfmt", "over" if rb_over.IsChecked else "proj")
        cfg_set("f0", yn(cb_f0.IsChecked))
        cfg_set("i0", yn(cb_i0.IsChecked))
        cfg_set("sp", yn(cb_sp.IsChecked))
        cfg_set("outs", [o for o, cb in out_boxes if cb.IsChecked])
        cfg_set("families", [l for l, cb in fam_boxes if cb.IsChecked])
        cfg_set("params", [[k[0], k[1]] for k in order if k in checked_keys])
        sn = style_combo.SelectedItem
        if sn is not None:
            cfg_set("style", to_u(sn))
        save_settings()

    def on_build(s, e):
        sel_labels = [l for l, cb in fam_boxes if cb.IsChecked]
        sel_keys = visible_order()
        sel_outs = [o for o, cb in out_boxes if cb.IsChecked]
        if not sel_labels:
            MessageBox.Show("Pick at least one family.", "Family Param Table")
            return
        if not sel_keys:
            MessageBox.Show("Pick at least one parameter.", "Family Param Table")
            return
        if not sel_outs:
            MessageBox.Show("Pick at least one output.", "Family Param Table")
            return
        needs_style = ("Drafting view" in sel_outs) or ("Active view (text notes)" in sel_outs)
        style_name = style_combo.SelectedItem
        if needs_style and style_name is None:
            MessageBox.Show("No text style available.", "Family Param Table")
            return
        over = bool(rb_over.IsChecked)
        result["action"] = "build"
        result["labels"] = sel_labels
        result["keys"] = sel_keys
        result["outs"] = sel_outs
        result["group"] = bool(rb_group.IsChecked)
        result["len_override"] = ({"feet0": bool(cb_f0.IsChecked),
                                   "inch0": bool(cb_i0.IsChecked),
                                   "spaces": bool(cb_sp.IsChecked)} if over else None)
        result["text_type_id"] = tmap[style_name] if needs_style else None
        save_state()
        win.DialogResult = True

    def on_cancel(s, e):
        save_state()
        win.DialogResult = False

    def on_update(s, e):
        save_state()
        result["action"] = "refresh"
        win.DialogResult = True

    update_btn.Click += on_update
    build_btn.Click += on_build
    cancel_btn.Click += on_cancel

    loading[0] = False
    update_fam_count()
    refresh_params()
    ok = win.ShowDialog()
    if ok:
        return result
    return None


# ---------------------------------------------------------------- 6. outputs
def out_window():
    output.print_table(table_data=rows, title=title_text, columns=headers)


def q(s):
    return u'"' + to_u(s).replace(u'"', u'""') + u'"'


def out_csv():
    path = forms.save_file(file_ext="csv", default_name="FamilyParamTable")
    if not path:
        return None
    lines = [u",".join([q(h) for h in headers])]
    for r in rows:
        lines.append(u",".join([q(c) for c in r]))
    with io.open(path, "w", encoding="utf-8-sig", newline=u"") as f:
        f.write(u"\r\n".join(lines) + u"\r\n")
    return path


def unique_name(base, existing):
    name = base
    n = 2
    while name in existing:
        name = "{} {}".format(base, n)
        n += 1
    return name


def make_measurer(tnt):
    """Returns f(text) -> width in em for the text type's font, or None if
    text measuring is not available. [CONFIRM] FormattedText overload on your Revit version."""
    try:
        from System.Windows.Media import FormattedText, Typeface
        from System.Windows import FontStyles, FontStretches, FlowDirection
        from System.Globalization import CultureInfo
        fname = tnt.get_Parameter(BuiltInParameter.TEXT_FONT).AsString() or "Arial"
        try:
            bold = tnt.get_Parameter(BuiltInParameter.TEXT_STYLE_BOLD).AsInteger() == 1
        except:
            bold = False
        tf = Typeface(FontFamily(fname), FontStyles.Normal,
                      FontWeights.Bold if bold else FontWeights.Normal, FontStretches.Normal)

        def f(txt):
            try:
                if not txt:
                    return 0.0
                ft = FormattedText(txt, CultureInfo.InvariantCulture,
                                   FlowDirection.LeftToRight, tf, 100.0, Brushes.Black)
                return ft.WidthIncludingTrailingWhitespace / 100.0
            except:
                return None
        if f("Test") is None:
            return None
        return f
    except:
        return None


def layout_metrics(factor, hdrs, rws):
    """Column widths and row height in model feet. factor = view scale
    (paper size to model size)."""
    tnt_id = TEXT_TYPE_ID
    tnt = doc.GetElement(tnt_id)
    size = tnt.get_Parameter(BuiltInParameter.TEXT_SIZE).AsDouble()   # feet, paper size
    try:
        wf = tnt.get_Parameter(BuiltInParameter.TEXT_WIDTH_SCALE).AsDouble()
    except:
        wf = 1.0
    char_w = size * 0.65 * wf    # fallback average character width estimate
    pad = size * 1.5
    measure = make_measurer(tnt)
    em_ft = size / 0.716         # [CONFIRM] Revit text size taken as Arial cap height (0.716 em)
    widths = []
    for ci in range(len(hdrs)):
        longest = 0.0
        for txt in [hdrs[ci]] + [r[ci] for r in rws]:
            w = None
            if measure is not None:
                w = measure(txt)
            if w is None:
                w = len(txt) * char_w
            else:
                w = w * em_ft * wf * 1.04   # 4 percent safety margin
            longest = max(longest, w)
        widths.append((longest + pad) * factor)
    return tnt_id, widths, size * 2.3 * factor, size * factor


def draw_table(view, x0, y0, z, factor, hdrs, rws, title):
    """Create the table as text notes and lines in 'view' with the top left at
    (x0, y0). Must run inside an open transaction. Returns the created ids."""
    from System.Collections.Generic import List
    tnt_id, widths, row_h, size_m = layout_metrics(factor, hdrs, rws)
    made = List[ElementId]()
    inset = size_m * 0.6      # gap between a vertical line and its text
    top_pad = size_m * 0.55   # gap between a horizontal line and text above it

    def add_line(xa, ya, xb, yb):
        try:
            made.Add(doc.Create.NewDetailCurve(
                view, Line.CreateBound(XYZ(xa, ya, z), XYZ(xb, yb, z))).Id)
        except:
            pass   # [CONFIRM] lines are optional, skipped if the view plane rejects them

    def add_text(x, y, txt):
        made.Add(TextNote.Create(doc, view.Id, XYZ(x, y, z), txt, tnt_id).Id)

    add_text(x0, y0, title)             # first element made is always the title
    hdr_y = y0 - row_h * 1.5            # top of header text
    table_top = hdr_y + top_pad
    x = x0
    for ci, h in enumerate(hdrs):
        add_text(x + inset, hdr_y, h)
        x += widths[ci]
    total_w = sum(widths)
    y = hdr_y - row_h
    for r in rws:
        x = x0
        for ci, c in enumerate(r):
            if c:
                add_text(x + inset, y, c)
            x += widths[ci]
        y -= row_h
    table_bottom = table_top - row_h * (len(rws) + 1)
    # horizontal lines: top, under header, between every row, bottom
    for i in range(len(rws) + 2):
        ly = table_top - row_h * i
        add_line(x0, ly, x0 + total_w, ly)
    # vertical lines: left edge, between every column, right edge
    x = x0
    add_line(x, table_top, x, table_bottom)
    for w in widths:
        x += w
        add_line(x, table_top, x, table_bottom)
    return made


def place_table(view, x, y, z, factor, hdrs, rws, title, gbase):
    """Draw and group a table. Inside an open transaction. The group type is
    named gbase so the table can be found again even if element ids change.
    Returns {"ids": [...], "grp": id or None, "title": id}."""
    made = draw_table(view, x, y, z, factor, hdrs, rws, title)
    ids = [get_id_value(i) for i in made]
    grp_id = None
    try:
        grp = doc.Create.NewGroup(made)   # [CONFIRM] groups so the table moves as one
        names = set([el_name(g) for g in FilteredElementCollector(doc).OfClass(GroupType)])
        grp.GroupType.Name = unique_name(gbase, names)
        grp_id = get_id_value(grp.Id)
    except Exception as ex:
        dbg("grouping failed: {}".format(ex))
    return {"ids": ids, "grp": grp_id, "title": ids[0]}


# ------------------------------------------- 7. saved table definitions (update)
SCHEMA_GUID = System.Guid("3f8d2c4e-7a51-4b9e-9c0d-6e2a1f5b8d37")


def make_element_id(val):
    try:
        return ElementId(System.Int64(val))
    except:
        return ElementId(System.Int32(val))


def get_schema(create):
    sch = Schema.Lookup(SCHEMA_GUID)
    if sch is None and create:
        sb = SchemaBuilder(SCHEMA_GUID)
        sb.SetSchemaName("MurrayFamilyParamTable")
        sb.SetReadAccessLevel(AccessLevel.Public)
        sb.SetWriteAccessLevel(AccessLevel.Public)
        sb.AddSimpleField("Json", clr.GetClrType(System.String))
        sch = sb.Finish()
    return sch


def find_storage(schema):
    for ds in FilteredElementCollector(doc).OfClass(DataStorage):
        try:
            if ds.GetEntity(schema).IsValid():
                return ds
        except:
            pass
    return None


def load_defs():
    sch = get_schema(False)
    if sch is None:
        return []
    ds = find_storage(sch)
    if ds is None:
        return []
    try:
        return json.loads(ds.GetEntity(sch).Get[System.String]("Json"))   # [CONFIRM] generic Get
    except:
        return []


def save_defs(defs):
    """Write all table definitions. Inside an open transaction."""
    sch = get_schema(True)
    ds = find_storage(sch)
    if ds is None:
        ds = DataStorage.Create(doc)
    ent = Entity(sch)
    ent.Set[System.String]("Json", json.dumps(defs))   # [CONFIRM] generic Set
    ds.SetEntity(ent)


def is_owned_by_current_user(element):
    if not doc.IsWorkshared:
        return True
    wid = element.WorksetId
    if wid == WorksetId.InvalidWorksetId:
        return True
    return WorksharingUtils.GetCheckoutStatus(doc, element.Id) != CheckoutStatus.OwnedByOtherUser


def make_def(did, kind, view, x, y, z, info, gbase):
    if scope_text == "selection":
        src = {"mode": "sel", "ids": [get_id_value(e.Id) for e in elements]}
    else:
        src = {"mode": "view", "view": get_id_value(doc.ActiveView.Id)}
    return {
        "id": did,
        "gbase": gbase,
        "created": System.DateTime.Now.ToString("MMM d, h:mm tt"),
        "view": get_id_value(view.Id),
        "kind": kind,
        "src": src,
        "scope_text": to_u(scope_text),
        "labels": list(res["labels"]),
        "keys": [[k[0], k[1]] for k in chosen_keys],
        "group": bool(do_group),
        "len": LEN_OVERRIDE,
        "style": get_id_value(TEXT_TYPE_ID),
        "x": x, "y": y, "z": z,
        "ids": info["ids"], "grp": info["grp"], "title": info["title"],
    }


def new_table_id():
    did = str(System.Guid.NewGuid())
    return did, "Family Param Table [{}]".format(did[:8])


def out_drafting():
    vft = None
    for t in FilteredElementCollector(doc).OfClass(ViewFamilyType):
        if t.ViewFamily == ViewFamily.Drafting:
            vft = t
            break
    if vft is None:
        return (False, "No drafting view type found.")
    existing = set([el_name(v) for v in FilteredElementCollector(doc).OfClass(ViewDrafting)])
    name = unique_name("Family Param Table", existing)
    did, gbase = new_table_id()
    t = Transaction(doc, "Family Param Table drafting view")
    t.Start()
    try:
        view = ViewDrafting.Create(doc, vft.Id)
        view.Name = name
        try:
            view.Scale = 1   # [CONFIRM] full size so offsets equal paper size
        except:
            pass
        info = place_table(view, 0.0, 0.0, 0.0, 1.0, headers, rows, title_text, gbase)
        saved = True
        try:
            defs = load_defs()
            defs.append(make_def(did, "draft", view, 0.0, 0.0, 0.0, info, gbase))
            save_defs(defs)
        except Exception as ex:
            saved = False
            dbg("save_defs failed: {}".format(ex))
        t.Commit()
    except Exception as ex:
        t.RollBack()
        return (False, "Drafting view failed and was rolled back: {}".format(ex))
    if not saved:
        return (False, "Table placed in '{}', but its update data could not be saved. "
                       "See %TEMP%\\FamilyParamTable_log.txt".format(name))
    return (True, name)


def out_active_view():
    view = doc.ActiveView
    if isinstance(view, (ViewSheet, ViewSchedule)) or view.ViewType == ViewType.ThreeD:
        return (False, "The active view cannot hold text notes. Open a plan, section or elevation.")
    try:
        factor = float(view.Scale)
    except:
        factor = 1.0
    try:
        pt = uidoc.Selection.PickPoint("Click the top left corner for the table")
    except OperationCanceledException:
        return (True, "Cancelled, nothing placed.")
    try:
        z = view.Origin.Z   # [CONFIRM] keeps detail lines on the view plane in plan views
    except:
        z = pt.Z
    did, gbase = new_table_id()
    t = Transaction(doc, "Family Param Table text notes")
    t.Start()
    try:
        info = place_table(view, pt.X, pt.Y, z, factor, headers, rows, title_text, gbase)
        saved = True
        try:
            defs = load_defs()
            defs.append(make_def(did, "active", view, pt.X, pt.Y, z, info, gbase))
            save_defs(defs)
        except Exception as ex:
            saved = False
            dbg("save_defs failed: {}".format(ex))
        t.Commit()
    except Exception as ex:
        t.RollBack()
        return (False, "Placement failed and was rolled back: {}".format(ex))
    if not saved:
        return (False, "Table placed, but its update data could not be saved. [CONFIRM] "
                       "See %TEMP%\\FamilyParamTable_log.txt")
    return (True, "placed in '{}' at 1:{} scale".format(el_name(view), int(factor)))


def build_table(work_elems, keys, group_rows):
    """Rows for a table. Returns (headers, rows). Uses LEN_OVERRIDE for lengths."""
    hdrs = [u"Family", u"Type"] + [col_label(k) for k in keys]
    raw = []
    for e in work_elems:
        t = get_type_element(e)
        try:
            fam = t.FamilyName
        except:
            fam = u""
        type_nm = to_u(el_name(t))
        if type_nm == to_u(fam):
            type_nm = u""    # type name identical to family name: show family name only
        vals = [to_u(fam), type_nm]
        for scope_key, nm in keys:
            src = e if scope_key == "I" else t
            vals.append(param_text(src.LookupParameter(nm)))
        raw.append(vals)
    # drop the Type column when every type name matched its family name
    if all([v[1] == u"" for v in raw]):
        hdrs = [u"Family"] + [col_label(k) for k in keys]
        raw = [[v[0]] + v[2:] for v in raw]
    if group_rows:
        counts = {}
        for vals in raw:
            k = tuple(vals)
            counts[k] = counts.get(k, 0) + 1
        return [u"Qty"] + hdrs, [[to_u(counts[k])] + list(k) for k in sorted(counts.keys())]
    return hdrs, [list(v) for v in sorted(raw, key=lambda r: tuple(r))]


def find_old_elements(d):
    """Everything that currently makes up a saved table: its group (by id or by
    group type name) and its member elements (by id)."""
    found = {}

    def add(e):
        if e is not None:
            found[get_id_value(e.Id)] = e

    if d.get("grp"):
        add(doc.GetElement(make_element_id(d["grp"])))
    gbase = d.get("gbase")
    if gbase:
        for g in FilteredElementCollector(doc).OfClass(Group):
            try:
                if el_name(g.GroupType).startswith(gbase):
                    add(g)
            except:
                pass
    for i in d["ids"]:
        add(doc.GetElement(make_element_id(i)))
    return list(found.values())


clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
from System.Windows.Forms import NotifyIcon, ToolTipIcon, Timer
from System.Drawing import Icon, SystemIcons

_balloons = []   # keeps notify icons alive until their cleanup timer fires


def show_balloon(title, message, timeout=5000):
    """Native Windows balloon notification. Uses Murray.ico next to the script
    if present, otherwise the standard information icon."""
    try:
        ni = NotifyIcon()
        ico = None
        try:
            icon_path = os.path.join(os.path.dirname(__file__), "Murray.ico")
            if os.path.exists(icon_path):
                ico = Icon(icon_path)
        except:
            ico = None
        ni.Icon = ico if ico is not None else SystemIcons.Information
        ni.Visible = True
        ni.ShowBalloonTip(timeout, title, message[:250], ToolTipIcon.Info)
        tm = Timer()
        tm.Interval = timeout + 2000

        def cleanup(sender, args):
            try:
                tm.Stop()
                tm.Dispose()
                ni.Visible = False
                ni.Dispose()
            except:
                pass
            try:
                _balloons.remove((ni, tm))
            except:
                pass

        tm.Tick += cleanup
        tm.Start()
        _balloons.append((ni, tm))
    except Exception as ex:
        dbg("balloon failed: {}".format(ex))


def refresh_one(d):
    """Rebuild one saved table. Inside a SubTransaction.
    Returns ("ok", ""), ("missing", msg) or ("error", msg)."""
    global TEXT_TYPE_ID, LEN_OVERRIDE
    view = doc.GetElement(make_element_id(d["view"]))
    if view is None:
        return ("missing", "its view no longer exists")
    old = find_old_elements(d)
    dbg("table {}: {} old element(s) found".format(d.get("id", "?")[:8], len(old)))
    if not old:
        return ("missing", "the table was not found in '{}' (deleted?)".format(el_name(view)))
    for e in old:
        if not is_owned_by_current_user(e):
            return ("error", "some table elements in '{}' are owned by another user".format(el_name(view)))
    # source elements
    src = d["src"]
    if src["mode"] == "view":
        sv = doc.GetElement(make_element_id(src["view"]))
        if sv is None:
            return ("error", "the source view no longer exists")
        elems = list(FilteredElementCollector(doc, sv.Id).WhereElementIsNotElementType())
    else:
        elems = [doc.GetElement(make_element_id(i)) for i in src["ids"]]
    labels_set = set(d["labels"])
    model_elems = filter_model_elements(elems)
    elems = [e for e in model_elems if family_label(e) in labels_set]
    if not elems:
        found_labels = sorted(set([family_label(e) for e in model_elems]))
        dbg("no match. saved={} found={}".format(sorted(labels_set), found_labels))
        return ("error", "no elements from the saved families were found in the source "
                         "({} model elements there). The table was left as it was.".format(len(model_elems)))
    # settings
    TEXT_TYPE_ID = make_element_id(d["style"])
    if not isinstance(doc.GetElement(TEXT_TYPE_ID), TextNoteType):
        TEXT_TYPE_ID = doc.GetDefaultElementTypeId(ElementTypeGroup.TextNoteType)
    LEN_OVERRIDE = d.get("len")
    keys = [(k[0], k[1]) for k in d["keys"]]
    hdrs, rws = build_table(elems, keys, d["group"])
    dbg("table {}: {} source element(s), {} row(s)".format(d.get("id", "?")[:8], len(elems), len(rws)))
    title = u"Family Param Table, {}".format(to_u(d["scope_text"]))
    # keep the table where the user left it (title note moves with the group)
    x, y, z = d["x"], d["y"], d["z"]
    te = doc.GetElement(make_element_id(d["title"]))
    if isinstance(te, TextNote):
        x, y = te.Coord.X, te.Coord.Y
    if d["kind"] == "draft":
        factor = 1.0
    else:
        try:
            factor = float(view.Scale)
        except:
            factor = 1.0
    # delete the old table, then its group type if nothing else uses it
    old_ids = [get_id_value(e.Id) for e in old]
    gtype_ids = []
    extra_ids = []
    for i in old_ids:
        e = doc.GetElement(make_element_id(i))
        if e is not None and isinstance(e, Group):
            try:
                gtype_ids.append(e.GroupType.Id)
            except:
                pass
            try:
                # ungroup first so Revit does not warn about an emptied group
                for mid in e.UngroupMembers():      # [CONFIRM]
                    extra_ids.append(get_id_value(mid))
            except:
                doc.Delete(e.Id)
    for i in old_ids + extra_ids:
        e = doc.GetElement(make_element_id(i))
        if e is not None:
            doc.Delete(e.Id)
    for gid in gtype_ids:
        try:
            doc.Delete(gid)
        except:
            pass
    gbase = d.get("gbase") or "Family Param Table"
    info = place_table(view, x, y, z, factor, hdrs, rws, title, gbase)
    d["x"], d["y"] = x, y
    d["ids"], d["grp"], d["title"] = info["ids"], info["grp"], info["title"]
    src_txt = "selection" if src["mode"] == "sel" else "view '{}'".format(el_name(sv))
    return ("ok", "{} element(s) read from {}, {} row(s) written to '{}'".format(
        len(elems), src_txt, len(rws), el_name(view)))


def table_label(d, idx, av):
    v = doc.GetElement(make_element_id(d["view"]))
    vname = to_u(el_name(v)) if v is not None else u"(view deleted)"
    fams = [l.split(u" | ")[-1] for l in d["labels"]]
    fam_txt = u", ".join(fams[:3]) + (u", ..." if len(fams) > 3 else u"")
    kind = u"drafting view" if d["kind"] == "draft" else u"text notes"
    here = (d["view"] == av) or (d["src"].get("mode") == "view" and d["src"].get("view") == av)
    made = to_u(d.get("created", ""))
    return u"{}. {} ({}): {}, {} columns{}{}".format(
        idx, vname, kind, fam_txt, len(d["keys"]),
        u", placed " + made if made else u"", u"   <- this view" if here else u"")


def refresh_tables_prompt():
    """Ask which saved table(s) to update, then rebuild them.
    Returns a list of problem messages (empty on success)."""
    defs = load_defs()
    dbg("--- update started, {} saved table(s)".format(len(defs)))
    if not defs:
        return ["No saved tables found. Place one first with the Active view or "
                "Drafting view output. Tables placed with older versions of this "
                "tool cannot be updated, delete and place them again."]
    # drop tables that no longer exist so they are not offered
    alive = []
    for d in defs:
        try:
            exists = (doc.GetElement(make_element_id(d["view"])) is not None
                      and len(find_old_elements(d)) > 0)
        except:
            exists = True
        if exists:
            alive.append(d)
    if len(alive) != len(defs):
        tp = Transaction(doc, "Clean up Family Param Table list")
        tp.Start()
        try:
            save_defs(alive)
            tp.Commit()
        except Exception as ex:
            tp.RollBack()
            dbg("prune failed: {}".format(ex))
        defs = alive
        if not defs:
            return ["No saved tables remain in the model. The tables that were saved "
                    "have been deleted. Place a new one first."]
    av = get_id_value(doc.ActiveView.Id)

    def is_here(d):
        return d["view"] == av or (d["src"].get("mode") == "view" and d["src"].get("view") == av)

    ordered = sorted(defs, key=lambda d: 0 if is_here(d) else 1)
    labels_map = {}
    items = []
    for n, d in enumerate(ordered):
        lab = table_label(d, n + 1, av)
        labels_map[lab] = d
        items.append(lab)
    if len(ordered) == 1:
        todo = ordered
    else:
        picked = forms.SelectFromList.show(items, multiselect=True,
                                           title="Pick table(s) to update",
                                           button_name="Update")
        if not picked:
            return []
        todo = [labels_map[p] for p in picked]
    msgs = []
    done = []
    drop = []
    t = Transaction(doc, "Update Family Param Tables")
    t.Start()
    swallow_warnings(t)
    try:
        for d in todo:
            st = SubTransaction(doc)
            st.Start()
            try:
                status, msg = refresh_one(d)
            except Exception as ex:
                status, msg = "error", "failed: {}".format(ex)
            dbg("table {}: {} {}".format(d.get("id", "?")[:8], status, msg))
            if status == "ok":
                st.Commit()
                done.append("Updated: {}.".format(msg))
            elif status == "missing":
                st.RollBack()
                drop.append(d)
                msgs.append("Removed from the update list, {}.".format(msg))
            else:
                st.RollBack()
                msgs.append("Not updated, {}.".format(msg))
        try:
            save_defs([d for d in defs if d not in drop])
        except Exception as ex:
            dbg("save_defs failed: {}".format(ex))
            msgs.append("Tables updated, but the saved data could not be written: {}".format(ex))
        if t.Commit() != TransactionStatus.Committed:
            done = []
            msgs.append("Revit rolled the update back. If a warning dialog appeared, "
                        "click OK instead of Cancel.")
    except Exception as ex:
        t.RollBack()
        done = []
        msgs.append("Update failed and was rolled back: {}".format(ex))
    msgs = done + msgs
    if LEN_OVERRIDE is not None and LEN_FORMAT_FAILED[0]:
        msgs.append("Length override failed on this Revit version, project units were used.")
    return msgs


# ------------------------------------------------------------------ main flow
res = show_dialog()
if res is None:
    script.exit()

if res.get("action") == "refresh":
    msgs_all = refresh_tables_prompt()
    done_msgs = [m for m in msgs_all if m.startswith("Updated:")]
    problems = [m for m in msgs_all if not m.startswith("Updated:")]
    if done_msgs:
        show_balloon("Family Param Table", "\n".join(done_msgs))
    if problems:
        forms.alert("\n\n".join(problems), title="Family Param Table")
    # No script.exit() here: exiting early makes pyRevit report the command as
    # cancelled, and Revit then rolls back everything the command changed.
else:
    work = []
    for l in res["labels"]:
        work.extend(groups[l])
    chosen_keys = res["keys"]
    do_group = res["group"]
    LEN_OVERRIDE = res["len_override"]
    outs = res["outs"]
    TEXT_TYPE_ID = res["text_type_id"]

    headers, rows = build_table(work, chosen_keys, do_group)
    title_text = u"Family Param Table, {}".format(to_u(scope_text))

    # Output window stays closed unless the "Output window" option was chosen or
    # something went wrong. Success is silent.
    errors = []
    if "Output window" in outs:
        out_window()
    if "CSV file" in outs:
        out_csv()
    if "Drafting view" in outs:
        ok, msg = out_drafting()
        if not ok:
            errors.append("Drafting view: " + msg)
    if "Active view (text notes)" in outs:
        ok, msg = out_active_view()
        if not ok:
            errors.append("Active view: " + msg)
    if LEN_OVERRIDE is not None and LEN_FORMAT_FAILED[0]:
        errors.append("Length override failed on this Revit version, project units were "
                      "used instead. [CONFIRM]")
    if errors:
        for m in errors:
            print(m)