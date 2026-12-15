# -*- coding: UTF-8 -*-
import Autodesk
from Autodesk.Revit.DB import FilteredElementCollector, BoundingBoxXYZ, XYZ, BuiltInCategory, Transaction, ViewSheet, ViewDuplicateOption, Viewport, ElementId
from Autodesk.Revit.UI.Selection import PickBoxStyle
from Autodesk.Revit.UI import TaskDialog
import sys, os, re, json, clr

clr.AddReference('System')
clr.AddReference('PresentationFramework')
clr.AddReference('PresentationCore')
clr.AddReference('WindowsBase')
clr.AddReference('System.Xaml')

import System
from System.Windows import Window, Thickness, ResizeMode, HorizontalAlignment, VerticalAlignment, GridLength, GridUnitType, WindowStartupLocation
from System.Windows.Controls import Label as WpfLabel, TextBox as WpfTextBox, Button as WpfButton, ScrollViewer, StackPanel, Grid, CheckBox, RadioButton, RowDefinition, ColumnDefinition, ScrollBarVisibility
from System.Windows.Controls.Primitives import UniformGrid
from System.Windows.Media import FontFamily, Brushes

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument
curview = doc.ActiveView
fec = FilteredElementCollector

if str(curview.ViewType) == 'DrawingSheet':
    TaskDialog.Show("Error", "This script cannot be run from a sheet view. Please open a model or detail view and try again.")
    sys.exit()

# Defaults stored as JSON in the same c:\Temp folder the tool used before.
SETTINGS_DIR = 'c:\\Temp'
SETTINGS_FILE = os.path.join(SETTINGS_DIR, 'Ribbon_CreateSketch.json')
LEGACY_FILE = os.path.join(SETTINGS_DIR, 'Ribbon_CreateSketch.txt')
FALLBACK_NUMBER = 'SK-001'
FALLBACK_NAME = 'SKETCH-001'


def load_defaults():
    """Return (number, name). Reads the JSON file, else migrates the old
    c:\\Temp text file once, else returns the built-in defaults."""
    number, name = FALLBACK_NUMBER, FALLBACK_NAME
    try:
        if os.path.exists(SETTINGS_FILE):
            with open(SETTINGS_FILE, 'r') as f:
                data = json.load(f)
            number = data.get('sheet_number') or number
            name = data.get('sheet_name') or name
        elif os.path.exists(LEGACY_FILE):
            with open(LEGACY_FILE, 'r') as f:
                old = [line.rstrip() for line in f.readlines()]
            if len(old) > 0 and old[0]:
                number = old[0]
            if len(old) > 1 and old[1]:
                name = old[1]
    except Exception:
        pass
    return number, name


def save_defaults(number, name):
    """Never let a settings problem stop the tool."""
    try:
        if not os.path.exists(SETTINGS_DIR):
            os.makedirs(SETTINGS_DIR)
        with open(SETTINGS_FILE, 'w') as f:
            json.dump({'sheet_number': number, 'sheet_name': name}, f, indent=2)
    except Exception:
        pass


INVALID_NAME_CHARS = set('\\:{}[]|;<>?`~')


def find_invalid_chars(text):
    return sorted(set(c for c in text if c in INVALID_NAME_CHARS))


def next_available_number(number, taken):
    """Increment the trailing digits (keeping zero padding) until the number is free.
    taken must hold lowercase sheet numbers."""
    m = re.match(r'^(.*?)(\d+)$', number)
    if not m:
        candidate = number + '-1'
        i = 1
        while candidate.lower() in taken:
            i += 1
            candidate = '{}-{}'.format(number, i)
        return candidate
    prefix, digits = m.group(1), m.group(2)
    n = int(digits)
    while True:
        n += 1
        candidate = prefix + str(n).zfill(len(digits))
        if candidate.lower() not in taken:
            return candidate


class SketchDataForm(Window):
    def __init__(self, default_number, default_name, taken_numbers):
        self.snumber = None
        self.sname = None
        self.taken_numbers = taken_numbers
        self.InitializeComponents(default_number, default_name)

    def InitializeComponents(self, default_number, default_name):
        self.Title = "Sketch Data"
        self.Width = 325
        self.Height = 260
        self.MinWidth = 325
        self.MinHeight = 260
        self.ResizeMode = ResizeMode.NoResize
        self.WindowStartupLocation = WindowStartupLocation.CenterScreen
        self.Topmost = True

        grid = Grid()
        grid.Margin = Thickness(10)

        for i in range(6):
            row = RowDefinition()
            row.Height = GridLength.Auto
            grid.RowDefinitions.Add(row)

        grid.RowDefinitions.Add(RowDefinition(Height=GridLength(1, GridUnitType.Star)))
        grid.ColumnDefinitions.Add(ColumnDefinition())

        self.label1 = WpfLabel()
        self.label1.Content = "Sheet Number:"
        self.label1.FontFamily = FontFamily("Arial")
        self.label1.FontSize = 14
        self.label1.Margin = Thickness(0, 0, 0, 4)
        Grid.SetRow(self.label1, 0)
        grid.Children.Add(self.label1)

        self.textBox1 = WpfTextBox()
        self.textBox1.Text = default_number
        self.textBox1.Height = 24
        self.textBox1.FontFamily = FontFamily("Arial")
        self.textBox1.FontSize = 12
        self.textBox1.Margin = Thickness(0, 0, 0, 8)
        Grid.SetRow(self.textBox1, 1)
        grid.Children.Add(self.textBox1)

        self.label2 = WpfLabel()
        self.label2.Content = "Sheet / View Name:"
        self.label2.FontFamily = FontFamily("Arial")
        self.label2.FontSize = 14
        self.label2.Margin = Thickness(0, 0, 0, 4)
        Grid.SetRow(self.label2, 2)
        grid.Children.Add(self.label2)

        self.textBox2 = WpfTextBox()
        self.textBox2.Text = default_name
        self.textBox2.Height = 24
        self.textBox2.FontFamily = FontFamily("Arial")
        self.textBox2.FontSize = 12
        self.textBox2.Margin = Thickness(0, 0, 0, 10)
        Grid.SetRow(self.textBox2, 3)
        grid.Children.Add(self.textBox2)

        self.error_text = WpfLabel()
        self.error_text.Content = ""
        self.error_text.FontFamily = FontFamily("Arial")
        self.error_text.FontSize = 11
        self.error_text.Foreground = Brushes.Black
        self.error_text.Margin = Thickness(0, 0, 0, 2)
        Grid.SetRow(self.error_text, 4)
        grid.Children.Add(self.error_text)

        self.textBox1.TextChanged += self.clear_error
        self.textBox2.TextChanged += self.clear_error

        button_panel = UniformGrid()
        button_panel.Columns = 2
        button_panel.HorizontalAlignment = HorizontalAlignment.Center
        button_panel.Margin = Thickness(0, 5, 0, 0)

        self.ok_button = WpfButton()
        self.ok_button.Content = "Set Data"
        self.ok_button.FontFamily = FontFamily("Arial")
        self.ok_button.FontSize = 12
        self.ok_button.Height = 28
        self.ok_button.Margin = Thickness(5, 0, 5, 0)
        self.ok_button.Click += self.on_ok
        button_panel.Children.Add(self.ok_button)

        self.cancel_button = WpfButton()
        self.cancel_button.Content = "Cancel"
        self.cancel_button.FontFamily = FontFamily("Arial")
        self.cancel_button.FontSize = 12
        self.cancel_button.Height = 28
        self.cancel_button.Margin = Thickness(5, 0, 5, 0)
        self.cancel_button.Background = Brushes.LightGray
        self.cancel_button.Click += self.on_cancel
        button_panel.Children.Add(self.cancel_button)

        Grid.SetRow(button_panel, 5)
        grid.Children.Add(button_panel)

        self.Content = grid
        self.Loaded += self.on_loaded

    def on_loaded(self, sender, args):
        self.textBox1.Focus()
        self.textBox1.SelectAll()

    def clear_error(self, sender, args):
        self.error_text.Content = ""

    def show_error(self, message, box):
        self.error_text.Content = message
        box.Focus()
        box.SelectAll()

    def on_ok(self, sender, args):
        number = self.textBox1.Text.strip()
        name = self.textBox2.Text.strip()

        if not number:
            self.show_error("Sheet number cannot be blank.", self.textBox1)
            return
        bad = find_invalid_chars(number)
        if bad:
            self.show_error("Sheet number cannot contain: {}".format(" ".join(bad)), self.textBox1)
            return
        if number.lower() in self.taken_numbers:
            suggestion = next_available_number(number, self.taken_numbers)
            self.textBox1.Text = suggestion
            self.show_error("{} is already used. Next free number entered: {}".format(number, suggestion), self.textBox1)
            return

        if not name:
            self.show_error("Sheet / view name cannot be blank.", self.textBox2)
            return
        bad = find_invalid_chars(name)
        if bad:
            self.show_error("Name cannot contain: {}".format(" ".join(bad)), self.textBox2)
            return

        self.snumber = number
        self.sname = name
        self.DialogResult = True
        self.Close()

    def on_cancel(self, sender, args):
        self.DialogResult = False
        self.Close()


class TitleblockSelectionFilter(Window):
    def __init__(self, titleblocks):
        self.selected_titleblock = None
        self.titleblock_list = sorted(
            titleblocks,
            key=lambda x: "{} - {}".format(
                x.FamilyName,
                x.get_Parameter(Autodesk.Revit.DB.BuiltInParameter.SYMBOL_NAME_PARAM).AsString()
            )
        )
        self.radio_buttons = []
        self.InitializeComponents()

    def InitializeComponents(self):
        self.Title = "Select Titleblock"
        self.Width = 425
        self.Height = 500
        self.MinWidth = 425
        self.MinHeight = 500
        self.ResizeMode = ResizeMode.NoResize
        self.WindowStartupLocation = WindowStartupLocation.CenterScreen

        grid = Grid()
        grid.Margin = Thickness(8)

        for i in range(4):
            row = RowDefinition()
            if i == 2:
                row.Height = GridLength(1, GridUnitType.Star)
            else:
                row.Height = GridLength.Auto
            grid.RowDefinitions.Add(row)

        grid.ColumnDefinitions.Add(ColumnDefinition())

        self.label = WpfLabel()
        self.label.Content = "Search and select titleblock:"
        self.label.FontFamily = FontFamily("Arial")
        self.label.FontSize = 16
        self.label.Margin = Thickness(0, 0, 0, 5)
        Grid.SetRow(self.label, 0)
        grid.Children.Add(self.label)

        self.search_box = WpfTextBox()
        self.search_box.Height = 24
        self.search_box.FontFamily = FontFamily("Arial")
        self.search_box.FontSize = 12
        self.search_box.Margin = Thickness(0, 0, 0, 5)
        self.search_box.TextChanged += self.search_changed
        Grid.SetRow(self.search_box, 1)
        grid.Children.Add(self.search_box)

        self.item_panel = StackPanel()
        scroll_viewer = ScrollViewer()
        scroll_viewer.Content = self.item_panel
        scroll_viewer.VerticalScrollBarVisibility = ScrollBarVisibility.Auto
        scroll_viewer.Margin = Thickness(0, 0, 0, 5)
        Grid.SetRow(scroll_viewer, 2)
        grid.Children.Add(scroll_viewer)

        button_container = Grid()
        button_panel = UniformGrid()
        button_panel.Columns = 2
        button_panel.HorizontalAlignment = HorizontalAlignment.Center
        button_panel.VerticalAlignment = VerticalAlignment.Bottom
        button_panel.Margin = Thickness(0, 5, 0, 0)

        self.select_button = WpfButton()
        self.select_button.Content = "Select"
        self.select_button.FontFamily = FontFamily("Arial")
        self.select_button.FontSize = 12
        self.select_button.Height = 28
        self.select_button.Margin = Thickness(5, 0, 5, 0)
        self.select_button.Click += self.select_clicked
        button_panel.Children.Add(self.select_button)

        self.cancel_button = WpfButton()
        self.cancel_button.Content = "Cancel"
        self.cancel_button.FontFamily = FontFamily("Arial")
        self.cancel_button.FontSize = 12
        self.cancel_button.Height = 28
        self.cancel_button.Margin = Thickness(5, 0, 5, 0)
        self.cancel_button.Background = Brushes.LightGray
        self.cancel_button.Click += self.cancel_clicked
        button_panel.Children.Add(self.cancel_button)

        button_container.Children.Add(button_panel)
        Grid.SetRow(button_container, 3)
        grid.Children.Add(button_container)

        self.Content = grid
        self.update_items(self.titleblock_list)

    def update_items(self, titleblocks):
        self.item_panel.Children.Clear()
        self.radio_buttons = []

        for tb in titleblocks:
            family_name = tb.FamilyName
            type_name = tb.get_Parameter(Autodesk.Revit.DB.BuiltInParameter.SYMBOL_NAME_PARAM).AsString()
            display_name = "{} - {}".format(family_name, type_name)

            radio = RadioButton()
            radio.Content = display_name.replace("_", "__")
            radio.Tag = tb
            radio.GroupName = "TitleblockGroup"
            radio.FontFamily = FontFamily("Arial")
            radio.FontSize = 12
            radio.Margin = Thickness(2)
            radio.Checked += self.radio_checked

            if self.selected_titleblock and self.selected_titleblock.Id == tb.Id:
                radio.IsChecked = True

            self.item_panel.Children.Add(radio)
            self.radio_buttons.append(radio)

    def search_changed(self, sender, args):
        search_text = self.search_box.Text.lower().strip()
        if search_text:
            filtered = [
                tb for tb in self.titleblock_list
                if search_text in tb.FamilyName.lower()
                or search_text in tb.get_Parameter(Autodesk.Revit.DB.BuiltInParameter.SYMBOL_NAME_PARAM).AsString().lower()
            ]
        else:
            filtered = self.titleblock_list
        self.update_items(filtered)

    def radio_checked(self, sender, args):
        self.selected_titleblock = sender.Tag

    def select_clicked(self, sender, args):
        self.DialogResult = True
        self.Close()

    def cancel_clicked(self, sender, args):
        self.DialogResult = False
        self.Close()


def get_unique_view_name(doc, base_name):
    # Sheets do not share the view name space, so they are skipped.
    # Compare case-insensitively because Revit treats "Sketch" and "SKETCH" as duplicates.
    existing_names = set()
    for view in fec(doc).OfClass(Autodesk.Revit.DB.View).ToElements():
        if isinstance(view, ViewSheet):
            continue
        try:
            existing_names.add(view.Name.lower())
        except:
            pass

    if base_name.lower() not in existing_names:
        return base_name

    i = 1
    while True:
        candidate = "{} ({})".format(base_name, i)
        if candidate.lower() not in existing_names:
            return candidate
        i += 1


def enable_annotation_crop(view):
    # [CONFIRM] VIEWER_ANNOTATION_CROP_ACTIVE on all view types used (plan, section, detail, 3D)
    p = view.get_Parameter(Autodesk.Revit.DB.BuiltInParameter.VIEWER_ANNOTATION_CROP_ACTIVE)
    if p is not None and not p.IsReadOnly:
        p.Set(1)


default_number, default_name = load_defaults()

taken_numbers = set(
    sheet.SheetNumber.lower()
    for sheet in fec(doc).OfClass(ViewSheet).ToElements()
)

form = SketchDataForm(default_number, default_name, taken_numbers)
result = form.ShowDialog()

if result and form.snumber is not None:
    snumber = form.snumber
    sname = form.sname
    unique_view_name = get_unique_view_name(doc, sname)

    if snumber.lower() in taken_numbers:
        TaskDialog.Show("Error", "Sheet Number {} already exists.".format(snumber))
        sys.exit()

    titleblocks = fec(doc).OfCategory(BuiltInCategory.OST_TitleBlocks).WhereElementIsElementType().ToElements()
    if not titleblocks:
        TaskDialog.Show("Error", "No title blocks found in the document.")
        sys.exit()

    tb_form = TitleblockSelectionFilter(titleblocks)
    if not tb_form.ShowDialog() or not tb_form.selected_titleblock:
        TaskDialog.Show("Error", "No title block selected.")
        sys.exit()

    selected_titleblock = tb_form.selected_titleblock

    if str(curview.ViewType) == 'FloorPlan':
        try:
            pickedBox = uidoc.Selection.PickBox(PickBoxStyle.Directional, "Select area for sketch")
        except Autodesk.Revit.Exceptions.OperationCanceledException:
            sys.exit()
        Maxx = pickedBox.Max.X
        Maxy = pickedBox.Max.Y
        Minx = pickedBox.Min.X
        Miny = pickedBox.Min.Y

        newmaxx = max(Maxx, Minx)
        newmaxy = max(Maxy, Miny)
        newminx = min(Maxx, Minx)
        newminy = min(Maxy, Miny)

        bbox = BoundingBoxXYZ()
        bbox.Max = XYZ(newmaxx, newmaxy, 0)
        bbox.Min = XYZ(newminx, newminy, 0)

        t = Transaction(doc, 'Create Sketch')
        try:
            t.Start()

            SHEET = ViewSheet.Create(doc, selected_titleblock.Id)
            SHEET.Name = sname
            SHEET.SheetNumber = snumber

            newView = curview.Duplicate(ViewDuplicateOption.WithDetailing)
            getnewview = doc.GetElement(newView)
            getnewview.Name = unique_view_name
            getnewview.get_Parameter(Autodesk.Revit.DB.BuiltInParameter.VIEWER_VOLUME_OF_INTEREST_CROP).Set(ElementId.InvalidElementId)
            getnewview.CropBoxActive = True
            getnewview.CropBoxVisible = True
            enable_annotation_crop(getnewview)
            getnewview.CropBox = bbox

            x = SHEET.Outline.Max.Add(SHEET.Outline.Min).Divide(2.0)[0]
            y = SHEET.Outline.Max.Add(SHEET.Outline.Min).Divide(2.0)[1]
            ViewLocation = XYZ(x, y, 0.0)

            NEWSHEET = Viewport.Create(doc, SHEET.Id, newView, ViewLocation)
            t.Commit()
        except Exception as ex:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            TaskDialog.Show("Error", "Sketch was not created. No changes were made.\n\n{}".format(ex))
            sys.exit()
        uidoc.RequestViewChange(SHEET)

    else:
        t = Transaction(doc, 'Create Sketch')
        try:
            t.Start()

            SHEET = ViewSheet.Create(doc, selected_titleblock.Id)
            SHEET.Name = sname
            SHEET.SheetNumber = snumber

            newView = curview.Duplicate(ViewDuplicateOption.WithDetailing)
            getnewview = doc.GetElement(newView)
            getnewview.Name = unique_view_name
            getnewview.get_Parameter(Autodesk.Revit.DB.BuiltInParameter.VIEWER_VOLUME_OF_INTEREST_CROP).Set(ElementId.InvalidElementId)
            getnewview.CropBoxActive = True
            getnewview.CropBoxVisible = True
            enable_annotation_crop(getnewview)

            x = SHEET.Outline.Max.Add(SHEET.Outline.Min).Divide(2.0)[0]
            y = SHEET.Outline.Max.Add(SHEET.Outline.Min).Divide(2.0)[1]
            ViewLocation = XYZ(x, y, 0.0)

            NEWSHEET = Viewport.Create(doc, SHEET.Id, newView, ViewLocation)
            t.Commit()
        except Exception as ex:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            TaskDialog.Show("Error", "Sketch was not created. No changes were made.\n\n{}".format(ex))
            sys.exit()
        uidoc.RequestViewChange(SHEET)

    save_defaults(snumber, sname)