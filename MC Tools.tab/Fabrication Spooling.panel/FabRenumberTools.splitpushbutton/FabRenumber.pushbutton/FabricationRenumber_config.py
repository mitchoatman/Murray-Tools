# DRAFT. Items marked [CONFIRM] need a test before field use.
from itertools import compress
from System.Collections.Generic import List
from Autodesk.Revit.DB import Transaction, ElementId, OverrideGraphicSettings
from Autodesk.Revit.DB.Fabrication import FabricationPartCompareType
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from Autodesk.Revit.Exceptions import OperationCanceledException
import os, sys, json
import clr

clr.AddReference('System.Windows.Forms')
clr.AddReference('System.Drawing')

from System.Windows.Forms import Form, Label, TextBox, Button, CheckBox, DialogResult, FormStartPosition, FormBorderStyle
from System.Drawing import Point, Size, Font, FontStyle, Color

from Parameters.Get_Set_Params import set_parameter_by_name
from Parameters.Add_SharedParameters import Shared_Params

Shared_Params()

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument


def get_id_value(eid):
    # Revit 2024+ uses Value (64-bit); IntegerValue was removed in 2026.
    try:
        return eid.Value
    except AttributeError:
        return eid.IntegerValue


def show_selected_elements(elements):
    ids = List[ElementId]()
    for e in elements:
        if e:
            ids.Add(e.Id)
    uidoc.Selection.SetElementIds(ids)

def mark_element_as_picked(view, element):
    ogs = OverrideGraphicSettings()
    ogs.SetHalftone(True)
    try:
        ogs.SetSurfaceTransparency(70)
    except:
        pass
    view.SetElementOverrides(element.Id, ogs)

def reset_element_graphics(view, element_ids, original_overrides):
    for elid in element_ids:
        if elid in original_overrides:
            view.SetElementOverrides(elid, original_overrides[elid])
        else:
            view.SetElementOverrides(elid, OverrideGraphicSettings())


class CustomISelectionFilter(ISelectionFilter):
    def __init__(self, categories):
        self.categories = categories

    def AllowElement(self, e):
        return e.Category and e.Category.Name in self.categories

    def AllowReference(self, ref, point):
        return True


fabrication_categories = [
    "MEP Fabrication Hangers",
    "MEP Fabrication Pipework",
    "MEP Fabrication Ductwork"
]

IgnBool = [False] * 28

ignoreFields = List[FabricationPartCompareType]()
ignoreFields.Add(FabricationPartCompareType.CutType)
ignoreFields.Add(FabricationPartCompareType.Material)
ignoreFields.Add(FabricationPartCompareType.Specification)
ignoreFields.Add(FabricationPartCompareType.InsulationSpecification)
ignoreFields.Add(FabricationPartCompareType.MaterialGauge)
ignoreFields.Add(FabricationPartCompareType.DuctFacing)
ignoreFields.Add(FabricationPartCompareType.Insulation)
ignoreFields.Add(FabricationPartCompareType.Notes)
ignoreFields.Add(FabricationPartCompareType.Filename)
ignoreFields.Add(FabricationPartCompareType.Description)
ignoreFields.Add(FabricationPartCompareType.CID)
ignoreFields.Add(FabricationPartCompareType.SkinMaterial)
ignoreFields.Add(FabricationPartCompareType.SkinGauge)
ignoreFields.Add(FabricationPartCompareType.Section)
ignoreFields.Add(FabricationPartCompareType.Status)
ignoreFields.Add(FabricationPartCompareType.Service)
ignoreFields.Add(FabricationPartCompareType.Pallet)
ignoreFields.Add(FabricationPartCompareType.BoxNo)
ignoreFields.Add(FabricationPartCompareType.OrderNo)
ignoreFields.Add(FabricationPartCompareType.Drawing)
ignoreFields.Add(FabricationPartCompareType.Zone)
ignoreFields.Add(FabricationPartCompareType.ETag)
ignoreFields.Add(FabricationPartCompareType.Alt)
ignoreFields.Add(FabricationPartCompareType.Spool)
ignoreFields.Add(FabricationPartCompareType.Alias)
ignoreFields.Add(FabricationPartCompareType.PCFKey)
ignoreFields.Add(FabricationPartCompareType.CustomData)
ignoreFields.Add(FabricationPartCompareType.ButtonAlias)

Bool_List = [
    'CutType', 'Material', 'Specification', 'InsulationSpecification', 'MaterialGauge',
    'DuctFacing', 'Insulation', 'Notes', 'Filename', 'Description', 'CID', 'SkinMaterial',
    'SkinGauge', 'Section', 'Status', 'Service', 'Pallet', 'BoxNo', 'OrderNo', 'Drawing',
    'Zone', 'ETag', 'Alt', 'Spool', 'Alias', 'PCFKey', 'CustomData', 'ButtonAlias'
]

folder_name = "c:\\Temp"
ignore_filepath = os.path.join(folder_name, 'Ribbon_FabRenumberOPS.json')
if not os.path.exists(folder_name):
    os.makedirs(folder_name)

# Read ignored fields from JSON
ignorebools = []
if os.path.exists(ignore_filepath):
    try:
        with open(ignore_filepath, 'r') as f:
            data = json.load(f)
            if isinstance(data, list):
                ignorebools = data
    except Exception:
        ignorebools = []

indices = [Bool_List.index(item) for item in ignorebools if item in Bool_List]
for index in indices:
    IgnBool[index] = True

IgnFld = list(compress(ignoreFields, IgnBool))


def show_ignore_fields_dialog():
    from pyrevit import forms

    folder_name = "c:\\Temp"
    filepath = os.path.join(folder_name, 'Ribbon_FabRenumberOPS.json')

    if not os.path.exists(folder_name):
        os.makedirs(folder_name)

    ignorebools = []
    if os.path.exists(filepath):
        try:
            with open(filepath, 'r') as f:
                data = json.load(f)
                if isinstance(data, list):
                    ignorebools = data
        except Exception:
            ignorebools = []

    ops = [forms.TemplateListItem(item, checked=(item in ignorebools)) for item in Bool_List]

    ignorebools = forms.SelectFromList.show(
        ops,
        title='IgnoreField Options',
        multiselect=True,
        button_name='Select IgnoreField(s)'
    )

    if ignorebools is None:
        ignorebools = []

    try:
        with open(filepath, 'w') as f:
            json.dump(ignorebools, f, indent=4)
    except Exception as e:
        print("Failed to save JSON options: {}".format(e))

    return ignorebools


class RenumberForm(Form):
    def __init__(self, prefix, start_num, checkboxdef):
        self.Text = 'Renumber Fabrication Parts'
        self.Size = Size(290, 270)
        self.FormBorderStyle = FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False
        self.StartPosition = FormStartPosition.CenterScreen

        self.label_prefix = Label()
        self.label_prefix.Text = 'Prefix and Separator:'
        self.label_prefix.ForeColor = Color.Black
        self.label_prefix.Font = Font("Arial", 10, FontStyle.Bold)
        self.label_prefix.Location = Point(10, 20)
        self.label_prefix.Size = Size(110, 40)
        self.Controls.Add(self.label_prefix)

        self.textbox_prefix = TextBox()
        self.textbox_prefix.Text = prefix
        self.textbox_prefix.Location = Point(125, 20)
        self.textbox_prefix.Size = Size(125, 40)
        self.textbox_prefix.Name = 'prefix'
        self.Controls.Add(self.textbox_prefix)

        self.label_startnum = Label()
        self.label_startnum.Text = 'Enter Start Number:'
        self.label_startnum.ForeColor = Color.Black
        self.label_startnum.Font = Font("Arial", 10, FontStyle.Bold)
        self.label_startnum.Location = Point(10, 70)
        self.label_startnum.Size = Size(110, 40)
        self.Controls.Add(self.label_startnum)

        self.textbox_startnum = TextBox()
        self.textbox_startnum.Text = start_num
        self.textbox_startnum.Location = Point(125, 70)
        self.textbox_startnum.Size = Size(125, 40)
        self.textbox_startnum.Name = 'StrtNum'
        self.Controls.Add(self.textbox_startnum)

        self.checkbox_same = CheckBox()
        self.checkbox_same.Text = 'Same Number for Identical Parts'
        self.checkbox_same.Checked = checkboxdef
        self.checkbox_same.ForeColor = Color.Black
        self.checkbox_same.Font = Font("Arial", 10, FontStyle.Regular)
        self.checkbox_same.Location = Point(10, 120)
        self.checkbox_same.AutoSize = True
        self.checkbox_same.Name = 'checkboxvalue'
        self.Controls.Add(self.checkbox_same)

        self.button_ignore = Button()
        self.button_ignore.Text = 'Ignore Fields'
        self.button_ignore.ForeColor = Color.Black
        self.button_ignore.Font = Font("Arial", 10, FontStyle.Regular)
        self.button_ignore.Location = Point(10, 150)
        self.button_ignore.Size = Size(250, 30)
        self.button_ignore.Click += self.on_ignore_click
        self.Controls.Add(self.button_ignore)

        self.button_select = Button()
        self.button_select.Text = 'Select Element(s)'
        self.button_select.ForeColor = Color.Black
        self.button_select.Font = Font("Arial", 10, FontStyle.Regular)
        self.button_select.Location = Point(10, 190)
        self.button_select.Size = Size(250, 30)
        self.button_select.Click += self.on_select_click
        self.Controls.Add(self.button_select)

        self.values = {}

    def on_ignore_click(self, sender, args):
        global IgnBool, IgnFld
        ignorebools = show_ignore_fields_dialog()
        IgnBool = [False] * 28
        indices = [Bool_List.index(item) for item in ignorebools if item in Bool_List]
        for index in indices:
            IgnBool[index] = True
        IgnFld = list(compress(ignoreFields, IgnBool))
        self.values['ignorebools'] = ignorebools

    def on_select_click(self, sender, args):
        self.values = {
            'prefix': self.textbox_prefix.Text,
            'StrtNum': self.textbox_startnum.Text,
            'checkboxvalue': self.checkbox_same.Checked
        }
        self.DialogResult = DialogResult.OK
        self.Close()


filepath = os.path.join(folder_name, 'Ribbon_FabRenumber.json')

default_config = {
    "prefix": "pre",
    "start_num": "num",
    "same_num_for_identical": False
}

if not os.path.exists(filepath):
    with open(filepath, 'w') as f:
        json.dump(default_config, f, indent=4)

config_data = dict(default_config)
try:
    with open(filepath, 'r') as f:
        loaded = json.load(f)
        if isinstance(loaded, dict):
            config_data.update(loaded)
except Exception:
    pass

prefix_val = str(config_data.get("prefix", "pre"))
start_num_val = str(config_data.get("start_num", "num"))
checkboxdef = bool(config_data.get("same_num_for_identical", False))

form = RenumberForm(prefix_val, start_num_val, checkboxdef)
if form.ShowDialog() != DialogResult.OK:
    sys.exit()

valuepre = form.values.get('prefix', prefix_val)
value = form.values.get('StrtNum', start_num_val)
snfip = form.values.get('checkboxvalue', checkboxdef)

start_number = int(value)
Fill_length = len(value)

Fhangers1 = []
Fhangers2 = []
unique_elements = {}
active_view = doc.ActiveView
original_overrides = {}
picked_ids = []

while True:
    t = None
    try:
        picked_ref = uidoc.Selection.PickObject(
            ObjectType.Element,
            CustomISelectionFilter(fabrication_categories),
            "Select a Fabrication Part (Press ESC to finish)"
        )

        element = doc.GetElement(picked_ref.ElementId)
        Fhangers1.append(element)
        Fhangers2.append(element)

        t = Transaction(doc, 'Re-Number Fabrication Parts')
        t.Start()

        # save original graphics once
        if element.Id not in original_overrides:
            original_overrides[element.Id] = active_view.GetElementOverrides(element.Id)
            picked_ids.append(element.Id)

        if not snfip:
            num_to_assign = valuepre + str(start_number).zfill(Fill_length)
            set_parameter_by_name(element, 'Item Number', str(num_to_assign))
            set_parameter_by_name(element, 'STRATUS Item Number', str(num_to_assign))
            start_number += 1
        else:
            identical_elements = [n for n in Fhangers2 if element.IsSameAs(n, IgnFld)]

            num_to_assign = None
            for existing_elem in identical_elements[:-1]:
                existing_key = get_id_value(existing_elem.Id)
                if existing_key in unique_elements:
                    num_to_assign = unique_elements[existing_key]
                    break

            if num_to_assign is None:
                num_to_assign = valuepre + str(start_number).zfill(Fill_length)
                start_number += 1

            unique_elements[get_id_value(element.Id)] = num_to_assign

            set_parameter_by_name(element, 'Item Number', str(num_to_assign))
            set_parameter_by_name(element, 'STRATUS Item Number', str(num_to_assign))

        # visually mark picked element
        mark_element_as_picked(active_view, element)

        t.Commit()

        # keep picked elements selected too
        show_selected_elements(Fhangers1)

    except OperationCanceledException:
        break

    except Exception as ex:
        if t:
            try:
                t.RollBack()
            except:
                pass
        print("Error: {}".format(ex))
        break

# optional: remove halftone after user is done
t = Transaction(doc, 'Clear Picked Part Graphics')
t.Start()
reset_element_graphics(active_view, picked_ids, original_overrides)
t.Commit()

# Save updated user configuration back to JSON
updated_config = {
    "prefix": valuepre,
    "start_num": str(start_number).zfill(Fill_length),
    "same_num_for_identical": bool(snfip)
}

try:
    with open(filepath, 'w') as f:
        json.dump(updated_config, f, indent=4)
except Exception as e:
    print("Failed to save JSON config: {}".format(e))