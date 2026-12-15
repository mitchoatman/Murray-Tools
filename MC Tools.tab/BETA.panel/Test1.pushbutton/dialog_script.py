# DRAFT. Items marked [CONFIRM] need a test before field use.
# Writes nominal volume (gallons) of selected Fabrication pipe straights into each part's Comments.
# Volume basis: nominal diameter ('Main Primary Diameter') x 'Length'. No wall thickness, no fittings.
import Autodesk
from Autodesk.Revit import DB
from Autodesk.Revit.DB import Transaction
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from Autodesk.Revit.UI import TaskDialog
import math
import sys

doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument

CUBIC_IN_PER_GAL = 231.0

class PipeworkSelectionFilter(ISelectionFilter):
    def __init__(self, category_id):
        self.category_id = category_id

    def AllowElement(self, element):
        return bool(element.Category and element.Category.Id == self.category_id)

    def AllowReference(self, reference, point):
        return False

def select_pipes():
    try:
        cat_id = DB.Category.GetCategory(doc, DB.BuiltInCategory.OST_FabricationPipework).Id
        refs = uidoc.Selection.PickObjects(
            ObjectType.Element, PipeworkSelectionFilter(cat_id),
            "Select MEP Fabrication Pipes")
        return [doc.GetElement(r.ElementId) for r in refs]
    except Autodesk.Revit.Exceptions.OperationCanceledException:
        TaskDialog.Show("Selection Cancelled", "Select at least one MEP Fabrication Pipe to continue.")
        sys.exit()
    except Exception as e:
        TaskDialog.Show("Error", "An unexpected error occurred during selection: " + str(e))
        sys.exit()

def get_double(element, name):
    p = element.LookupParameter(name)
    return p.AsDouble() if p else None

def get_comments_param(element):
    # [CONFIRM] Comments on Fabrication parts: built-in instance comments, fallback by name
    p = element.get_Parameter(DB.BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
    if p is None:
        p = element.LookupParameter("Comments")
    return p

def nominal_gallons(pipe):
    dia_ft = get_double(pipe, "Main Primary Diameter")
    len_ft = get_double(pipe, "Length")
    if not dia_ft or not len_ft:
        return None
    radius_in = dia_ft * 12.0 / 2.0
    volume_in3 = math.pi * radius_in * radius_in * (len_ft * 12.0)
    return volume_in3 / CUBIC_IN_PER_GAL

pipes = select_pipes()

t = Transaction(doc, "Write Pipe Gallons to Comments")
t.Start()
try:
    for pipe in pipes:
        gal = nominal_gallons(pipe)
        if gal is None:
            continue
        cp = get_comments_param(pipe)
        if cp is None or cp.IsReadOnly:
            continue
        cp.Set("{:.2f}".format(gal))
    t.Commit()
except Exception as e:
    t.RollBack()
    TaskDialog.Show("Error", "Rolled back. " + str(e))
    sys.exit()