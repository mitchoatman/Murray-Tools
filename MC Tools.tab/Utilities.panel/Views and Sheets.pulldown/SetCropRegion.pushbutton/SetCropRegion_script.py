# -*- coding: UTF-8 -*-
# DRAFT. Items marked [CONFIRM] need a test before field use.
import Autodesk
from Autodesk.Revit.DB import FilteredElementCollector, BoundingBoxXYZ, XYZ, Transaction, Transform, BuiltInParameter
from Autodesk.Revit.UI.Selection import PickBoxStyle
from Autodesk.Revit.UI import TaskDialog

# Define the active Revit document and view
doc = __revit__.ActiveUIDocument.Document
uidoc = __revit__.ActiveUIDocument
curview = doc.ActiveView

PLAN_TYPES = ['FloorPlan', 'CeilingPlan']
SECTION_TYPES = ['Section']  # add 'Detail' or 'Elevation' here if wanted

view_type = str(curview.ViewType)

# Check if the active view is a Floor Plan, Ceiling Plan or Section
if view_type in PLAN_TYPES or view_type in SECTION_TYPES:
    # Prompt the user to select a box area
    pickedBox = uidoc.Selection.PickBox(PickBoxStyle.Directional, "Select area for sketch")
    newmax = pickedBox.Max
    newmin = pickedBox.Min

    # Check if view is set to True North
    def is_true_north(view):
        orient_param = view.get_Parameter(BuiltInParameter.PLAN_VIEW_NORTH)
        return orient_param and orient_param.AsInteger() == 1  # 1 = True North

    # Adjust crop box based on view orientation (plan views, unchanged)
    def adjust_crop_box(view, max_pt, min_pt):
        # Initialize min and max points
        adj_max = XYZ(max_pt.X, max_pt.Y, 0)
        adj_min = XYZ(min_pt.X, min_pt.Y, 0)

        if is_true_north(view) and view.CropBox.Transform:
            # Transform view coordinates to model space using view's transform
            transform = view.CropBox.Transform.Inverse
            adj_max = transform.OfPoint(adj_max)
            adj_min = transform.OfPoint(adj_min)

        # Ensure min/max ordering
        corrected_min = XYZ(min(adj_min.X, adj_max.X), min(adj_min.Y, adj_max.Y), 0)
        corrected_max = XYZ(max(adj_min.X, adj_max.X), max(adj_min.Y, adj_max.Y), 0)

        # Create adjusted bounding box
        adjusted_bbox = BoundingBoxXYZ()
        adjusted_bbox.Min = corrected_min
        adjusted_bbox.Max = corrected_max
        adjusted_bbox.Transform = Transform.Identity

        return adjusted_bbox

    # Section views: convert the picked world points into the section's local
    # crop box space. Keep the existing transform and the existing depth
    # (Min.Z / Max.Z = far clip), so only the width and height change.
    def adjust_section_crop_box(view, max_pt, min_pt):
        old_bbox = view.CropBox
        inv = old_bbox.Transform.Inverse
        p1 = inv.OfPoint(min_pt)
        p2 = inv.OfPoint(max_pt)

        new_bbox = BoundingBoxXYZ()
        new_bbox.Transform = old_bbox.Transform
        new_bbox.Min = XYZ(min(p1.X, p2.X), min(p1.Y, p2.Y), old_bbox.Min.Z)
        new_bbox.Max = XYZ(max(p1.X, p2.X), max(p1.Y, p2.Y), old_bbox.Max.Z)
        return new_bbox

    # Start a transaction to apply the changes
    t = Transaction(doc, 'Set Crop Box for Active View')
    t.Start()
    try:
        # Set the crop box properties for the active view
        if view_type in SECTION_TYPES:
            adjusted_bbox = adjust_section_crop_box(curview, newmax, newmin)
        else:
            adjusted_bbox = adjust_crop_box(curview, newmax, newmin)
        curview.CropBox = adjusted_bbox
        curview.CropBoxActive = True
        curview.CropBoxVisible = True
        t.Commit()
    except Exception as ex:
        t.RollBack()
        TaskDialog.Show("Error", "Crop box not changed: {}".format(ex))
else:
    TaskDialog.Show("Error", "Active view is not a Floor Plan, Ceiling Plan or Section view.")