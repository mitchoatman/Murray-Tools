# Tag Point Number

Adds a tag showing the TS_Point_Number value to the points and fixtures in the active view, so the point numbers show on the drawing without tagging each one by hand. The tool also spaces the tags so they do not sit on top of each other.

---

## Before you start

1. Open a **2D view**, for example a plan view. The tool does not work in a 3D view.
2. Make sure the elements are visible in the view. The tool only looks at what is visible.

---

## Quick start

1. Click **Tag Point Number**. A window lists every point number found in the view.
2. Select the point numbers you want, then click **Tag Selected**.
3. Or click **Fence** and pick the elements in the view.
4. Check the tags in the view.

---

## The window

* **Search Point Number:** type to narrow the list to numbers that contain what you typed.
* **Select Points to Tag:** the list of point numbers, in natural order (1, 2, 10). Hold **Ctrl** or **Shift** to select more than one.
* **Select All:** selects every number in the list.
* **Include Leader:** ticked by default. Clear it for tags with no leader.
* **Tag Selected:** tags every element in the view with a selected point number. If nothing is selected, nothing happens.
* **Fence:** closes the window so you can pick elements in the view.

  * If you already had elements selected in Revit, the tool uses them and does not ask you to pick.
  * Otherwise, select the elements, then click **Finish**. Use a window or click each one.
  * Only elements in the view with a TS_Point_Number value are tagged. Anything else you select is ignored.
  * Press **Esc** to cancel.
* **Cancel:** closes the window without tagging.

---

## What gets tagged

* Pipe Accessories, Plumbing Fixtures, Structural Stiffeners, Generic Models, and Duct Accessories.
* Only elements with a value in TS_Point_Number. Nested family parts are not included, only the parent family.
* If no element in the view has a point number, a message says so and the tool stops.

---

## Notes

- Each tag is horizontal and shows the point number.
- If the tag family is not in the project, the tool loads it.
- Elements that already have a tag in the view are skipped, so running the tool again does not add duplicate tags.
- The tool moves each tag to a nearby open spot so it does not overlap other tags. The overlap check is an estimate based on the tag text length, so move any tags that still overlap by hand. If no open spot is found, the tag stays at the element.
- A Windows notification near the system clock says "Tagging Complete" and shows how many elements were tagged. A count of 0 means everything you chose was already tagged. If no notification appears, check the view for the tags.
- All the tags go in as one step, so one **Undo** removes them all.
- Check every tag against the point numbers in the model or layout data before the view is placed on a sheet or sent to another trade.