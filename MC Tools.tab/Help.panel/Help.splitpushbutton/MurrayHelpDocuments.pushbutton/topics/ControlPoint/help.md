# Control Point

Places Control Point families in a plan view and fills in each point's **Point Number** and **Point Description**, so the points can be scheduled, tagged, and exported for layout.

There are two ways to run it: **Click** to place points by hand, or **Shift+Click** to place a point at every intersection of the grids you select.

---

## Before you start

1. Open a **plan view**. The tool does not work in a 3D view.
2. For grid intersections, make sure the grids you want are visible in the view.

---

## Quick start: place points by hand

1. Click **Control Point**.
2. Type the **Point Number** and **Point Description**. Both are required.
3. Click **Place**.
4. Click in the view to place each point.
5. Press **Esc** when you are done.

---

## Quick start: place points at grid intersections

1. **Shift+Click** **Control Point**.
2. Select 2 or more grid lines, then finish the selection.
3. Choose the **Point Number Mode**.
4. Type the **Point Description**. It is required.
5. Click **Place**. A message shows how many points were placed.

---

## The window

The window remembers your last entries.

* **Point Number:** the number written to the points you place by hand.
* **Point Description:** the description written to every point you place.
* **Point Number Mode** (grid method only): how the points are numbered.

  * **Append Grid Names** (default): the number is CP_ plus the two grid names, for example CP_A-3. The first name is the more vertical grid and the second is the more horizontal grid. The Point Number box is not used.
  * **Custom:** every point gets the number you type.
* **Place:** starts the placement. If you close the window without clicking Place, nothing is placed.

---

## Notes

- Every point placed in one hand-placement run gets the same Point Number. Run the tool again for each different number.
- If the Control Point family is not in the project, the tool loads it. It uses the CP type.
- Grid points all go in as one step, so one **Undo** removes them all.
- If the selected grids do not cross, a message says no intersections were found.
- Revit 2022 only: the first time the family is loaded, a message asks you to run the tool again.
- If a warning says a parameter was not found or is read-only, the points were placed but the number or description was not written. Check that TS_Point_Number and TS_Point_Description exist on the Control Point family as editable text parameters.
- Check the point locations against the control or layout data before they are used in the field or sent to another trade.