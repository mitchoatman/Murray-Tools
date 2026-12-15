# Move Control Point

Moves a group of Generic Model elements, such as control points, by the same X and Y distance in one step. Use it to shift points that were placed or imported off by a known amount.

Only elements in the Generic Models category can be selected, so the tool moves any generic model element, not only Control Point families.

---

## Quick start

1. Open the view that shows the points you want to move.
2. Click **Move Control Point**.
3. Drag a window around the points, from left to right, then finish the selection.
4. Type the **X Distance** and **Y Distance** in decimal feet.
5. Click **OK**.

---

## The window

The window remembers the last distances you used. It starts at 0 and 0 the first time.

* **X Distance (ft):** positive moves right, negative moves left.
* **Y Distance (ft):** positive moves up, negative moves down.
* **OK:** moves the selected elements. If you close the window without clicking OK, nothing is moved.

Enter distances as decimal feet, for example 2.5, -0.25, or 10. Do not use inches, fractions, or units. For 6 inches, enter 0.5.

---

## Notes

- Every selected element moves by the same distance, in X and Y only. The height does not change.
- All the elements move as one step, so one **Undo** puts them back.
- The tool shows no confirmation message. Check the points in the view.
- The distances are saved, so the next run starts with the same values. Check them before you click OK.
- If the points moved the wrong way, press **Undo** and run it again with the signs reversed.
- If you select nothing or cancel, a message appears and the tool stops. If a box has text that is not a number, a message asks for valid numbers.
- Check the new point locations against the control or layout data before they are used in the field or sent to another trade.