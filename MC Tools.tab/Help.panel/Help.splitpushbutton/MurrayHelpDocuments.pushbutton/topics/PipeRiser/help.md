# Pipe Riser

Places Pipe Riser families on vertical fabrication pipe, sized to the pipe, so riser locations can be seen, scheduled, and coordinated.

There are two ways to run it: **Click** to place risers where vertical pipe crosses a level, or **Shift+Click** to pick specific pipe and place a riser on each at the current view's level.

---

## Before you start

1. Model the vertical fabrication pipe and set the levels.
2. For **Click**, open a **Floor Plan** or a **3D view**.
3. For **Shift+Click**, open a **plan view** for the level you want. It does not work in a 3D view.

---

## Quick start: Click

1. Select the fabrication pipe you want, or select nothing to use all fabrication pipe in the view.
2. Click **Pipe Riser**. No window opens.
3. Read the **Pipe Riser** message.

How it works:

* Only **vertical** pipe is used. Other parts are counted as skipped.
* A riser is placed at each level the pipe passes through.

  * **Floor Plan:** that plan's level only.
  * **3D view:** every level. If a section box is on, only the levels and pipe inside it.
* If a riser is already at the same spot, the tool does not place another or update the old one.

---

## Quick start: Shift+Click

1. Open a plan view for the level.
2. **Shift+Click** **Pipe Riser**.
3. Select the vertical, straight fabrication pipe, then finish the selection.
4. Read the **Result** message.

How it works:

* One riser is placed on each selected pipe, at the center of the pipe and at the elevation of the current view's level.
* If a riser is already at that spot, the tool updates its diameter instead of placing a new one.
* The tool does not check that the pipe passes through the level. Check the levels yourself.

---

## What gets set

* The riser **Diameter** is set from the pipe size.
* With **Click**, the **Schedule Level** is set, and these are filled in from the pipe: FP_Product Entry, FP_Service Name, and FP_Service Abbreviation.
* If the Pipe Riser family is not in the project, the tool loads it.

---

## The result message

* **Click:** how many risers were placed, how many non-vertical parts were skipped, and up to 10 warnings.
* **Shift+Click:** how many were placed, how many existing risers were updated, and counts for pipe with no location, diameters that could not be set, and placements that failed.

---

## Notes

- All risers from one run go in as one step, so one **Undo** removes them all.
- Read the message every time. A count of 0 with **Click** usually means the pipe is not vertical, does not cross a level in the view, or a riser is already in place.
- If something fails, the message names the problem, for example not in a Floor Plan or 3D view, or the Pipe Riser family file missing.
- Check riser locations, levels, and sizes against the model before use for coordination or before sending to another trade.