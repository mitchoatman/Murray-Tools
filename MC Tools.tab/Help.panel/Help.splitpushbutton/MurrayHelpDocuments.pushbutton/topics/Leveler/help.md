# Leveler

Sets the **Reference Level** of fabrication pipework and ductwork from where each part sits in height, so the parts report the right level for schedules, tags, filters, and exports.

There are two ways to run it: **Click** to choose a Top and Bottom level, or **Shift+Click** to set levels automatically with no window.

Both ways work only on fabrication pipework and ductwork that is visible in the active view. Parts that are hidden or filtered out of the view are not changed. The height used is the **bottom** of each part.

---

## Before you start

1. Model the fabrication parts and set the levels.
2. Open the view that shows the parts you want to set, and make sure the parts are visible.
3. Use view filters, a section box, or the view range to limit which parts are in the view.

---

## Quick start: Click

1. Click **Leveler**. A **Select Levels** window opens.
2. Choose the **Top Level** and **Bottom Level** that bound the parts.
3. Click **Ok**.
4. Select a part and check **Reference Level** in Properties.
5. Run it again for the next zone, for example the next floor.

---

## The window

The window reads "Set zone of elements to set level on." It starts with the lowest level as Bottom and the next level up as Top.

* **Choose Top Level:** the upper level of the zone. The list has every level in the project, plus (None).
* **Choose Bottom Level:** the lower level of the zone. The list has every level in the project, plus (None).
* **Ok:** sets the levels.
* **Cancel:** closes the window without changing anything.

Parts whose bottom is between the Bottom and Top elevations, including the elevations themselves, get the **Bottom** level.

Special cases:

* **Roof:** set Bottom to the roof level and Top to (None). Parts at or above the Bottom level get the Bottom level.
* **Underground:** set Top to the level and Bottom to (None). Parts at or below the Top level get the Top level.
* **Both set to (None):** nothing is changed.
* **Bottom higher than Top:** nothing is changed.

---

## Quick start: Shift+Click

1. Open the view with the parts you want to set.
2. **Shift+Click** **Leveler**. No window opens.
3. Select a part and check **Reference Level** in Properties.

How it works:

* Every part in the view gets the closest level at or below the bottom of the part.
* The tool uses the levels that are visible in the active view. If none are visible, it stops with an error.
* Parts below the lowest visible level get the lowest level.
* Only parts that need a change are changed. Parts with no size, or a Reference Level that cannot be edited, are skipped.
* In a workshared model, the tool checks the parts out first. Parts owned by another user are skipped, and no message tells you. Ask the owner to relinquish them, then run the tool again.

---

## Notes

- The tool shows no confirmation message. Check Reference Level in Properties.
- All the changes go in as one step, so one **Undo** puts them all back.
- Click only changes parts between the levels you chose. Parts outside that zone keep their old level.
- If nothing changed, the parts are not in the active view, the levels you chose do not bound them, or both levels are (None).
- If an Error processing element message appears, a part could not be changed, often because its Reference Level cannot be edited.
- Check the Top and Bottom levels in the window before you click Ok.
- If the parts got the wrong level, press **Undo** and run it again with the right levels.
- Check the Reference Levels against the model and the level schedule before they are used for schedules or exports, or sent to another trade.