# Tag Sleeve Size

Adds a size tag to every sleeve and pipe riser in the active view in one click, so sleeve sizes show on the drawing without tagging each one by hand.

No window opens. Click the button and it tags everything it finds in the active view.

---

## Before you start

1. Open the view you want to tag, for example a plan view.
2. Make sure the sleeves and risers are in the view and not hidden by view settings. The tool only works on what is visible in the active view.

---

## Quick start

1. Click **Tag Sleeve Size**.
2. Check the tags in the view.

---

## What gets tagged

The tool tags pipe accessories whose type name contains any of these:

* Metal Sleeve
* Plastic Sleeve
* Round Floor Sleeve
* Cast Iron Sleeve
* Pipe Riser

Risers placed by the Pipe Riser tool are included.

---

## Notes

- Each tag is horizontal, placed at the sleeve or riser, with no leader.
- If the sleeve size tag family is not in the project, the tool loads it.
- The tool does not check for existing tags. Every run adds a new tag to every sleeve, even ones already tagged. Run it once per view, and press **Undo** if you run it twice.
- All the tags go in as one step, so one **Undo** removes them all.
- The tool shows no confirmation message. Look over the view to confirm the tags are there.
- The tool places tags by category, so Revit uses the default Pipe Accessory tag type in the project. If the tags show the wrong type, change the type of the placed tags.
- A sleeve with no tag has a type name that is not on the list above. Tag it by hand.
- Move or adjust tags by hand if they overlap other items.
- Check every tag and sleeve size against the model and the sleeve schedule before the view is placed on a sheet or sent to another trade.