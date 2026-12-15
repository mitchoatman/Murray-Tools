# Fixture CL

Places FixtureCL families in a plan view, each one labeled with the fixture type you enter, for example WC-1 or L-1. Use it when fixture locations need to be marked at chosen points and told apart by type.

---

## Before you start

1. Open a **plan view**. The tool does not work in a 3D view.

---

## Quick start

1. Click **Fixture CL**.
2. Type the fixture type in the box.
3. Click **Place**.
4. Click in the view to place each fixture.
5. Press **Esc** when you are done.

---

## The window

The window remembers the last type you used. The first time, it shows WC-1.

* **Enter Fixture Type:** the fixture type for the points you place, for example WC-1 or L-1. Letters change to capitals as you type. The box cannot be empty.
* **Place:** starts the placement. If the type does not exist, the tool creates it.
* **Close:** closes the window without placing anything.

---

## Notes

- Every fixture placed in one run is the type you entered. To place a different type, click the button again and enter the new type.
- The type name is also written to the fixture's TS_Point_Description.
- If the FixtureCL family is not in the project, the tool loads it.
- Press **Esc**, or right-click and choose **Cancel**, to finish placing.
- Revit 2022 only: the first time the family is loaded, a message asks you to run the tool again.
- The tool shows no confirmation message. Select a fixture and check its type in Properties.
- If a message says TS_Point_Description was not found, is read-only, or is not a text parameter, the new type could not be created. Check that it exists on the FixtureCL family as an editable text parameter.
- Check the fixture type in the box before you click Place. The last type is saved, so the next run starts with it.
- Check the fixture locations and types against the model or layout data before they are used in the field or sent to another trade.