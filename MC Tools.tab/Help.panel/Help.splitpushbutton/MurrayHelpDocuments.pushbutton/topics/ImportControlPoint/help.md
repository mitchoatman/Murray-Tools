# Import Control Points

Places Control Point families in the active Revit model from a CSV file of coordinates, and fills in each point's **Point Number** and **Point Description**. Use it when you have a list of points, for example from a survey or layout file, that needs to go into the model.

To place points by hand or at grid intersections, use the **Control Point** tool instead.

---

## Before you start

1. Open a Revit **project**.
2. Have your CSV file ready. It needs a header row and one row per point. Click **Make Template** in the window if you need a blank one.

---

## Quick start

1. Click **Import Control Points**.
2. Check the **Control Point Type**. The default is **CP**.
3. Choose the **CSV Coordinate System**: **Shared** or **Project Internal**.
4. Choose the **Import Order**. Leave it on **Auto** if your CSV has header names like X, Y, Z.
5. Click **Browse...** and pick your CSV file.
6. Click **Import**.
7. Read the **CSV Import Result** message.

---

## The window

The window remembers your settings from last time.

* **Control Point Type:** the type of the Control Point family to place. The default is **CP**. If the type is not in the project, the tool creates it. Letters change to capitals as you type.
* **CSV Coordinate System:** how to read the coordinates in your CSV.

  * **Shared** (default): the CSV values are in the project's shared coordinates (easting, northing, elevation). The tool converts them to the model's position.
  * **Project Internal**: the CSV values are in the model's own coordinates and are used as they are.
* **Import Order:** how the tool finds the X, Y, and Z columns. See below.
* **CSV File:** the path to your CSV. Type it, or click **Browse...**.
* **Make Template:** creates a blank CSV named CONTROL_POINT_TEMPLATE.csv on your Desktop and offers to open it.
* **Import:** places the points. If the Control Point family is not in the project, the tool loads it first.
* **Cancel:** closes the window without importing.

### Import Order

* **Auto** (default): finds X, Y, and Z by the header names in your CSV.
* **(Y,X,Z : N,E,H):** ignores the header names and reads by column position, with Y first.
* **(X,Y,Z : E,N,H):** ignores the header names and reads by column position, with X first.

When you choose a fixed order:

* **4 or 5 columns:** column 1 is the Point Number, columns 2 to 4 are the coordinates in the order you chose, and column 5 (if there) is the Description.
* **3 columns:** coordinates only, in the order you chose.
* **Fewer than 3 columns:** the tool stops with a message.

---

## The CSV file

* The first row is always the header row.
* Coordinates must be numbers in decimal feet.
* The file can be separated by commas, semicolons, tabs, or pipes.
* A row with a missing or non-numeric X, Y, or Z is skipped and listed in the result.
* The Point Number and Description columns are optional. If they are missing, those fields are left blank.

### Accepted header names (Auto order)

Capital letters, spaces, and underscores do not matter.

* **Point number:** POINT NUMBER, POINT NO, POINT NUM, POINT ID, NUMBER, PT NO, PT NUM, TS_Point_Number
* **Y:** Y, N, NORTH, NORTHING
* **X:** X, E, EAST, EASTING
* **Z:** Z, H, EL, ELEV, ELEVATION, HEIGHT
* **Description:** DESCRIPTION, DESC, POINT DESCRIPTION, POINT DESC, TS_Point_Description

---

## The result message

When the import finishes, **CSV Import Result** shows:

* How many points were placed and how many failed.
* How many CSV rows were skipped before placement.
* The coordinate system, import order, family, type, and file that were used.
* A parameter warning, if a Point Number or Description could not be written.
* The first 10 skipped rows and the first 10 placement failures, with their row numbers.

All the points go in as one step, so one **Undo** removes them all. If a point cannot be placed in 3D, the tool places it on the nearest level instead.

---

## Notes

- One bad row does not stop the rest, so a partial import is possible. Read the result message every time.
- If the points land in the wrong place, press **Undo** and check the coordinate system and the import order (X first or Y first).
- If **Could not detect X/Y/Z columns** appears, rename the headers to match the table above, or choose a fixed import order.
- The Point Number and Description are written to TS_Point_Number and TS_Point_Description. Both must exist on the Control Point family as editable text parameters.
- Check the placed points against the survey or layout data before they are used in the field or sent to another trade.