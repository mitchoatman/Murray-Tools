# Deck Sleeve Schedules

Creates the **DECK SLEEVE SCHEDULE** for you, with the columns, sorting, and filters already set, so you do not build the schedule by hand on every project. If the schedule already exists, the tool updates it and opens it.

No window opens. Click the button and the schedule is created or updated, then opened.

---

## Before you start

1. Place the Round Floor Sleeve families in the project. The schedule is built from Pipe Accessories.
2. Give each sleeve a value in TS_Point_Number. It becomes the ITEM NO column.

---

## Quick start

1. Click **Deck Sleeve Schedules**. You can run it from any view.
2. The schedule opens as the active view.
3. Check the schedule.
4. Drag **DECK SLEEVE SCHEDULE** from the Project Browser onto the sheet. The tool does not place it on a sheet.

---

## What the schedule contains

When the tool creates a new schedule, it sets up:

* **Name:** DECK SLEEVE SCHEDULE
* **Category:** Pipe Accessories
* **Columns:**

  * **ITEM NO** from TS_Point_Number
  * **SIZE** from Diameter
  * **LENGTH** from Length
  * **NAME** from Family
* **Sorting:** by ITEM NO, ascending.
* **Filter** (Revit 2022 and newer): shows only the Round Floor Sleeve type, taken from the first Round Floor Sleeve found in the project.
* **Filter by Sheet** (Revit 2023 and newer): turned on, so the schedule lists only the sleeves in views on the sheet where it is placed.

---

## If the schedule already exists

* The tool re-applies the sort by ITEM NO and, in Revit 2023 and newer, Filter by Sheet.
* Columns, headings, and the filter are not changed, and nothing missing is added.
* To rebuild the schedule from scratch, delete the old DECK SLEEVE SCHEDULE and run the tool again.

---

## Notes

- A column is added only if its parameter is in the project. If a column is missing, check that TS_Point_Number, Diameter, and Length exist as project or shared parameters on the Pipe Accessories category.
- The filter is added only if a Round Floor Sleeve is in the project when the schedule is created. If none is, the schedule lists all pipe accessories. Place a Round Floor Sleeve, delete the schedule, and run the tool again.
- The filter uses one sleeve type, the type of the first Round Floor Sleeve found. Other types of the family are left out.
- Revit 2021 and older do not get the type filter.
- The tool shows no confirmation message.
- If the schedule cannot be opened, open it from the Project Browser.
- Check the schedule against the model and the sleeve locations before it is placed on a sheet or sent to another trade.