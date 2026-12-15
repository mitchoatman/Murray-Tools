# Compare Hanger CSV Exports

Compares the original hanger layout CSV (the one loaded on the Trimble device) with a new export, and writes the hangers that changed to a new CSV for the device. Hangers are matched by their location, not by Point Number.

The tool only reads your CSV files. It does not touch the Revit model.

---

## Before you start

1. Have both CSV files ready: the original, and the new export with the changes.
2. Both files use the same columns: Point Number, Y, X, Z, Description. A header row is optional.

---

## Quick start

1. Click **Hanger CSV Compare**.
2. Click **Browse** under **Original CSV** and pick the file currently on the device.
3. Click **Browse** under **New CSV** and pick the new export.
4. Check the **Revision** name. The default is Rev1.
5. Check the save folder. It starts as the new CSV's folder.
6. Click **Compare and export**.
7. Read the counts in the window and open the new files.

---

## The window

* **Original CSV (currently on the device):** the layout file loaded on the device now.
* **New CSV (with the changes):** the new export to compare against it.
* **Revision:** added to the output file names. The default is Rev1.
* **Save to folder:** where the files are written. It starts as the new CSV's folder. Click **Browse** to pick another folder.
* **Open the folder when done:** ticked by default.
* **Compare and export:** runs the comparison and writes the files.
* **Close:** closes the window.

---

## How hangers are matched

* Hangers are matched by X and Y. Z is not used.
* Two hangers are the same hanger if they are within 2 units of each other. Units are whatever your CSV uses, for example feet.
* The closest pairs are matched first, and each hanger is matched only once.
* A matched hanger counts as **Moved** if it is more than 0.01 units from its old position. Otherwise it is **Unchanged**.
* A hanger in the new file with no match is **New**.
* A hanger in the original file with no match is **Deleted**.

---

## What it writes

* **Name_Rev1.csv:** the New and Moved hangers, with a header row, in the order of the new file. Name is the new CSV's file name, and Rev1 is your revision. Load this file on the device.
* **Name_Rev1_Deleted.csv:** the hangers that were removed. This file is written only if there are any.

If a file with that name already exists, the tool adds (2), (3), and so on instead of overwriting it.

---

## The result

The window shows:

* How many hangers are in the original and the new file.
* The count of New, Moved, Deleted, and Unchanged hangers.
* How many rows were skipped because the coordinates were not numbers.
* A note if matched hangers have a different Point Number in the new file.
* The folder and the names of the files written.

---

## Notes

- The files can be separated by commas, semicolons, tabs, or pipes. The output uses the same separator as the new CSV.
- The first row is treated as a header if its X or Y cell is not a number.
- Each file needs at least 4 columns. A row with a coordinate that is not a number is skipped and counted.
- Matching is by position, so a hanger with only a new Point Number is Unchanged. The tool notes it in the result.
- A hanger that moved more than 2 units shows as one Deleted and one New.
- A message in the window tells you if a file is not chosen, a file has too few columns, no hangers can be read, or the save folder does not exist.
- Review the results before loading anything on a field device.