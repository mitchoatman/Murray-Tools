# Create Carrier Views

Builds a Floor Plan, an Elevation View, and a 3D Isometric View around the carrier and runs you select, names them from the text you type, and can place them on a sheet. It replaces creating each section and 3D view by hand.

The window stays open while you work, so you can keep selecting and moving around in Revit.

![The three views on a sheet](images/img-01.png)

---

## The views you get

Each view is named from the text you type:

* **Your name - Floor Plan** at 1/2" = 1'-0".
* **Your name - Elevation View** at 1/2" = 1'-0".
* **Your name - 3D Isometric View** at 1-1/2" = 1'-0".

---

## Before you start

1. Open a **plan view**. The tool uses the bottom of the plan as the front.
2. Have your view name ready, for example L1-A1-WV_WTR-01.
3. If you want a new sheet, have the title block, sheet number, and sheet name ready.

---

## Quick start

1. Select the fabrication parts and/or family instances you want shown.
2. Click **Create Carrier Views**.
3. Type the view name.
4. Choose a sheet option.
5. Click **Create**.
6. Choose the face for the Elevation View, then click **Use this face**.
7. Check the result line and the views.

---

## 1. Select the elements

Select the carrier, the pipe runs on it, hangers, and anything else you want in the views. You can select fabrication parts and family instances. Other element types are ignored.

Include at least one straight pipe run if you can. The views line up to the longest straight pipe in your selection. If you select no straight pipe, the tool uses the longest straight pipe in the same STRATUS Assembly. If it finds none, the views follow the plan orientation.

![A carrier and runs selected in a plan view](images/img-02.png)

---

## 2. Name the views

Type the view name. Do not type "Floor Plan" or "Elevation View", because the tool adds the view type.

* The name cannot be empty.
* These characters are not allowed: \ : { } [ ] | ; < > ? ` ~
* If the name is already used, the tool adds (2), (3), and so on.
* If you change your selection after the window is open, click **Update selection info**.

![The Create Carrier Views window](images/img-03.png)

---

## 3. Choose a sheet option

* **Do not place on a sheet:** creates the three views only.
* **Place on an existing sheet:** pick a sheet from the list.
* **Create a new sheet:** pick a title block, then enter a sheet number and sheet name. The sheet number must not already exist.

Click **Create**. The window hides while Revit works. Do not click in Revit until the next window appears.

---

## 4. Choose the face for the Elevation View

A **Choose the face** window shows four previews: **Front**, **Back**, **Right end**, and **Left end**.

* Select the side that shows the face of the carrier and its runs.
* Click **Use this face** to continue.
* Click **Cancel** to stop. Nothing is created.

The previews are temporary and do not change your model.

![The Choose the face window](images/img-04.png)

---

## 5. Check the result

The window shows one line, for example: Created 3 views for L1-A1-WV_WTR-01. Elevation face: Front.

If you chose a sheet, the views are placed and the sheet opens. The Floor Plan is above the Elevation View on the left, and the 3D Isometric View is on the right. Click **Close** when you are done, or change the selection and run it again.

![The finished sheet](images/img-05.png)

---

## What the tool sets for you

* **Hides what you did not select.** If your selection has a STRATUS Assembly value, other fabrication parts and model families outside that assembly are hidden in the new views. Your selected elements always stay.
* **Hides clutter.** Scope boxes, section lines, section heads, and Revit links are hidden in every new view.
* **Sets the details.** The detail level is Fine, the view scales are set, and the Title on Sheet text is set from your name.

---

## Notes

- Each run creates a new set of three views. Delete old sets you no longer need.
- If no STRATUS Assembly value is found, the views are still created but nothing is hidden by assembly.
- If the views are larger than the sheet area, a warning appears. Change the view scales or crop, then move the viewports on the sheet.
- If the wrong side shows in the Elevation View, run the tool again and pick a different face.
- If the sheet step fails, the three views are still in the Project Browser. Drag them onto a sheet yourself.
- This tool is a draft and has not been tested on a live model. Try it in a test project first.
- Check every view and the sheet before anything is issued. Your PM or PE must review them first.