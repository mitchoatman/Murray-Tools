# Opening a Corrupt Model

Opens a workshared cloud model with the **Specify** option, so you choose which worksets open. Use it when a model has a broken link. You open the model with the worksets closed, unload the links for yourself, sync, and then reload only the links you need.

---

## Before you start

1. Open Revit.
2. Make sure you have access to the project that holds the model in Autodesk Projects.

---

## Quick start

1. In Revit, click **Autodesk Projects** and open the project.
2. Click the three dots next to the model and choose **Open with worksets - Specify...**.
3. In the Worksets window, select the worksets and click **Close**, then click **OK**.
4. Once the model is open, open **Manage Links**.
5. Select all the links and choose **Unload**, then **For me**.
6. **Sync** the model.
7. Reload the links you need, such as Architectural and Structural.

---

## 1. Open the project

On the Revit home screen, click **Autodesk Projects**. Pick the project that holds your model.

![Revit home screen with Autodesk Projects selected](images/specify-01-autodesk-projects.jpg)

---

## 2. Choose Specify

Click the three dots at the end of the model's row. The menu has these options:

* **Open with worksets - All**
* **Open with worksets - Editable**
* **Open with worksets - Specify...**
* **Open and audit**
* **Publish latest**
* **Publish latest without links**
* **Version history**
* **Relinquish**

Choose **Open with worksets - Specify...**.

![The model menu with Open with worksets - Specify](images/specify-02-open-with-worksets.jpg)

---

## 3. Close the worksets

The Worksets window lists the worksets in the model, for example DO NOT SPOOL, Future, LINKS, MURRAY Levels and Grids, POINTLAYOUT, and Workset1.

* Select the worksets in the list.
* Click **Close**. The **Opened** column changes to No for each one.
* Click **OK** to open the model.

![The Worksets window with the worksets and the Close button highlighted](images/specify-03-worksets-close.png)

---

## 4. Unload the links for you

Once the model is open:

* Open **Manage Links**.
* Select all the links.
* Click **Unload**, then choose **For me**.

The Unload menu also has **For all users** and **Clear my override**. Use **For me** so the links are unloaded only on your side.

![Manage Links with the Unload menu open](images/specify-04-unload-for-me.jpg)

---

## 5. Sync

**Sync** the model. This confirms the broken link is unloaded. Do not continue until the sync is done.

---


## 6. Turn On All Worksets

Before reloading the links, turn on all the worksets you need.

---

## 7. Reload the Links You Need

When the sync is done and the worksets are on, reload only the links you need, such as Architectural and Structural. In **Manage Links**, select a link and click **Reload**.

---

## Notes

- If you know which link is broken, unload that one first.
- Unload and reload are for you only. Other users still see their own links.
- Sync before you reload anything.
- Leave the links you do not need unloaded. It keeps the model lighter to work in.
