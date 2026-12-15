# Hanger QC

Hanger QC audits the Fabrication hangers in the active Revit view. It checks rod size against pipe size, checks hanger spacing against a limit set per pipe material, and flags horizontal pipe that has no hanger. You set the rules in a panel on the left and read the results on the right. The window stays open while you keep working in Revit.

Status: draft. Test on a copy of the model before relying on the results.

## Quick start

1. Open the project and activate the view you want to audit (a plan, section or 3D view).
2. Click **Hanger QC** on the ribbon. The window opens and reads the pipe materials in the model.
3. Review the rod size ranges and the material spacing groups on the left. Change anything that does not match your project spec.
4. Click **Run Audit**. Your rules are saved and the results appear on the right.
5. Click any element ID in the results to select that element in Revit.
6. Fix the model, click **Run Audit** again, and repeat until the report is clean.

The audit covers only the elements visible in the active view. To audit another level or area, activate that view and click **Run Audit** again.

## How size ranges work

Both the rod table and the spacing groups use size ranges. Each row has an **Up To Size (")** and a value. A pipe uses the first range whose Up To Size is greater than or equal to the pipe size.

Example: rows of 2 and 0.375, then 999 and 0.5 mean every pipe 2" and smaller needs a 0.375" rod, and every larger pipe needs a 0.5" rod.

- Use **+ Add Range** to add a row and **X** to remove one.
- Use **999** as the catch-all for the largest sizes.
- A pipe larger than every range uses the largest range.
- Sizes accept decimals or fractions, for example 1.5, 3/8 or 1 1/2.
- Two rows cannot have the same Up To Size, and every box needs a number greater than 0. The window tells you what to fix.

## Min rod size

The top table sets the minimum rod diameter in inches by pipe size. A hanger fails if its actual rod is smaller than the minimum for the pipe it hosts. The default ranges are 0.375" up to 4", 0.5" up to 8", and 0.625" above that.

## Max hanger spacing by material

The window creates one group for every pipe material it finds in the model. Each group has its own size ranges and a maximum spacing in feet.

New groups are pre-filled from Table 313.3 (Hangers and Supports), horizontal spacing:

| Material | Starting rule |
|---|---|
| Cast iron and hubless | 8 ft, all sizes (Murray default) |
| Copper and copper alloys | 6 ft up to 1-1/2", 10 ft at 2" and larger |
| Steel pipe for water or DWV | 10 ft up to 3/4", 12 ft at 1" and larger |
| Schedule 40 PVC and ABS | 4 ft, all sizes |
| CPVC | 3 ft up to 1", 4 ft above |
| PEX, PE-RT, polypropylene | 32 in up to 1", 4 ft above |
| PEX-AL-PEX, PE-AL-PE | 98 in, all sizes |

Each card shows a gray line saying where its starting values came from. A material the tool does not recognize, such as lead, stainless steel or steel for gas, starts at a 10 ft placeholder. Set those by hand.

Things to know about groups:

- Group names must match the material name in the model exactly. The audit does not match partial names.
- A hanger on a material with no group is checked at 10 ft, and the report lists those materials in a note.
- **Remove Group** deletes a card. If the material is still in the model, the group comes back the next time the window opens or you click Refresh Materials.
- Once you edit a group, it is yours. The tool never overwrites it.

## Buttons

- **Run Audit** validates your rules, saves them, and audits the active view.
- **Refresh Materials** re-reads the model and adds groups for any new materials. Existing groups are left alone. Use it after materials are added to the model.
- **Defaults** puts the rod ranges and all material groups back to the starting values above.
- **List individual passing hanger line items** adds a full table of passing hangers under the summary.

## Reading the results

The chips at the top show Passed, Missing hanger pipes, Undersized rods, Over-spaced runs, and Total checked. Chips with problems are highlighted.

- **Horizontal pipes missing hangers:** horizontal straight pipe longer than 10 ft, higher than 5 ft in model elevation, with no hanger on it and not sitting inside a trapeze.
- **Unhosted / invalid hangers:** hangers that are not hosted on a Fabrication part.
- **QC violations found:** hangers with an undersized rod, an over-limit spacing, or both.
- **Rolled-up summary of passing runs:** passing hangers grouped by pipe size and material.
- **Note:** appears when some materials had no group and used the 10 ft fallback.

Click an element ID to select it in Revit. If one element is selected, Revit also zooms to it. **Select all failures in Revit** selects every failing hanger and every pipe missing a hanger.

## What the audit checks

- Rod size comes from the hanger's ancillary data, or the FP_Rod Size parameter if that is empty.
- Spacing is the plan distance between neighboring hangers hosted on the same straight of pipe. The first hanger on a straight has no spacing check, and spacing is not measured across fittings.
- A spacing passes if it is within the limit plus 0.15 ft.
- Trapeze hangers are not checked for rod size or spacing. They are used to clear the missing hanger flag on pipe that passes through them.
- Risers are skipped in the missing hanger check. A pipe steeper than 22.5 degrees from horizontal counts as a riser.

## Where your rules are saved

Rules are saved to `C:\Temp\Ribbon_HangerQC.json` every time you click Run Audit, so they carry over between Revit sessions. The file belongs to the computer, not the project, so the same rules load in every project. Click Refresh Materials in a new project to add its materials.

The first time the tool opens an older settings file, it keeps a copy named `Ribbon_HangerQC_v1_backup.json` in the same folder and converts the rod sizes. Material spacing from the old file is not carried over.

## Troubleshooting

**The window does not open.** The tool needs the WebView2 runtime. If a message names missing WebView2 files, copy `Microsoft.Web.WebView2.Core.dll`, `Microsoft.Web.WebView2.WinForms.dll` and `WebView2Loader.dll` into the `webview2` folder inside the button folder.

**"The active view cannot be audited."** Sheets and schedules cannot be audited. Activate a plan, section or 3D view.

**No materials in the list, or the wrong ones.** Click Refresh Materials. The tool reads materials from Fabrication straight pipe in the whole model.

**Clicking an ID says the element was not found.** The element was deleted or replaced after the audit ran. Run the audit again.

**I switched projects and the results look wrong.** The window stays tied to the project that was active when it opened. Close it and click the button again.

**Revit freezes for a moment.** Revit is busy while an audit runs. Large views take longer.

## Verification note

The Table 313.3 values were transcribed from the table as supplied. Confirm the code edition and any local amendments for the project before relying on them. The cast iron 8 ft value is a Murray default and differs from the table (5 ft, or 10 ft where 10 ft lengths are installed). This tool is a drafting and QC aid, not stamped. An engineer, code official or Safety representative must verify hanger spacing and support requirements before field use.
