# Duct Pointload

**Tab / Panel:** MC Tools / Fabrication Pointload
**Applies to:** MEP Fabrication ductwork and fabrication hangers
**Status:** DRAFT. Items marked [CONFIRM] need a test in Revit before field use.

## What it does

Duct Pointload spreads the weight of the selected fabrication duct across the selected fabrication hangers and writes the result to the `FP_Pointload` parameter on each hanger. The value is written per rod, so a hanger with two rods gets half the value of a one-rod hanger carrying the same share.

## Before you start

- The model must use Fabrication ductwork and Fabrication hangers (not Revit Duct or MEP families).
- The `FP_Pointload` shared parameter must exist on fabrication hangers. The tool loads it automatically at startup (`Shared_Params()`).
- The duct parts must report a `Weight` value in pounds (lbm). See Limitations.
- Work in a copy of the model the first time you run it. [CONFIRM: test on a copy before production use]

## How to use

1. Click **Duct Pointload** on the ribbon.
2. In the model, window or click-select the duct run and the hangers that carry it. Only Fabrication Ductwork and Fabrication Hangers can be picked; everything else is filtered out.
3. Finish the selection (Finish button or Enter).
4. The tool totals the duct weight, divides it across the hangers, and writes `FP_Pointload` to each hanger. No confirmation message appears on success.
5. Check the result in the hanger's properties or in a schedule.

To cancel, press Esc during selection. A message confirms the cancel and the tool exits without changes.

## The two modes

| Action | File | Calculation |
|---|---|---|
| Click | `Duct_Pointload_script.py` | (Total duct weight / hanger count) / 10, rounded up to a whole number, then divided by rod count |
| Shift+Click | `Duct_Pointload_config.py` | Total duct weight / hanger count, no divide by 10, no rounding, then divided by rod count |

[CONFIRM: that the config file is intended as the unrounded, undivided variant on Shift+Click, and what the divide by 10 represents (unit scaling or a design factor).]

## Calculation detail

1. **Total weight.** For every selected duct, the tool reads the `Weight` value (for example `45.2 lbm`), strips the unit, and adds it to a running total.
2. **Share per hanger.** Total weight divided by the number of selected hangers. Every hanger gets an equal share. The tool does not consider hanger spacing or position.
3. **Per-rod value.** The share is divided by the hanger's rod count and written to `FP_Pointload`.

### Worked example (Click mode)

Assumed inputs, for illustration only:

- Selected duct weight total: 600 lbm
- Selected hangers: 6, each with 2 rods

Share per hanger = 600 / 6 = 100. Divide by 10 = 10. Round up = 10. Per rod = 10 / 2 = **5** written to `FP_Pointload` on each hanger.

Shift+Click mode on the same inputs: 100 / 2 = **50** per rod.

## Messages

| Message | Meaning | Fix |
|---|---|---|
| At least one fabrication duct must be selected. | No ductwork was in the selection. | Re-run and include the duct. |
| At least one fabrication hanger must be selected. | No hangers were in the selection. | Re-run and include the hangers. |
| Selection Cancelled | You pressed Esc during selection. | Re-run when ready. |
| An unexpected error occurred during selection | Revit raised an error while picking. | Note the text shown and report it to the BIM lead. |

## Limitations

- **Hangers with zero rods are skipped** with no message. Their `FP_Pointload` is left unchanged.
- **Ducts without a pound weight are skipped** with no message. The tool only counts `Weight` values that end in `lbm`. If project units show weight in another unit, the total will be low or zero.
- **Equal split only.** Each hanger gets the same share regardless of how much duct it actually supports. Select only the hangers that carry the selected duct run.
- **Overwrites.** Any existing `FP_Pointload` value on the selected hangers is replaced.
- **No worksharing check.** If a hanger is owned by another user, the write can fail. [CONFIRM: behavior with borrowed or unowned elements]
- **Output units.** The value is written as a raw number into `FP_Pointload`. [CONFIRM: parameter data type and unit shown in the hanger properties]
- The selection prompt reads "Select MEP Fabrication Pipes and Hangers" even though the tool works on duct. This is a wording issue only.

## Troubleshooting

- **Nothing happens after selection.** Check that both duct and hangers were selected. A missing group shows an error message; if no message appears, the hangers likely had zero rods or the duct had no readable weight.
- **FP_Pointload is blank or zero.** Open a duct part and confirm `Weight` is populated and shown in lbm.
- **Values look 10 times too small.** You used Click mode, which divides by 10. Use Shift+Click for the undivided value, or confirm the intended factor. [CONFIRM]

## Safety and use

This tool is a drafting aid, not stamped output. Pointloads must be verified by the engineer of record or a qualified Murray engineer before they are used for hanger or support selection in the field.

## Notes for maintainers

- IronPython 2.7, uses `Parameters.Add_SharedParameters.Shared_Params` and Fabrication `GetRodInfo().RodCount`.
- The config file imports `set_parameter_by_name` and `get_parameter_value_by_name_AsValueString` from `Parameters.Get_Set_Params` but then redefines local helpers of similar names. Only the local versions are used.
- `fraction_pattern` is defined in both files and not used.
- Transaction name: `Write Pointload Info`. The transaction has no try/except, so an error mid-loop leaves it open until Revit closes it. [CONFIRM: add rollback]

## Open items

1. Purpose of the divide by 10 and round up in Click mode.
2. Whether Shift+Click is meant to run the config variant.
3. `FP_Pointload` data type and display unit.
4. Behavior with worksharing-owned hangers.
