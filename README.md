# Fusion site selection tool

This is a blank general-purpose tool for any locations for which users can provide the 21 predefined site characteristics. It contains no expert names, coal-site records, case-study weights or location-specific presets. No project license has been assigned; that decision is left to the owner.

## Start once, then use the Refresh button

1. Extract all files into the same folder on Windows. Install Python 3.10 or newer if it is not already installed.
2. Run **Setup_Tool.bat** once. This creates an isolated Python environment beside the workbook and installs the requirements. Internet is needed for this installation; normal calculation is local and does not send input data anywhere.
3. Open **Fusion_Siting_Tool.xlsm** in Windows desktop Excel. Enable this workbook's macros when Excel asks. No global security setting or programmatic VBA-project access needs to be changed.
4. On **Inputs**, enter the number of experts and number of sites. The input tables expand to match. Enter integer expert ratings from 1 to 5 for all 21 subattributes. Names are optional.
5. On **Site values**, enter your site characteristics using the same unit for a given characteristic across all sites. Site names, location text and coordinates are optional. Blank names display as Site 1, Site 2, etc.
6. Click **Refresh results** on Inputs. Use the two links beside it to open **Attribute ranking** and **Site ranking**. Every entered site is ranked. Save the workbook normally to keep inputs and results.

You do not need a running terminal or a live-update service after setup. Keep the workbook, Python script and .venv folder together. The Refresh button uses their relative locations, so a saved copy should remain in the same tool folder. The provided worksheet button requires Windows desktop Excel; Excel Online does not run VBA. The numerical `calculate()` function itself works anywhere NumPy and SciPy are available.

## Missing characteristics

Above each characteristic on Site values, choose **No** in **Use for site ranking** to omit it for all sites. Values in an excluded column may be blank. At least one characteristic must be included. An included characteristic must have a valid number for every site; the tool never silently imputes missing data or turns a blank into zero.

All 21 expert judgments remain required because they define the paper's full hierarchy. The Attribute ranking sheet shows:

- the rank and expert-derived global weight of all 21 subattributes;
- whether each is included in site ranking;
- the weight actually used for sites, with excluded weights set to zero and the remaining weights adjusted to total 100%.

Entering the same value for every site does remove that characteristic's ability to distinguish sites. It does **not** remove its weight: constant columns can still affect MARCOS score magnitudes. Use the explicit No choice to omit missing information. Do not substitute a common constant for only the sites with missing data, because that introduces an unsupported assumption.

## Counts and adding sites

There is no application-specific cap of 5 or 50 experts or 85 or 500 sites. The tables expand with the selected counts, up to the Excel row limits (1,048,564 experts and 1,048,570 sites with this layout). Large runs are limited by memory and calculation time. Five hundred sites are supported and tested. Lowering a count excludes later rows; their cell values are retained so increasing the count can restore them. Experts have equal influence. Enter each expert's judgments on a separate row; this is a single-workbook workflow, not a simultaneous multi-user service.

## Input meanings

The characteristics and their preferred directions follow the predefined paper framework. Lower is preferred for restrictions, labor cost, protected-land and hazardous-facility counts, adverse hazard indicators, distance to roads, distance to operating nuclear facilities and distance to substations. Higher is preferred for electricity price, supportive policies, regulated-market indicator, net electricity imports, hydrogen demand, incentives, earthquake/slope suitability, distance to population centers and nearby nuclear-research counts.

Binary conventions: 1 means present/yes for inclusive policy, market regulation and incentives; 1 means the adverse condition is present for fault-line hazard, landslide hazard, flood hazard and open water/wetland. **Earthquake suitability = 1** means suitable/safe; **slope suitability = 1** means suitable. These two columns have the favorable polarity and must not be entered as adverse-hazard flags. Population is measured as **distance to a population center**, not population count. Operating nuclear facility, road and substation columns are distances, not counts.

Geographic measurement units are user-selected; use one consistent unit per characteristic across sites. Currency and energy units must also be consistent within each column. Units can be edited in row 4 of Site values. All characteristics except net electricity imports must be nonnegative. Count fields must be whole numbers and binary fields must be 0 or 1. Coordinates do not enter the score and are not required. This tool does not fetch geographical data or provide a map.

## Method reference and implementation notes


The paper's application is a case study; this workbook applies its predefined criteria to user-provided sites. Calculations run in Python; only input and result sheets are exposed.

For reproducibility, the code uses main-group FUCOM weights from mean expert ratings, fuzzy FUCOM local weights, GMIR conversion, equal-expert averaging of global weights, and MARCOS. The RHM mean uses its actual eight subattributes. Main weights are the exact mean-derived zero-inconsistency solution, with no intermediate comparison rounding, matching V2 Appendix A. Rating ties retain criterion order in the fuzzy optimization, whose optimum can be nonunique. SciPy HiGHS can choose a different optimal fuzzy solution from the paper's Gurobi run; there are no hardcoded baseline solutions.

MARCOS uses x/ideal for a benefit and ideal/x for a cost, following V2 Equations 16-17. Original net electricity imports are transformed as raw imports minus their original minimum plus 1e-6. For other characteristics, zero values are replaced by 1e-6, following V2 Equation 1. The fuzzy model uses nonnegative lower/modal/upper weights, triangular ordering and GMIR normalization, without additional component upper bounds, as stated in Appendices B-E. Excluding characteristics rescales the global weights for site scoring; it does not rerun the expert hierarchy with a smaller criterion set. Scores and weights equal to 12 decimal places share a rank. All results are comparative to the sites included in that run.

There are no separate group ranks, sensitivity analysis, industry-selected-site comparisons, charts, or technical calculation tabs.

## Regenerate the blank workbook

After setup, close Excel and run:

```powershell
.venv\Scripts\python.exe fusion_siting_tool.py create --workbook My_New_Tool.xlsm
```

The generator refuses to overwrite an existing workbook. The button in a newly generated workbook uses the same Python code and environment from its folder. To refresh a saved workbook from a terminal while it is closed:

```powershell
.venv\Scripts\python.exe fusion_siting_tool.py refresh-file --workbook My_New_Tool.xlsm
```

This folder combines the blank generalized workbook with the V2-aligned Python source. The exact Python and workbook files passed 11 numerical checks and 8 native Excel checks, including the Refresh button with 500 synthetic sites. Evidence is in validation/.

Source files: fusion_siting_tool.py (engine and generator), Refresh.bas (button and table behavior), ThisWorkbook.cls (input-change behavior). Validation evidence is in validation/numerical_report.json and validation/excel_report.json. No license has been assigned to this project. Dependency licenses remain their own; see THIRD_PARTY.md.


## Reproduce the validation

After setup, the exact dependency versions used for the audit can be installed with:

```powershell
.venv\Scripts\python.exe -m pip install -r requirements-lock.txt
```

Then run:

```powershell
.venv\Scripts\python.exe tests/audit_numeric.py --tool-dir . --output validation/numerical_report.json
.venv\Scripts\python.exe tests/audit_excel.py --tool-dir . --output validation/excel_report.json
```

The audit environment used Python 3.12 and Windows desktop Excel 16.0; see validation/test_environment.json for exact versions. The Excel audit uses temporary copies.

## Before the public publication release

Add your approved LICENSE and complete publication/CITATION.cff.template as CITATION.cff in the repository root. The software author's name, repository URL, license and DOI have not been invented. See publication/UPLOAD_GUIDE.md for GitHub/GitLab and DOI steps. Review the manuscript corrections identified in the separate audit report. If the paper promises reproducible case-study results, deposit the case-study data and final analysis scripts separately from this blank tool; these are not included here.
