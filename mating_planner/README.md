# Pig mating planner

A single-page tool that turns a mating list into a plan: which boar for which dam, with two backup boars.

- Open `index.html` in a browser. Excel import and export need internet (SheetJS from cdnjs); files stay on your computer.
- Load two files, in any order: a pedigree (`ID, Sire, Dam, DOB, Sex, Index...`) and a mating list (`ID, Sex, Breed`).
- The page starts with a **simulated** herd. No real animals are in this repository.

## Method

The ideas are explained with figures in [Concepts](../README.md#concepts).

Per breed, as in `optiSel_pig.R`: highest mean index under the kinship ceiling for the target Ne, whole matings per boar, then Hungarian allocation for the lowest offspring F.

## Source

| File | Function |
|---|---|
| `src/engine.js` | Kinship, optimum contributions, allocation |
| `src/page.html` | Interface |
| `src/make_example.py` | Simulates `example_data.json` |
| `src/build.py` | Builds `index.html` from the files above |
| `src/extract_data.py` | Optional: prepares your own data for a private page |

To build a private page with your own data (do not commit it):

```bash
python3 src/extract_data.py pedigree.xlsx mating_list.xlsx private_data.json
python3 src/build.py private_data.json private_page.html
```
