# Real-world fixtures

Excel models written by people for real use, not generated for Tangle. They come from [lifelib](https://lifelib.io), an open-source library of actuarial models, version 0.17.6 as published on PyPI, under the MIT License (`LICENSE-lifelib.txt`). They are illustrative actuarial models with synthetic policy data.

| File | lifelib path | What it is |
| --- | --- | --- |
| `basic_term_sample.xlsx` | `libraries/basiclife/basic_term_sample.xlsx` | Term life projection: 20,705 formulas over 3 sheets |
| `cash_value_sample.xlsx` | `libraries/savings/cash_value_sample.xlsx` | Savings product with cash values: 83,645 formulas over 7 sheets, a loop between `saving_model` and `return` |
| `Smith-Wilson-example.xlsx` | `libraries/economic_curves/smith_wilson/Smith&Wilson_example.xlsx` | Smith-Wilson yield-curve extrapolation: 7,526 formulas, dense cross-sheet references |
| `PolicyData.xlsx` | `libraries/fastlife/PolicyData.xlsx` | Policy data scaled 10x and 100x by formula: 453,600 formulas, the largest file here (#31) |

The four files are byte-for-byte the published ones (only the Smith-Wilson file is renamed, to drop the `&`).

## Split versions

Real models are often spread over several files. `split.ts` (`npm run fixtures:real-world`) splits two of them into linked workbooks, rewriting each formula that reaches a moved sheet into an external reference. Values and formulas are kept; formatting is not.

- `basic-term-split/`: `BasicTerm-Model.xlsx` reads `BasicTerm-Mortality.xlsx` and `BasicTerm-Discount.xlsx` (1,510 cross-file references).
- `cash-value-split/`: `CashValue-Model.xlsx`, `CashValue-Assumptions.xlsx` and `CashValue-Economic.xlsx` (6,011 cross-file references, with a loop between the model and the economic file).

`tests/unit/real-world.test.ts` checks every formula is read and the links between the split files.
