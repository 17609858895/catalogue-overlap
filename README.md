# Checking the supplementary statistics

Run the following commands from this directory with Python 3.9 or later. Supply your own copy of the accompanying workbook.

```sh
python -m pip install openpyxl
python check_summaries.py Supplementary_Tables.xlsx
```

The script opens the workbook read-only and prints the results. A discrepancy larger than 0.0000001 in a checked value raises an error.

## What the script calculates

- **Equal halves.** Study sizes in Table S1 determine the number of equal-size subsets. Each subset and its complement form one partition. For each row of Partitions, the intersection equals the sum of both counts minus the union. The script also counts partitions with exactly one side above expected coverage.
- **Fractions confined to one side.** For each set in Table S10 the fraction is one minus the mean intersection divided by the set size. The repeated-entry denominator comes from the two repeated counts and their intersection. The multiple-study denominator subtracts the single-study counts in Table S1 from the full union.
- **Weighted differences.** The script averages the reported within-study AUC and AP differences in Table S3 with equal, sample-count and pair-count weights. It renormalizes the weights after each omission and compares both differences with every row of Table S4. The console shows the Ranker minus Prevalence comparison.

## Scope

Expected counts come from Partitions and Table S10. For unrestricted allocation of repeated entries, the script checks the expected intersection against twice the expected count per half minus the union. Random allocation expectations and the study-level metrics are inputs. The calculations require only aggregate summaries.
