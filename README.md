# Segregation analysis in *Tribolium castaneum*

Crossing data and Python scripts for Krämer et al., *Visual genotyping of insertion zygosity streamlines functional gene analysis and reporter transgene combination*.

Each script tests observed progeny counts against the expected ratios in `SHEET_CONFIGS` using Pearson’s χ² statistic and 100,000 multinomial simulations per test (seed 42). The Monte Carlo P value is the fraction of simulations with a statistic at least as large as the observed value, including ties.

| File prefix | Analysis | Manuscript table | Tests |
| --- | --- | --- | ---: |
| 1 | Semi-random insertions | S1 | 138 |
| 2 | Complementary *zen1* alleles (mCe and mVe) | 2 | 14 |
| 3 | Reporter crosses with the mCe-tagged *zen1* allele | S2 | 12 |
| 4 | Reporter crosses with the mVe-tagged *zen1* allele | S3 | 12 |
| 5 | Combined *zen1* alleles in the reporter background | 3 | 9 |
| 6 | Control crosses of imaged embryos, by individual (E2, E3, E5, E16) | S5 | 4 |

## Reproduce the results

Keep each numbered script and its matching input workbook in the same folder. To reproduce set 1, run the following commands from that folder.

```bash
python -m pip install numpy==2.3.5 scipy==1.17.0 openpyxl==3.1.5
python 1_Kraemer2027A-StatisticalAnalysis-SemiRandom.py
```

Each script **overwrites its matching `_Evaluated.xlsx` file** and leaves the input workbook unchanged. Tests use the integer counts below each ID. Displayed percentages are rounded to one decimal place and adjusted where needed to total 100.0%.

Read each test result on its labelled row in column K (sets 1, 3, 4) or G (sets 2, 5, 6). The **Formatted** list starts at M2 or I2, respectively, and uses one row per test in worksheet order.

Tested with Python 3.12.16, NumPy 2.3.5, SciPy 1.17.0 and openpyxl 3.1.5.
