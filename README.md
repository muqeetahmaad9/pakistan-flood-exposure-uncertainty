# Why do satellite estimates of flood-exposed population disagree?

Code, results and manuscript for a study of the 2022 Pakistan floods (lower Indus basin): how much of the
disagreement between satellite-based estimates of exposed population comes from the AI model, flood reference,
image date, population map and counting rule, plus a conformal range for model error and a missing-orbit test.

## Contents
| Path | What it is |
|---|---|
| `01_train_flood_model.ipynb` | Trains 5 U-Net models on Sen1Floods11 (Colab, GPU) |
| `02_map_pakistan_flood.ipynb` | Maps the flood in Sentinel-1 (Google Earth Engine) for 4 windows, checks against Copernicus EMSR629 |
| `03_exposure_uncertainty.ipynb` | People exposed for all 1,800 combinations, variance split, conformal range, missing-orbit test (Colab, CPU) |
| `04_second_architecture_deeplab.ipynb` | Same as 1-2 with DeepLabV3+ |
| `scripts/fig1_map.py` | Figure 1 (run in Colab, reads Drive `EnvRisk/`) |
| `scripts/make_figs.py` | Figures 2-4 from `data/nb3/*.csv` |
| `scripts/make_manuscript.js` | Builds `Manuscript*.docx` and `Highlights.docx` (docx-js) |
| `data/nb3/` | Result tables from notebook 3 |
| `figures/` | Figures 1-4 |

## Data not included
- Copernicus EMSR629 vector products: https://mapping.emergency.copernicus.eu/activations/EMSR629
- UNOSAT district exposure table (FL20220808PAK): Humanitarian Data Exchange (https://data.humdata.org)
- Sen1Floods11, Sentinel-1, WorldPop, GHSL, Meta HRSL and JRC Global Surface Water are read directly by the notebooks.
