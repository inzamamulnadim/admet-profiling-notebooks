# ADMET Profiling and Lead Selection (7 steps, 37 switchable parameters)

Two notebooks that take a table of compounds (`SMILES` + an ID column) and filter it step by step:

**1 Lipinski → 2 Beyond Lipinski → 3 Absorption → 4 Distribution → 5 Metabolism → 6 Excretion → 7 Toxicity**

* **37 parameters**, each one with three settings: **ON** (needed or not), **MIN** and **MAX** (the allowed range). Switch a parameter off, or raise or lower its range, in the settings cell.
* Predictions come from [ADMET-AI](https://github.com/swansonk14/admet_ai) (Chemprop-RDKit) plus RDKit descriptors.
* Output: a *pure* Excel file with all 37 parameters, a *filtering* Excel file with only the parameters that are ON (why and where each compound was dropped), and a **screening attrition funnel plot** (PNG) with a short analysis.

| Folder | Use it when |
|---|---|
| `Colab/` | You work in Google Colab: open `ADMET_Analysis_Colab.ipynb`, fill the form in cell 2, **Runtime ▸ Run all**. |
| `Antigravity/` | You work on your own computer (Antigravity, VS Code, Jupyter). Python 3.11 or newer. Run `python setup_install.py` once, then open `ADMET_Analysis.ipynb` or run `python ADMET_Analysis.py`. See `README_Antigravity.md` (Bangla) for details. |

Your own compound table (for example `Compound.xlsx`) is not part of this repository. Put it next to the notebook, or upload it when the notebook asks.

## Please note
The values are computer predictions, meant to rank and prioritise compounds, not to replace laboratory experiments. The default ranges are common starting values and can all be changed.

## Citation
If you use these notebooks, please cite this repository (see `CITATION.cff`) and the tool behind the predictions:

Swanson K, Walther P, Leitz J, Mukherjee S, Wu JC, Shivnaraine RV, Zou J. *ADMET-AI: a machine learning ADMET platform for evaluation of large-scale chemical libraries.* Bioinformatics 40(7):btae416, 2024. doi:10.1093/bioinformatics/btae416

## License
Copyright (c) 2026 Inzamamul Hoque Nadim. Released under the [MIT License](LICENSE).
The notebooks install and use third-party libraries (ADMET-AI, MIT; RDKit, BSD-3-Clause; pandas, NumPy, openpyxl, matplotlib) under their own licenses; they are not redistributed here.
