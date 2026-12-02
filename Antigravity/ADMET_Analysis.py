# © 2026 Inzamamul Hoque Nadim · Released under the MIT License (see LICENSE)
# ADMET_Analysis.py — same code as ADMET_Analysis.ipynb. "# %%" cell markers work in Antigravity / VS Code / Spyder.
# Run:  python ADMET_Analysis.py   (needs Compound.xlsx next to it; first time:  python setup_install.py)

# %% [markdown]
# # 🧬 ADMET Profiling & Lead Selection (Day 5) — Antigravity / VS Code / Jupyter
#
# From a docking-hit table to drug-like leads in **7 steps**: Lipinski → Beyond Lipinski → A → D → M → E → T. **37 parameters; each one has ON · MIN · MAX** in cell 2. Only the parameters that are ON reach the two Excel files and the filter. One graph at the end: the screening attrition funnel plot.
#
# ### ▶️ How to run (details: `README_Antigravity.md`)
# 1. Put `Compound.xlsx` next to this notebook.
# 2. Select a **Python 3.11+** kernel (top right), then **Run All**. Cell 1 installs anything that is missing (first run: a few minutes).
# 3. Values to change live only in **Cell 2**: files, target, and for every parameter `<NAME>_ON, <NAME>_MIN, <NAME>_MAX`.
#
# All rules start ON with the standard values, so with everything ON very few or no compounds survive; switch rules OFF or loosen them step by step.
# Results go to `admet_outputs/`: `ADMET_7Step_RawData.xlsx`, `ADMET_7Step_Filtering.xlsx`, `ADMET_7Step_Funnel.png`, `ADMET_7Step_Package.zip`.

# %% [markdown]
# ## 1 · Setup
# Installs only what is missing, then imports everything.

# %%
# ═══ Cell 1 · Install & Import Libraries ═══
import sys, os, subprocess, importlib, importlib.util, importlib.metadata as md_, platform, warnings, logging
warnings.filterwarnings("ignore")

if sys.version_info < (3, 11):
    raise SystemExit(f"Python {platform.python_version()} is too old. ADMET-AI needs Python 3.11 or newer "
                     "(Colab: already fine.  Local: select a 3.11+ kernel / environment).")

IN_COLAB = "google.colab" in sys.modules

# (import name, pip name)
REQUIRED = [("rdkit", "rdkit"), ("admet_ai", "admet-ai"), ("pandas", "pandas"), ("numpy", "numpy"),
            ("openpyxl", "openpyxl"), ("tqdm", "tqdm"), ("matplotlib", "matplotlib")]

def _missing(pkgs):
    return [pip for mod, pip in pkgs if importlib.util.find_spec(mod) is None]

_loaded_before = {m: sys.modules[m].__version__ for m in ("numpy", "pandas") if m in sys.modules}
todo = _missing(REQUIRED)
if todo:
    print("Installing:", ", ".join(todo), "  (first run only — admet-ai downloads PyTorch, please wait)")
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", *todo])
    except subprocess.CalledProcessError:
        raise SystemExit("pip install failed. Check the internet connection, then run  python setup_install.py  "
                         "(it prints exactly which library failed and why).")
    importlib.invalidate_caches()

# numpy / pandas upgraded while already loaded in memory (happens on Colab) -> restart needed
_stale = [m for m, v in _loaded_before.items() if md_.version(m) != v]
if _stale:
    raise SystemExit(f"{', '.join(_stale)} was upgraded during installation.\n"
                     "➜ Colab: Runtime ▸ Restart session, then Run all again (nothing needs to be installed the second time).")

import numpy as np, pandas as pd, re, io, time, zipfile
from pathlib import Path
from rdkit import Chem, RDLogger
from rdkit.Chem import rdMolDescriptors, RDConfig
RDLogger.DisableLog("rdApp.*")
try:                                                   # synthetic-accessibility score (ships with RDKit)
    sys.path.append(os.path.join(RDConfig.RDContribDir, "SA_Score"))
    import sascorer
except Exception:
    sascorer = None
try:
    from IPython.display import display
except ImportError:                                   # plain `python ADMET_Analysis.py`
    display = print
try:
    from admet_ai import ADMETModel
except Exception as e:
    raise SystemExit(f"ADMET-AI could not be imported ({e}).\n➜ Colab: Runtime ▸ Restart session and Run all.  "
                     "Local: run  python setup_install.py")
for _n in ("lightning", "lightning.pytorch", "pytorch_lightning"):
    logging.getLogger(_n).setLevel(logging.ERROR)

pd.set_option("display.max_columns", 60); pd.set_option("display.width", 220)
pd.set_option("display.float_format", "{:.3f}".format)

print(f"✅ Ready  ·  Python {platform.python_version()}  ·  RDKit {md_.version('rdkit')}  ·  ADMET-AI {md_.version('admet-ai')}"
      f"  ·  {'Google Colab' if IN_COLAB else 'Local (' + platform.system() + ')'}")

# %% [markdown]
# ## 2 · Settings · Switches · Ranges
# ✏️ Files, target, and for every parameter: ON (need) · MIN · MAX. Only ON parameters reach Excel.

# %%
# ═══ Cell 2 · Settings · Switches · Ranges (all 7 steps) ═══
# ✏️  ONLY EDIT THE VALUES IN THIS CELL — the rest of the notebook needs no changes.

# ── Compound library (.xlsx or .csv with a SMILES column + an ID column such as PUBCHEM_CID)
INPUT_SOURCE = "Local file"        # keep as it is on your computer
DATASET_FILE = "Compound.xlsx"     # file name (next to this notebook) or a full path, e.g. r"C:\Users\user\Desktop\MLBDD\DAY_5\Compound.xlsx"
OUTPUT_DIR   = "admet_outputs"     # results folder (created next to the notebook)

# ── Target & options
TARGET_TYPE  = "non-CNS"           # "non-CNS" (target outside the brain): BBB rule NOT needed   |   "CNS" (brain drug): BBB rule needed, TPSA uses TPSA_CNS_MAX
TPSA_CNS_MAX = 90                  # used only when TARGET_TYPE = "CNS"
USE_CACHE    = True                # True = reuse earlier ADMET-AI predictions (a re-run takes seconds)

# ── Every parameter:   <NAME>_ON, <NAME>_MIN, <NAME>_MAX = need?, lowest allowed, highest allowed
#    ON  = True  -> parameter is needed (it filters and goes to the filtering Excel).   False -> no need.
#    MIN / MAX   -> None = no limit on that side. Raise / lower the number to loosen / tighten the rule.
#    ON with MIN = None and MAX = None  -> report only (value in Excel, nobody removed).
#    "below" rules pass when value < MAX (strict); all others pass when MIN <= value <= MAX.
#    All 37 rules start ON with the standard values. With everything ON very few or no compounds survive: switch rules OFF or loosen them step by step.


# ── Step 1 · Lipinski
MW_ON, MW_MIN, MW_MAX             = True, None , 500     # MW (g/mol) — molecular weight
LOGP_ON, LOGP_MIN, LOGP_MAX       = True, None , 5       # LogP — lipophilicity (octanol/water)
HBD_ON, HBD_MIN, HBD_MAX          = True, None , 5       # H-bond donors — count
HBA_ON, HBA_MIN, HBA_MAX          = True, None , 10      # H-bond acceptors — count

# ── Step 2 · Beyond Lipinski
ROTB_ON, ROTB_MIN, ROTB_MAX       = True, None , 10      # Rotatable bonds — count (Veber)
TPSA_ON, TPSA_MIN, TPSA_MAX       = True, None , 140     # TPSA (Å²) — polar surface area; CNS target uses TPSA_CNS_MAX
QED_ON, QED_MIN, QED_MAX          = True, 0.5  , None    # QED — drug-likeness 0-1
SA_ON, SA_MIN, SA_MAX             = True, None , 6       # Synthetic accessibility — 1 easy ... 10 very hard
STEREO_ON, STEREO_MIN, STEREO_MAX = True, None , 3       # Stereo centers — count
PAINS_ON, PAINS_MIN, PAINS_MAX    = True, None , 0       # PAINS alert — number of alerts
BRENK_ON, BRENK_MIN, BRENK_MAX    = True, None , 0       # BRENK alert — number of alerts (can loosen to 2)
NIH_ON, NIH_MIN, NIH_MAX          = True, None , 0       # NIH alert — number of alerts (can loosen to 2)

# ── Step 3 · Absorption
HIA_ON, HIA_MIN, HIA_MAX          = True, 0.5  , None    # HIA (GI absorption) — probability
BIOAV_ON, BIOAV_MIN, BIOAV_MAX    = True, 0.5  , None    # Bioavailability — probability
PGP_ON, PGP_MIN, PGP_MAX          = True, None , 0.3     # Pgp substrate — probability (low = not pumped out)
PAMPA_ON, PAMPA_MIN, PAMPA_MAX    = True, 0.7  , None    # PAMPA — probability
CACO2_ON, CACO2_MIN, CACO2_MAX    = True, -5.15, None    # Caco-2 (log Papp) — log Papp
LOGD_ON, LOGD_MIN, LOGD_MAX       = True, 1    , 3       # Lipophilicity (logD) — logD 7.4
SOL_ON, SOL_MIN, SOL_MAX          = True, -4   , None    # Solubility (logS) — logS

# ── Step 4 · Distribution
PPBR_ON, PPBR_MIN, PPBR_MAX       = True, None , 90      # PPBR (% bound) — % bound; filter is '< max'  [below MAX]
BBB_ON, BBB_MIN, BBB_MAX          = True, 0.7  , None    # BBB permeant — probability; needed only for a CNS target
VDSS_ON, VDSS_MIN, VDSS_MAX       = True, 0.5  , 5       # VDss (L/kg) — L/kg

# ── Step 5 · Metabolism
CYP1A2_ON, CYP1A2_MIN, CYP1A2_MAX = True, None , 0.7     # CYP1A2 inhibition — probability; filter is '< max'  [below MAX]
CYP2C9_ON, CYP2C9_MIN, CYP2C9_MAX = True, None , 0.7     # CYP2C9 inhibition — probability; filter is '< max'  [below MAX]
CYP2C19_ON, CYP2C19_MIN, CYP2C19_MAX= True, None , 0.7     # CYP2C19 inhibition — probability; filter is '< max'  [below MAX]
CYP2D6_ON, CYP2D6_MIN, CYP2D6_MAX = True, None , 0.7     # CYP2D6 inhibition — probability; filter is '< max'  [below MAX]
CYP3A4_ON, CYP3A4_MIN, CYP3A4_MAX = True, None , 0.7     # CYP3A4 inhibition — probability; filter is '< max'  [below MAX]

# ── Step 6 · Excretion
HALF_ON, HALF_MIN, HALF_MAX       = True, 4    , 24      # Half-life (h) — hours
CLHEP_ON, CLHEP_MIN, CLHEP_MAX    = True, None , 30      # Hepatocyte clearance — uL/min/10^6 cells; filter is '< max'  [below MAX]
CLMIC_ON, CLMIC_MIN, CLMIC_MAX    = True, None , 30      # Microsome clearance — mL/min/g; filter is '< max'  [below MAX]

# ── Step 7 · Toxicity
HERG_ON, HERG_MIN, HERG_MAX       = True, None , 0.7     # hERG (cardiotoxicity) — probability; filter is '< max'  [below MAX]
AMES_ON, AMES_MIN, AMES_MAX       = True, None , 0.7     # AMES (mutagenicity) — probability; filter is '< max'  [below MAX]
DILI_ON, DILI_MIN, DILI_MAX       = True, None , 0.7     # DILI (hepatotoxicity) — probability; filter is '< max'  [below MAX]
CARC_ON, CARC_MIN, CARC_MAX       = True, None , 0.7     # Carcinogenicity — probability; filter is '< max'  [below MAX]
CLINTOX_ON, CLINTOX_MIN, CLINTOX_MAX= True, None , 0.7     # ClinTox — probability; filter is '< max'  [below MAX]
SKIN_ON, SKIN_MIN, SKIN_MAX       = True, None , 0.7     # Skin sensitization — probability; filter is '< max'  [below MAX]
LD50_ON, LD50_MIN, LD50_MAX       = True, None , 3.0     # Oral rat acute toxicity LD50 — -log(mol/kg); lower = safer


STEPS = ['Lipinski', 'Beyond Lipinski', 'Absorption', 'Distribution', 'Metabolism', 'Excretion', 'Toxicity']
# (step, name, label, column, source) — the list of every parameter of the 7 steps
CATALOG = [
    (1, 'MW', 'MW (g/mol)', 'molecular_weight', 'RDKit'),
    (1, 'LOGP', 'LogP', 'logP', 'RDKit'),
    (1, 'HBD', 'H-bond donors', 'hydrogen_bond_donors', 'RDKit'),
    (1, 'HBA', 'H-bond acceptors', 'hydrogen_bond_acceptors', 'RDKit'),
    (2, 'ROTB', 'Rotatable bonds', 'rotatable_bonds', 'RDKit'),
    (2, 'TPSA', 'TPSA (Å²)', 'tpsa', 'RDKit'),
    (2, 'QED', 'QED', 'QED', 'RDKit'),
    (2, 'SA', 'Synthetic accessibility', 'SA_score', 'RDKit'),
    (2, 'STEREO', 'Stereo centers', 'stereo_centers', 'RDKit'),
    (2, 'PAINS', 'PAINS alert', 'PAINS_alert', 'RDKit'),
    (2, 'BRENK', 'BRENK alert', 'BRENK_alert', 'RDKit'),
    (2, 'NIH', 'NIH alert', 'NIH_alert', 'RDKit'),
    (3, 'HIA', 'HIA (GI absorption)', 'HIA_Hou', 'ADMET-AI'),
    (3, 'BIOAV', 'Bioavailability', 'Bioavailability_Ma', 'ADMET-AI'),
    (3, 'PGP', 'Pgp substrate', 'Pgp_Broccatelli', 'ADMET-AI'),
    (3, 'PAMPA', 'PAMPA', 'PAMPA_NCATS', 'ADMET-AI'),
    (3, 'CACO2', 'Caco-2 (log Papp)', 'Caco2_Wang', 'ADMET-AI'),
    (3, 'LOGD', 'Lipophilicity (logD)', 'Lipophilicity_AstraZeneca', 'ADMET-AI'),
    (3, 'SOL', 'Solubility (logS)', 'Solubility_AqSolDB', 'ADMET-AI'),
    (4, 'PPBR', 'PPBR (% bound)', 'PPBR_AZ', 'ADMET-AI'),
    (4, 'BBB', 'BBB permeant', 'BBB_Martins', 'ADMET-AI'),
    (4, 'VDSS', 'VDss (L/kg)', 'VDss_Lombardo', 'ADMET-AI'),
    (5, 'CYP1A2', 'CYP1A2 inhibition', 'CYP1A2_Veith', 'ADMET-AI'),
    (5, 'CYP2C9', 'CYP2C9 inhibition', 'CYP2C9_Veith', 'ADMET-AI'),
    (5, 'CYP2C19', 'CYP2C19 inhibition', 'CYP2C19_Veith', 'ADMET-AI'),
    (5, 'CYP2D6', 'CYP2D6 inhibition', 'CYP2D6_Veith', 'ADMET-AI'),
    (5, 'CYP3A4', 'CYP3A4 inhibition', 'CYP3A4_Veith', 'ADMET-AI'),
    (6, 'HALF', 'Half-life (h)', 'Half_Life_Obach', 'ADMET-AI'),
    (6, 'CLHEP', 'Hepatocyte clearance', 'Clearance_Hepatocyte_AZ', 'ADMET-AI'),
    (6, 'CLMIC', 'Microsome clearance', 'Clearance_Microsome_AZ', 'ADMET-AI'),
    (7, 'HERG', 'hERG (cardiotoxicity)', 'hERG', 'ADMET-AI'),
    (7, 'AMES', 'AMES (mutagenicity)', 'AMES', 'ADMET-AI'),
    (7, 'DILI', 'DILI (hepatotoxicity)', 'DILI', 'ADMET-AI'),
    (7, 'CARC', 'Carcinogenicity', 'Carcinogens_Lagunin', 'ADMET-AI'),
    (7, 'CLINTOX', 'ClinTox', 'ClinTox', 'ADMET-AI'),
    (7, 'SKIN', 'Skin sensitization', 'Skin_Reaction', 'ADMET-AI'),
    (7, 'LD50', 'Oral rat acute toxicity LD50', 'LD50_Zhu', 'ADMET-AI'),
]
STRICT_MAX = set(['AMES', 'CARC', 'CLHEP', 'CLINTOX', 'CLMIC', 'CYP1A2', 'CYP2C19', 'CYP2C9', 'CYP2D6', 'CYP3A4', 'DILI', 'HERG', 'PPBR', 'SKIN'])          # these rules pass when value < MAX (all others: MIN <= value <= MAX)
CNS = (TARGET_TYPE == "CNS")

def _bound(v):
    """None, '' or 'none' -> no limit; otherwise a number."""
    if v is None or (isinstance(v, str) and v.strip().lower() in ("", "none")):
        return None
    return float(v)

def _pretty(lo, hi, strict):
    a = f"≥ {lo:g}" if lo is not None else ""
    b = (f"< {hi:g}" if strict else f"≤ {hi:g}") if hi is not None else ""
    return " and ".join(x for x in (a, b) if x) or "report only"

ALL = [dict(step=st, key=k, label=lab, col=c, src=sr) for st, k, lab, c, sr in CATALOG]   # every parameter (the pure Excel uses all of them)
ON, RULES, REPORT_ONLY = [], [], []         # ON = every needed parameter, RULES = those that also filter
for step, key, label, col, src in CATALOG:
    if not bool(globals()[f"{key}_ON"]):
        continue
    if key == "BBB" and not CNS:
        continue                              # BBB is not needed for a non-CNS target
    lo, hi = _bound(globals()[f"{key}_MIN"]), _bound(globals()[f"{key}_MAX"])
    if key == "TPSA" and CNS:
        hi = _bound(TPSA_CNS_MAX)
    item = dict(step=step, key=key, label=label, col=col, src=src, lo=lo, hi=hi, strict=key in STRICT_MAX)
    item["text"] = _pretty(lo, hi, item["strict"])
    ON.append(item)
    (RULES if (lo is not None or hi is not None) else REPORT_ONLY).append(item)

def rule_pass(series, r):
    """True where `series` satisfies rule r; missing values fail."""
    s = pd.to_numeric(series, errors="coerce"); ok = pd.Series(True, index=s.index)
    if r["lo"] is not None:
        ok &= s >= r["lo"]
    if r["hi"] is not None:
        ok &= (s < r["hi"]) if r["strict"] else (s <= r["hi"])
    return ok & s.notna()

# the table of switched-ON parameters: one column per step
cols7 = {}
for s in range(1, 8):
    cols7[f"{s} · {STEPS[s - 1]}"] = [f"{r['label']}  {r['text']}" for r in ON if r["step"] == s]
n = max([len(v) for v in cols7.values()] + [1])
param_map = pd.DataFrame({k: v + [""] * (n - len(v)) for k, v in cols7.items()})
per_step = [sum(1 for r in RULES if r["step"] == s) for s in range(1, 8)]
display(param_map)
print(f"Target: {TARGET_TYPE}   ·   {len(ON)} parameters ON (of {len(CATALOG)})   ·   {len(RULES)} filter rules in 7 steps {per_step}   ·   {len(REPORT_ONLY)} report-only")
if not ON:
    raise SystemExit("Every parameter is OFF. Switch at least one ON in this cell.")

# %% [markdown]
# ## 3 · Calculate all parameters
# Loads the table, runs RDKit + ADMET-AI (cached) and writes **ADMET_7Step_RawData.xlsx** (pure file: every compound, all parameters, grouped in the 7 steps).

# %%
# ═══ Cell 3 · Calculate the Selected Parameters (RDKit + ADMET-AI) ═══
def find_file(name):
    p = Path(name.strip().strip('"').strip("'")).expanduser()
    if p.is_file():
        return p
    for base in (Path.cwd(), Path.cwd() / "data", Path.cwd().parent, Path.cwd().parent.parent, Path("/content")):
        if (base / p.name).is_file():
            return base / p.name
    return None

def read_table(src, name):
    return pd.read_csv(src) if str(name).lower().endswith((".csv", ".txt")) else pd.read_excel(src)

path = None
if INPUT_SOURCE == "Google Drive":
    from google.colab import drive
    drive.mount("/content/drive")
    p = Path(DATASET_FILE)
    path = p if p.is_absolute() else Path("/content/drive/MyDrive") / DATASET_FILE
    if not path.is_file():
        raise FileNotFoundError(f"Not found in Google Drive: {path}\nWrite the path inside MyDrive, e.g.  MLBDD/DAY_5/Compound.xlsx")
else:
    path = find_file(DATASET_FILE)

if path is not None:
    df_raw, source = read_table(path, path.name), str(path)
elif INPUT_SOURCE.startswith("Upload") and IN_COLAB:
    from google.colab import files
    print(f"Choose '{DATASET_FILE}' (or your own table) from your computer:")
    uploaded = files.upload()
    name, data = next(iter(uploaded.items()))
    df_raw, source = read_table(io.BytesIO(data), name), name
else:
    raise FileNotFoundError(f"'{DATASET_FILE}' not found.\nPut it in this folder ({Path.cwd()}) "
                            "or write its full path in DATASET_FILE (step 2).")

cols = {c.lower().strip(): c for c in df_raw.columns}
smiles_col = next((cols[k] for k in cols if "smiles" in k), None)
if smiles_col is None:
    raise ValueError(f"No SMILES column found. Columns present: {list(df_raw.columns)}")
ID_COL = (next((cols[k] for k in ("pubchem_cid", "cid", "compound_id", "id", "name") if k in cols), None)
          or next((c for c in df_raw.columns if c != smiles_col), None) or "ID")      # fall back to the first other column
lib = pd.DataFrame({ID_COL: df_raw[ID_COL] if ID_COL in df_raw.columns else range(1, len(df_raw) + 1),
                    "SMILES": df_raw[smiles_col].astype(str).str.strip()})
print(f"✅ {Path(source).name}: {len(lib)} compounds   ·   ID column: {ID_COL}   ·   SMILES column: {smiles_col}")
display(lib.head())


OUT = Path(OUTPUT_DIR); OUT.mkdir(parents=True, exist_ok=True)
CACHE = OUT / "admet_predictions_cache.csv"

ok = lib["SMILES"].map(lambda s: Chem.MolFromSmiles(s) is not None)
if (~ok).any():
    print(f"⚠️  {(~ok).sum()} invalid SMILES skipped: {lib.loc[~ok, ID_COL].tolist()[:10]}")
work = lib[ok].reset_index(drop=True)

# ── ADMET-AI predictions for ALL parameters (cached by SMILES), so the pure Excel is always complete
cached = pd.read_csv(CACHE) if (USE_CACHE and CACHE.exists()) else pd.DataFrame(columns=["SMILES"])
cached = cached.drop_duplicates("SMILES")
todo = [s for s in dict.fromkeys(work["SMILES"]) if s not in set(cached["SMILES"])]

t0 = time.time()
if todo:
    print(f"Running ADMET-AI on {len(todo)} unique molecules  (from cache: {work['SMILES'].nunique() - len(todo)})"
          f" — about {max(1, len(todo) // 50)} s on a normal CPU, please wait …")
    import contextlib
    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):   # hide the very long progress bars
        pred = ADMETModel().predict(smiles=todo).reset_index(drop=True)
    assert len(pred) == len(todo), "ADMET-AI returned an unexpected number of rows"
    pred.insert(0, "SMILES", todo)
    cached = pd.concat([cached, pred], ignore_index=True)
    cached.to_csv(CACHE, index=False)
else:
    print("All predictions found in the cache — ADMET-AI not run.")
res = work.merge(cached, on="SMILES", how="left")

# ── RDKit parameters that ADMET-AI does not give
def rdkit_extra(smi):
    m = Chem.MolFromSmiles(smi)
    d = dict(rotatable_bonds=rdMolDescriptors.CalcNumRotatableBonds(m))
    if sascorer:                                          # synthetic accessibility needs RDKit's Contrib folder
        d["SA_score"] = sascorer.calculateScore(m)
    return d
res = pd.concat([res, pd.DataFrame([rdkit_extra(s) for s in res["SMILES"]], index=res.index)], axis=1)

missing = sorted({r["col"] for r in ALL} - set(res.columns))
if missing:
    print("⚠️  Columns not produced by this ADMET-AI / RDKit version (those parameters are skipped):", missing)
    ALL = [r for r in ALL if r["col"] in res.columns]
    ON = [r for r in ON if r["col"] in res.columns]
    RULES = [r for r in RULES if r["col"] in res.columns]
    REPORT_ONLY = [r for r in REPORT_ONLY if r["col"] in res.columns]
print(f"✅ {len(res)} molecules · {len(ALL)} parameters calculated · {len(ON)} switched ON · {time.time() - t0:.0f} s")

# ── Excel file 1 (pure): every compound, ALL parameters, columns grouped in the 7 steps. The ON/OFF switches do not change this file.
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
STEP_COLORS = ["2F6A5E", "4A9B2C", "7DB52A", "E3A02F", "B5483A", "5F716C", "1E2B28"]

def fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)

def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row, c); cell.fill = fill("2F6A5E"); cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def widths(ws, mn=9, mx=42):
    for col in ws.columns:
        w = max((len(str(c.value)) for c in col[:60] if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w + 2, mn), mx)

layout = [("Compound", ID_COL, ID_COL, 0), ("Compound", "SMILES", "SMILES", 0)]
for r in ALL:
    layout.append((f"{r['step']} · {STEPS[r['step'] - 1]}", r["label"], r["col"], r["step"]))

RAW_XLSX = OUT / "ADMET_7Step_RawData.xlsx"
wb = Workbook(); ws = wb.active; ws.title = "Raw_Data_7_Steps"
ws.append([g for g, *_ in layout]); ws.append([lab for _, lab, *_ in layout])
for row in res[[c for _, _, c, _ in layout]].itertuples(index=False):
    ws.append([None if (isinstance(v, float) and np.isnan(v)) else (float(f"{v:.6g}") if isinstance(v, (float, np.floating)) else
                                                                    (v.item() if isinstance(v, np.generic) else v)) for v in row])
start = 1
for j in range(1, len(layout) + 2):                         # merge the step name over its columns
    if j == len(layout) + 1 or layout[j - 1][0] != layout[start - 1][0]:
        s = layout[start - 1][3]
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=j - 1)
        c1 = ws.cell(1, start); c1.value = layout[start - 1][0]; c1.fill = fill(STEP_COLORS[s - 1] if s else "1E2B28")
        c1.font = Font(bold=True, color="FFFFFF", size=12); c1.alignment = Alignment(horizontal="center", vertical="center")
        start = j
for j, (_, lab, _, s) in enumerate(layout, start=1):
    c2 = ws.cell(2, j); base = STEP_COLORS[s - 1] if s else "1E2B28"
    c2.fill, c2.font = fill(base), Font(bold=True, color="FFFFFF")
    c2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[2].height = 34
ws.freeze_panes = "C3"; ws.auto_filter.ref = f"A2:{get_column_letter(len(layout))}{len(res) + 2}"
widths(ws, 10, 16); ws.column_dimensions["B"].width = 28

wl = wb.create_sheet("Parameter_List")                       # one parameter per row
wl.append(["Step", "Parameter", "Column", "Source"])
for r in ALL:
    wl.append([f"{r['step']} · {STEPS[r['step'] - 1]}", r["label"], r["col"], r["src"]])
style_header(wl, 1, 4); widths(wl, 12, 40); wl.freeze_panes = "A2"
wb.save(RAW_XLSX)
print(f"✅ Saved (pure file: all compounds, all {len(ALL)} parameters in 7 step blocks): {RAW_XLSX.resolve()}")

# %% [markdown]
# ## 4 · Filter in 7 steps
# Lipinski → Beyond Lipinski → A → D → M → E → T. Writes **ADMET_7Step_Filtering.xlsx** (only the ON parameters: at which step and why each compound was dropped) and draws the **screening attrition funnel plot** with a short analysis.

# %%
# ═══ Cell 4 · Filter in 7 Steps + Excel + Attrition Funnel Plot ═══
reached_before, step_ok, rule_ok = {}, {}, {}
alive = pd.Series(True, index=res.index)
dropped_at = pd.Series(0, index=res.index)
for s in range(1, 8):
    reached_before[s] = alive.copy()
    ok_s = pd.Series(True, index=res.index)
    for r in RULES:
        if r["step"] == s:
            rule_ok[r["key"]] = rule_pass(res[r["col"]], r)
            ok_s &= rule_ok[r["key"]]
    step_ok[s] = ok_s
    dropped_at[alive & ~ok_s] = s
    alive &= ok_s
res["Selected"] = alive
res["Dropped_at_step"] = dropped_at

# ── funnel: how many compounds enter and leave each step
funnel = []
for s in range(1, 8):
    rs = [r for r in RULES if r["step"] == s]
    n_in, n_out = int(reached_before[s].sum()), int((reached_before[s] & step_ok[s]).sum())
    fails = {r["label"]: int((reached_before[s] & ~rule_ok[r["key"]]).sum()) for r in rs}
    main = max(fails, key=fails.get) if fails and max(fails.values()) > 0 else "-"
    funnel.append({"Step": s, "Name": STEPS[s - 1], "Rules": len(rs), "Compounds_in": n_in, "Dropped": n_in - n_out, "Remaining": n_out,
                   "Remaining_%_of_library": round(100 * n_out / max(len(res), 1), 1), "Biggest_reason": main})
funnel_df = pd.DataFrame(funnel)
display(funnel_df)

# ── why was each compound dropped?
def why(i):
    s = int(dropped_at[i]); bits = []
    for r in RULES:
        if r["step"] == s and not rule_ok[r["key"]][i]:
            v = res.at[i, r["col"]]
            bits.append(f"{r['label']} = {v:.3g} (rule: {r['text']})" if pd.notna(v) else f"{r['label']} missing")
    return "; ".join(bits)

fate = res[[ID_COL, "SMILES"]].copy()
fate["Result"] = np.where(res["Selected"], "SELECTED", "dropped")
fate["Dropped_at_step"] = [int(v) if v else "" for v in res["Dropped_at_step"]]
fate["Dropped_at_name"] = [STEPS[s - 1] if s else "" for s in res["Dropped_at_step"]]
fate["Why_dropped"] = [why(i) if dropped_at[i] else "" for i in res.index]
for s in range(1, 8):
    if any(r["step"] == s for r in RULES):                   # a step with no active rule has nothing to pass
        fate[f"Step{s}_{STEPS[s - 1].replace(' ', '')}"] = np.where(~reached_before[s], "-", np.where(step_ok[s], "pass", "FAIL"))

step_rules = {s: [r for r in RULES if r["step"] == s] for s in range(1, 8)}
rule_df = pd.DataFrame([{"Step": f"{r['step']} · {STEPS[r['step'] - 1]}", "Rule": r["label"], "Must_pass": r["text"],
                         "Compounds_reaching_step": int(reached_before[r["step"]].sum()),
                         "Failed_this_rule": int((reached_before[r["step"]] & ~rule_ok[r["key"]]).sum()),
                         "Failed_only_this_rule": int((reached_before[r["step"]] & ~rule_ok[r["key"]]
                                                       & (sum((~rule_ok[q["key"]]).astype(int) for q in step_rules[r["step"]]) == 1)).sum())}
                        for r in RULES], columns=["Step", "Rule", "Must_pass", "Compounds_reaching_step", "Failed_this_rule", "Failed_only_this_rule"])

sort_by = "QED" if any(r["key"] == "QED" for r in ON) else None
selected = res[res["Selected"]]
if sort_by:
    selected = selected.sort_values(sort_by, ascending=False)
n_fail_in_step = pd.Series([sum(1 for r in RULES if r["step"] == dropped_at[i] and not rule_ok[r["key"]][i]) for i in res.index], index=res.index)
closest = res[~res["Selected"]].assign(_f=n_fail_in_step).sort_values(["Dropped_at_step", "_f"] + (["QED"] if sort_by else []),
                                                                     ascending=[False, True] + ([False] if sort_by else [])).head(10).drop(columns="_f")

# ── Excel file 2: where and how every compound was dropped (only the parameters that are ON)
FILTER_XLSX = OUT / "ADMET_7Step_Filtering.xlsx"
IS_RULE = {r["col"] for r in RULES}
show_cols = [ID_COL, "SMILES"] + [r["col"] for r in ON]
LABEL = {r["col"]: r["label"] for r in ON}
cut_df = pd.DataFrame([(f"{r['step']} · {STEPS[r['step'] - 1]}", r["label"], r["col"], r["text"], "filter" if r["col"] in IS_RULE else "report only") for r in ON],
                      columns=["Step", "Parameter", "Column", "Must pass", "Role"])
with pd.ExcelWriter(FILTER_XLSX, engine="openpyxl") as xw:
    funnel_df.to_excel(xw, sheet_name="Funnel", index=False)
    fate.to_excel(xw, sheet_name="Compound_Fate", index=False)
    selected[show_cols].rename(columns=LABEL).to_excel(xw, sheet_name="Selected", index=False)
    closest[show_cols + ["Dropped_at_step"]].rename(columns=LABEL).to_excel(xw, sheet_name="Closest_Candidates", index=False)
    rule_df.to_excel(xw, sheet_name="Dropped_per_Rule", index=False)
    cut_df.to_excel(xw, sheet_name="Cutoffs_Used", index=False)
    for ws_ in xw.book.worksheets:
        style_header(ws_, 1, ws_.max_column); widths(ws_, 10, 60); ws_.freeze_panes = "A2"
        ws_.auto_filter.ref = ws_.dimensions


# ── Screening attrition funnel plot + analysis (saved as a PNG and put in the ZIP)
import matplotlib
import matplotlib.pyplot as plt
FUNNEL_PNG = OUT / "ADMET_7Step_Funnel.png"
n_lib = len(res)
fd = funnel_df.copy()
fd["Dropped_%_of_step"] = [round(100 * d / n, 1) if n else 0.0 for d, n in zip(fd["Dropped"], fd["Compounds_in"])]
fd["Active"] = fd["Rules"] > 0
labels = ["Library"] + [f"{r.Step} · {r.Name}" for r in fd.itertuples()]
counts = [n_lib] + fd["Remaining"].tolist()
cols = ["#" + c for c in STEP_COLORS]
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 6.4), gridspec_kw={"width_ratios": [1.25, 1]})
y = list(range(len(counts)))[::-1]
for yi, lab, n, i in zip(y, labels, counts, range(len(counts))):
    active = True if i == 0 else bool(fd["Active"].iloc[i - 1])
    colr = "#5F716C" if i == 0 else cols[i - 1]
    w = max(n, 0)
    ax1.barh(yi, w, left=(n_lib - w) / 2, height=0.72, color=colr, alpha=0.9 if active else 0.25,
             hatch=None if active else "//", edgecolor="white")
    txt = f"{n}  ({100 * n / max(n_lib, 1):.1f}%)" + ("" if active else "  · step skipped (all OFF)")
    if n > 0.28 * n_lib and active:
        ax1.text(n_lib / 2, yi, txt, ha="center", va="center", fontsize=10, fontweight="bold", color="white")
    else:
        ax1.text((n_lib + w) / 2 + 0.015 * n_lib, yi, txt, ha="left", va="center", fontsize=10, fontweight="bold", color="#1E2B28")
ax1.set_yticks(y); ax1.set_yticklabels(labels, fontsize=10)
ax1.set_xlim(0, n_lib); ax1.set_xticks([]); ax1.spines[["top", "right", "bottom"]].set_visible(False)
ax1.set_title("Compounds remaining after each step", loc="left", fontsize=12, fontweight="bold")
yy = y[1:]
rates = fd["Dropped_%_of_step"].tolist()
for yi, rt, r, i in zip(yy, rates, fd.itertuples(), range(len(fd))):
    ax2.barh(yi, rt, height=0.72, color=cols[i], alpha=0.9 if r.Active else 0.25, hatch=None if r.Active else "//", edgecolor="white")
    note = f"{r.Dropped} of {r.Compounds_in}" + (f" · {r.Biggest_reason}" if r.Dropped and r.Biggest_reason != "-" else "")
    ax2.text(rt + 1.5, yi, note, va="center", fontsize=9, color="#1E2B28")
ax2.set_yticks(yy); ax2.set_yticklabels([]); ax2.set_ylim(min(y) - 0.6, max(y) + 0.6)
ax2.set_xlim(0, 175); ax2.set_xticks([0, 20, 40, 60, 80, 100]); ax2.tick_params(axis="y", length=0); ax2.set_xlabel("% of the compounds entering the step that were dropped")
ax2.spines[["top", "right"]].set_visible(False)
ax2.set_title("Attrition per step (and its biggest reason)", loc="left", fontsize=12, fontweight="bold")
fig.suptitle(f"Screening attrition funnel: {n_lib} compounds → {int(res['Selected'].sum())} selected   "
             f"(target: {TARGET_TYPE}, {len(RULES)} active rules)", fontsize=13, fontweight="bold", x=0.01, ha="left")
fig.tight_layout(rect=(0, 0, 1, 0.95))
fig.savefig(FUNNEL_PNG, dpi=200, bbox_inches="tight")
try:
    get_ipython()                       # notebook (Colab / Antigravity / Jupyter): show the plot under the cell
    plt.show()
except NameError:                       # plain `python ADMET_Analysis.py`: only save the PNG, no window
    plt.close(fig)

print("\n📉 Attrition analysis")
act = fd[fd["Active"]]
if len(act) and act["Dropped"].max() > 0:
    big = act.loc[act["Dropped"].idxmax()]
    print(f"   • Biggest loss in absolute numbers: step {big.Step} · {big.Name}: {int(big.Dropped)} of {int(big.Compounds_in)} compounds dropped ({big['Dropped_%_of_step']}% of those entering it); main reason: {big.Biggest_reason}.")
    harsh = act.loc[act["Dropped_%_of_step"].idxmax()]
    print(f"   • Harshest step relative to its input: step {harsh.Step} · {harsh.Name} ({harsh['Dropped_%_of_step']}% dropped).")
zero = fd[(fd["Remaining"] == 0) & (fd["Compounds_in"] > 0)]
if len(zero):
    z = zero.iloc[0]
    print(f"   • The library reaches 0 at step {z.Step} · {z.Name}. Switch OFF or loosen the rules of that step (and the ones that remove most compounds) in cell 2.")
else:
    print(f"   • {int(fd['Remaining'].iloc[-1])} compounds ({100 * fd['Remaining'].iloc[-1] / max(n_lib, 1):.1f}% of the library) pass every active rule.")
skipped = fd[~fd["Active"]]
if len(skipped):
    print("   • Steps skipped because all their parameters are OFF: " + ", ".join(f"{r.Step} · {r.Name}" for r in skipped.itertuples()) + ".")
print(f"   • Plot saved: {FUNNEL_PNG.resolve()}")

ZIP = OUT / "ADMET_7Step_Package.zip"
with zipfile.ZipFile(ZIP, "w", zipfile.ZIP_DEFLATED) as z:
    for f in (RAW_XLSX, FILTER_XLSX, FUNNEL_PNG):
        z.write(f, Path(f).name)

print(f"\n🏁 Selected ligands: {len(selected)} / {len(res)}   ({len(RULES)} filter rules, all must pass)")
if len(selected):
    show = [ID_COL] + [r["col"] for r in ON][:10]
    display(selected[show].rename(columns=LABEL).head(15).reset_index(drop=True))
else:
    print("   Nobody passes every rule. Not an error: the standard values of all rules together are strict.")
    print("   Look at the funnel: the step where the count falls to 0 is the bottleneck. The rules that remove most compounds:")
    top = rule_df.sort_values("Failed_this_rule", ascending=False).head(5)
    display(top[["Step", "Rule", "Must_pass", "Compounds_reaching_step", "Failed_this_rule"]].reset_index(drop=True))
    print("   Fix it in cell 2: untick (OFF) a rule you do not need, or raise / lower its MIN or MAX. Then run only cells 2 to 4 again (seconds).")
    print("   The 10 closest candidates (NOT selected) are in the Excel sheet Closest_Candidates:")
    display(closest[[ID_COL, "Dropped_at_step"]].reset_index(drop=True))
print("✅ Saved:", RAW_XLSX.resolve(), "\n✅ Saved:", FILTER_XLSX.resolve(), "\n✅ Saved:", FUNNEL_PNG.resolve(), "\n✅ Saved:", ZIP.resolve())
if IN_COLAB:
    from google.colab import files
    files.download(str(ZIP))
