#!/usr/bin/env python3
"""
setup_install.py - installs and checks every library used by ADMET_Analysis.ipynb / .py

  python setup_install.py            install what is missing, then verify
  python setup_install.py --check    only report, install nothing
  python setup_install.py --smoke    also run a 2-molecule ADMET-AI test prediction
  python setup_install.py --kernel   also register this Python as a Jupyter kernel (Antigravity / VS Code)

Works on Windows, macOS, Linux.  Needs Python 3.11+ and an internet connection.
"""
import importlib, importlib.util, importlib.metadata as md, platform, subprocess, sys

LIBS = [  # import name, pip name, what it is used for
    ("admet_ai",   "admet-ai",   "ADMET predictions (41 endpoints) - brings PyTorch + Chemprop, big download"),
    ("rdkit",      "rdkit",      "chemistry toolkit: SMILES, descriptors, synthetic accessibility"),
    ("pandas",     "pandas",     "tables"),
    ("numpy",      "numpy",      "numbers"),
    ("openpyxl",   "openpyxl",   "Excel export"),
    ("tqdm",       "tqdm",       "progress bars"),
    ("matplotlib", "matplotlib", "the screening attrition funnel plot"),
    ("ipykernel",  "ipykernel",  "run notebooks in Antigravity / VS Code / Jupyter"),
    ("notebook",   "notebook",   "classic Jupyter server - fallback:  jupyter notebook  (optional)"),
]

def version(pip_name):
    try:
        return md.version(pip_name)
    except md.PackageNotFoundError:
        return None

def report():
    print(f"\nPython {platform.python_version()}  ({sys.executable})\n")
    print(f"{'library':<12}{'status':<12}{'version':<12}used for")
    missing = []
    for mod, pip, why in LIBS:
        found = importlib.util.find_spec(mod) is not None
        if not found:
            missing.append(pip)
        print(f"{pip:<12}{'ok' if found else 'MISSING':<12}{(version(pip) or '-'):<12}{why}")
    return missing

def pip_install(pkgs):
    print("\nInstalling:", " ".join(pkgs), "\n(admet-ai downloads PyTorch - this can take several minutes)\n")
    cmd = [sys.executable, "-m", "pip", "install", *pkgs]
    r = subprocess.run(cmd)
    if r.returncode != 0:
        print("\n*** pip failed. Common fixes ***"
              "\n 1. No internet / proxy  -> connect, then run this script again."
              "\n 2. 'No matching distribution' for torch or rdkit -> your Python is too new/old: use Python 3.11-3.13 (python.org or Anaconda)."
              "\n 3. Permission error     -> add  --user  :  python -m pip install --user -r requirements.txt"
              "\n 4. Corporate/Windows 'long path' error -> install in a short folder, or enable Windows long paths."
              f"\n Failed command: {' '.join(cmd)}")
        sys.exit(1)
    importlib.invalidate_caches()

def smoke():
    from admet_ai import ADMETModel
    p = ADMETModel().predict(smiles=["CC(=O)Oc1ccccc1C(=O)O", "CCO"])
    print(f"\nSmoke test OK: ADMET-AI returned {p.shape[0]} rows x {p.shape[1]} columns")

def main():
    args = set(sys.argv[1:])
    if sys.version_info < (3, 11):
        sys.exit(f"Python {platform.python_version()} is too old - ADMET-AI needs 3.11 or newer.\n"
                 "Install Python 3.11+ (python.org or Anaconda) and run this script with it.")
    missing = report()
    if missing and "--check" not in args:
        pip_install(missing)
        missing = report()
    if missing:
        print("\nStill missing:", ", ".join(missing))
        sys.exit(1 if "--check" not in args else 0)
    if "--kernel" in args:
        subprocess.check_call([sys.executable, "-m", "ipykernel", "install", "--user", "--name", "admet", "--display-name", "Python (ADMET)"])
        print("Kernel 'Python (ADMET)' registered - select it in Antigravity / VS Code / Jupyter.")
    if "--smoke" in args:
        smoke()
    print("\nAll libraries are available.  Next:"
          "\n  Antigravity / VS Code : once, install the 'Python' and 'Jupyter' extensions (Extensions panel);"
          "\n                          open ADMET_Analysis.ipynb -> 'Select Kernel' -> choose THIS Python -> Run All"
          "\n                          (no Jupyter extension? run the cells of ADMET_Analysis.py, or:  jupyter notebook)"
          "\n  Terminal              : python ADMET_Analysis.py"
          "\n  Google Colab          : nothing to install - upload the notebook, Run all")

if __name__ == "__main__":
    main()
