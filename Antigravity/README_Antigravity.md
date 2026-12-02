# ADMET Notebook — Antigravity IDE-তে চালানোর গাইড

এই ফোল্ডারে যা আছে:

| ফাইল | কী কাজ |
|---|---|
| `ADMET_Analysis.ipynb` | মূল notebook (মাত্র ৪টা cell) |
| `ADMET_Analysis.py` | একই code, শুধু ভিন্ন ফরম্যাটে। terminal থেকে এক কমান্ডে চালানো যায় |
| `setup_install.py` | সব library ঠিকমতো আছে কি না দেখে, না থাকলে নিজে ইনস্টল করে |
| `requirements.txt` | library-র তালিকা (`pip install -r requirements.txt`) |

এই notebook-এ **একটাই graph** আছে: Screening attrition funnel plot (cell 4-এর শেষে)। আর আছে table আর দুটো Excel ফাইল।

---

## ১. Antigravity IDE আসলে কী?

Antigravity হলো Google-এর বানানো একটা **code editor**। দেখতে অনেকটা VS Code-এর মতো। Word-এ যেমন লেখা লেখা যায়, এখানে তেমন Python code লেখা, খোলা আর চালানো যায়।

এর বাড়তি বৈশিষ্ট্য হলো পাশের **Agent panel**। সেখানে সাধারণ ভাষায় লিখে দিলে AI কাজটা করে দেয়, যেমন: "`ADMET_Analysis.py` চালাও আর ফলাফলের সারাংশ দাও"।

**Colab আর Antigravity-র পার্থক্য:**

| | Google Colab | Antigravity |
|---|---|---|
| কোথায় চলে | Google-এর server-এ, browser-এর ভেতরে | আপনার নিজের কম্পিউটারে |
| ইনস্টল | কিছুই লাগে না | Python আর Antigravity নিজের পিসিতে লাগে |
| মান বসানো | form দিয়ে: প্রতিটা প্যারামিটারের ON টিক আর MIN / MAX ঘর | Cell 2-এ প্রতিটা প্যারামিটারের এক লাইন: `NAME_ON, NAME_MIN, NAME_MAX = True, ..., ...` |
| কখন ভালো | ক্লাসে, দ্রুত, কিছু ইনস্টল না করে | নিজের পিসিতে, internet ছাড়া (প্রথম ইনস্টলের পর) |

> **গুরুত্বপূর্ণ:** Antigravity `.ipynb` ফাইল **শুধু দেখাতে** পারে (view-only)। নিজে থেকে cell চালায় না। এটা সমস্যা না, নিচের ৩টা উপায়ের যেকোনো একটায় চালানো যায়।

---

## ২. একবারের সেটআপ (প্রথমবার মাত্র)

1. **Python 3.11 বা তার বেশি** ইনস্টল করুন (python.org)। ইনস্টলের সময় **"Add Python to PATH"** টিক দিন। ADMET-AI-এর জন্য 3.11+ লাগে।
2. Antigravity খুলে **File ▸ Open Folder** দিয়ে এই `Antigravity` ফোল্ডারটা খুলুন।
3. `Compound.xlsx` ফাইলটা এই ফোল্ডারে রাখুন। না রাখলেও চলবে, যদি ফাইলটা এক বা দুই ধাপ উপরের ফোল্ডারে (যেমন `DAY_5`) থাকে। তাও খুঁজে নেয়।
4. নিচে **Terminal** খুলুন (shortcut: `Ctrl` আর backtick `` ` `` একসঙ্গে), তারপর লিখুন:

```
python setup_install.py
```

এটা যা যা নেই সব ইনস্টল করে। প্রথমবার কয়েক মিনিট লাগবে, কারণ ADMET-AI-এর সঙ্গে PyTorch নামে। শেষে সব library-র একটা তালিকা দেখাবে। কোনোটা না নামলে কারণ লিখে দেবে।

---

## ৩. চালানোর ৩টা উপায়

### উপায় A: সবচেয়ে সহজ, কোনো extension ছাড়াই

Terminal-এ লিখুন:

```
python ADMET_Analysis.py
```

সব cell নিজে নিজে চলবে। Table terminal-এ দেখাবে, দুটো Excel ফাইল চলে যাবে `admet_outputs/` ফোল্ডারে।

### উপায় B: notebook-এর মতো, cell by cell

1. বাঁ পাশে **Extensions** (`Ctrl + Shift + X`) খুলে **Python** আর **Jupyter** সার্চ করে ইনস্টল করুন।
2. `ADMET_Analysis.ipynb` খুলুন। ডান দিকের উপরে **Select Kernel** চেপে **Python 3.11+** বেছে নিন।
3. **Run All** চাপুন, অথবা প্রতিটা cell-এর পাশের ▶ বাটনে একটা একটা করে চালান।

(Extension সার্চে না এলে উপায় A বা C ব্যবহার করুন।)

### উপায় C: Jupyter browser-এ

Terminal-এ:

```
jupyter notebook
```

Browser খুলবে। সেখানে `ADMET_Analysis.ipynb` খুলে **Run ▸ Run All Cells**।

### Agent দিয়েও চালানো যায়

Agent panel-এ লিখুন: **"ADMET_Analysis.py চালাও এবং admet_outputs-এর ফলাফল সারাংশ করে বলো"**। Agent terminal-এ চালিয়ে দেবে।

---

## ৪. Notebook-এর ৪টা cell

| Cell | কী করে |
|---|---|
| 1 · Install & Import | যা library নেই ইনস্টল করে, সব import করে |
| 2 · Settings · Switches · Ranges | ফাইলের নাম, target, আর ৩৭টা প্যারামিটারের প্রতিটার ON, MIN, MAX। নিচে ON থাকা প্যারামিটারের টেবিল দেখায় |
| 3 · Calculate All Parameters | ফাইল লোড, RDKit + ADMET-AI হিসাব (cache সহ), পিওর Excel (সব ৩৭টা প্যারামিটার) |
| 4 · Filter in 7 Steps + Funnel Plot | ৭ ধাপে ছাঁকনি, দ্বিতীয় Excel (শুধু ON প্যারামিটার), attrition funnel plot (PNG) ও তার সংক্ষিপ্ত বিশ্লেষণ, ZIP |

মান বদলে আবার চালাতে চাইলে শুধু **Cell 2, Cell 3, Cell 4** আবার চালান। prediction জমা থাকে, তাই কয়েক সেকেন্ড লাগে।

---

## ৫. ৩৭টা প্যারামিটার আর ডিফল্ট range

| ধাপ | প্যারামিটার (ডিফল্ট range) |
|---|---|
| 1 · Lipinski | MW ≤ 500 · LogP ≤ 5 · H-bond donors ≤ 5 · H-bond acceptors ≤ 10 |
| 2 · Beyond Lipinski | Rotatable bonds ≤ 10 · TPSA ≤ 140 (CNS: `TPSA_CNS_MAX` = 90) · QED ≥ 0.5 · Synthetic accessibility ≤ 6 · Stereo centers ≤ 3 · PAINS ≤ 0 · BRENK ≤ 0 · NIH ≤ 0 |
| 3 · Absorption | HIA ≥ 0.5 · Bioavailability ≥ 0.5 · Pgp ≤ 0.3 · PAMPA ≥ 0.7 · Caco-2 ≥ −5.15 · LogD 1 থেকে 3 · Solubility (logS) ≥ −4 |
| 4 · Distribution | PPBR < 90 · BBB ≥ 0.7 (শুধু CNS target-এ লাগে) · VDss 0.5 থেকে 5 |
| 5 · Metabolism | CYP1A2, CYP2C9, CYP2C19, CYP2D6, CYP3A4 inhibition, প্রতিটা < 0.7 |
| 6 · Excretion | Half-life 4 থেকে 24 · Hepatocyte clearance < 30 · Microsome clearance < 30 |
| 7 · Toxicity | hERG, AMES, DILI, Carcinogenicity, ClinTox, Skin reaction, প্রতিটা < 0.7 · LD50 ≤ 3.0 |

* **একটা ধাপের সব ON নিয়ম পাস করতে হয়।** একটা নিয়মেও ফেল করলে কম্পাউন্ড ওই ধাপেই বাদ।
* "below" নিয়মগুলোতে (PPBR, clearance, CYP, toxicity probability) মান MAX-এর **চেয়ে ছোট** হতে হয়। বাকিগুলোতে MIN ≤ মান ≤ MAX।
* ADMET-AI আরও কিছু দেয় (Tox21-এর ১২টা assay, CYP substrate তিনটা, Hydration free energy)। একটা drug সব criteria মানে না, তাই এগুলো এই notebook-এ রাখা হয়নি।
* ADMET-AI যা দেয় না: chronic toxicity (LOAEL), neurotoxicity, immunotoxicity, cytotoxicity, CYP2E1।

---

## ৬. মান বদলাবেন কোথায়? (Cell 2)

প্রতিটা প্যারামিটারের জন্য এক লাইন, তিনটা মান:

```
QED_ON, QED_MIN, QED_MAX = True, 0.5, None
```

* **ON:** `True` মানে দরকার, ছাঁকনিতে ব্যবহার হবে আর filtering Excel-এ আসবে। `False` মানে দরকার নেই, বন্ধ।
* **MIN আর MAX:** সর্বনিম্ন আর সর্বোচ্চ সীমা। কোনো দিকে সীমা না চাইলে `None`। সংখ্যা বাড়ালে বা কমালে নিয়ম শিথিল বা কড়া হয়।
* **ON কিন্তু MIN আর MAX দুটোই `None`:** শুধু রিপোর্ট। মান Excel-এ আসে, কেউ বাদ যায় না।
* **একটা ধাপের সব বন্ধ:** ওই ধাপ আর ছাঁকনি হিসেবে কাজ করে না, কেউ ওই ধাপে বাদ যায় না।
* **TARGET_TYPE:** `"non-CNS"` হলে BBB লাগে না। `"CNS"` হলে BBB লাগে আর TPSA-তে `TPSA_CNS_MAX` ব্যবহার হয়।
* সব ৩৭টা ডিফল্টে ON। সবগুলো একসঙ্গে ON থাকলে খুব কম কম্পাউন্ড টেকে, আমাদের ১০০০ কম্পাউন্ডের লাইব্রেরিতে কেউ টেকে না। তখন কিছু নিয়ম বন্ধ করুন বা শিথিল করুন।

Colab-এর মতো টিক-বক্সের form এখানে নেই, কারণ `#@param` শুধু Colab-এ কাজ করে। তাই Antigravity-তে `True` বদলে `False` লিখতে হয়।

---

## ৭. ফলাফল কোথায় পাবেন

নতুন তৈরি হওয়া `admet_outputs/` ফোল্ডারে:

* **`ADMET_7Step_RawData.xlsx` (পিওর ফাইল):** সব কম্পাউন্ডের সব ৩৭টা প্যারামিটার (RDKit + ADMET-AI), ৭টা রঙিন ধাপের ব্লকে সাজানো। ON/OFF বদলালেও এই ফাইল বদলায় না। শিট: `Raw_Data_7_Steps`, `Parameter_List`।
* **`ADMET_7Step_Filtering.xlsx` (শুধু ON প্যারামিটার):** কোন কম্পাউন্ড কোন ধাপে কেন বাদ গেল। শিট: `Funnel`, `Compound_Fate`, `Selected`, `Closest_Candidates`, `Dropped_per_Rule`, `Cutoffs_Used`। যেগুলো OFF সেগুলো এখানে আসে না।
* **`ADMET_7Step_Funnel.png`:** Screening attrition funnel plot। বাঁ পাশে প্রতি ধাপের পর কতগুলো কম্পাউন্ড বাকি, ডান পাশে প্রতি ধাপে কত শতাংশ বাদ গেল আর সবচেয়ে বড় কারণ কী।
* **`ADMET_7Step_Package.zip`:** দুটো Excel আর funnel plot একসঙ্গে।
* `admet_predictions_cache.csv`: আগের prediction জমা থাকে।

---

## ৮. সমস্যা হলে

| বার্তা বা সমস্যা | কী করবেন |
|---|---|
| `Python 3.x is too old` | Python 3.11+ ইনস্টল করুন, kernel/terminal সেই Python-এ চালান |
| `pip install failed` | internet দেখুন, তারপর `python setup_install.py` চালান |
| Kernel খুঁজে পায় না | `python setup_install.py --kernel` চালান, তারপর Select Kernel থেকে নতুন kernel বেছে নিন |
| `numpy was upgraded… restart` | Kernel Restart করে আবার Run All |
| `Compound.xlsx not found` | ফাইলটা এই ফোল্ডারে রাখুন, বা Cell 2-এ `DATASET_FILE`-এ পুরো path লিখুন |
| `Every parameter is OFF` | অন্তত একটা প্যারামিটার ON করুন |
| `Selected ligands: 0` | ভুল না। নিয়মগুলো একসঙ্গে খুব কড়া। `Funnel` শিটে দেখুন কোন ধাপে সংখ্যা শূন্য হয়, `Dropped_per_Rule` শিটে দেখুন কোন নিয়ম সবচেয়ে বেশি বাদ দিচ্ছে, তারপর সেটা বন্ধ করুন বা MIN/MAX শিথিল করুন। সবচেয়ে কাছাকাছি ১০টা `Closest_Candidates` শিটে থাকে |
