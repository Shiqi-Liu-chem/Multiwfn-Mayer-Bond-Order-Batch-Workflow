# Mayer Bond Order Analysis — Multiwfn Batch Automation

Batch extraction of **Mayer bond orders** from Gaussian formatted checkpoint (`.fchk`) files via [Multiwfn](http://sobereva.com/multiwfn), with numerical bond-order clustering and Excel reporting.

## Features

- Runs Multiwfn non-interactively (menu sequence: `9 → 1 → n → 0 → q`)
- Extracts all bond-order entries printed by Multiwfn under the configured output threshold (`|B.O.| ≥ 0.05` in the tested setup)
- **Numerical bond-order clustering** within each element pair based on relative gaps (default threshold: 15%), producing subtypes such as `Cu-Cu1` and `Cu-Cu2`
- **Batch processing** — pass multiple `.fchk` filenames in a single command and each generates its own Excel workbook
- Outputs one formatted `.xlsx` per input file with two sheets:
  - **RawData** — atom indices, element types, bond pairs, assigned bond classes, and Mayer bond orders
  - **Summary** — per-type count, sum, average, minimum, and maximum Mayer bond order

> **Scientific note:** The generated subtypes (e.g. `Cu-Cu1`, `Cu-Cu2`, `C-C1`, `C-C2`) are determined from numerical gaps in Mayer bond-order values. They do **not** automatically represent distinct coordination environments or chemically defined bond classes. Users should verify the assignments before using the grouped results in publications.

## Requirements

- [Multiwfn](http://sobereva.com/multiwfn) (tested with v2026.1.12)
- Python ≥ 3.9
- [openpyxl](https://openpyxl.readthedocs.io/) ≥ 3.0

## Installation

1. Install Python 3.9 or later.
2. Download and set up [Multiwfn](http://sobereva.com/multiwfn).
3. Clone this repository:

   ```bash
   git clone https://github.com/Shiqi-Liu-chem/Multiwfn-Mayer-Bond-Order-Batch-Workflow.git
   cd Multiwfn-Mayer-Bond-Order-Batch-Workflow
   ```

4. Install the Python dependency:

   ```bash
   python -m pip install -r requirements.txt
   ```

## Quick Start

1. Set the path to `Multiwfn.exe`:

   **Windows PowerShell:**

   ```powershell
   $env:MULTIWFN_EXE = "D:\Multiwfn\Multiwfn.exe"
   ```

   **Linux/macOS (bash):**

   ```bash
   export MULTIWFN_EXE=/path/to/Multiwfn
   ```

   > Environment variables set this way are only active in the current terminal session. Reopen the terminal or add them to your system environment for permanent use.

2. Create the `fchk/` directory (excluded from Git by `.gitignore`) and place your `.fchk` files inside:

   ```bash
   mkdir fchk
   ```

3. Run the script:

   **Windows PowerShell:**

   ```powershell
   python .\mayer_bond_order.py L1A.fchk
   ```

   **Linux/macOS (bash):**

   ```bash
   python mayer_bond_order.py L1A.fchk
   ```

## Configuration

Edit the `CONFIGURATION` block at the top of `mayer_bond_order.py`, or set environment variables:

| Variable | Default | Description |
|---|---|---|
| `MULTIWFN_EXE` | `../Multiwfn.exe` (relative to script) | Path to Multiwfn binary |
| `FCHK_DIR` | `./fchk/` (relative to script) | Folder containing `.fchk` input files |
| `OUTPUT_DIR` | same directory as the script | Where `.xlsx` output files are saved |

## Usage

### Single file

```bash
python mayer_bond_order.py L1A.fchk
```

### Batch processing (multiple files)

```bash
python mayer_bond_order.py L1A.fchk L2A.fchk L3A.fchk
```

Each input file produces an independent `*_Mayer_bond_order.xlsx` workbook. The console prints a summary table for each file plus a final tally (e.g. "3 succeeded, 0 failed out of 3 total").

## Output Workbook

Each `.xlsx` file contains two sheets:

| Sheet | Content |
|---|---|
| **RawData** | Index, Bond Type, Atom 1, Atom 1 (Idx), Atom 2, Atom 2 (Idx), Bond Pair, Mayer Bond Order |
| **Summary** | Bond Type, Count, Sum Mayer Bond Order, Average Mayer Bond Order, Min Bond Order, Max Bond Order |

> Bond orders below the Multiwfn output threshold (`bndordthres`, 0.05 by default) are not included. Changing this setting in Multiwfn may affect both the number of extracted bonds and the automatic clustering result. The current script parses Multiwfn's on-screen output rather than the full bond-order matrix (`bndmat.txt`).

## Bond-Type Clustering Method

After extracting all bond orders, the script groups bonds by element pair (e.g. all `Cu-Cu`, all `C-C`). Within each element pair it applies a relative-gap splitting algorithm:

1. Sort all bond-order values for that element pair in ascending order.
2. Compute the relative gap between consecutive values: `gap = (next − prev) / prev`.
3. Split where the relative gap exceeds a threshold (default: **15%**).
4. Label the resulting clusters by descending mean bond order: `Cu-Cu1` (largest), `Cu-Cu2`, …, `C-C1`, `C-C2`, etc.

If all values within an element pair are within the relative-gap threshold, no splitting occurs and the raw element-pair label is kept.

Users can adjust the threshold by passing a custom value to the `classify_bonds()` call in the script. To disable clustering entirely, set the threshold to a very large value (e.g. `10.0`).

## Example

```text
$ python mayer_bond_order.py L1A.fchk

============================================================
Processing: ./fchk/L1A.fchk
Output: ./L1A_Mayer_bond_order.xlsx
============================================================
Running Multiwfn Mayer bond order analysis...
Parsing bond order data...
Found 144 bond entries with |B.O.| >= 0.05
Clustering bond types by order of magnitude...

Bond type summary for L1A.fchk:
--------------------------------------------------------------------------
Bond Type       Count         Sum B.O.         Avg B.O.         Min B.O.         Max B.O.
--------------------------------------------------------------------------
C-C1               36      48.88003863       1.35777885       1.30150125       1.37736120
C-C2                6       0.58682880       0.09780480       0.09780210       0.09780781
C-C3               12       0.85102526       0.07091877       0.06635265       0.07548614
C-H                24      23.76328553       0.99013690       0.98170304       1.00172358
C-N1                6       8.75557627       1.45926271       1.45919408       1.45934823
C-N2                6       7.14154512       1.19025752       1.19018018       1.19032040
C-O                12      12.99124246       1.08260354       1.06248353       1.10276480
C-S                 6       7.41009933       1.23501655       1.23484428       1.23514594
Cu-Cu1              6       0.85186821       0.14197804       0.14152335       0.14232441
Cu-Cu2              6       0.60295008       0.10049168       0.10017012       0.10107926
Cu-H                6       0.92784823       0.15464137       0.15396208       0.15534351
Cu-N                6       1.93752571       0.32292095       0.32280034       0.32308059
Cu-S               12       4.53677991       0.37806499       0.37717026       0.37906577
--------------------------------------------------------------------------
Excel file saved to: ./L1A_Mayer_bond_order.xlsx

============================================================
Done. 1 succeeded, 0 failed out of 1 total.
============================================================
```

## Troubleshooting

| Error | Solution |
|---|---|
| `Multiwfn.exe not found` | Verify `MULTIWFN_EXE` points to the correct binary. |
| `fchk file not found` | Check the filename spelling and that `FCHK_DIR` points to the folder containing your `.fchk` files. |
| `No bond orders found` | Ensure Multiwfn version is compatible, the `.fchk` file is valid, and the output threshold is not set too high. |
| `ModuleNotFoundError: No module named 'openpyxl'` | Run `python -m pip install -r requirements.txt`. |

## Directory Structure

```text
Multiwfn-Mayer-Bond-Order-Batch-Workflow/
├── mayer_bond_order.py            # Main script
├── requirements.txt
├── README.md
├── LICENSE
├── .gitignore
└── fchk/                          # Local input directory (not in Git)
    └── L1A.fchk
```

The `fchk/` directory is excluded from Git because formatted checkpoint files are usually large (hundreds of MB). Create this directory locally before use. Similarly, `*.xlsx` output files, `*.fchk`, `*.log`, `Multiwfn.exe`, and other large or generated artifacts are excluded by `.gitignore`.

## Reproducibility

For consistent and comparable results across runs and machines, record the following metadata alongside your output:

- Input `.fchk` filename
- Multiwfn version
- Python script version (Git commit hash)
- Multiwfn bond-order output threshold (`bndordthres`)
- Automatic clustering relative-gap threshold
- Whether automatic clustering was used
- Run date

## Citation

This tool wraps Multiwfn. If you use it in published work, you **must cite**:

- Tian Lu, Feiwu Chen, *J. Comput. Chem.*, **33**, 580–592 (2012) [DOI: 10.1002/jcc.22885](https://doi.org/10.1002/jcc.22885)
- Tian Lu, *J. Chem. Phys.*, **161**, 082503 (2024) [DOI: 10.1063/5.0216272](https://doi.org/10.1063/5.0216272)

Please also consult the `How to cite Multiwfn` document distributed with the specific Multiwfn version used in your calculation.

## License

This project is released under the MIT License. Multiwfn is a separate external program and is not distributed with this repository.
