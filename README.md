# Western Blot Calculator

A comprehensive BCA (Bicinchoninic Acid) protein assay calculator for Western blot sample preparation. This tool automates the calibration curve fitting from plate reader absorbance data and calculates the exact sample volumes needed to load 10µg of protein onto your gel.

## What This Code Does

The calculator performs three key functions:

1. **Calibration Curve Fitting**: Reads BCA absorbance measurements from known protein standards, performs linear regression with blank subtraction, and generates a calibration curve with R² metrics.

2. **Sample Concentration Estimation**: Uses the fitted calibration curve to estimate unknown sample protein concentrations from their absorbance values.

3. **Volume Calculations**: Automatically calculates:
   - Required sample volume to load exactly 10µg of protein
   - Laemmli buffer volume needed (1/4 of sample volume for proper loading)

4. **Quality Control**: Provides interactive threshold cells to flag samples that exceed quality metrics:
   - Maximum sample volume (default: 40µL)
   - Absorbance standard deviation threshold (default: 0.03)
   - Concentration standard deviation threshold (default: 10 ng/µL)

## Key Features

- **Interactive Thresholds**: Edit threshold values in Excel and conditional formatting updates in real-time to highlight problematic samples
- **Dual Sheets**:
  - `Calibration`: Standards table, fit parameters, R², and scatter plot with trendline
  - `Samples`: Sample data, concentrations, volumes, with absorbance matrix reference
- **Flexible Input**: Accepts 8×12 plate layout or simple Well/Absorbance tables
- **Batch Processing**: Handle duplicates or triplicates with automatic mean and standard deviation calculations
- **Excel Formulas**: All calculations use Excel formulas for live recalculation when editing calibration values

## Dependencies

- **Python 3.7+**
- **pandas**: Data manipulation and analysis
- **openpyxl**: Reading/writing Excel workbooks with advanced formatting
- **xlsxwriter**: Creating Excel workbooks with charts
- **pytest**: (dev/testing) Unit testing framework

## Installation

### 1. Create and activate a virtual environment

```bash
python -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

This installs all required packages including pytest for testing.

## Usage

### Running the Calculator

```bash
python excel_calibrate.py BCA.xlsx
```

This will:
1. Prompt you interactively for blank well locations and standard concentrations
2. Read absorbance data from `BCA.xlsx`
3. Generate `calibration_output.xlsx` with calibration and samples sheets

### Default Standard Concentrations

The standard protocol uses the following BCA protein concentrations (ng/µL):

| Standard | Concentration (ng/µL) |
|----------|----------------------|
| Standard 1 | 2000 |
| Standard 2 | 1000 |
| Standard 3 | 500 |
| Standard 4 | 250 |
| Standard 5 | 25 |
| Blank | 0 |

These defaults follow typical BCA assay optimization for the working range of most plate readers.

#### Customizing Standard Concentrations

You can use different concentrations if your protocol calls for it. When prompted during program execution, enter your custom concentrations in the format:

```
wells -> concentration
```

Examples:
- `A2,B2 -> 2000` (use this exact format with comma-separated wells and arrow)
- `A3,B3 -> 1500` (use any numeric concentration value)
- `A1,B1 -> blank` (mark blanks as "blank", not a number)

You can specify any number of standards with any concentrations:

```
Enter standard wells and concentration:
  A2,B2 -> 2000
  A3,B3 -> 1000
  A4,B4 -> 500
  (blank line to finish)
```

Or with custom values:

```
Enter standard wells and concentration:
  A2,B2 -> 3000
  A3,B3 -> 1500
  A4,B4 -> 750
  A5,B5 -> 375
  A6,B6 -> 188
  (blank line to finish)
```

**Important**: 
- Use the format `wells -> concentration` (with the arrow separator)
- Separate multiple wells with commas (no spaces): `A2,B2` not `A2, B2`
- Enter a blank line when finished with standards
- Concentrations must be numeric (integers or decimals)

### Default Sample Replicates

The calculator supports two replication modes:

**Duplicates Mode** (default):
- Groups two consecutive wells as a replicate pair
- Example: Wells C1,D1 = Sample 1; C2,D2 = Sample 2; etc.
- Calculates mean and standard deviation for each pair
- Flags pairs with high absorbance or concentration variability

**Triplicates Mode**:
- Groups three consecutive wells as a replicate triplet
- Example: Wells C1,D1,E1 = Sample 1; C2,D2,E2 = Sample 2; etc.
- Calculates mean and standard deviation for each triplet
- More robust statistics with three measurements

You specify the replication mode when running the program - it is not automatically detected. The program will prompt you to choose between duplicates and triplicates based on your experimental design.

### Interactive Input Example

When prompted during program execution, enter blank wells and standard concentrations like this:

```
Enter blank wells (comma-separated, e.g., A1,B1): A1,B1
Select replication mode (duplicates/triplicates): duplicates
Enter standard wells and concentration (format: "wells -> concentration"):
  A2,B2 -> 2000
  A3,B3 -> 1000
  A4,B4 -> 500
  A5,B5 -> 250
  A6,B6 -> 25
  (blank line to finish)
```

### Using the Output

**Calibration Sheet:**
- View your standards table with mean absorbance and standard deviations
- See the fitted equation: y = mx + b
- Check R² value (closer to 1.0 = better fit)
- Modify the StDev threshold in cell B16 to flag high-variability standards

**Samples Sheet:**
- Sample names (editable for your convenience)
- Replicate grouping and statistics
- **Estimated_Conc**: Concentration calculated from calibration curve
- **Volume_for_10ug**: How much sample to load (automatically calculated)
- **Volume_of_Laemmli**: Amount of loading buffer needed
- **Interactive Thresholds** (editable):
  - B20: Max Volume (µL) - highlights samples that need >40µL
  - B21: StDev_Abs - highlights standards with high absorbance variability
  - B22: StDev_Conc - highlights samples with high concentration variability

Red highlighting indicates samples exceeding thresholds. Edit threshold values to see instant updates.

## How It Works

### Calibration Curve Fitting

1. Loads absorbance data from Excel file (8×12 plate layout or Well/Absorbance table)
2. Calculates mean absorbance for blank wells
3. Subtracts blank from all absorbance values
4. Performs linear regression: `MeanAbs_blank_sub = m × Concentration + b`
5. Computes R² for goodness-of-fit

### Volume Calculation

For each sample:
1. Gets estimated concentration from calibration formula: `(Absorbance - b) / m`
2. Calculates volume needed for 10µg: `Volume = 10,000 ng / Concentration (ng/µL)`
3. Calculates Laemmli buffer: `Laemmli_Volume = Sample_Volume / 4`

### Conditional Formatting

The Excel file uses formula-based conditional formatting (not static values):
- Dynamic references to threshold cells ($B$20, $B$21, $B$22)
- Red highlighting automatically updates when thresholds are edited
- No need to recalculate or re-save

## Testing

Run the comprehensive test suite to validate all functionality:

```bash
pytest test_excel_calibrate.py -v
```

This runs 21 tests covering:
- Well naming and plate coordinate validation
- Number parsing and validation
- Plate file reading (multiple formats)
- Calibration curve fitting
- Excel output generation
- Threshold cell positioning
- Conditional formatting application
- Volume calculations
- Integration test with real BCA data

All tests should pass: **21 passed ✓**

### Run with Coverage Report

```bash
pytest test_excel_calibrate.py -v --cov=excel_calibrate --cov-report=html
```

## Input File Format

The calculator supports multiple input formats:

### Format 1: 8×12 Plate Grid
```
      1      2      3    ...
A   0.201  0.210  0.301
B   0.215  0.204  0.298
C   0.405  0.398  0.601
...
```

### Format 2: Well/Absorbance Table
```
Well  Absorbance
A1    0.201
A2    0.210
B1    0.215
...
```

## Example Workflow

```bash
# 1. Create virtual environment
python -m venv .venv
source .venv/bin/activate

# 2. Install dependencies
pip install -r requirements.txt

# 3. Run calculator
python excel_calibrate.py BCA.xlsx

# 4. Run tests to verify functionality
pytest test_excel_calibrate.py -v

# 5. Open calibration_output.xlsx in Excel
# 6. Edit threshold cells and see formatting update instantly
# 7. Export final volume calculations for gel loading
```

## Troubleshooting

**"No plate found"**: The file may use a different layout. Check your file with:
```bash
python inspect_plate.py BCA.xlsx
```

**"IndexError in plate reading"**: Ensure your Excel file has data in the expected 8×12 grid or uses the Well/Absorbance format.

**Poor R² fit**: May indicate:
- Inconsistent standard preparation
- Plate reader drift or temperature issues
- Wrong concentration values entered

## File Structure

```
western-blot-calculator/
├── excel_calibrate.py          # Main calculator script
├── inspect_plate.py            # Plate layout inspection utility
├── gui.py                      # (Optional) GUI interface
├── test_excel_calibrate.py     # Comprehensive test suite (21 tests)
├── requirements.txt            # Python dependencies
├── README.md                   # This file
├── USAGE.md                    # Legacy usage documentation
├── BCA.xlsx                    # Example input file
└── calibration_output.xlsx     # Generated output (example)
```

## License

This project is part of a bioanalytical workflow for protein assay quantification in Western blot experiments.

## Notes

- All concentrations are in **ng/µL** (nanograms per microliter)
- All volumes are in **µL** (microliters)
- The calculator assumes a standard BCA assay with protein concentrations
- Interactive formatting works in Excel and other spreadsheet applications that support conditional formatting with formulas