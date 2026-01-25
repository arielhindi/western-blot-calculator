import argparse
import pandas as pd

import os
import math
from typing import Dict, List, Tuple, Optional
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill


def well_name(row: int, col: int) -> str:
    return f"{chr(ord('A')+row)}{col+1}"


def _is_number(v) -> bool:
    try:
        float(v)
        return True
    except Exception:
        return False


def read_plate_file(path: str) -> Dict[str, float]:
    """Try to read an Excel/CSV file and return mapping well->absorbance.

    Supports:
    - 8x12 grid where rows correspond to A-H and columns 1-12
    - long table with columns 'Well' and 'Absorbance'
    """
    if path.lower().endswith(('.xls', '.xlsx')):
        # prefer openpyxl engine when available to avoid ambiguous engine errors
        try:
            df = pd.read_excel(path, header=None, engine='openpyxl')
        except Exception:
            # fallback to default (let pandas choose)
            df = pd.read_excel(path, header=None)
    else:
        # try CSV
        df = pd.read_csv(path, header=None)

    # If dataframe looks like 8x12 (or contains 8x12 block) try to map
    h, w = df.shape

    def is_row_label(val: object) -> bool:
        try:
            s = str(val).strip()
            return len(s) == 1 and s.upper() >= 'A' and s.upper() <= 'H'
        except Exception:
            return False

    def is_col_header(val: object) -> bool:
        try:
            v = str(val).strip()
            if not v:
                return False
            iv = int(float(v))
            return 1 <= iv <= 12
        except Exception:
            return False

    # find candidate label column
    label_col = None
    label_rows = None
    for c in range(w):
        rows_with_label = [r for r in range(h) if is_row_label(df.iat[r, c])]
        if len(rows_with_label) >= 2:
            seqs = []
            cur = [rows_with_label[0]]
            for idx in rows_with_label[1:]:
                if idx == cur[-1] + 1:
                    cur.append(idx)
                else:
                    seqs.append(cur)
                    cur = [idx]
            seqs.append(cur)
            longest = max(seqs, key=len)
            if len(longest) >= 2:
                label_col = c
                label_rows = longest
                break

    header_row = None
    header_cols = None
    for r in range(h):
        cols_with_nums = [c for c in range(w) if is_col_header(df.iat[r, c])]
        if len(cols_with_nums) >= 2:
            seqs = []
            cur = [cols_with_nums[0]]
            for idx in cols_with_nums[1:]:
                if idx == cur[-1] + 1:
                    cur.append(idx)
                else:
                    seqs.append(cur)
                    cur = [idx]
            seqs.append(cur)
            longest = max(seqs, key=len)
            if len(longest) >= 2:
                header_row = r
                header_cols = longest
                break

    if label_col is not None and header_row is not None:
        mapping: Dict[str, float] = {}
        col_nums = []
        for c in header_cols:
            try:
                col_nums.append(int(float(str(df.iat[header_row, c]).strip())))
            except Exception:
                col_nums.append(None)
        for i_idx, r in enumerate(label_rows):
            label = str(df.iat[r, label_col]).strip()
            if not label:
                continue
            row_letter = label.upper()
            for j_idx, c in enumerate(header_cols):
                col_num = col_nums[j_idx]
                if col_num is None:
                    continue
                well = f"{row_letter}{col_num}"
                try:
                    val = df.iat[r, c]
                    if isinstance(val, str):
                        v2 = val.strip().replace(',', '')
                    else:
                        v2 = val
                    mapping[well] = float(v2)
                except Exception:
                    mapping[well] = math.nan
        if mapping:
            return mapping

    # try to find 8x12 block
    if h >= 8 and w >= 12:
        for r0 in range(0, max(1, h - 7)):
            for c0 in range(0, max(1, w - 11)):
                candidates = []
                if r0 + 8 <= h and c0 + 12 <= w:
                    candidates.append(df.iloc[r0:r0+8, c0:c0+12])
                if r0 + 9 <= h and c0 + 13 <= w:
                    candidates.append(df.iloc[r0+1:r0+9, c0+1:c0+13])
                if r0 + 8 <= h and c0 + 13 <= w:
                    candidates.append(df.iloc[r0:r0+8, c0+1:c0+13])
                if r0 + 9 <= h and c0 + 12 <= w:
                    candidates.append(df.iloc[r0+1:r0+9, c0:c0+12])

                for block in candidates:
                    def try_float(x):
                        try:
                            if isinstance(x, str):
                                x2 = x.strip().replace(',', '')
                            else:
                                x2 = x
                            float(x2)
                            return True
                        except Exception:
                            return False

                    numeric_mask = block.applymap(try_float)
                    if numeric_mask.values.sum() >= 8*12*0.5:
                        mapping: Dict[str, float] = {}
                        for i in range(8):
                            for j in range(12):
                                val = block.iat[i, j]
                                try:
                                    if isinstance(val, str):
                                        val2 = val.strip().replace(',', '')
                                    else:
                                        val2 = val
                                    mapping[well_name(i, j)] = float(val2)
                                except Exception:
                                    mapping[well_name(i, j)] = math.nan
                        return mapping

    # Try long format
    cols = list(df.columns)
    txtcols = [str(c).lower() for c in cols]
    if 'well' in txtcols and ('abs' in ''.join(txtcols) or 'absorbance' in txtcols):
        well_col = cols[txtcols.index('well')]
        abs_idx = next(i for i,c in enumerate(txtcols) if 'absorb' in c)
        abs_col = cols[abs_idx]
        mapping = {}
        for _, row in df.iterrows():
            w = str(row[well_col]).strip()
            try:
                mapping[w] = float(row[abs_col])
            except Exception:
                mapping[w] = math.nan
        return mapping

    # fallback
    if df.shape[1] >= 2:
        mapping = {}
        for _, row in df.iterrows():
            w = str(row.iloc[0]).strip()
            try:
                mapping[w] = float(row.iloc[1])
            except Exception:
                mapping[w] = math.nan
        return mapping

    raise RuntimeError("Could not interpret plate file format; expected 8x12 grid or Well/Absorbance table")


def prompt_replicates() -> str:
    """Ask the user if samples are duplicates or triplicates.
    
    Returns 'duplicates' or 'triplicates'
    """
    print("\n=== Sample Replicates ===")
    print("Are your samples duplicates or triplicates?")
    print("  - Duplicates: 2 replicates per sample (e.g., C1, D1)")
    print("  - Triplicates: 3 replicates per sample (e.g., C1, D1, E1)")
    
    while True:
        reply = input("Enter 'duplicates' or 'triplicates': ").strip().lower()
        if reply in ['duplicates', 'triplicates', 'dup', 'tri']:
            if reply == 'dup':
                return 'duplicates'
            elif reply == 'tri':
                return 'triplicates'
            return reply
        print("Invalid input. Please enter 'duplicates' or 'triplicates'.")


def prompt_groups() -> Tuple[List[str], List[Tuple[List[str], Optional[float]]]]:
    """Ask the user for blank wells and standard groups.

    Returns (blank_wells, standards) where standards is list of (wells, conc in ng/µL)
    """
    # Offer default concentrations
    print("\n=== Default Standard Concentrations ===")
    print("  A1,B1 -> 2000 ng/µL")
    print("  A2,B2 -> 1000 ng/µL")
    print("  A3,B3 -> 500 ng/µL")
    print("  A4,B4 -> 250 ng/µL")
    print("  A5,B5 -> 25 ng/µL")
    print("  A6,B6 -> blank")
    print("=====================================\n")
    
    use_defaults = input("Would you like to use these default settings? (yes/no): ").strip().lower()
    
    if use_defaults in ['yes', 'y']:
        print("Using default concentrations.")
        blank_wells = ['A6', 'B6']
        standards = [
            (['A1', 'B1'], 2000.0),
            (['A2', 'B2'], 1000.0),
            (['A3', 'B3'], 500.0),
            (['A4', 'B4'], 250.0),
            (['A5', 'B5'], 25.0),
        ]
        return blank_wells, standards
    
    # Otherwise, prompt for custom groups
    print("\nEnter groups, one per line. Format examples:")
    print("  A1,A2 -> blank")
    print("  B1,B2 -> 2.0 (concentration in ng/µL)")
    print("Finish with an empty line.")
    standards: List[Tuple[List[str], float]] = []
    blank_wells: List[str] = []
    all_assigned_wells = set()  # Track all wells assigned so far
    
    while True:
        try:
            line = input('group> ').strip()
        except EOFError:
            break
        if not line:
            break
        if '->' not in line:
            print("Invalid format; use 'W1,W2 -> value' where value is numeric or 'blank'")
            continue
        left, right = [s.strip() for s in line.split('->', 1)]
        wells = [w.strip().upper() for w in left.split(',') if w.strip()]
        
        # Check for duplicate wells and remove previous entries
        duplicate_wells = [w for w in wells if w in all_assigned_wells]
        if duplicate_wells:
            print(f"  Warning: Well(s) {duplicate_wells} already assigned. Removing previous entry(ies).")
            # Remove previous entries containing these wells
            standards = [(w_list, conc) for w_list, conc in standards if not any(w in duplicate_wells for w in w_list)]
            blank_wells = [w for w in blank_wells if w not in duplicate_wells]
            # Update all_assigned_wells
            all_assigned_wells = set()
            for w_list, _ in standards:
                all_assigned_wells.update(w_list)
            all_assigned_wells.update(blank_wells)
        
        if right.lower() == 'blank':
            blank_wells.extend(wells)
            all_assigned_wells.update(wells)
        else:
            try:
                conc = float(right)
            except Exception:
                print('Could not parse concentration; try again')
                continue
            standards.append((wells, conc))
            all_assigned_wells.update(wells)
    
    return blank_wells, standards


def compute_calibration(blank_wells: List[str], standards: List[Tuple[List[str], float]], mapping: Dict[str, float]):
    # compute blank mean - only use valid numeric values
    blank_vals = [mapping[w] for w in blank_wells if w in mapping and isinstance(mapping[w], (int, float)) and not math.isnan(mapping[w])]
    blank_mean = sum(blank_vals) / len(blank_vals) if blank_vals else 0.0

    xs = []
    ys = []
    for wells, conc in standards:
        # Only use wells with valid numeric values (not NaN, not empty)
        vals = [mapping[w] for w in wells if w in mapping and isinstance(mapping[w], (int, float)) and not math.isnan(mapping[w])]
        if not vals:
            raise RuntimeError(f'No numeric values for wells {wells}')
        mean_abs = sum(vals) / len(vals)
        ys.append(mean_abs - blank_mean)
        xs.append(conc)

    # fit y = m*x + b
    mean_x = sum(xs) / len(xs)
    mean_y = sum(ys) / len(ys)
    num = sum((xi - mean_x) * (yi - mean_y) for xi, yi in zip(xs, ys))
    den = sum((xi - mean_x) ** 2 for xi in xs)
    if den == 0:
        raise RuntimeError('Zero variance in concentrations; cannot fit')
    m = num / den
    b = mean_y - m * mean_x
    # R^2
    ss_res = sum((yi - (m * xi + b)) ** 2 for xi, yi in zip(xs, ys))
    ss_tot = sum((yi - mean_y) ** 2 for yi in ys)
    r2 = 1 - ss_res / ss_tot if ss_tot != 0 else 0.0
    return m, b, r2, blank_mean


def write_results_excel(out_path: str, mapping: Dict[str, float], standards: List[Tuple[List[str], float]], m: float, b: float, r2: float, blank_mean: float, blank_wells: List[str], replicates: str):
    # create a DataFrame for calibration points and samples, then write with xlsxwriter and add chart
    cal_rows = []
    cal_stdevs = []  # Track standard deviations for formatting
    
    for wells, conc in standards:
        # Only use wells with valid numeric values for calibration
        vals = [mapping[w] for w in wells if w in mapping and isinstance(mapping[w], (int, float)) and not math.isnan(mapping[w])]
        if vals:  # Only add if there are valid values
            mean_abs = sum(vals) / len(vals)
            # Calculate standard deviation
            if len(vals) > 1:
                variance = sum((x - mean_abs) ** 2 for x in vals) / (len(vals) - 1)
                stdev = math.sqrt(variance)
            else:
                stdev = 0.0
            cal_rows.append({'Concentration (ng/µL)': conc, 'MeanAbs': mean_abs, 'StDev': stdev, 'MeanAbs_blank_sub': mean_abs - blank_mean})
            cal_stdevs.append(stdev)
    
    # Add blank wells to calibration sheet with concentration 0
    blank_vals = [mapping[w] for w in blank_wells if w in mapping and isinstance(mapping[w], (int, float)) and not math.isnan(mapping[w])]
    if blank_vals:
        mean_abs = sum(blank_vals) / len(blank_vals)
        # Calculate standard deviation for blank wells
        if len(blank_vals) > 1:
            variance = sum((x - mean_abs) ** 2 for x in blank_vals) / (len(blank_vals) - 1)
            stdev = math.sqrt(variance)
        else:
            stdev = 0.0
        cal_rows.append({'Concentration (ng/µL)': 0, 'MeanAbs': mean_abs, 'StDev': stdev, 'MeanAbs_blank_sub': mean_abs - blank_mean})
        cal_stdevs.append(stdev)

    samples = []
    assigned = {w for grp, _ in standards for w in grp}
    assigned.update(blank_wells)  # Exclude blank wells from samples sheet
    
    # Determine replicate size
    replicate_size = 2 if replicates == 'duplicates' else 3
    
    # Get all unique sample positions (first row letter, ignoring replicates)
    # We'll group wells that are stacked vertically
    well_columns = {}  # Map from column number to list of (row_letter, well) tuples
    for w in sorted(mapping):
        if w in assigned:
            continue
        row_letter = w[0]
        col_num = int(w[1:])
        if col_num not in well_columns:
            well_columns[col_num] = []
        well_columns[col_num].append((row_letter, w))
    
    # Sort each column's wells by row letter
    for col_num in well_columns:
        well_columns[col_num].sort()
    
    # Process each column's samples (assuming replicates are stacked vertically)
    for col_num in sorted(well_columns.keys()):
        wells_in_col = well_columns[col_num]
        
        # Take only the first replicate_size wells (stacked vertically)
        replicate_wells = [w for _, w in wells_in_col[:replicate_size]]
        
        # Get values for these wells
        vals = []
        for w in replicate_wells:
            val = mapping[w]
            if isinstance(val, (int, float)) and not math.isnan(val):
                vals.append(val)
        
        if not vals:
            continue
        
        # Calculate mean and std dev
        mean_abs = sum(vals) / len(vals)
        if len(vals) > 1:
            variance = sum((x - mean_abs) ** 2 for x in vals) / (len(vals) - 1)
            stdev = math.sqrt(variance)
        else:
            stdev = 0.0
        
        adj = mean_abs - blank_mean
        try:
            est = (adj - b) / m
        except Exception:
            est = float('nan')
        # Calculate volume needed for 10 µg protein load
        # Concentration is in ng/µL, so 10 µg = 10,000 ng
        # Volume (µL) = 10,000 ng / Concentration (ng/µL)
        try:
            volume_for_10ug = 10000.0 / est if est > 0 else float('nan')
        except Exception:
            volume_for_10ug = float('nan')
        
        wells_used = ','.join(replicate_wells)
        stdev_conc = stdev / abs(m) if m != 0 else 0
        # Calculate Laemmli volume as 1/4 of the 10ug volume
        volume_of_laemmli = volume_for_10ug / 4 if not math.isnan(volume_for_10ug) else float('nan')
        samples.append({'Sample Name': '', 'Replicates': wells_used, 'Mean_Abs': mean_abs, 
                       'StDev_Abs': stdev, 'Mean_Abs_blank_sub': adj, 'Estimated_Conc (ng/µL)': est, 
                       'StDev_Conc': stdev_conc, 'Volume_for_10ug (µL)': volume_for_10ug, 
                       'Volume_of_Laemmli (µL)': volume_of_laemmli})

    cal_df = pd.DataFrame(cal_rows)
    samp_df = pd.DataFrame(samples)

    # write to Excel with a chart using xlsxwriter
    with pd.ExcelWriter(out_path, engine='xlsxwriter') as writer:
        cal_df.to_excel(writer, sheet_name='Calibration', index=False)
        samp_df.to_excel(writer, sheet_name='Samples', index=False)
        workbook = writer.book
        worksheet = writer.sheets['Calibration']
        worksheet_samples = writer.sheets['Samples']
        
        # Apply conditional formatting to StDev column in Calibration sheet
        # The "bad" style is applied if StDev > 0.03
        bad_format = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})  # Light red background, dark red text
        stdev_col = 2  # StDev is column C (index 2: Concentration, MeanAbs, StDev)
        for row_idx in range(1, len(cal_stdevs) + 1):  # Start from row 1 (skip header)
            if cal_stdevs[row_idx - 1] > 0.03:
                cell = worksheet.write_row(row_idx, stdev_col, [cal_stdevs[row_idx - 1]], bad_format)
        
        # create scatter chart: x = Concentration, y = MeanAbs_blank_sub
        chart = workbook.add_chart({'type': 'scatter', 'subtype': 'straight_with_markers'})
        # data ranges
        nrows = len(cal_df)
        if nrows > 0:
            # Column indices: 0=Concentration, 1=MeanAbs, 2=StDev, 3=MeanAbs_blank_sub
            chart.add_series({
                'name': 'Standards',
                'categories': ['Calibration', 1, 0, nrows, 0],
                'values':     ['Calibration', 1, 3, nrows, 3],  # Use MeanAbs_blank_sub (column 3)
                'marker': {'type': 'circle', 'size': 6},
            })
            # add a trendline series by computing fitted y for plotting points
            xs_list = cal_df['Concentration (ng/µL)'].tolist()
            ys_fit = [m * x + b for x in xs_list]
            # write fit values to new column
            fit_col = cal_df.shape[1] + 1
            for i, v in enumerate(ys_fit, start=1):
                worksheet.write(i, fit_col, v)
            chart.add_series({
                'name': 'Fit',
                'categories': ['Calibration', 1, 0, nrows, 0],
                'values':     ['Calibration', 1, fit_col, nrows, fit_col],
                'line': {'color': 'red'},
            })
            chart.set_x_axis({'name': 'Concentration'})
            chart.set_y_axis({'name': 'Absorbance (blank-subtracted)'})
            chart.set_title({'name': f'Calibration (R^2={r2:.3f})'})
            worksheet.insert_chart('E2', chart, {'x_scale': 1.5, 'y_scale': 1.5})
        # write fitted function and stats below the calibration table
        meta_row = nrows + 3
        worksheet.write(meta_row, 0, 'Slope (m)')
        worksheet.write(meta_row, 1, m)
        worksheet.write(meta_row+1, 0, 'Intercept (b)')
        worksheet.write(meta_row+1, 1, b)
        worksheet.write(meta_row+2, 0, 'R^2')
        worksheet.write(meta_row+2, 1, r2)
        worksheet.write(meta_row+3, 0, 'Blank mean')
        worksheet.write(meta_row+3, 1, blank_mean)
        # write equation text
        eq_text = f"y = {m:.9g}*x + {b:.9g}"
        worksheet.write(meta_row+4, 0, 'Fitted function')
        worksheet.write(meta_row+4, 1, eq_text)

        # Apply conditional formatting to Samples sheet
        bad_format_samples = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
        
        # Add threshold input cells below the absorbance matrix
        stdev_abs_threshold = 0.03
        stdev_conc_threshold = 10.0
        max_volume_default = 40.0
        input_format = workbook.add_format({'bg_color': '#FFFFCC', 'border': 1, 'bold': True})  # Light yellow with border
        matrix_start_row = len(samp_df) + 3
        # Place input cells after matrix (estimate 8 rows for matrix + 2 spacing)
        input_row = matrix_start_row + 10
        
        # Max Volume input
        worksheet_samples.write(input_row, 0, 'Max Volume (µL):')
        max_vol_cell = f'B{input_row + 1}'  # +1 because xlsxwriter is 0-indexed
        worksheet_samples.write(input_row, 1, max_volume_default, input_format)
        
        # StDev_Abs threshold input
        worksheet_samples.write(input_row + 1, 0, 'StDev Abs Threshold:')
        stdev_abs_cell = f'B{input_row + 2}'
        worksheet_samples.write(input_row + 1, 1, stdev_abs_threshold, input_format)
        
        # StDev_Conc threshold input
        worksheet_samples.write(input_row + 2, 0, 'StDev Conc Threshold:')
        stdev_conc_cell = f'B{input_row + 3}'
        worksheet_samples.write(input_row + 2, 1, stdev_conc_threshold, input_format)
        
        # Note: Interactive conditional formatting will be added after xlsxwriter closes using openpyxl
        # Do NOT apply static formatting here - it will prevent dynamic formatting from working
        
        # Add absorbance matrix below the samples table
        matrix_start_row = len(samp_df) + 3
        
        # Get the original plate layout (8x12 grid)
        # Extract row letters and column numbers from mapping
        row_letters = sorted(set(w[0] for w in mapping.keys()))
        col_numbers = sorted(set(int(w[1:]) for w in mapping.keys()))
        
        # Write header for matrix
        worksheet_samples.write(matrix_start_row, 0, 'Absorbance Matrix from Original Plate')
        
        # Write column headers (1-12)
        for col_idx, col_num in enumerate(col_numbers):
            worksheet_samples.write(matrix_start_row + 1, col_idx + 1, col_num)
        
        # Write row labels and values
        for row_idx, row_letter in enumerate(row_letters):
            worksheet_samples.write(matrix_start_row + 2 + row_idx, 0, row_letter)
            for col_idx, col_num in enumerate(col_numbers):
                well = f"{row_letter}{col_num}"
                if well in mapping:
                    val = mapping[well]
                    if isinstance(val, (int, float)) and not math.isnan(val):
                        worksheet_samples.write(matrix_start_row + 2 + row_idx, col_idx + 1, val)
    
    # After xlsxwriter closes, use openpyxl to add interactive conditional formatting
    from openpyxl import load_workbook
    wb = load_workbook(out_path)
    ws_samples = wb['Samples']
    
    # Add interactive conditional formatting for all three columns
    num_samples = len(samp_df)
    if num_samples > 0:
        red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
        
        # Column D (index 3): StDev_Abs - bad if > $B$21
        formula_stdev_abs = f'=(D2)>$B$21'
        rule_stdev_abs = FormulaRule([formula_stdev_abs], fill=red_fill, stopIfTrue=False)
        ws_samples.conditional_formatting.add(f'D2:D{num_samples + 1}', rule_stdev_abs)
        
        # Column G (index 6): StDev_Conc - bad if > $B$22
        formula_stdev_conc = f'=(G2)>$B$22'
        rule_stdev_conc = FormulaRule([formula_stdev_conc], fill=red_fill, stopIfTrue=False)
        ws_samples.conditional_formatting.add(f'G2:G{num_samples + 1}', rule_stdev_conc)
        
        # Column H (index 7): Volume_for_10ug - bad if (H2+I2) > $B$20
        formula_volume = f'=(H2+I2)>$B$20'
        rule_volume = FormulaRule([formula_volume], fill=red_fill, stopIfTrue=False)
        ws_samples.conditional_formatting.add(f'H2:H{num_samples + 1}', rule_volume)
    
    # Add interactive formatting to Calibration sheet
    ws_cal = wb['Calibration']
    
    # The fitted function is at meta_row + 4 in xlsxwriter
    # meta_row = nrows + 3 (where nrows is number of calibration standards, typically 6)
    # So fitted function is typically at row 9 + 4 = row 13 in openpyxl (1-indexed in openpyxl)
    # We'll find it dynamically
    
    fitted_func_row = None
    for row in ws_cal.iter_rows(min_row=1, max_row=20, values_only=True):
        if row[0] and 'Fitted function' in str(row[0]):
            fitted_func_row = row[0]
            break
    
    # Count actual rows to find fitted function position
    fitted_func_row_num = 1
    for row in ws_cal.iter_rows(min_row=1, values_only=False):
        if row[0].value and 'Fitted function' in str(row[0].value):
            fitted_func_row_num = row[0].row
            break
    
    # Place threshold 2 rows after fitted function
    threshold_row = fitted_func_row_num + 2
    
    input_format_cell = ws_cal.cell(threshold_row, 1)
    input_format_cell.value = 'StDev Threshold:'
    input_format_cell.fill = PatternFill(start_color='FFFFCC', end_color='FFFFCC', fill_type='solid')
    
    stdev_threshold_cell = ws_cal.cell(threshold_row, 2)
    stdev_threshold_cell.value = 0.03
    stdev_threshold_cell.fill = PatternFill(start_color='FFFFCC', end_color='FFFFCC', fill_type='solid')
    
    # Apply conditional formatting to calibration StDev column (C2:C7 for 6 standards)
    red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    threshold_cell_ref = f'B{threshold_row}'
    formula_cal_stdev = f'=(C2)>${threshold_cell_ref}'
    rule_cal_stdev = FormulaRule([formula_cal_stdev], fill=red_fill, stopIfTrue=False)
    ws_cal.conditional_formatting.add(f'C2:C7', rule_cal_stdev)
    
    wb.save(out_path)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('input', help='Plate file (Excel or CSV)')
    parser.add_argument('--output', '-o', help='Output Excel file', default='calibration_output.xlsx')
    args = parser.parse_args()

    mapping = read_plate_file(args.input)
    print(f'Read {len(mapping)} wells from {args.input}')
    blank_wells, standards = prompt_groups()
    if not standards:
        print('No standards provided; aborting')
        return
    replicates = prompt_replicates()
    m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
    print(f'Fit: y = {m:.6g} x + {b:.6g} (R^2={r2:.4f}), blank_mean={blank_mean:.6g}')
    write_results_excel(args.output, mapping, standards, m, b, r2, blank_mean, blank_wells, replicates)
    print(f'Wrote results to {args.output}')


if __name__ == '__main__':
    main()
