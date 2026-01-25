"""
Pytest test suite for Western blot calculator (excel_calibrate.py)
Tests core functionality including plate reading, calibration fitting, and Excel output.
"""

import pytest
import os
import tempfile
import math
import pandas as pd
import openpyxl
from excel_calibrate import (
    well_name,
    _is_number,
    read_plate_file,
    compute_calibration,
    write_results_excel,
)


class TestWellName:
    """Test well name generation."""

    def test_well_name_a1(self):
        """Test well name A1 generation."""
        assert well_name(0, 0) == "A1"

    def test_well_name_h12(self):
        """Test well name H12 generation."""
        assert well_name(7, 11) == "H12"

    def test_well_name_d6(self):
        """Test well name D6 generation."""
        assert well_name(3, 5) == "D6"


class TestIsNumber:
    """Test number validation."""

    def test_is_number_int(self):
        """Test integer is recognized as number."""
        assert _is_number(42) is True

    def test_is_number_float(self):
        """Test float is recognized as number."""
        assert _is_number(3.14) is True

    def test_is_number_string_int(self):
        """Test string integer is recognized as number."""
        assert _is_number("42") is True

    def test_is_number_string_float(self):
        """Test string float is recognized as number."""
        assert _is_number("3.14") is True

    def test_is_number_non_numeric_string(self):
        """Test non-numeric string is rejected."""
        assert _is_number("abc") is False

    def test_is_number_empty_string(self):
        """Test empty string is rejected."""
        assert _is_number("") is False


class TestReadPlateFile:
    """Test plate file reading functionality."""

    def test_read_plate_file_8x12_grid(self):
        """Test reading 8x12 plate grid layout."""
        # Create a temporary 8x12 grid file
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
            tmp_path = tmp.name

        try:
            # Create test data: 8x12 grid with plate layout
            data = []
            # Row headers A-H
            headers = [[''] + list(range(1, 13))]
            for row_idx, row_letter in enumerate('ABCDEFGH'):
                row_data = [row_letter] + [0.5 + row_idx * 0.05 + col * 0.01 for col in range(12)]
                headers.append(row_data)

            df = pd.DataFrame(headers)
            df.to_excel(tmp_path, header=False, index=False)

            # Read the plate file
            mapping = read_plate_file(tmp_path)

            # Verify we got readings
            assert len(mapping) > 0
            assert "A1" in mapping or len(mapping) >= 8  # At least 8 rows of wells

        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)

    def test_read_plate_file_missing_file(self):
        """Test reading non-existent file raises error."""
        with pytest.raises(FileNotFoundError):
            read_plate_file("/nonexistent/path/to/file.xlsx")


class TestComputeCalibration:
    """Test calibration curve fitting."""

    def test_compute_calibration_valid_data(self):
        """Test calibration computation with valid data."""
        # Create test data: blank wells and standards with known relationship
        mapping = {
            # Blank wells (absorbance ~0.2)
            "A1": 0.2,
            "B1": 0.21,
            # Standards with linear relationship: y = 0.001*x + 0.2
            "A2": 0.3,    # concentration 100
            "B2": 0.29,
            "A3": 0.5,    # concentration 300
            "B3": 0.51,
            "A4": 0.7,    # concentration 500
            "B4": 0.69,
        }

        blank_wells = ["A1", "B1"]  # Just the well names
        standards = [
            (["A2", "B2"], 100),
            (["A3", "B3"], 300),
            (["A4", "B4"], 500),
        ]

        m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)

        # Check that we got reasonable values
        assert m > 0  # Slope should be positive
        assert 0.9 < r2 <= 1.0  # R-squared should be high
        assert blank_mean > 0  # Blank mean should be positive
        assert 0.2 < blank_mean < 0.25  # Blank mean should be around 0.2

    def test_compute_calibration_poor_fit(self):
        """Test calibration with poor fit still returns valid values."""
        mapping = {
            "A1": 0.5, "B1": 0.5,
            "A2": 0.3, "B2": 0.8,  # Poor correlation
            "A3": 0.4, "B3": 0.2,
            "A4": 0.6, "B4": 0.9,
        }

        blank_wells = ["A1", "B1"]
        standards = [
            (["A2", "B2"], 100),
            (["A3", "B3"], 300),
            (["A4", "B4"], 500),
        ]

        m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)

        # Should still return valid values even with poor fit
        assert isinstance(m, (int, float)) and not math.isnan(m)
        assert isinstance(b, (int, float)) and not math.isnan(b)
        assert isinstance(r2, (int, float)) and 0 <= r2 <= 1
        assert isinstance(blank_mean, (int, float)) and not math.isnan(blank_mean)


class TestWriteResultsExcel:
    """Test Excel output generation."""

    def test_write_results_excel_creates_file(self):
        """Test that write_results_excel creates output file."""
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "test_output.xlsx")

            # Create test data
            mapping = {
                "A1": 0.2, "B1": 0.21, "A2": 0.3, "B2": 0.29,
                "A3": 0.5, "B3": 0.51, "A4": 0.7, "B4": 0.69,
                "C1": 0.4, "D1": 0.41, "C2": 0.6, "D2": 0.59,
            }

            blank_wells = ["A1", "B1"]
            standards = [
                (["A2", "B2"], 100),
                (["A3", "B3"], 300),
                (["A4", "B4"], 500),
            ]

            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)

            # Write results
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Verify file was created
            assert os.path.exists(output_path)

    def test_write_results_excel_has_calibration_sheet(self):
        """Test that output file has Calibration sheet."""
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "test_output.xlsx")

            mapping = {
                "A1": 0.2, "B1": 0.21, "A2": 0.3, "B2": 0.29,
                "A3": 0.5, "B3": 0.51, "A4": 0.7, "B4": 0.69,
                "C1": 0.4, "D1": 0.41, "C2": 0.6, "D2": 0.59,
            }

            blank_wells = ["A1", "B1"]
            standards = [
                (["A2", "B2"], 100),
                (["A3", "B3"], 300),
                (["A4", "B4"], 500),
            ]

            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Load and verify
            wb = openpyxl.load_workbook(output_path)
            assert "Calibration" in wb.sheetnames
            assert "Samples" in wb.sheetnames

    def test_write_results_excel_calibration_headers(self):
        """Test that Calibration sheet has correct headers."""
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "test_output.xlsx")

            mapping = {
                "A1": 0.2, "B1": 0.21, "A2": 0.3, "B2": 0.29,
                "A3": 0.5, "B3": 0.51, "A4": 0.7, "B4": 0.69,
                "C1": 0.4, "D1": 0.41, "C2": 0.6, "D2": 0.59,
            }

            blank_wells = ["A1", "B1"]
            standards = [
                (["A2", "B2"], 100),
                (["A3", "B3"], 300),
                (["A4", "B4"], 500),
            ]

            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Load and verify headers
            wb = openpyxl.load_workbook(output_path)
            ws_cal = wb["Calibration"]
            
            headers = [ws_cal.cell(1, col).value for col in range(1, 5)]
            assert "Concentration (ng/µL)" in headers
            assert "StDev" in headers

    def test_write_results_excel_samples_sheet_structure(self):
        """Test that Samples sheet has correct structure."""
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "test_output.xlsx")

            mapping = {
                "A1": 0.2, "B1": 0.21, "A2": 0.3, "B2": 0.29,
                "A3": 0.5, "B3": 0.51, "A4": 0.7, "B4": 0.69,
                "C1": 0.4, "D1": 0.41, "C2": 0.6, "D2": 0.59,
            }

            blank_wells = ["A1", "B1"]
            standards = [
                (["A2", "B2"], 100),
                (["A3", "B3"], 300),
                (["A4", "B4"], 500),
            ]

            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Load and verify samples sheet
            wb = openpyxl.load_workbook(output_path)
            ws_samp = wb["Samples"]
            
            # Check for key columns (rows have data starting from row 2 with headers in row 1)
            # Just verify the structure has expected data
            data_rows = 0
            for row in range(2, 10):
                if ws_samp.cell(row, 2).value:  # Check Replicates column
                    data_rows += 1
            assert data_rows > 0, "No sample data found"
            assert any("Volume" in str(ws_samp.cell(1, col).value) for col in range(1, 10) if ws_samp.cell(1, col).value)

    def test_write_results_excel_threshold_cells(self):
        """Test that threshold input cells are present."""
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "test_output.xlsx")

            mapping = {
                "A1": 0.2, "B1": 0.21, "A2": 0.3, "B2": 0.29,
                "A3": 0.5, "B3": 0.51, "A4": 0.7, "B4": 0.69,
                "C1": 0.4, "D1": 0.41, "C2": 0.6, "D2": 0.59,
            }

            blank_wells = ["A1", "B1"]
            standards = [
                (["A2", "B2"], 100),
                (["A3", "B3"], 300),
                (["A4", "B4"], 500),
            ]

            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Load and verify thresholds exist
            wb = openpyxl.load_workbook(output_path)
            ws_cal = wb["Calibration"]
            ws_samp = wb["Samples"]

            # Check calibration sheet has threshold
            found_cal_threshold = False
            for row in range(1, 20):
                if ws_cal.cell(row, 1).value and "Threshold" in str(ws_cal.cell(row, 1).value):
                    found_cal_threshold = True
                    assert ws_cal.cell(row, 2).value == 0.03
                    break
            
            assert found_cal_threshold, "StDev Threshold not found in Calibration sheet"

            # Check samples sheet has thresholds
            found_vol_threshold = False
            found_stdev_abs_threshold = False
            found_stdev_conc_threshold = False
            
            for row in range(1, 30):
                cell_val = ws_samp.cell(row, 1).value
                if cell_val and "Max Volume" in str(cell_val):
                    found_vol_threshold = True
                    assert ws_samp.cell(row, 2).value == 40
                elif cell_val and "StDev Abs" in str(cell_val):
                    found_stdev_abs_threshold = True
                    assert ws_samp.cell(row, 2).value == 0.03
                elif cell_val and "StDev Conc" in str(cell_val):
                    found_stdev_conc_threshold = True
                    assert ws_samp.cell(row, 2).value == 10

            assert found_vol_threshold, "Max Volume threshold not found"
            assert found_stdev_abs_threshold, "StDev Abs threshold not found"
            assert found_stdev_conc_threshold, "StDev Conc threshold not found"

    def test_write_results_excel_conditional_formatting(self):
        """Test that conditional formatting is applied."""
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "test_output.xlsx")

            mapping = {
                "A1": 0.2, "B1": 0.21, "A2": 0.3, "B2": 0.29,
                "A3": 0.5, "B3": 0.51, "A4": 0.7, "B4": 0.69,
                "C1": 0.4, "D1": 0.41, "C2": 0.6, "D2": 0.59,
            }

            blank_wells = ["A1", "B1"]
            standards = [
                (["A2", "B2"], 100),
                (["A3", "B3"], 300),
                (["A4", "B4"], 500),
            ]

            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Load and verify conditional formatting
            wb = openpyxl.load_workbook(output_path)
            ws_cal = wb["Calibration"]
            ws_samp = wb["Samples"]

            # Check calibration sheet has conditional formatting
            assert ws_cal.conditional_formatting._cf_rules, "No conditional formatting on Calibration sheet"

            # Check samples sheet has conditional formatting
            assert ws_samp.conditional_formatting._cf_rules, "No conditional formatting on Samples sheet"

    def test_write_results_excel_volume_calculations(self):
        """Test that volume calculations are correct."""
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "test_output.xlsx")

            mapping = {
                "A1": 0.2, "B1": 0.21, "A2": 0.3, "B2": 0.29,
                "A3": 0.5, "B3": 0.51, "A4": 0.7, "B4": 0.69,
                "C1": 0.4, "D1": 0.41, "C2": 0.6, "D2": 0.59,
            }

            blank_wells = ["A1", "B1"]
            standards = [
                (["A2", "B2"], 100),
                (["A3", "B3"], 300),
                (["A4", "B4"], 500),
            ]

            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Load and verify file structure using openpyxl
            wb = openpyxl.load_workbook(output_path)
            ws = wb["Samples"]

            # Check header row (row 1) for volume columns
            has_volume_col = False
            has_laemmli_col = False
            for col in range(1, 15):
                header = ws.cell(1, col).value
                if header and isinstance(header, str):
                    if "Volume_for_10ug" in header:
                        has_volume_col = True
                    if "Laemmli" in header:
                        has_laemmli_col = True

            assert has_volume_col and has_laemmli_col, "Volume or laemmli columns not found"
            
            # Verify volume values are present and positive
            for row in range(2, 8):  # Sample data rows
                volume = ws.cell(row, 8).value  # Volume_for_10ug column
                if volume is not None:
                    assert isinstance(volume, (int, float)), f"Volume should be numeric, got {type(volume)}"
                    assert volume > 0, f"Volume should be positive, got {volume}"            # Check that volume values are calculated and positive
            for row in range(3, 8):
                vol_val = ws.cell(row, 8).value  # Column H should be Volume_for_10ug
                if vol_val and isinstance(vol_val, (int, float)) and not math.isnan(vol_val):
                    assert vol_val > 0, f"Volume value should be positive, got {vol_val}"


class TestIntegration:
    """Integration tests using real data."""

    def test_full_workflow_with_bca_file(self):
        """Test full workflow with BCA.xlsx if it exists."""
        bca_path = "/Users/arielhindi/western-blot-calculator/BCA.xlsx"
        
        if not os.path.exists(bca_path):
            pytest.skip("BCA.xlsx not found")

        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "integration_test_output.xlsx")

            # Read plate
            mapping = read_plate_file(bca_path)
            assert len(mapping) > 0, "Failed to read plate file"

            # Define standards
            blank_wells = ["A6", "B6"]
            standards = [
                (["A1", "B1"], 2000),
                (["A2", "B2"], 1000),
                (["A3", "B3"], 500),
                (["A4", "B4"], 250),
                (["A5", "B5"], 25),
            ]

            # Compute calibration
            m, b, r2, blank_mean = compute_calibration(blank_wells, standards, mapping)
            
            assert m > 0, "Slope should be positive"
            assert 0.99 < r2 <= 1.0, "R-squared should be high with real data"

            # Write results
            write_results_excel(output_path, mapping, standards, m, b, r2, blank_mean, blank_wells, "duplicates")

            # Verify output
            assert os.path.exists(output_path)
            wb = openpyxl.load_workbook(output_path)
            assert "Calibration" in wb.sheetnames
            assert "Samples" in wb.sheetnames


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
