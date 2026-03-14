# parser.py
# Parse and extract Male Life Expectancy data from UN WPP xlsx

import os
import logging
import openpyxl
import pandas as pd
import config

logger = logging.getLogger(__name__)


class UNWPPParser:
    """
    Dynamically parses the UN World Population Prospects xlsx file.
    Scans sheet structure, identifies headers, extracts target age data,
    and pivots into the required output format.
    """

    def __init__(self):
        self.logger = logger

    def find_estimates_sheet(self, workbook):
        """
        Dynamically find the Estimates sheet by keyword match.

        Args:
            workbook: openpyxl Workbook

        Returns:
            Sheet name string or None
        """
        self.logger.info(f"Searching for sheet matching '{config.TARGET_SHEET_KEYWORD}'...")
        self.logger.info(f"Available sheets: {workbook.sheetnames}")

        for name in workbook.sheetnames:
            if config.TARGET_SHEET_KEYWORD.lower() in name.lower():
                self.logger.info(f"Found target sheet: '{name}'")
                return name

        self.logger.error(f"No sheet matching '{config.TARGET_SHEET_KEYWORD}' found")
        return None

    def find_header_row(self, worksheet):
        """
        Dynamically find the header row by scanning for known header keywords.
        Looks for a row containing columns like 'Year', 'Region', 'Type', etc.

        Args:
            worksheet: openpyxl Worksheet

        Returns:
            (header_row_number, header_values_dict) or (None, None)
        """
        self.logger.info("Scanning for header row...")

        # Scan first 30 rows looking for the header
        for row_num in range(1, min(31, worksheet.max_row + 1)):
            row_values = {}
            for col in range(1, min(worksheet.max_column + 1, 20)):
                val = worksheet.cell(row=row_num, column=col).value
                if val is not None:
                    row_values[col] = val

            # Check if this row looks like a header
            values_str = [str(v).lower() for v in row_values.values()]
            has_year = any('year' in v for v in values_str)
            has_region = any('region' in v for v in values_str)
            has_type = any('type' in v for v in values_str)

            if has_year and has_region and has_type:
                self.logger.info(f"Header row found at row {row_num}")
                return row_num, row_values

        self.logger.error("Could not find header row")
        return None, None

    def identify_columns(self, worksheet, header_row):
        """
        Dynamically identify key columns by examining header values and content.
        Does NOT hardcode column numbers.

        Args:
            worksheet: openpyxl Worksheet
            header_row: Row number of the header

        Returns:
            Dict mapping column roles to column numbers:
            {
                'year_col': int,
                'region_col': int,
                'iso3_col': int,
                'type_col': int,
                'target_age_col': int,
            }
            or None on failure
        """
        self.logger.info("Identifying columns dynamically...")

        max_col = worksheet.max_column
        columns = {}

        # Read all header values
        headers = {}
        for col in range(1, max_col + 1):
            val = worksheet.cell(row=header_row, column=col).value
            if val is not None:
                headers[col] = val

        self.logger.debug(f"Header columns found: {len(headers)}")

        # --- Identify metadata columns by header text ---
        for col, val in headers.items():
            val_str = str(val).strip().lower()

            if val_str == 'year' or val_str == 'reference year' or 'year' in val_str:
                if 'year_col' not in columns:
                    columns['year_col'] = col
                    self.logger.info(f"  Year column: {col} (header='{val}')")

            elif 'region' in val_str or 'country' in val_str or 'area' in val_str:
                if 'region_col' not in columns:
                    columns['region_col'] = col
                    self.logger.info(f"  Region column: {col} (header='{val}')")

            elif 'iso3' in val_str or 'iso 3' in val_str or val_str == 'country code':
                if 'iso3_col' not in columns:
                    columns['iso3_col'] = col
                    self.logger.info(f"  ISO3 column: {col} (header='{val}')")

            elif val_str == 'type' or val_str == 'row type' or val_str == 'classification':
                if 'type_col' not in columns:
                    columns['type_col'] = col
                    self.logger.info(f"  Type column: {col} (header='{val}')")

        # --- Identify ISO3 column by content if not found by header ---
        if 'iso3_col' not in columns:
            self.logger.info("ISO3 column not found by header, scanning by content...")
            data_row = header_row + 10  # Check a few rows down
            for col in range(1, min(max_col + 1, 20)):
                val = worksheet.cell(row=data_row, column=col).value
                if val and isinstance(val, str) and len(val) == 3 and val.isalpha() and val.isupper():
                    columns['iso3_col'] = col
                    self.logger.info(f"  ISO3 column (by content): {col}")
                    break

        # --- Identify Region column by content if not found by header ---
        if 'region_col' not in columns:
            self.logger.info("Region column not found by header, scanning by content...")
            # The region column contains long country/area name strings
            # Check multiple rows to find a column with known country names
            known_names = {'china', 'india', 'brazil', 'japan', 'australia', 'argentina'}
            for col in range(1, min(max_col + 1, 20)):
                for check_row in range(header_row + 1, min(header_row + 50, worksheet.max_row + 1)):
                    val = worksheet.cell(row=check_row, column=col).value
                    if val and isinstance(val, str) and val.lower().strip() in known_names:
                        columns['region_col'] = col
                        self.logger.info(f"  Region column (by content): {col} (found '{val}')")
                        break
                if 'region_col' in columns:
                    break

        # --- Identify Year column by content if not found by header ---
        if 'year_col' not in columns:
            self.logger.info("Year column not found by header, scanning by content...")
            data_row = header_row + 1
            for col in range(1, min(max_col + 1, 20)):
                val = worksheet.cell(row=data_row, column=col).value
                if val and isinstance(val, (int, float)):
                    int_val = int(val)
                    if 1900 <= int_val <= 2200:
                        columns['year_col'] = col
                        self.logger.info(f"  Year column (by content): {col} (value={int_val})")
                        break

        # --- Identify Type column by content if not found by header ---
        if 'type_col' not in columns:
            self.logger.info("Type column not found by header, scanning by content...")
            data_row = header_row + 1
            type_keywords = {'world', 'country/area', 'region', 'subregion'}
            for col in range(1, min(max_col + 1, 20)):
                val = worksheet.cell(row=data_row, column=col).value
                if val and isinstance(val, str) and val.lower().strip() in type_keywords:
                    columns['type_col'] = col
                    self.logger.info(f"  Type column (by content): {col} (value='{val}')")
                    break

        # --- Identify target age column ---
        # Age columns have numeric headers (0, 1, 2, ..., 60, ..., 100+)
        target_age = config.TARGET_AGE
        for col, val in headers.items():
            if val == target_age or (isinstance(val, (int, float)) and int(val) == target_age):
                columns['target_age_col'] = col
                self.logger.info(f"  Age {target_age} column: {col}")
                break

        # Fallback: scan for age column by checking numeric header sequence
        if 'target_age_col' not in columns:
            self.logger.info(f"Age {target_age} column not found directly, scanning numeric headers...")
            for col, val in sorted(headers.items()):
                try:
                    if int(float(val)) == target_age:
                        columns['target_age_col'] = col
                        self.logger.info(f"  Age {target_age} column (by scan): {col}")
                        break
                except (ValueError, TypeError):
                    continue

        # Validate all required columns found
        required = ['year_col', 'region_col', 'iso3_col', 'type_col', 'target_age_col']
        missing = [r for r in required if r not in columns]
        if missing:
            self.logger.error(f"Missing required columns: {missing}")
            return None

        return columns

    def extract_data(self, worksheet, header_row, columns):
        """
        Extract data for target countries from the Estimates sheet.

        Args:
            worksheet: openpyxl Worksheet
            header_row: Row number of the header
            columns: Dict from identify_columns()

        Returns:
            Dict: {iso3: {year: value, ...}, ...} or None
        """
        self.logger.info("Extracting data from worksheet...")

        year_col = columns['year_col']
        region_col = columns['region_col']
        iso3_col = columns['iso3_col']
        type_col = columns['type_col']
        age_col = columns['target_age_col']

        target_iso3_set = set(config.COUNTRY_ORDER)
        data = {}  # {iso3: {year: value}}
        country_names = {}  # {iso3: region_name} from the source

        data_start = header_row + 1
        rows_scanned = 0
        rows_matched = 0

        for row_num in range(data_start, worksheet.max_row + 1):
            rows_scanned += 1

            type_val = worksheet.cell(row=row_num, column=type_col).value
            if not type_val or str(type_val).strip().lower() != 'country/area':
                continue

            iso3_raw = worksheet.cell(row=row_num, column=iso3_col).value
            if not iso3_raw:
                continue
            iso3 = str(iso3_raw).strip()
            if iso3 not in target_iso3_set:
                continue

            year = worksheet.cell(row=row_num, column=year_col).value
            age_value = worksheet.cell(row=row_num, column=age_col).value
            region = worksheet.cell(row=row_num, column=region_col).value

            if year is None:
                continue

            try:
                year = int(year)
            except (ValueError, TypeError):
                self.logger.debug(f"Row {row_num}: skipping non-numeric year '{year}'")
                continue

            if iso3 not in data:
                data[iso3] = {}
                country_names[iso3] = region

            # Preserve the value exactly as-is (full decimal precision)
            data[iso3][year] = age_value
            rows_matched += 1

        self.logger.info(f"Scanned {rows_scanned} rows, matched {rows_matched} data points")
        self.logger.info(f"Countries found: {len(data)} of {len(target_iso3_set)}")

        # Check for missing countries
        missing = target_iso3_set - set(data.keys())
        if missing:
            self.logger.warning(f"Missing countries: {sorted(missing)}")

        # Log year range per country
        for iso3 in sorted(data.keys()):
            years = sorted(data[iso3].keys())
            self.logger.debug(f"  {iso3}: {years[0]}-{years[-1]} ({len(years)} years)")

        return data, country_names

    def build_dataframe(self, data, country_names):
        """
        Build the pivoted DataFrame: years as rows, countries as columns.

        Args:
            data: {iso3: {year: value}}
            country_names: {iso3: source_region_name}

        Returns:
            Dict with 'data' (DataFrame), 'header_codes', 'header_descriptions', metadata
        """
        self.logger.info("Building pivoted DataFrame...")

        # Collect all years across all countries
        all_years = set()
        for iso3_data in data.values():
            all_years.update(iso3_data.keys())
        years_sorted = sorted(all_years)

        self.logger.info(f"Year range: {years_sorted[0]}-{years_sorted[-1]} ({len(years_sorted)} years)")

        # Build header rows
        header_codes = ['']  # First column is empty (year column)
        header_descriptions = ['']

        for iso3 in config.COUNTRY_ORDER:
            if iso3 not in data:
                self.logger.warning(f"Skipping {iso3} - no data found")
                continue

            # Build code
            code = config.CODE_PATTERN.format(iso3=iso3)
            header_codes.append(code)

            # Build description - use the country name from config
            country_name = config.COUNTRY_MAP[iso3]
            if iso3 in config.DESCRIPTION_OVERRIDES:
                desc = config.DESCRIPTION_OVERRIDES[iso3].format(
                    age=config.TARGET_AGE, country=country_name
                )
            else:
                desc = config.DESCRIPTION_PATTERN.format(
                    age=config.TARGET_AGE, country=country_name
                )
            header_descriptions.append(desc)

        # Build data rows
        rows = []
        for year in years_sorted:
            row = [year]
            for iso3 in config.COUNTRY_ORDER:
                if iso3 not in data:
                    continue
                value = data[iso3].get(year)
                row.append(value)
            rows.append(row)

        # Build column names for the DataFrame
        col_names = ['Year']
        for iso3 in config.COUNTRY_ORDER:
            if iso3 in data:
                col_names.append(iso3)

        df = pd.DataFrame(rows, columns=col_names)

        self.logger.info(f"DataFrame shape: {df.shape[0]} rows x {df.shape[1]} columns")

        return {
            'data': df,
            'header_codes': header_codes,
            'header_descriptions': header_descriptions,
            'row_count': len(df),
            'column_count': len(df.columns),
            'year_range': (years_sorted[0], years_sorted[-1]),
            'countries_found': [iso3 for iso3 in config.COUNTRY_ORDER if iso3 in data],
            'country_names_source': country_names,
        }

    def validate_data(self, parsed_result):
        """
        Validate the parsed data against expectations.

        Args:
            parsed_result: Dict from build_dataframe()

        Returns:
            True if valid, False if critical thresholds not met
        """
        self.logger.info("Validating parsed data...")
        valid = True

        df = parsed_result['data']

        # Check minimum rows (fail if too few)
        if len(df) < config.MIN_EXPECTED_ROWS:
            self.logger.error(
                f"VALIDATION FAILED: Row count {len(df)} below minimum {config.MIN_EXPECTED_ROWS}"
            )
            valid = False

        # Check minimum countries (fail if too few)
        countries_found = len(parsed_result['countries_found'])
        if countries_found < config.MIN_EXPECTED_COUNTRIES:
            self.logger.error(
                f"VALIDATION FAILED: Country count {countries_found} below minimum {config.MIN_EXPECTED_COUNTRIES}"
            )
            valid = False

        # Check for null values (warn only)
        null_counts = df.isnull().sum()
        cols_with_nulls = null_counts[null_counts > 0]
        if len(cols_with_nulls) > 0:
            self.logger.warning(f"Columns with null values:\n{cols_with_nulls}")

        # Verify a known value (ARG, 1950 should be ~13.6999)
        if 'ARG' in df.columns:
            arg_1950 = df.loc[df['Year'] == 1950, 'ARG']
            if not arg_1950.empty:
                val = arg_1950.iloc[0]
                self.logger.info(f"Spot check - ARG 1950: {val}")
            else:
                self.logger.warning("Spot check failed: no ARG data for 1950")

        self.logger.info(f"Data validation {'PASSED' if valid else 'FAILED'}")
        return valid

    def parse_file(self, file_path):
        """
        Main method: parse the downloaded xlsx and return structured data.

        Args:
            file_path: Path to the downloaded xlsx file

        Returns:
            Dict with parsed data and metadata, or None on failure
        """
        self.logger.info(f"Parsing file: {file_path}")

        if not os.path.exists(file_path):
            self.logger.error(f"File not found: {file_path}")
            return None

        self.logger.info(f"File size: {os.path.getsize(file_path):,} bytes")

        # Open workbook (not read_only - need full column access)
        self.logger.info("Loading workbook (this may take a moment for large files)...")
        try:
            wb = openpyxl.load_workbook(file_path, read_only=False, data_only=True)
        except Exception as e:
            self.logger.error(f"Failed to open workbook: {e}")
            return None

        try:
            # Step 1: Find the Estimates sheet
            sheet_name = self.find_estimates_sheet(wb)
            if not sheet_name:
                return None

            ws = wb[sheet_name]
            self.logger.info(f"Sheet dimensions: {ws.max_row} rows x {ws.max_column} columns")

            # Step 2: Find the header row
            header_row, header_vals = self.find_header_row(ws)
            if header_row is None:
                return None

            # Step 3: Identify columns dynamically
            columns = self.identify_columns(ws, header_row)
            if columns is None:
                return None

            # Step 4: Extract data
            data, country_names = self.extract_data(ws, header_row, columns)
            if not data:
                self.logger.error("No data extracted")
                return None

            # Step 5: Build pivoted DataFrame
            result = self.build_dataframe(data, country_names)
            result['source_file'] = file_path
            result['sheet_name'] = sheet_name

            # Step 6: Validate
            if not self.validate_data(result):
                self.logger.error("Data validation failed - aborting")
                return None

            return result

        finally:
            wb.close()


def main():
    """Test the parser with the sample file"""
    import sys
    from logger_setup import setup_logging

    setup_logging()

    if len(sys.argv) > 1:
        file_path = sys.argv[1]
    else:
        file_path = os.path.join(
            os.path.dirname(__file__),
            'Project_information',
            'WPP2024_MORT_F05_2_LIFE_EXPECTANCY_BY_AGE_MALE.xlsx'
        )

    print("\n" + "=" * 60)
    print(" UNLE Parser Test")
    print("=" * 60 + "\n")

    if not os.path.exists(file_path):
        print(f"[ERROR] File not found: {file_path}")
        sys.exit(1)

    print(f"Input file: {file_path}")
    print()

    parser = UNWPPParser()
    result = parser.parse_file(file_path)

    if result:
        print("\n" + "=" * 60)
        print(" Parse Result")
        print("=" * 60)
        print(f"  Rows: {result['row_count']}")
        print(f"  Countries: {len(result['countries_found'])}")
        print(f"  Year range: {result['year_range'][0]}-{result['year_range'][1]}")
        print()
        print("First 5 rows:")
        print(result['data'].head().to_string())
        print()
        print("Last 3 rows:")
        print(result['data'].tail(3).to_string())
        print("=" * 60 + "\n")
    else:
        print("\n[ERROR] Parse failed\n")


if __name__ == '__main__':
    main()
