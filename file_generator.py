# file_generator.py
# Generate UNLE DATA and META Excel files, plus zip archive

import os
import logging
import shutil
import zipfile
from datetime import datetime
import xlwt
import config

logger = logging.getLogger(__name__)


class UNLEFileGenerator:
    """Generates UNLE DATA .xls, META .xls, and .zip output files"""

    def __init__(self):
        self.logger = logger

    def create_data_file(self, parsed_result, output_path):
        """
        Create the UNLE_DATA .xls file with 2 header rows + data.

        Layout:
        - Row 1: empty, UNLE.MALELIFEEXPECTANCY.ARG.A, ...
        - Row 2: empty, "Male life expectancy, at exact age 60, Estimates, Argentina", ...
        - Row 3+: year, value, value, ...

        Args:
            parsed_result: Dict from parser with 'data', 'header_codes', 'header_descriptions'
            output_path: Path to save the .xls file

        Returns:
            Path to created file
        """
        self.logger.info(f"Creating DATA file: {output_path}")

        try:
            workbook = xlwt.Workbook(encoding='utf-8')
            sheet = workbook.add_sheet('Sheet1')

            header_codes = parsed_result['header_codes']
            header_descriptions = parsed_result['header_descriptions']
            df = parsed_result['data']

            # Style: plain text, no borders
            text_style = xlwt.XFStyle()

            # Number style for data values - preserve decimals as-is
            number_style = xlwt.XFStyle()
            number_style.num_format_str = '0.0000'

            # Year style (integer)
            year_style = xlwt.XFStyle()
            year_style.num_format_str = '0'

            # Row 0: Header codes
            for col_idx, code in enumerate(header_codes):
                sheet.write(0, col_idx, code, text_style)

            # Row 1: Header descriptions
            for col_idx, desc in enumerate(header_descriptions):
                sheet.write(1, col_idx, desc, text_style)

            # Row 2+: Data rows
            for row_idx, (_, row) in enumerate(df.iterrows()):
                for col_idx, col_name in enumerate(df.columns):
                    value = row[col_name]

                    if col_idx == 0:
                        # Year column - write as integer
                        if value is not None:
                            sheet.write(row_idx + 2, col_idx, int(value), year_style)
                    else:
                        # Data column - write numeric value as-is
                        if value is not None and str(value) != '':
                            try:
                                sheet.write(row_idx + 2, col_idx, float(value), number_style)
                            except (ValueError, TypeError):
                                sheet.write(row_idx + 2, col_idx, value, text_style)

            # Set column widths
            sheet.col(0).width = 3000  # Year column
            for col_idx in range(1, len(header_codes)):
                sheet.col(col_idx).width = 5000

            workbook.save(output_path)

            # Verify the file was written
            if not os.path.exists(output_path) or os.path.getsize(output_path) == 0:
                raise IOError(f"DATA file was not written correctly: {output_path}")

            file_size = os.path.getsize(output_path)
            self.logger.info(f"DATA file saved: {output_path} ({file_size:,} bytes)")
            return output_path

        except Exception as e:
            self.logger.error(f"Error creating DATA file: {e}")
            raise

    def create_meta_file(self, parsed_result, output_path):
        """
        Create the UNLE_META .xls file.

        20 columns per country row:
        CODE, CODE_MNEMONIC, DESCRIPTION, FREQUENCY, MULTIPLIER,
        AGGREGATION_TYPE, UNIT_TYPE, DATA_TYPE, DATA_UNIT,
        SEASONALLY_ADJUSTED, ANNUALIZED, STATE, PROVIDER_MEASURE_URL,
        PROVIDER, SOURCE, SOURCE_DESCRIPTION, COUNTRY, DATASET,
        NEXT_RELEASE_DATE, LAST_RELEASE_DATE

        Args:
            parsed_result: Dict from parser
            output_path: Path to save the .xls file

        Returns:
            Path to created file
        """
        self.logger.info(f"Creating META file: {output_path}")

        try:
            workbook = xlwt.Workbook(encoding='utf-8')
            sheet = workbook.add_sheet('Sheet1')

            text_style = xlwt.XFStyle()

            # Header row
            meta_headers = [
                'CODE', 'CODE_MNEMONIC', 'DESCRIPTION', 'FREQUENCY',
                'MULTIPLIER', 'AGGREGATION_TYPE', 'UNIT_TYPE', 'DATA_TYPE',
                'DATA_UNIT', 'SEASONALLY_ADJUSTED', 'ANNUALIZED', 'STATE',
                'PROVIDER_MEASURE_URL', 'PROVIDER', 'SOURCE', 'SOURCE_DESCRIPTION',
                'COUNTRY', 'DATASET', 'NEXT_RELEASE_DATE', 'LAST_RELEASE_DATE',
            ]

            for col_idx, header in enumerate(meta_headers):
                sheet.write(0, col_idx, header, text_style)

            # Data rows - one per country
            countries_found = parsed_result['countries_found']
            country_names_source = parsed_result.get('country_names_source', {})

            # Current dates for release dates
            now = datetime.now()
            last_release = now.strftime('%Y-%m-%dT14:00:00')
            # Next release ~1 year from now
            next_release_year = now.year + 1
            next_release = f"{next_release_year}-01-28T14:00:00"

            row_num = 1
            for iso3 in config.COUNTRY_ORDER:
                if iso3 not in countries_found:
                    continue

                country_name = config.COUNTRY_MAP[iso3]

                code = config.CODE_PATTERN.format(iso3=iso3)
                mnemonic = config.MNEMONIC_PATTERN.format(iso3=iso3)
                description = config.META_DESCRIPTION_PATTERN.format(
                    age=config.TARGET_AGE, country=country_name
                )

                row_data = [
                    code,                                          # CODE
                    mnemonic,                                      # CODE_MNEMONIC
                    description,                                   # DESCRIPTION
                    config.META_DEFAULTS['FREQUENCY'],             # FREQUENCY
                    config.META_DEFAULTS['MULTIPLIER'],            # MULTIPLIER
                    config.META_DEFAULTS['AGGREGATION_TYPE'],      # AGGREGATION_TYPE
                    config.META_DEFAULTS['UNIT_TYPE'],             # UNIT_TYPE
                    config.META_DEFAULTS['DATA_TYPE'],             # DATA_TYPE
                    config.META_DEFAULTS['DATA_UNIT'],             # DATA_UNIT
                    config.META_DEFAULTS['SEASONALLY_ADJUSTED'],   # SEASONALLY_ADJUSTED
                    config.META_DEFAULTS['ANNUALIZED'],            # ANNUALIZED
                    config.META_DEFAULTS['STATE'],                 # STATE
                    config.PROVIDER_MEASURE_URL,                   # PROVIDER_MEASURE_URL
                    config.META_DEFAULTS['PROVIDER'],              # PROVIDER
                    config.META_DEFAULTS['SOURCE'],                # SOURCE
                    config.META_DEFAULTS['SOURCE_DESCRIPTION'],    # SOURCE_DESCRIPTION
                    iso3,                                          # COUNTRY
                    config.META_DEFAULTS['DATASET'],               # DATASET
                    next_release,                                   # NEXT_RELEASE_DATE
                    last_release,                                   # LAST_RELEASE_DATE
                ]

                for col_idx, value in enumerate(row_data):
                    sheet.write(row_num, col_idx, value, text_style)

                row_num += 1

            # Set column widths
            col_widths = [
                12000,  # CODE
                10000,  # CODE_MNEMONIC
                25000,  # DESCRIPTION
                3000,   # FREQUENCY
                4000,   # MULTIPLIER
                5000,   # AGGREGATION_TYPE
                4000,   # UNIT_TYPE
                4000,   # DATA_TYPE
                4000,   # DATA_UNIT
                5000,   # SEASONALLY_ADJUSTED
                4000,   # ANNUALIZED
                4000,   # STATE
                15000,  # PROVIDER_MEASURE_URL
                4000,   # PROVIDER
                3000,   # SOURCE
                5000,   # SOURCE_DESCRIPTION
                4000,   # COUNTRY
                4000,   # DATASET
                8000,   # NEXT_RELEASE_DATE
                8000,   # LAST_RELEASE_DATE
            ]
            for col_idx, width in enumerate(col_widths):
                sheet.col(col_idx).width = width

            workbook.save(output_path)

            # Verify the file was written
            if not os.path.exists(output_path) or os.path.getsize(output_path) == 0:
                raise IOError(f"META file was not written correctly: {output_path}")

            file_size = os.path.getsize(output_path)
            self.logger.info(f"META file saved: {output_path} ({row_num - 1} countries, {file_size:,} bytes)")
            return output_path

        except Exception as e:
            self.logger.error(f"Error creating META file: {e}")
            raise

    def create_zip_file(self, files_to_zip, zip_path):
        """
        Create a zip archive containing the output files.

        Args:
            files_to_zip: List of file paths to include
            zip_path: Path for the output zip file

        Returns:
            Path to created zip file
        """
        self.logger.info(f"Creating ZIP file: {zip_path}")

        try:
            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                for file_path in files_to_zip:
                    arcname = os.path.basename(file_path)
                    zf.write(file_path, arcname)
                    self.logger.debug(f"  Added to zip: {arcname}")

            # Verify the file was written
            if not os.path.exists(zip_path) or os.path.getsize(zip_path) == 0:
                raise IOError(f"ZIP file was not written correctly: {zip_path}")

            file_size = os.path.getsize(zip_path)
            self.logger.info(f"ZIP file saved: {zip_path} ({file_size:,} bytes)")
            return zip_path

        except Exception as e:
            self.logger.error(f"Error creating ZIP file: {e}")
            raise

    def generate_files(self, parsed_result, data_date_str, output_dir):
        """
        Generate all output files from parsed data.

        Args:
            parsed_result: Dict from parser
            data_date_str: Date string for filenames (YYYYMMDD)
            output_dir: Directory to save output files

        Returns:
            Dict with paths to created files
        """
        os.makedirs(output_dir, exist_ok=True)

        # Generate filenames
        data_filename = config.DATA_FILE_PATTERN.format(date=data_date_str)
        meta_filename = config.META_FILE_PATTERN.format(date=data_date_str)
        zip_filename = config.ZIP_FILE_PATTERN.format(date=data_date_str)

        data_path = os.path.join(output_dir, data_filename)
        meta_path = os.path.join(output_dir, meta_filename)
        zip_path = os.path.join(output_dir, zip_filename)

        # Create DATA file
        self.create_data_file(parsed_result, data_path)

        # Create META file
        self.create_meta_file(parsed_result, meta_path)

        # Create ZIP file
        self.create_zip_file([data_path, meta_path], zip_path)

        # Copy to 'latest' folder
        latest_dir = config.LATEST_OUTPUT_DIR
        os.makedirs(latest_dir, exist_ok=True)

        latest_data = os.path.join(latest_dir, 'UNLE_DATA_latest.xls')
        latest_meta = os.path.join(latest_dir, 'UNLE_META_latest.xls')
        latest_zip = os.path.join(latest_dir, 'UNLE_latest.zip')

        try:
            shutil.copy2(data_path, latest_data)
            shutil.copy2(meta_path, latest_meta)
            shutil.copy2(zip_path, latest_zip)
            self.logger.info("Files also copied to 'latest' folder")
        except OSError as e:
            self.logger.warning(f"Could not copy to 'latest' folder: {e}")
            latest_data = None
            latest_meta = None
            latest_zip = None

        return {
            'data_file': data_path,
            'meta_file': meta_path,
            'zip_file': zip_path,
            'latest_data': latest_data,
            'latest_meta': latest_meta,
            'latest_zip': latest_zip,
            'data_date': data_date_str,
            'row_count': parsed_result['row_count'],
            'country_count': len(parsed_result['countries_found']),
        }


def main():
    """Test the file generator with sample data"""
    import sys
    import pandas as pd
    from logger_setup import setup_logging

    setup_logging()

    print("\n" + "=" * 60)
    print(" UNLE File Generator Test")
    print("=" * 60 + "\n")

    # Create minimal sample data
    sample_data = {
        'Year': [1950, 1951, 1952],
        'ARG': [13.6999, 13.881, 14.093],
        'AUS': [15.3437, 15.1441, 15.267],
        'USA': [15.7136, 15.7575, 15.8763],
    }
    df = pd.DataFrame(sample_data)

    parsed_result = {
        'data': df,
        'header_codes': ['', 'UNLE.MALELIFEEXPECTANCY.ARG.A', 'UNLE.MALELIFEEXPECTANCY.AUS.A', 'UNLE.MALELIFEEXPECTANCY.USA.A'],
        'header_descriptions': ['', 'Male life expectancy, at exact age 60, Estimates, Argentina', 'Male life expectancy, at exact age 60, Estimates, Australia', 'Male life expectancy, at exact age 60, Estimates, United States of America'],
        'row_count': 3,
        'column_count': 4,
        'year_range': (1950, 1952),
        'countries_found': ['ARG', 'AUS', 'USA'],
        'country_names_source': {'ARG': 'Argentina', 'AUS': 'Australia', 'USA': 'United States of America'},
    }

    generator = UNLEFileGenerator()
    result = generator.generate_files(parsed_result, '20260313', config.OUTPUT_DIR)

    print("\n" + "=" * 60)
    print(" Generated Files")
    print("=" * 60)
    for key, value in result.items():
        print(f"  {key}: {value}")
    print("=" * 60 + "\n")


if __name__ == '__main__':
    main()
