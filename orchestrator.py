#!/usr/bin/env python3
# orchestrator.py
# Main orchestrator for UNLE data collection

import os
import sys
import io
from datetime import datetime

# Fix Windows console encoding for Unicode characters
if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

import config
from logger_setup import setup_logging
from scraper import UNWPPDownloader
from parser import UNWPPParser
from file_generator import UNLEFileGenerator
import logging

logger = logging.getLogger(__name__)


def print_banner():
    """Print a welcome banner"""
    print("\n" + "=" * 70)
    print(" UNLE - UN Male Life Expectancy Data Collection")
    print(" World Population Prospects - Life Expectancy at Exact Age 60 (Male)")
    print("=" * 70 + "\n")


def print_configuration():
    """Print current configuration"""
    print("Configuration:")
    print("-" * 70)
    print(f"  Source: {config.BASE_URL[:60]}...")
    print(f"  Target Age: {config.TARGET_AGE}")
    print(f"  Target Sheet: {config.TARGET_SHEET_KEYWORD}")
    print(f"  Countries: {len(config.COUNTRY_ORDER)}")
    print(f"  Output: {config.OUTPUT_DIR}")
    print(f"  Downloads: {config.DOWNLOAD_DIR}")
    print(f"  Run Timestamp: {config.RUN_TIMESTAMP}")
    print(f"  Headless Mode: {config.HEADLESS_MODE}")
    print("-" * 70 + "\n")


def main():
    """Main execution flow"""

    try:
        # Setup logging
        setup_logging()

        print_banner()
        print_configuration()

        # Data date is today's date for the run
        data_date_str = datetime.now().strftime('%Y%m%d')

        # Step 1: Download xlsx from UN WPP
        print("STEP 1: Downloading data from UN World Population Prospects")
        print("=" * 70)

        downloader = UNWPPDownloader()
        download_result = downloader.download_data()

        if not download_result:
            logger.error("Download failed")
            print("\n[ERROR] Download failed. Exiting.")
            sys.exit(1)

        downloaded_file = download_result['file_path']
        print(f"\n[SUCCESS] Downloaded: {os.path.basename(downloaded_file)}")
        print(f"  Size: {os.path.getsize(downloaded_file):,} bytes\n")
        logger.info(f"Downloaded: {downloaded_file}")

        # Step 2: Parse and extract data
        print("\nSTEP 2: Parsing and extracting data")
        print("=" * 70 + "\n")

        parser = UNWPPParser()
        parsed_data = parser.parse_file(downloaded_file)

        if not parsed_data:
            logger.error("Parsing failed")
            print("\n[ERROR] Failed to parse downloaded file. Exiting.")
            sys.exit(1)

        print(f"  Countries extracted: {len(parsed_data['countries_found'])}")
        print(f"  Year range: {parsed_data['year_range'][0]}-{parsed_data['year_range'][1]}")
        print(f"  Total data rows: {parsed_data['row_count']}")
        print(f"\n[SUCCESS] Data parsed successfully\n")
        logger.info(f"Parsed {parsed_data['row_count']} rows for {len(parsed_data['countries_found'])} countries")

        # Step 3: Generate output files
        print("\nSTEP 3: Generating output files")
        print("=" * 70 + "\n")

        generator = UNLEFileGenerator()
        output_files = generator.generate_files(
            parsed_data,
            data_date_str,
            config.OUTPUT_DIR
        )

        # Step 4: Summary
        print("\n" + "=" * 70)
        print(" EXECUTION COMPLETE")
        print("=" * 70 + "\n")

        print("Summary:")
        print(f"  Data Date: {data_date_str}")
        print(f"  Countries: {output_files['country_count']}")
        print(f"  Rows: {output_files['row_count']}")
        print(f"  Frequency: Annual")
        print()

        print("Output files:")
        print(f"  DATA (XLS): {os.path.basename(output_files['data_file'])}")
        print(f"  META (XLS): {os.path.basename(output_files['meta_file'])}")
        print(f"  ZIP:        {os.path.basename(output_files['zip_file'])}")
        print()

        print(f"Output directory: {os.path.dirname(output_files['data_file'])}")
        print(f"Latest files: {config.LATEST_OUTPUT_DIR}")
        print()

        print("=" * 70 + "\n")

        logger.info("Orchestrator completed successfully")

        return 0

    except KeyboardInterrupt:
        print("\n\n[INTERRUPTED] Process interrupted by user")
        logger.warning("Process interrupted by user")
        sys.exit(130)

    except Exception as e:
        print(f"\n[ERROR] An unexpected error occurred: {e}")
        logger.exception("Unexpected error in orchestrator")
        sys.exit(1)


if __name__ == '__main__':
    sys.exit(main())
