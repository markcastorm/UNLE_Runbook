# config.py
# UNLE - UN Life Expectancy Data Collection Configuration

import os
from datetime import datetime

# =============================================================================
# DATA SOURCE CONFIGURATION
# =============================================================================

BASE_URL = 'https://population.un.org/wpp/downloads?folder=Standard%20Projections&group=Mortality'
PROVIDER_NAME = 'United Nations - Population Division'
DATASET_NAME = 'UNLE'
DATASET_DESCRIPTION = 'UN Male Life Expectancy at Exact Age 60'
SOURCE = 'UN'
SOURCE_DESCRIPTION = 'United Nations'
PROVIDER = 'AfricaAI'
PROVIDER_MEASURE_URL = 'https://esa.un.org/unpd/wpp/Download/Standard/Mortality/'

# The download link text to search for on the page
DOWNLOAD_LINK_TEXT = 'Life Expectancy at Exact Age x (ex) - Male (XLSX)'
# Partial href to match as fallback (version-agnostic so it works across WPP releases)
DOWNLOAD_LINK_HREF_PATTERN = 'LIFE_EXPECTANCY_BY_AGE_MALE.xlsx'

# =============================================================================
# PARSING CONFIGURATION
# =============================================================================

# Target sheet keyword (dynamically matched)
TARGET_SHEET_KEYWORD = 'Estimates'

# Target age column to extract
TARGET_AGE = 60

# The variant to filter on in the Estimates sheet
TARGET_VARIANT = 'Estimates'

# =============================================================================
# TIMESTAMPED FOLDERS CONFIGURATION
# =============================================================================

RUN_TIMESTAMP = datetime.now().strftime('%Y%m%d_%H%M%S')
USE_TIMESTAMPED_FOLDERS = True

# =============================================================================
# COUNTRY CONFIGURATION
# =============================================================================

# 44 countries in the exact order they appear in the output
# Each entry: (ISO3 code, display name for descriptions)
COUNTRIES = [
    ('ARG', 'Argentina'),
    ('AUS', 'Australia'),
    ('BEL', 'Belgium'),
    ('BGR', 'Bulgaria'),
    ('BRA', 'Brazil'),
    ('CAN', 'Canada'),
    ('CHE', 'Switzerland'),
    ('CHL', 'Chile'),
    ('CHN', 'China'),
    ('COL', 'Colombia'),
    ('CZE', 'Czechia'),
    ('DEU', 'Germany'),
    ('ECU', 'Ecuador'),
    ('ESP', 'Spain'),
    ('FRA', 'France'),
    ('GBR', 'United Kingdom'),
    ('GRC', 'Greece'),
    ('HKG', 'China, Hong Kong SAR'),
    ('HUN', 'Hungary'),
    ('IDN', 'Indonesia'),
    ('IND', 'India'),
    ('IRL', 'Ireland'),
    ('ITA', 'Italy'),
    ('JPN', 'Japan'),
    ('KOR', 'Republic of Korea'),
    ('MEX', 'Mexico'),
    ('MYS', 'Malaysia'),
    ('NLD', 'Netherlands'),
    ('NOR', 'Norway'),
    ('NZL', 'New Zealand'),
    ('PER', 'Peru'),
    ('PHL', 'Philippines'),
    ('POL', 'Poland'),
    ('PRT', 'Portugal'),
    ('RUS', 'Russian Federation'),
    ('SAU', 'Saudi Arabia'),
    ('SGP', 'Singapore'),
    ('SWE', 'Sweden'),
    ('THA', 'Thailand'),
    ('TUR', 'T\u00fcrkiye'),
    ('USA', 'United States of America'),
    ('VEN', 'Venezuela (Bolivarian Republic of)'),
    ('ZAF', 'South Africa'),
    ('PRK', "Dem. People's Republic of Korea"),
]

# Quick lookup: ISO3 -> display name
COUNTRY_MAP = {iso3: name for iso3, name in COUNTRIES}

# Ordered list of ISO3 codes
COUNTRY_ORDER = [iso3 for iso3, _ in COUNTRIES]

# =============================================================================
# OUTPUT COLUMN/HEADER CONFIGURATION
# =============================================================================

# Code pattern for DATA file header row 1
CODE_PATTERN = 'UNLE.MALELIFEEXPECTANCY.{iso3}.A'

# Mnemonic pattern for META file
MNEMONIC_PATTERN = 'UNLE.MALELIFEEXPECTANCY.{iso3}'

# Description pattern for DATA file header row 2
# Most countries follow this pattern:
DESCRIPTION_PATTERN = 'Male life expectancy, at exact age {age}, Estimates, {country}'
# PRK uses a different description format:
DESCRIPTION_OVERRIDES = {
    'PRK': "World Population Prospects, Estimates, Male life expectancy, at exact age {age}, Dem. People's Republic of Korea",
}

# META description pattern
META_DESCRIPTION_PATTERN = 'World Population Prospects, Estimates, Male life expectancy, at exact age {age}, {country}'

# =============================================================================
# META FILE DEFAULTS
# =============================================================================

META_DEFAULTS = {
    'FREQUENCY': 'A',
    'MULTIPLIER': 0.0,
    'AGGREGATION_TYPE': 'UNDEFINED',
    'UNIT_TYPE': 'FLOW',
    'DATA_TYPE': 'UNITS',
    'DATA_UNIT': 'Years',
    'SEASONALLY_ADJUSTED': 'NSA',
    'ANNUALIZED': False,
    'STATE': 'ACTIVE',
    'PROVIDER': PROVIDER,
    'SOURCE': SOURCE,
    'SOURCE_DESCRIPTION': SOURCE_DESCRIPTION,
    'DATASET': DATASET_NAME,
}

# =============================================================================
# BROWSER CONFIGURATION
# =============================================================================

HEADLESS_MODE = True
DEBUG_MODE = True
WAIT_TIMEOUT = 30
PAGE_LOAD_DELAY = 5
DOWNLOAD_WAIT_TIME = 120  # Large xlsx file, allow generous download time

# =============================================================================
# OUTPUT CONFIGURATION
# =============================================================================

BASE_DOWNLOAD_DIR = './downloads'
BASE_OUTPUT_DIR = './output'
BASE_LOG_DIR = './logs'

if USE_TIMESTAMPED_FOLDERS:
    DOWNLOAD_DIR = os.path.join(BASE_DOWNLOAD_DIR, RUN_TIMESTAMP)
    OUTPUT_DIR = os.path.join(BASE_OUTPUT_DIR, RUN_TIMESTAMP)
    LOG_DIR = os.path.join(BASE_LOG_DIR, RUN_TIMESTAMP)
else:
    DOWNLOAD_DIR = BASE_DOWNLOAD_DIR
    OUTPUT_DIR = BASE_OUTPUT_DIR
    LOG_DIR = BASE_LOG_DIR

LATEST_OUTPUT_DIR = os.path.join(BASE_OUTPUT_DIR, 'latest')

# File naming patterns
DATA_FILE_PATTERN = 'UNLE_DATA_{date}.xls'
META_FILE_PATTERN = 'UNLE_META_{date}.xls'
ZIP_FILE_PATTERN = 'UNLE_{date}.zip'

# Log file naming
LOG_FILE_PATTERN = 'unle_{timestamp}.log'

# =============================================================================
# LOGGING CONFIGURATION
# =============================================================================

LOG_LEVEL = 'DEBUG' if DEBUG_MODE else 'INFO'
LOG_FORMAT = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
LOG_DATE_FORMAT = '%Y-%m-%d %H:%M:%S'
LOG_TO_CONSOLE = True
LOG_TO_FILE = True

# =============================================================================
# VALIDATION SETTINGS
# =============================================================================

MIN_EXPECTED_ROWS = 50  # At least 50 years of data expected
MIN_EXPECTED_COUNTRIES = 40  # Should find at least 40 of 44 countries

# =============================================================================
# ERROR HANDLING
# =============================================================================

MAX_DOWNLOAD_RETRIES = 3
RETRY_DELAY = 2.0
CONTINUE_ON_ERROR = False
