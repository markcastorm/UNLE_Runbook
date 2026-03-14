# scraper.py
# Downloads Life Expectancy xlsx from UN World Population Prospects

import os
import sys
import time
import logging
import glob
import random
import re
import platform
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    WebDriverException,
)
from selenium_stealth import stealth
import config

logger = logging.getLogger(__name__)


def human_delay(min_seconds=0.5, max_seconds=1.5):
    """Add a random delay to simulate human behavior"""
    delay = random.uniform(min_seconds, max_seconds)
    time.sleep(delay)


def find_chrome_binary():
    """
    Find Chrome/Chromium binary path.
    Uses winreg on Windows, common paths on Linux/Mac.
    Returns path string or None.
    """
    system = platform.system()

    if system == 'Windows':
        try:
            import winreg
            # Check common registry locations for Chrome
            reg_paths = [
                (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe'),
                (winreg.HKEY_CURRENT_USER, r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe'),
                (winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe'),
            ]
            for hive, key_path in reg_paths:
                try:
                    key = winreg.OpenKey(hive, key_path)
                    chrome_path, _ = winreg.QueryValueEx(key, '')
                    winreg.CloseKey(key)
                    if chrome_path and os.path.exists(chrome_path):
                        logger.info(f"Chrome found via registry: {chrome_path}")
                        return chrome_path
                except (FileNotFoundError, OSError):
                    continue
        except ImportError:
            pass

        # Fallback: check common Windows paths
        common_paths = [
            os.path.expandvars(r'%ProgramFiles%\Google\Chrome\Application\chrome.exe'),
            os.path.expandvars(r'%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe'),
            os.path.expandvars(r'%LocalAppData%\Google\Chrome\Application\chrome.exe'),
        ]
        for p in common_paths:
            if os.path.exists(p):
                logger.info(f"Chrome found at: {p}")
                return p

    elif system == 'Linux':
        linux_paths = [
            '/usr/bin/google-chrome',
            '/usr/bin/google-chrome-stable',
            '/usr/bin/chromium',
            '/usr/bin/chromium-browser',
            '/snap/bin/chromium',
        ]
        for p in linux_paths:
            if os.path.exists(p):
                logger.info(f"Chrome found at: {p}")
                return p

    elif system == 'Darwin':
        mac_paths = [
            '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
            '/Applications/Chromium.app/Contents/MacOS/Chromium',
        ]
        for p in mac_paths:
            if os.path.exists(p):
                logger.info(f"Chrome found at: {p}")
                return p

    logger.warning("Chrome binary not found, relying on PATH")
    return None


class UNWPPDownloader:
    """Downloads Life Expectancy Excel from UN World Population Prospects"""

    def __init__(self):
        self.driver = None
        self.download_dir = None
        self.logger = logger

    def setup_driver(self):
        """Initialize Chrome driver with stealth and download preferences"""

        self.download_dir = os.path.abspath(config.DOWNLOAD_DIR)
        os.makedirs(self.download_dir, exist_ok=True)

        # Clean up any partial downloads from previous failed runs
        self._cleanup_partial_downloads()

        chrome_options = Options()

        # Set download directory
        prefs = {
            "download.default_directory": self.download_dir,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        }
        chrome_options.add_experimental_option("prefs", prefs)

        # Stealth-friendly options
        chrome_options.add_argument('--no-sandbox')
        chrome_options.add_argument('--disable-dev-shm-usage')
        chrome_options.add_argument('--disable-blink-features=AutomationControlled')
        chrome_options.add_argument('--window-size=1920,1080')
        chrome_options.add_experimental_option('excludeSwitches', ['enable-automation'])
        chrome_options.add_experimental_option('useAutomationExtension', False)

        if config.HEADLESS_MODE:
            chrome_options.add_argument('--headless=new')
            chrome_options.add_argument('--disable-gpu')

        # Find Chrome binary
        chrome_path = find_chrome_binary()
        if chrome_path:
            chrome_options.binary_location = chrome_path

        try:
            self.driver = webdriver.Chrome(options=chrome_options)
        except WebDriverException as e:
            self.logger.error(f"Failed to start Chrome driver: {e}")
            raise RuntimeError(
                "Could not start Chrome. Ensure Chrome and chromedriver are installed."
            ) from e

        self.driver.set_page_load_timeout(config.WAIT_TIMEOUT * 2)

        # Apply selenium-stealth
        stealth(
            self.driver,
            languages=["en-US", "en"],
            vendor="Google Inc.",
            platform="Win32",
            webgl_vendor="Intel Inc.",
            renderer="Intel Iris OpenGL Engine",
            fix_hairline=True,
        )

        # Enable downloads in headless mode
        if config.HEADLESS_MODE:
            self.driver.execute_cdp_cmd(
                "Page.setDownloadBehavior",
                {"behavior": "allow", "downloadPath": self.download_dir}
            )

        self.logger.info("Chrome driver initialized with stealth")
        self.logger.info(f"Download directory: {self.download_dir}")

    def _cleanup_partial_downloads(self):
        """Remove any .crdownload or .tmp partial downloads from previous runs"""
        for pattern in ('*.crdownload', '*.tmp'):
            partials = glob.glob(os.path.join(self.download_dir, pattern))
            for f in partials:
                try:
                    os.remove(f)
                    self.logger.debug(f"Cleaned up partial download: {os.path.basename(f)}")
                except OSError:
                    pass

    def navigate_to_page(self):
        """Navigate to the UN WPP Mortality downloads page with error handling"""

        self.logger.info(f"Navigating to {config.BASE_URL}")

        try:
            self.driver.get(config.BASE_URL)
        except WebDriverException as e:
            self.logger.error(f"Failed to load page {config.BASE_URL}: {e}")
            raise RuntimeError(
                f"Could not reach UN WPP page. Check internet connectivity and URL."
            ) from e

        # Wait for page to load
        human_delay(config.PAGE_LOAD_DELAY, config.PAGE_LOAD_DELAY + 2)

        # Verify page loaded (check for meaningful content, not an error page)
        page_title = self.driver.title or ''
        if 'error' in page_title.lower() or 'not found' in page_title.lower():
            self.logger.warning(f"Page may have loaded with error, title: {page_title}")

        self.logger.info(f"Page loaded (title: {page_title[:60]})")

    def find_download_link(self):
        """
        Find the download link for Male Life Expectancy xlsx.
        Uses 5 dynamic strategies - no hardcoded URLs.

        Returns:
            WebElement or None
        """

        self.logger.info(f"Searching for download link: {config.DOWNLOAD_LINK_TEXT}")

        # Strategy 1: Find by link text (exact or partial)
        try:
            link = WebDriverWait(self.driver, config.WAIT_TIMEOUT).until(
                EC.presence_of_element_located((
                    By.XPATH,
                    "//a[contains(text(), 'Life Expectancy at Exact Age') and contains(text(), 'Male')]"
                ))
            )
            if link:
                self.logger.info("Found download link by text content")
                return link
        except TimeoutException:
            self.logger.warning("Could not find link by text, trying alternatives...")

        # Strategy 2: Find by href pattern (version-agnostic)
        try:
            link = self.driver.find_element(
                By.CSS_SELECTOR,
                f"a[href*='{config.DOWNLOAD_LINK_HREF_PATTERN}']"
            )
            if link:
                self.logger.info("Found download link by href pattern")
                return link
        except NoSuchElementException:
            self.logger.warning("Could not find link by href pattern")

        # Strategy 3: Search all links in file-item divs
        try:
            file_items = self.driver.find_elements(By.CSS_SELECTOR, "div.file-item a")
            for item in file_items:
                href = item.get_attribute('href') or ''
                text = item.text or ''
                if 'MALE' in href.upper() and 'LIFE_EXPECTANCY' in href.upper():
                    self.logger.info(f"Found download link by file-item scan: {text}")
                    return item
                if 'male' in text.lower() and 'life expectancy' in text.lower():
                    self.logger.info(f"Found download link by file-item text: {text}")
                    return item
        except Exception as e:
            self.logger.warning(f"file-item scan failed: {e}")

        # Strategy 4: Scan all anchor tags for href pattern
        try:
            all_links = self.driver.find_elements(By.TAG_NAME, "a")
            for link in all_links:
                href = link.get_attribute('href') or ''
                if config.DOWNLOAD_LINK_HREF_PATTERN.lower() in href.lower():
                    self.logger.info("Found download link by full anchor scan")
                    return link
        except Exception as e:
            self.logger.warning(f"Full anchor scan failed: {e}")

        # Strategy 5: Extract href dynamically from page source using regex
        # This catches links that may be dynamically generated or hidden in the DOM
        try:
            page_source = self.driver.page_source
            # Look for any href containing the pattern (version-agnostic)
            pattern = r'href=["\']([^"\']*LIFE_EXPECTANCY_BY_AGE_MALE\.xlsx[^"\']*)["\']'
            matches = re.findall(pattern, page_source, re.IGNORECASE)
            if matches:
                extracted_url = matches[0]
                self.logger.info(f"Found download URL via page source regex: {extracted_url[:80]}")
                # Navigate directly to the extracted URL to trigger the download
                self.driver.get(extracted_url)
                self.logger.info("Triggered download via direct navigation to extracted URL")
                return 'DIRECT_NAVIGATION'  # Signal that download was triggered directly
        except Exception as e:
            self.logger.warning(f"Page source regex scan failed: {e}")

        self.logger.error("Could not find download link with any strategy")
        return None

    def scroll_to_element(self, element):
        """Scroll element into view with human-like behavior"""
        self.driver.execute_script(
            "arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});",
            element
        )
        human_delay(0.8, 1.5)

    def click_download(self, link_element):
        """
        Click the download link with human-like behavior.

        Args:
            link_element: WebElement for the download link, or 'DIRECT_NAVIGATION'

        Returns:
            True if click succeeded
        """

        # If Strategy 5 already triggered the download via direct navigation
        if link_element == 'DIRECT_NAVIGATION':
            self.logger.info("Download already triggered via direct URL navigation")
            return True

        self.logger.info("Clicking download link...")

        try:
            # Scroll into view
            self.scroll_to_element(link_element)

            # Human pause before clicking
            human_delay(1.0, 2.0)

            # Try regular click
            link_element.click()
            self.logger.info("Download link clicked")
            return True

        except Exception as click_err:
            self.logger.warning(f"Regular click failed ({click_err}), trying JS click...")
            # Fallback: JS click
            try:
                self.driver.execute_script("arguments[0].click();", link_element)
                self.logger.info("Download link clicked via JavaScript")
                return True
            except Exception as e:
                self.logger.error(f"Failed to click download link: {e}")
                return False

    def wait_for_download(self, timeout=None):
        """
        Wait for the xlsx file to finish downloading.
        Watches the download directory for a completed .xlsx file.

        Args:
            timeout: Max seconds to wait (default from config)

        Returns:
            Path to downloaded file, or None
        """

        if timeout is None:
            timeout = config.DOWNLOAD_WAIT_TIME

        self.logger.info(f"Waiting for download to complete (max {timeout}s)...")

        start_time = time.time()
        while time.time() - start_time < timeout:
            # Check for .xlsx files (not .crdownload or .tmp)
            xlsx_files = glob.glob(os.path.join(self.download_dir, '*.xlsx'))

            # Filter out partial downloads
            completed = []
            for f in xlsx_files:
                # Check no corresponding .crdownload exists
                crdownload = f + '.crdownload'
                tmp_file = f + '.tmp'
                if not os.path.exists(crdownload) and not os.path.exists(tmp_file):
                    # Check file size is stable (not still writing)
                    try:
                        size1 = os.path.getsize(f)
                        time.sleep(0.5)
                        size2 = os.path.getsize(f)
                        if size1 == size2 and size1 > 0:
                            completed.append(f)
                    except OSError:
                        continue

            if completed:
                # Return the most recently modified file
                downloaded_file = max(completed, key=os.path.getmtime)
                self.logger.info(f"Download complete: {os.path.basename(downloaded_file)}")
                self.logger.info(f"File size: {os.path.getsize(downloaded_file):,} bytes")
                return downloaded_file

            # Also check for .crdownload files (download in progress)
            in_progress = glob.glob(os.path.join(self.download_dir, '*.crdownload'))
            if in_progress:
                self.logger.debug("Download in progress...")

            time.sleep(2)

        self.logger.error(f"Download timed out after {timeout}s")
        return None

    def download_data(self):
        """
        Main method to download the Life Expectancy xlsx from UN WPP.
        Includes retry logic for transient network errors.

        Returns:
            Dict with file_path and metadata, or None on failure
        """

        last_error = None

        for attempt in range(1, config.MAX_DOWNLOAD_RETRIES + 1):
            try:
                if attempt > 1:
                    self.logger.info(
                        f"Retry attempt {attempt}/{config.MAX_DOWNLOAD_RETRIES} "
                        f"(waiting {config.RETRY_DELAY}s)..."
                    )
                    print(f"\n  Retry {attempt}/{config.MAX_DOWNLOAD_RETRIES}...")
                    time.sleep(config.RETRY_DELAY)

                self.setup_driver()
                self.navigate_to_page()

                # Find the download link
                print("\n" + "=" * 60)
                print("Searching for Male Life Expectancy download link...")
                print("=" * 60 + "\n")

                link = self.find_download_link()
                if not link:
                    self.logger.error("Download link not found")
                    print("[FAILED] Could not find the download link on page")
                    last_error = "Download link not found on page"
                    continue

                if link != 'DIRECT_NAVIGATION':
                    link_text = link.text or link.get_attribute('href') or 'unknown'
                    print(f"  Found: {link_text[:80]}")
                else:
                    print("  Found: Download triggered via dynamic URL extraction")

                # Click to download
                if not self.click_download(link):
                    self.logger.error("Failed to click download link")
                    last_error = "Failed to click download link"
                    continue

                # Wait for the file to download
                print("\nDownloading file (this may take a moment)...")
                downloaded_file = self.wait_for_download()

                if downloaded_file:
                    print(f"\n[SUCCESS] Downloaded: {os.path.basename(downloaded_file)}")
                    self.logger.info(f"Successfully downloaded: {downloaded_file}")

                    return {
                        'file_path': downloaded_file,
                        'download_dir': self.download_dir,
                        'timestamp': config.RUN_TIMESTAMP,
                    }
                else:
                    print("[FAILED] Download timed out or failed")
                    self.logger.error("Download failed")
                    last_error = "Download timed out"
                    continue

            except RuntimeError as e:
                # Raised by setup_driver or navigate_to_page for fatal issues
                self.logger.error(f"Fatal error on attempt {attempt}: {e}")
                last_error = str(e)
                continue

            except Exception as e:
                self.logger.exception(f"Unexpected error on attempt {attempt}: {e}")
                last_error = str(e)
                continue

            finally:
                if self.driver:
                    try:
                        self.driver.quit()
                    except Exception:
                        pass
                    self.driver = None
                    self.logger.info("Browser closed")

        # All retries exhausted
        self.logger.error(
            f"All {config.MAX_DOWNLOAD_RETRIES} download attempts failed. "
            f"Last error: {last_error}"
        )
        print(f"\n[FAILED] All {config.MAX_DOWNLOAD_RETRIES} attempts failed: {last_error}")
        return None


def main():
    """Test the downloader"""
    from logger_setup import setup_logging
    setup_logging()

    print("\n" + "=" * 60)
    print(" UNLE Data Downloader Test")
    print("=" * 60 + "\n")

    print(f"Download directory: {config.DOWNLOAD_DIR}")
    print()

    downloader = UNWPPDownloader()
    result = downloader.download_data()

    if result:
        print("\n" + "=" * 60)
        print(" Download Result")
        print("=" * 60)
        print(f"  File: {result['file_path']}")
        print(f"  Size: {os.path.getsize(result['file_path']):,} bytes")
        print("=" * 60 + "\n")
    else:
        print("\n[ERROR] Download failed\n")


if __name__ == '__main__':
    main()
