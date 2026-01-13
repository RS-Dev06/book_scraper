"""
Production-Grade Web Scraper for books.toscrape.com
====================================================

A robust, class-based scraper that extracts all book data and exports
to both CSV and Excel formats.

Author: Raheim Swaby
"""

import logging
import time
from typing import Optional
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logger = logging.getLogger(__name__)


class BookScraper:
    """
    Production-grade scraper for books.toscrape.com.
    
    Features:
    - Automatic pagination handling
    - Robust error handling with retries
    - Polite scraping with delays
    - Clean data extraction and transformation
    - Export to CSV and Excel formats
    """
    
    BASE_URL = "https://books.toscrape.com/"
    
    # Star rating word-to-number mapping
    RATING_MAP = {
        'One': 1,
        'Two': 2,
        'Three': 3,
        'Four': 4,
        'Five': 5
    }
    
    def __init__(self, delay: float = 1.0, timeout: int = 10, max_retries: int = 3):
        """
        Initialize the scraper with configurable settings.
        
        Args:
            delay: Seconds to wait between page requests (default: 1.0)
            timeout: Request timeout in seconds (default: 10)
            max_retries: Maximum retry attempts for failed requests (default: 3)
        """
        self.delay = delay
        self.timeout = timeout
        self.max_retries = max_retries
        self.books_data: list[dict] = []
        
        # Setup session with realistic headers
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Language': 'en-US,en;q=0.5',
            'Connection': 'keep-alive',
        })
        
        logger.info("BookScraper initialized with delay=%.1fs, timeout=%ds", delay, timeout)
    
    def _get_page(self, url: str) -> Optional[BeautifulSoup]:
        """
        Fetch a page with retry logic and error handling.
        
        Args:
            url: The URL to fetch
            
        Returns:
            BeautifulSoup object or None if all retries failed
        """
        for attempt in range(1, self.max_retries + 1):
            try:
                response = self.session.get(url, timeout=self.timeout)
                response.raise_for_status()
                
                # Parse with lxml for better performance and malformed HTML handling
                soup = BeautifulSoup(response.content, 'lxml')
                return soup
                
            except requests.exceptions.Timeout:
                logger.warning("Timeout on attempt %d/%d for: %s", attempt, self.max_retries, url)
            except requests.exceptions.ConnectionError:
                logger.warning("Connection error on attempt %d/%d for: %s", attempt, self.max_retries, url)
            except requests.exceptions.HTTPError as e:
                logger.error("HTTP error %s for: %s", e.response.status_code, url)
                return None  # Don't retry on HTTP errors like 404
            except requests.exceptions.RequestException as e:
                logger.error("Request failed on attempt %d/%d: %s", attempt, self.max_retries, str(e))
            
            # Exponential backoff before retry
            if attempt < self.max_retries:
                wait_time = 2 ** attempt
                logger.info("Retrying in %d seconds...", wait_time)
                time.sleep(wait_time)
        
        logger.error("All %d attempts failed for: %s", self.max_retries, url)
        return None
    
    def _clean_price(self, price_str: str) -> float:
        """
        Convert price string to float (e.g., '£51.77' → 51.77).
        
        Args:
            price_str: Raw price string with currency symbol
            
        Returns:
            Price as a float
        """
        # Remove currency symbol and any whitespace
        cleaned = price_str.replace('£', '').replace('Â', '').strip()
        try:
            return float(cleaned)
        except ValueError:
            logger.warning("Could not parse price: '%s'", price_str)
            return 0.0
    
    def _clean_rating(self, rating_classes: list[str]) -> int:
        """
        Convert star rating classes to integer (e.g., ['star-rating', 'Three'] → 3).
        
        Args:
            rating_classes: List of CSS classes from the rating element
            
        Returns:
            Star rating as integer (1-5), or 0 if not found
        """
        for css_class in rating_classes:
            if css_class in self.RATING_MAP:
                return self.RATING_MAP[css_class]
        
        logger.warning("Could not determine rating from classes: %s", rating_classes)
        return 0
    
    def _clean_availability(self, availability_text: str) -> str:
        """
        Normalize availability text.
        
        Args:
            availability_text: Raw availability string
            
        Returns:
            Cleaned availability string
        """
        # Remove extra whitespace and newlines
        cleaned = ' '.join(availability_text.split())
        return cleaned.strip()
    
    def _parse_book(self, article: BeautifulSoup, page_url: str) -> Optional[dict]:
        """
        Extract data from a single book article element.
        
        Args:
            article: BeautifulSoup element for the book
            page_url: Current page URL for resolving relative links
            
        Returns:
            Dictionary with book data, or None if parsing failed
        """
        try:
            # Title - stored in the 'title' attribute of the link
            title_element = article.select_one('h3 a')
            if not title_element:
                logger.warning("Missing title element in book article")
                return None
            title = title_element.get('title', title_element.get_text(strip=True))
            
            # URL - convert relative to absolute
            relative_url = title_element.get('href', '')
            book_url = urljoin(page_url, relative_url)
            
            # Price
            price_element = article.select_one('p.price_color')
            price_str = price_element.get_text(strip=True) if price_element else '£0.00'
            price = self._clean_price(price_str)
            
            # Star Rating
            rating_element = article.select_one('p.star-rating')
            rating_classes = rating_element.get('class', []) if rating_element else []
            rating = self._clean_rating(rating_classes)
            
            # Availability
            availability_element = article.select_one('p.availability')
            availability_raw = availability_element.get_text() if availability_element else 'Unknown'
            availability = self._clean_availability(availability_raw)
            
            return {
                'title': title,
                'price': price,
                'rating': rating,
                'availability': availability,
                'url': book_url
            }
            
        except Exception as e:
            logger.error("Error parsing book: %s", str(e))
            return None
    
    def scrape_page(self, url: str) -> list[dict]:
        """
        Scrape all books from a single page.
        
        Args:
            url: The page URL to scrape
            
        Returns:
            List of book dictionaries
        """
        soup = self._get_page(url)
        if not soup:
            return []
        
        books = []
        articles = soup.select('article.product_pod')
        
        for article in articles:
            book_data = self._parse_book(article, url)
            if book_data:
                books.append(book_data)
        
        return books
    
    def scrape_all_pages(self) -> list[dict]:
        """
        Scrape all pages by following pagination links.
        
        Returns:
            List of all book dictionaries
        """
        all_books = []
        current_url = self.BASE_URL
        page_number = 1
        
        while current_url:
            logger.info("Scraping page %d: %s", page_number, current_url)
            
            # Fetch and parse current page
            soup = self._get_page(current_url)
            if not soup:
                logger.error("Failed to fetch page %d, stopping.", page_number)
                break
            
            # Extract books from current page
            articles = soup.select('article.product_pod')
            page_books = []
            
            for article in articles:
                book_data = self._parse_book(article, current_url)
                if book_data:
                    page_books.append(book_data)
            
            all_books.extend(page_books)
            logger.info("Extracted %d books from page %d (Total: %d)", 
                       len(page_books), page_number, len(all_books))
            
            # Check for next page
            next_link = soup.select_one('li.next a')
            if next_link:
                next_href = next_link.get('href', '')
                current_url = urljoin(current_url, next_href)
                page_number += 1
                
                # Polite delay between requests
                time.sleep(self.delay)
            else:
                logger.info("Reached last page (page %d)", page_number)
                current_url = None
        
        self.books_data = all_books
        return all_books
    
    def save_to_csv(self, filename: str = 'books_data.csv') -> bool:
        """
        Save scraped data to CSV file.
        
        Args:
            filename: Output filename
            
        Returns:
            True if successful, False otherwise
        """
        if not self.books_data:
            logger.warning("No data to save to CSV")
            return False
        
        try:
            df = pd.DataFrame(self.books_data)
            
            # Reorder columns for better readability
            columns_order = ['title', 'price', 'rating', 'availability', 'url']
            df = df[columns_order]
            
            # Save with utf-8-sig encoding for Windows compatibility (handles £ symbol)
            df.to_csv(filename, index=False, encoding='utf-8-sig')
            
            logger.info("Successfully saved %d books to %s", len(df), filename)
            return True
            
        except Exception as e:
            logger.error("Failed to save CSV: %s", str(e))
            return False
    
    def save_to_excel(self, filename: str = 'books_data.xlsx') -> bool:
        """
        Save scraped data to Excel file.
        
        Args:
            filename: Output filename
            
        Returns:
            True if successful, False otherwise
        """
        if not self.books_data:
            logger.warning("No data to save to Excel")
            return False
        
        try:
            df = pd.DataFrame(self.books_data)
            
            # Reorder columns for better readability
            columns_order = ['title', 'price', 'rating', 'availability', 'url']
            df = df[columns_order]
            
            # Save using openpyxl engine (default for xlsx)
            df.to_excel(filename, index=False, engine='openpyxl')
            
            logger.info("Successfully saved %d books to %s", len(df), filename)
            return True
            
        except Exception as e:
            logger.error("Failed to save Excel: %s", str(e))
            return False
    
    def run(self, csv_filename: str = 'books_data.csv', 
            excel_filename: str = 'books_data.xlsx') -> bool:
        """
        Main orchestration method - scrape all data and save to files.
        
        Args:
            csv_filename: Output CSV filename
            excel_filename: Output Excel filename
            
        Returns:
            True if all operations successful, False otherwise
        """
        logger.info("=" * 60)
        logger.info("Starting Books to Scrape - Full Site Extraction")
        logger.info("=" * 60)
        
        start_time = time.time()
        
        # Scrape all pages
        books = self.scrape_all_pages()
        
        if not books:
            logger.error("No books were scraped. Aborting export.")
            return False
        
        # Export to both formats
        csv_success = self.save_to_csv(csv_filename)
        excel_success = self.save_to_excel(excel_filename)
        
        elapsed_time = time.time() - start_time
        
        logger.info("=" * 60)
        logger.info("Scraping Complete!")
        logger.info("Total books scraped: %d", len(books))
        logger.info("Time elapsed: %.2f seconds", elapsed_time)
        logger.info("CSV export: %s", "SUCCESS" if csv_success else "FAILED")
        logger.info("Excel export: %s", "SUCCESS" if excel_success else "FAILED")
        logger.info("=" * 60)
        
        return csv_success and excel_success


def main():
    """Entry point for the scraper."""
    scraper = BookScraper(delay=1.0)
    success = scraper.run()
    
    if not success:
        logger.error("Scraping completed with errors")
        exit(1)
    
    logger.info("All operations completed successfully!")


if __name__ == '__main__':
    main()
