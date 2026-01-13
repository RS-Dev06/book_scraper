# Book Scraper

A Python web scraper for [books.toscrape.com](https://books.toscrape.com/) that extracts all 1,000 books and exports to CSV and Excel.

## Setup

```bash
# Create virtual environment
python -m venv venv

# Activate (Windows)
venv\Scripts\activate

# Activate (Mac/Linux)
source venv/bin/activate

# Install dependencies
pip install -r requirements.txt
```

## Usage

```bash
python main.py
```

## Output

- `books_data.csv` - CSV with UTF-8 encoding
- `books_data.xlsx` - Excel format

Each file contains: **Title**, **Price**, **Rating** (1-5), **Availability**, and **URL**.
