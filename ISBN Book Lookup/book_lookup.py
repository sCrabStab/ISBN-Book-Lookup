"""
Look up book title, author(s), publication year, and publisher from
Open Library, and optionally save results to an Excel file.
"""

import os
import re

import pandas as pd
import requests

try:
    import isbnlib
except ImportError:
    isbnlib = None

BOOKS_API_URL = "https://openlibrary.org/api/books"


def format_isbn(isbn):
    """
    Return the ISBN with proper hyphens (e.g. 978-0-670-01661-7),
    based on its actual registration group/publisher/title ranges.
    Falls back to the raw ISBN if isbnlib isn't installed or can't
    determine the correct hyphenation.
    """
    if isbnlib is None:
        return isbn
    masked = isbnlib.mask(isbn)
    return masked if masked else isbn


def extract_year(publish_date):
    """Pull a 4-digit year out of a publish_date string like 'August 2009'."""
    if not publish_date:
        return None
    match = re.search(r"(1[5-9]\d{2}|20\d{2})", publish_date)
    return int(match.group(1)) if match else None


def get_book_info(isbn):
    """Fetch title, authors, publish year, and publisher for one ISBN."""
    params = {"bibkeys": f"ISBN:{isbn}", "format": "json", "jscmd": "data"}
    resp = requests.get(BOOKS_API_URL, params=params, timeout=10)
    resp.raise_for_status()
    data = resp.json()

    key = f"ISBN:{isbn}"
    if key not in data:
        return None

    book = data[key]
    publishers = [p.get("name") for p in book.get("publishers", [])]
    return {
        "title": book.get("title"),
        "authors": [a.get("name") for a in book.get("authors", [])],
        "publisher": publishers[0] if publishers else None,
        "publish_year": extract_year(book.get("publish_date")),
        "edition": book.get("edition_name"),
        "isbn": format_isbn(isbn),
    }


def get_multiple_books(isbns):
    """Fetch info for several ISBNs in a single API call."""
    bibkeys = ",".join(f"ISBN:{i}" for i in isbns)
    params = {"bibkeys": bibkeys, "format": "json", "jscmd": "data"}
    resp = requests.get(BOOKS_API_URL, params=params, timeout=10)
    resp.raise_for_status()
    data = resp.json()

    results = {}
    for isbn in isbns:
        book = data.get(f"ISBN:{isbn}")
        if book:
            publishers = [p.get("name") for p in book.get("publishers", [])]
            results[isbn] = {
                "title": book.get("title"),
                "authors": [a.get("name") for a in book.get("authors", [])],
                "publisher": publishers[0] if publishers else None,
                "publish_year": extract_year(book.get("publish_date")),
                "edition": book.get("edition_name"),
            }
        else:
            results[isbn] = None
    return results


def export_to_excel(isbns, filename="books.xlsx"):
    """Look up ISBNs and add them to an Excel file, skipping duplicates."""
    results = get_multiple_books(isbns)

    columns = ["Title", "Author", "Publisher", "Year", "Edition", "ISBN"]

    rows = []
    for isbn, info in results.items():
        if info:
            rows.append({
                "Title": info["title"],
                "Author": ", ".join(info["authors"]) if info["authors"] else "Unknown",
                "Publisher": info["publisher"],
                "Year": info["publish_year"],
                "Edition": info["edition"],
                "ISBN": format_isbn(isbn),
            })
        else:
            rows.append({"Title": "NOT FOUND", "Author": None, "Publisher": None, "Year": None, "Edition": None, "ISBN": format_isbn(isbn)})

    new_df = pd.DataFrame(rows, columns=columns)

    if os.path.exists(filename):
        existing_df = pd.read_excel(filename, dtype={"ISBN": str})
        combined = pd.concat([existing_df, new_df], ignore_index=True)
        combined["_isbn_digits"] = combined["ISBN"].astype(str).str.replace("-", "", regex=False)
        combined = combined.drop_duplicates(subset="_isbn_digits", keep="first").drop(columns="_isbn_digits")
    else:
        combined = new_df

    combined.to_excel(filename, index=False)
    print(f"{filename} now has {len(combined)} books")
    return combined


if __name__ == "__main__":
    isbns = ["0596156715", "9780132350884", "9780262033848"]
    export_to_excel(isbns)
