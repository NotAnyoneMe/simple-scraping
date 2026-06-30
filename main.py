import requests
from bs4 import BeautifulSoup, NavigableString
from openpyxl import Workbook


class Scrape:
    def __init__(self):
        self.base_url = "https://bookshop.org/lists/indie-booksellers-most-recommended-kids-books-2026"
        self.headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        }
    
    def fetch_page(self, page_num):
        params = {
            "new-list-page": "true",
            "curated": "false",
            "page": page_num
        }
        
        try:
            r = requests.get(self.base_url, params=params, headers=self.headers)
            r.raise_for_status()
            bs = BeautifulSoup(r.text, "html.parser")
            
            container = bs.find("div", class_="mx-auto grid max-w-[1024px] grid-cols-5 gap-x-6 gap-y-8 px-6")
            if not container:
                print(f"Page {page_num}: Grid container not found")
                return []
            
            books = []
            for card in container.children:
                if isinstance(card, NavigableString):
                    continue
                
                title_tag = card.find("h2", class_="title size-sm mt-2 line-clamp-5")
                regular_tag = card.find("p", {"aria-label": "regular price"})
                sale_tag = card.find("p", {"aria-label": "sale price"})
                type_tag = card.find("p", class_="ml-1 mr-3 text-[16px] text-dark")
                cover_img = card.find("img", alt=lambda x: x and "bookcover" in x.lower())
                
                book = {
                    "title": title_tag.get_text(strip=True) if title_tag else None,
                    "book_type": type_tag.get_text(strip=True) if type_tag else None,
                    "regular_price": regular_tag.get_text(strip=True) if regular_tag else None,
                    "sale_price": sale_tag.get_text(strip=True) if sale_tag else None,
                    "cover_url": cover_img.get("src") if cover_img else None,
                }
                books.append(book)
            
            print(f"Page {page_num}: Found {len(books)} books")
            return books
            
        except requests.exceptions.RequestException as e:
            print(f"Page {page_num}: Request error - {e}")
            return []
        except Exception as e:
            print(f"Page {page_num}: Unexpected error - {e}")
            return []
    
    def get_all_books(self, pages: list):
        all_books = []
        for page in pages:
            books = self.fetch_page(page)
            all_books.extend(books)
        print(f"\nTotal books collected: {len(all_books)}")
        return all_books

    def to_excel_file(self, books, filename="books.xlsx"):
        if not books:
            print("No books to write.")
            return None
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Books"

        headers = ["Title", "Book Type", "Regular Price", "Sale Price", "Cover URL"]
        ws.append(headers)

        for cell in ws[1]:
            cell.font = cell.font.copy(bold=True)
        for book in books:
            ws.append([
                book.get("title", ""),
                book.get("book_type", ""),
                book.get("regular_price", ""),
                book.get("sale_price", ""),
                book.get("cover_url", ""),
            ])
        
        for col in ws.columns:
            max_length = 0
            col_letter = col[0].column_letter
            for cell in col:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            adjusted_width = min(max_length + 2, 60)
            ws.column_dimensions[col_letter].width = adjusted_width
        
        wb.save(filename)
        print(f"Saved {len(books)} books to {filename}")
        return filename


if __name__ == "__main__":
    scr = Scrape()

    all_books = scr.get_all_books(pages=[1, 2, 3])

    if all_books:
        scr.to_excel_file(all_books, filename="books.xlsx")
