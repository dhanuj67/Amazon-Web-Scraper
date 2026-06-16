import time
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SEARCH_URL = "https://www.amazon.com/s?k=gaming+laptops"
OUTPUT_FILE = "amazon_data.xlsx"

def scrape_amazon():
    print("[1/2] Sending stealth network request to Amazon...")
    
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
        "Accept-Encoding": "gzip, deflate, br",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
        "Referer": "https://www.google.com/",
        "Connection": "keep-alive"
    }
    
    try:
        response = requests.get(SEARCH_URL, headers=headers, timeout=15)
        if response.status_code != 200:
            print(f"✗ Amazon blocked the request with Status Code: {response.status_code}")
            return []
    except Exception as e:
        print(f"✗ Network error: {e}")
        return []

    soup = BeautifulSoup(response.content, "html.parser")
    
    cards = soup.select("div[data-component-type='s-search-result']")
    if not cards:
        cards = soup.select(".s-result-item")
        
    print(f"      Successfully processed {len(cards)} item cards from raw HTML stream.")
    
    products = []
    for card in cards:
        img_el = card.find("img", class_="s-image")
        if not img_el:
            continue
            
        try:
            # 1. Extract Title
            title = img_el.get("alt", "").strip()
            if not title or len(title) < 5:
                title_el = card.select_one("h2 a span, .a-size-medium")
                title = title_el.text.strip() if title_el else "N/A"
            
            if len(title) > 120:
                title = title[:117] + "..."

            # 2. Extract Price
            price = "Check Site"
            price_el = card.select_one("span.a-price span.a-offscreen, .a-price-whole")
            if price_el:
                price = price_el.text.strip()

            # 3. Extract Star Rating
            rating = "No Ratings"
            rating_el = card.select_one("i.a-icon-star-small span.a-icon-alt, i.a-icon-star span.a-icon-alt, [class*='a-icon-star']")
            if rating_el:
                raw_rating = rating_el.text.strip().split(" ")[0]
                if raw_rating.replace('.', '', 1).isdigit():
                    rating = f"{raw_rating} / 5"

            # 4. Extract Total Reviews Count
            review_count = "0"
            review_el = card.select_one("span.a-size-base.s-underline-text, .a-size-base")
            if review_el:
                clean_rev = "".join([c for c in review_el.text.strip() if c.isdigit() or c == ','])
                if clean_rev:
                    review_count = clean_rev
                
            if title != "N/A":
                products.append({
                    "Name": title, 
                    "Price": price,
                    "Rating": rating,
                    "Reviews": review_count
                })
        except Exception:
            continue
            
    return products[:15]

def build_excel(products, filepath):
    print("[2/2] Engineering premium styled Excel dashboard...")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Amazon Data Analytics"
    
    # Gridlines visibility setup
    ws.views.sheetView[0].showGridLines = True
    
    # Premium Design Elements
    header_font = Font(name="Segoe UI", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", start_color="131921") # Amazon Dark Slate
    
    rating_fill_alt = PatternFill("solid", start_color="FFF9E6") # Soft Gold highlight for alternate rows
    rating_fill_reg = PatternFill("solid", start_color="FFFDF5") # Soft Gold highlight for regular rows
    
    alt_row_fill = PatternFill("solid", start_color="F7F9FA") # Soft Zebra row accent
    
    grid_border = Border(
        left=Side(style="thin", color="E0E0E0"), right=Side(style="thin", color="E0E0E0"),
        top=Side(style="thin", color="E0E0E0"), bottom=Side(style="thin", color="E0E0E0")
    )
    
    # Headers Setup
    headers = ["ID", "Product Name", "Current Price", "Star Rating", "Total Reviews"]
    ws.append(headers)
    
    for col_idx in range(1, 6):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = grid_border
    
    ws.row_dimensions[1].height = 28 # Generous padding for header

    # Data Presentation Loop
    for idx, p in enumerate(products, start=1):
        row_idx = idx + 1
        ws.append([idx, p["Name"], p["Price"], p["Rating"], p["Reviews"]])
        
        ws.row_dimensions[row_idx].height = 22 # Add cell breathing room
        is_alt = (row_idx % 2 == 0)
        
        for col_idx in range(1, 6):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = Font(name="Segoe UI", size=10)
            cell.border = grid_border
            
            # Apply Base Alternating Row Fills
            if is_alt:
                cell.fill = alt_row_fill
            
            # Highlight Rating Column visually with subtle gold tones
            if col_idx == 4 and "No Ratings" not in p["Rating"]:
                cell.fill = rating_fill_alt if is_alt else rating_fill_reg
                cell.font = Font(name="Segoe UI", size=10, bold=True, color="B88600")
            
            # Content Alignments
            if col_idx in [1, 4]: 
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in [3, 5]: 
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else: 
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Clean Structural Width Allocation
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 60
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 16
    
    wb.save(filepath)
    print(f"✓ Cleanly styled metric dashboard compiled to: {filepath}")

def main():
    results = scrape_amazon()
    if results:
        build_excel(results, OUTPUT_FILE)
        print("\n🚀 SUCCESS! The styled sheet is completely written in your Downloads folder!")
    else:
        print("\nAmazon connection throttled. Give it one quick retry rerun.")

if __name__ == "__main__":
    main()