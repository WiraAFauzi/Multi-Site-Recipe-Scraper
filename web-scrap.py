import tkinter as tk
from tkinter import messagebox, ttk
import pandas as pd
import json
import os
from recipe_scrapers import scrape_me
from playwright.sync_api import sync_playwright

# GUI setup
root = tk.Tk()
root.title("Recipe Scraper")
root.configure(bg="#2e2e2e")

tk.Label(root, text="Enter recipe name:", fg="white", bg="#2e2e2e").pack(pady=5)
entry = tk.Entry(root, width=40)
entry.pack(pady=5)

tk.Label(root, text="Number of recipes:", fg="white", bg="#2e2e2e").pack(pady=5)
recipe_count = ttk.Combobox(root, values=["5", "10", "20"])
recipe_count.current(0)
recipe_count.pack(pady=5)

status_label = tk.Label(root, text="", fg="lightgreen", bg="#2e2e2e")
status_label.pack(pady=5)

def scrape_recipes(search_term, count, status_label):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font
    import requests
    from io import BytesIO
    from PIL import Image as PILImage

    recipes = []
    with open("search_history.txt", "a") as f:
        f.write(search_term + "\n")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context()
        page = context.new_page()

        sources = {
            "AllRecipes": f"https://www.allrecipes.com/search?q={search_term.replace(' ', '+')}",
            "BBC Good Food": f"https://www.bbcgoodfood.com/search?q={search_term.replace(' ', '+')}",
            "Epicurious": f"https://www.epicurious.com/search/{search_term.replace(' ', '%20')}"
        }

        urls = []
        for site, url in sources.items():
            status_label.config(text=f"Searching {site}...")
            root.update()
            page.goto(url)
            page.wait_for_timeout(4000)
            page.mouse.wheel(0, 2000)
            page.wait_for_timeout(1000)

            if "allrecipes" in url:
                links = page.query_selector_all("a[href*='/recipe/']")
            elif "bbcgoodfood" in url:
                links = page.query_selector_all("a[href*='/recipes/']")
            elif "epicurious" in url:
                links = page.query_selector_all("a[href*='/recipes/']")

            for link in links:
                href = link.get_attribute("href")
                if href and href not in urls:
                    urls.append(href)

        for i, url in enumerate(urls[:count]):
            status_label.config(text=f"Scraping recipe {i+1} of {count}...")
            root.update()
            try:
                scraper = scrape_me(url)
                page.goto(url)
                page.wait_for_timeout(3000)

                title = scraper.title()
                total_time = scraper.total_time()
                yields = scraper.yields()
                ingredients = "\n".join(scraper.ingredients())
                instructions = scraper.instructions()

                image = page.query_selector("img")
                thumbnail = image.get_attribute("src") if image else ""

                rating = page.query_selector("span.review-star-text")
                rating_text = rating.inner_text() if rating else ""

                reviews = page.query_selector("span#reviews-count")
                review_count = reviews.inner_text() if reviews else ""

                recipes.append({
                    "Title": title,
                    "Total Time": total_time,
                    "Yields": yields,
                    "Ingredients": ingredients,
                    "Instructions": instructions,
                    "Rating": rating_text,
                    "Reviews": review_count,
                    "Thumbnail": thumbnail,
                    "URL": url
                })
            except Exception as e:
                print(f"Error scraping {url}: {e}")
                continue

        browser.close()

    if recipes:
        df = pd.DataFrame(recipes)
        df.to_csv("recipes.csv", index=False)
        with open("recipes.json", "w") as f:
            json.dump(recipes, f, indent=2)

        wb = Workbook()
        ws = wb.active
        headers = ["Title", "Total Time", "Yields", "Ingredients", "Instructions", "Rating", "Reviews", "Thumbnail", "URL"]
        ws.append(headers)

        for r in recipes:
            row = [
                r["Title"], r["Total Time"], r["Yields"], r["Ingredients"], r["Instructions"],
                r["Rating"], r["Reviews"], "", r["URL"]
            ]
            ws.append(row)
            link_cell = ws.cell(row=ws.max_row, column=9)
            link_cell.font = Font(color="0000FF", underline="single")

            if r["Thumbnail"]:
                try:
                    img_data = requests.get(r["Thumbnail"]).content
                    pil_img = PILImage.open(BytesIO(img_data))
                    pil_img.thumbnail((100, 100))
                    img_path = f"thumb_{ws.max_row}.png"
                    pil_img.save(img_path)
                    xl_img = XLImage(img_path)
                    ws.add_image(xl_img, f"H{ws.max_row}")
                except Exception as e:
                    print(f"Image error: {e}")

        wb.save("recipes.xlsx")
        return len(recipes)
    else:
        return 0

def run_scraper():
    term = entry.get().strip()
    count = int(recipe_count.get())
    if not term:
        messagebox.showwarning("Input Error", "Please enter a recipe name.")
        return
    status_label.config(text="Starting scrape...")
    root.update()
    result = scrape_recipes(term, count, status_label)
    if result > 0:
        status_label.config(text="Scraping complete!")
        messagebox.showinfo("Success", f"Scraped {result} recipes. Saved to CSV, Excel, and JSON.")
    else:
        status_label.config(text="No recipes found.")
        messagebox.showwarning("No Results", "No recipes found or scraped.")

tk.Button(root, text="Scrape Recipes", command=run_scraper).pack(pady=10)
root.mainloop()