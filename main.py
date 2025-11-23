import requests
from bs4 import BeautifulSoup
import pandas as pd

# Target URL
url = "http://books.toscrape.com/"

print("Fetching page...")
response = requests.get(url)
response.raise_for_status()  # Raise an exception for bad status codes

print("Parsing HTML...")
soup = BeautifulSoup(response.content, 'html.parser')

# Find all book articles on the first page
print("Finding book articles...")
book_articles = soup.find_all('article', class_='product_pod')

books_data = []

print(f"\nFound {len(book_articles)} books. Extracting data...\n")

for article in book_articles:
    # Extract book title from h3 a tag title attribute
    title_tag = article.find('h3').find('a')
    title = title_tag.get('title', 'N/A')
    
    # Extract price from .price_color
    price_tag = article.find('p', class_='price_color')
    price = price_tag.text.strip() if price_tag else 'N/A'
    
    # Extract rating from .star-rating class
    rating_tag = article.find('p', class_='star-rating')
    rating = 'N/A'
    if rating_tag:
        # Get the class names and find the rating (e.g., 'Three', 'Four', 'Five')
        classes = rating_tag.get('class', [])
        for class_name in classes:
            if class_name in ['One', 'Two', 'Three', 'Four', 'Five']:
                rating = class_name
                break
    
    # Store in dictionary
    book_dict = {
        'Title': title,
        'Price': price,
        'Rating': rating
    }
    books_data.append(book_dict)
    
    # Print progress
    print(f"Found: {title} - {price}")

print(f"\nTotal books extracted: {len(books_data)}")
print("\nSaving to books.xlsx...")

# Create DataFrame and save to Excel
df = pd.DataFrame(books_data)
df.to_excel('books.xlsx', index=False)

print("Data saved successfully to books.xlsx!")

