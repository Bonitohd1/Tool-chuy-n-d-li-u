import pdfplumber
import os

pdf_path = r"c:\Users\KCCShopVn\Desktop\Bách\Desktop\Tháng 4\2550.PDF"

def analyze_layout(path):
    with pdfplumber.open(path) as pdf:
        page = pdf.pages[0]
        # Get all words with their coordinates
        words = page.extract_words()
        print(f"Total words: {len(words)}")
        
        # Sort words by top then left
        words.sort(key=lambda x: (x['top'], x['x0']))
        
        # Sample first 20 words to see patterns
        print("\nSample Word Layout (Text, Top, Left, Right):")
        for word in words[:30]:
            print(f"{word['text']:<20} | Top: {word['top']:>6.1f} | Left: {word['x0']:>6.1f}")

        # Check total page height and width
        print(f"\nPage Size: {page.width} x {page.height}")

if __name__ == "__main__":
    analyze_layout(pdf_path)
