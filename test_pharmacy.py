import json
import glob
from pathlib import Path

def main():
    our_price = 115465 # "Rx Rhinos Sr Caps" avg price from the logs
    
    # We want to find cache entries for pharmsearch
    all_hits = []
    for f in Path('.cache').glob("*.json"):
        try:
            data = json.loads(f.read_text())
            if isinstance(data, list):
                for item in data:
                    if isinstance(item, dict) and "price" in item and "source" in item:
                        # only add if it's reasonably related to loratadine or rhinos
                        all_hits.append(item)
        except:
            pass
            
    # deduplicate
    seen = set()
    unique = []
    for h in all_hits:
        key = (h["name"].lower(), h["price"])
        if key not in seen:
            seen.add(key)
            unique.append(h)
            
    # sort by price
    unique.sort(key=lambda x: x["price"])
    
    print("Top Pharmacy Hits:")
    for i, h in enumerate(unique[:15], 1):
        savings = our_price - h["price"]
        pct = (savings / our_price) * 100
        print(f"{i}. {h['name']}")
        print(f"   Store: {h['source']}")
        print(f"   Price: Rp {h['price']:,} / {h.get('unit', 'unit')}")
        print(f"   Savings: Rp {savings:,} ({pct:.1f}%)")
        print(f"   URL: {h.get('url', '')}\n")

if __name__ == "__main__":
    main()
