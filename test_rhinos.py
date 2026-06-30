import sys
from drug_price_compare import drugdb_session, resolve_composition, find_substitutes

def main():
    session, token = drugdb_session()
    drug_name = "rhinos sr"
    print(f"Resolving composition for: {drug_name}")
    
    drugdb_info = resolve_composition(session, token, drug_name)
    if not drugdb_info:
        print("Could not resolve composition.")
        return
        
    composition = drugdb_info.get("composition", "")
    print(f"\n--- Ingredient / Composition ---")
    print(composition)
    print("--------------------------------\n")
    
    print("Finding substitutes...")
    subs = find_substitutes(session, token, composition)
    
    print(f"\nFound {len(subs)} substitutes total. Top 5 Alternatives:")
    for i, sub in enumerate(subs[:5], 1):
        print(f"{i}. {sub['name']} - Form: {sub['form']}, Mfg: {sub['manufacturer']}")

if __name__ == "__main__":
    main()
