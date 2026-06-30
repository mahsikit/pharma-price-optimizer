import sys
from drug_price_compare import drugdb_session, resolve_composition, load_drugs, clean_name

def main():
    session, token = drugdb_session()
    drugs = load_drugs("medicine.xlsx", 10)
    
    for d in drugs:
        name = d["name"]
        drugdb_info = resolve_composition(session, token, name)
        if not drugdb_info:
            print(f"{name} -> NOT FOUND")
            continue
            
        # We need to get the exact row to see PRODUCT_PACKAGE
        # resolve_composition returns drugdb_name but not package
        # Let's do a direct search
        from drug_price_compare import _drugdb_post
        q = clean_name(name)
        data = _drugdb_post(session, token, {"product_name": q})
        rows = data.get("data", [])
        active = [r for r in rows if r.get("CLASS_ID") == "01" and r.get("STATUS") == "Berlaku"]
        if active:
            pkg = active[0].get("PRODUCT_PACKAGE", "")
            print(f"{name} -> {pkg}")
            
if __name__ == "__main__":
    main()
