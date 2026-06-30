import sys
import bs4
from drug_price_compare import drugdb_session, _drugdb_post, DRUGDB_DETAIL_URL

def main():
    session, token = drugdb_session()
    
    query = "rhinos sr"
    data = _drugdb_post(session, token, {"product_name": query})
    rows = data.get("data", [])
    drug_active = [r for r in rows if r.get("CLASS_ID") == "01" and r.get("STATUS") == "Berlaku"]
    
    if not drug_active:
        print("Not found")
        return
        
    for row in drug_active:
        name = row.get('PRODUCT_NAME')
        if name == "RHINOS SR":
            product_id = row.get("PRODUCT_ID", "")
            app_id = row.get("APPLICATION_ID", "05")
            
            url = DRUGDB_DETAIL_URL.format(product_id=product_id, app_id=app_id)
            resp = session.get(url, headers={"X-CSRF-TOKEN": token, "X-Requested-With": "XMLHttpRequest"})
            
            print("--- HTML DUMP ---")
            soup = bs4.BeautifulSoup(resp.text, "html.parser")
            for div in soup.find_all("div", class_="product_ingredients"):
                print(div.prettify())
            
if __name__ == "__main__":
    main()
