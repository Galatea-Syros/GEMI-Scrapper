import os
import time
import requests
import dotenv
import pandas as pd
from urllib.parse import urljoin
from urllib.parse import urlparse

dotenv.load_dotenv()

API_KEY = os.getenv("GEMI_API_KEY")
BASE_URL = "https://opendata-api.businessportal.gr/api/opendata/v1/companies/"
HEADERS = {
    "api_key": f"{API_KEY}",  # if docs say Bearer, switch to Bearer
    "Accept": "application/json"
}

def fetch_company_data(company_path):
    # extract ID from URL or take directly
    company_id = urlparse(company_path).path.strip("/").split("/")[-1].strip()
    url = f"{BASE_URL}{company_id}"
    resp = requests.get(url,headers=HEADERS)
    if resp.status_code != 200:
        print("Error", resp.status_code, resp.text)
        return None
    return resp.json()


def extract_person_rows(company_json):
    """
    Given the JSON for one company, yield dicts for each person role in it.
    Each dict will map the columns you want.
    """
    company_name = company_json.get("coNameEl")
    # adapt field names to actual JSON structure
    persons = company_json.get("persons")
    if persons is None:
        persons = "No Persons Found"
    for p in persons:
        # p could have multiple roles, or a role field
        # Suppose p = {"personName": "...", "roles": ["Διευθυντής", "Μέτοχος"], ...other fields}
        person_name = p.get("personName") or p.get("businessName")
        roles = p.get("role")
        if roles and isinstance(roles, list):
            for role in roles:
                row = {
                    "Εταιρεία": company_name,
                    "Ονοματεπώνυμο": person_name,
                    "Ρόλος (για μέλη)": role
                }
                # add extra fields of the person
                for k, v in p.items():
                    if k not in ("personName", "name", "roles"):
                        row[k] = v
                yield row
        else:
            # single role or no roles list
            role = p.get("role") or None
            row = {
                "Εταιρεία": company_name,
                "Ονοματεπώνυμο": person_name,
                "Ρόλος (για μέλη)": role
            }
            for k, v in p.items():
                if k not in ("personName", "name", "role"):
                    row[k] = v
            yield row

def companies_to_excel(company_list, output_path="output.xlsx"):
    all_rows = []
    for idx, comp in enumerate(company_list):
        print(f"Fetching {idx+1}/{len(company_list)}: {comp}")
        data = fetch_company_data(comp)
        if data:
            for row in extract_person_rows(data):
                all_rows.append(row)
        time.sleep(10)  # wait to avoid overloading API
    df = pd.DataFrame(all_rows)
    df.to_excel(output_path, index=False)
    print(f"Saved to {output_path}")

if __name__ == "__main__":
    company_list = [
    "https: // publicity.businessportal.gr / company / 253001000",
    "https: // publicity.businessportal.gr / company / 132429901000",
    "https: // publicity.businessportal.gr / company / 2517401000",
    "https: // publicity.businessportal.gr / company / 160754801000",
    "https: // publicity.businessportal.gr / company / 4082101000",
    "https: // publicity.businessportal.gr / company / 3824801000",
    "https: // publicity.businessportal.gr / company / 6857301000",
    "https: // publicity.businessportal.gr / company / 128179601000",
    "https: // publicity.businessportal.gr / company / 162341201000",
    "https: // publicity.businessportal.gr / company / 223301000",
    "https: // publicity.businessportal.gr / company / 171553501000",
    "https: // publicity.businessportal.gr / company / 6145101000",
    "https: // publicity.businessportal.gr / company / 8827501000",
    "https: // publicity.businessportal.gr / company / 9190401000",
    "https: // publicity.businessportal.gr / company / 178852001000",
    "https: // publicity.businessportal.gr / company / 184171901000",
    "https: // publicity.businessportal.gr / company / 27146840000",
    "https: // publicity.businessportal.gr / company / 3367001000",
    "https: // publicity.businessportal.gr / company / 5955701000",
    "https: // publicity.businessportal.gr / company / 44986907000",
    "https: // publicity.businessportal.gr / company / 5378101000",
    "https: // publicity.businessportal.gr / company / 6922901000",
    "https: // publicity.businessportal.gr / company / 184979901000",
    "https: // publicity.businessportal.gr / company / 176302605000",
    "https: // publicity.businessportal.gr / company / 121548307000",
    "https: // publicity.businessportal.gr / company / 2741501000",
    "https: // publicity.businessportal.gr / company / 7462701000",
    "https: // publicity.businessportal.gr / company / 178155801000"
    ]
companies_to_excel(company_list, "companies_persons.xlsx")
