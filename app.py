import io
import time
import requests
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup
from urllib.parse import urljoin

# ================= PAGE CONFIG =================
st.set_page_config(
    page_title="AutoScrape Pro | Web Scraper & Lead Generator",
    page_icon="⚡",
    layout="wide"
)

st.title("⚡ AutoScrape Pro — Automated Price & Lead Extractor")
st.caption("Built by Vivek Kumar • Extract clean Excel/CSV reports in seconds")

tab1, tab2 = st.tabs([
    "🛒 E-Commerce Price & Stock Tracker",
    "📍 Local Business Lead & Website Audit Finder"
])

# ================= HELPER: EXCEL EXPORT =================
def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Extracted_Data") -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
    return output.getvalue()

# ================= TAB 1: E-COMMERCE SCRAPER =================
with tab1:
    st.subheader("Live E-Commerce Product & Competitor Price Scraper")
    col1, col2 = st.columns([3, 1])
    with col1:
        target_url = st.text_input(
            "Target Catalog URL",
            value="https://books.toscrape.com/catalogue/page-1.html"
        )
    with col2:
        max_pages = st.number_input("Pages to Scrape", min_value=1, max_value=5, value=2)

    if st.button("🚀 Start Price Extraction", type="primary"):
        all_products = []
        progress = st.progress(0)
        status_text = st.empty()

        headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
        current_url = target_url

        for page in range(1, max_pages + 1):
            status_text.text(f"Scraping page {page} of {max_pages}...")
            try:
                resp = requests.get(current_url, headers=headers, timeout=10)
                resp.raise_for_status()
            except Exception as e:
                st.error(f"Error fetching page {page}: {e}")
                break

            soup = BeautifulSoup(resp.text, "html.parser")
            items = soup.select("article.product_pod")

            for item in items:
                title = item.h3.a["title"].strip()
                price_raw = item.select_one("p.price_color").get_text(strip=True)
                price_clean = "".join(ch for ch in price_raw if ch.isdigit() or ch == ".")
                stock = item.select_one("p.instock.availability").get_text(strip=True)
                rating_classes = item.select_one("p.star-rating")["class"]
                rating = [c for c in rating_classes if c != "star-rating"][0]
                link = urljoin(current_url, item.h3.a["href"])

                all_products.append({
                    "Product Name": title,
                    "Price (£)": float(price_clean) if price_clean else 0.0,
                    "Availability": stock,
                    "Rating": f"{rating} Stars",
                    "Product URL": link
                })

            progress.progress(int((page / max_pages) * 100))
            next_btn = soup.select_one("li.next a")
            if next_btn:
                current_url = urljoin(current_url, next_btn["href"])
                time.sleep(0.3)
            else:
                break

        if all_products:
            df_products = pd.DataFrame(all_products)
            status_text.success(f"✅ Extracted {len(df_products)} products in seconds!")

            m1, m2, m3 = st.columns(3)
            m1.metric("Total Products", len(df_products))
            m2.metric("Average Price", f"£{df_products['Price (£)'].mean():.2f}")
            m3.metric("In Stock Items", len(df_products[df_products["Availability"].str.contains("In stock", case=False)]))

            st.dataframe(df_products, use_container_width=True)

            d1, d2 = st.columns(2)
            with d1:
                st.download_button(
                    label="📥 Download Clean Excel (.xlsx)",
                    data=to_excel_bytes(df_products, "Product_Prices"),
                    file_name="competitor_prices_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            with d2:
                st.download_button(
                    label="📄 Download CSV (.csv)",
                    data=df_products.to_csv(index=False).encode("utf-8"),
                    file_name="competitor_prices_report.csv",
                    mime="text/csv"
                )

# ================= TAB 2: DYNAMIC LIVE BUSINESS LEAD FINDER =================
REGION_TO_HUB = {
    # Indian States
    "bihar": "Patna",
    "rajasthan": "Jaipur",
    "rajsthan": "Jaipur",
    "punjab": "Ludhiana",
    "haryana": "Gurugram",
    "uttar pradesh": "Lucknow",
    "up": "Lucknow",
    "maharashtra": "Mumbai",
    "gujarat": "Ahmedabad",
    "west bengal": "Kolkata",
    "karnataka": "Bengaluru",
    "tamil nadu": "Chennai",
    "telangana": "Hyderabad",
    "kerala": "Kochi",
    "madhya pradesh": "Indore",
    "mp": "Indore",
    "jharkhand": "Ranchi",
    "odisha": "Bhubaneswar",
    "assam": "Guwahati",
    "himachal pradesh": "Shimla",
    "uttarakhand": "Dehradun",
    # Countries
    "india": "New Delhi",
    "russia": "Moscow",
    "usa": "New York",
    "united states": "New York",
    "uk": "London",
    "united kingdom": "London",
    "canada": "Toronto",
    "australia": "Sydney",
    "germany": "Berlin",
    "france": "Paris",
    "japan": "Tokyo",
    "uae": "Dubai",
    "china": "Shanghai",
    "brazil": "Sao Paulo",
}

def geocode_location(place_name: str):
    """Cloud-safe dual geocoder mapping states/countries to major commercial hubs."""
    clean_query = REGION_TO_HUB.get(place_name.strip().lower(), place_name.strip())

    # 1. Open-Meteo Geocoding API
    try:
        r = requests.get(
            "https://geocoding-api.open-meteo.com/v1/search",
            params={"name": clean_query, "count": 1, "language": "en", "format": "json"},
            timeout=10
        )
        if r.status_code == 200 and r.json().get("results"):
            hit = r.json()["results"][0]
            label = f"{hit['name']}, {hit.get('country', '')}".strip(", ")
            return float(hit["latitude"]), float(hit["longitude"]), label
    except Exception:
        pass

    # 2. Fallback: Komoot Photon Geocoder
    try:
        r = requests.get(
            "https://photon.komoot.io/api/",
            params={"q": clean_query, "limit": 1},
            headers={"User-Agent": "AutoScrapePro/2.2"},
            timeout=10
        )
        if r.status_code == 200 and r.json().get("features"):
            feat = r.json()["features"][0]
            lon, lat = feat["geometry"]["coordinates"]
            props = feat.get("properties", {})
            label = props.get("name") or clean_query.title()
            return float(lat), float(lon), label
    except Exception:
        pass

    return None, None, clean_query

def fetch_overpass_leads(lat: float, lon: float, tag_key: str, tag_val: str, limit: int):
    """Query multiple Overpass mirrors within 15km for live businesses."""
    query = f"""
    [out:json][timeout:18];
    (
      node["{tag_key}"="{tag_val}"](around:15000,{lat},{lon});
      way["{tag_key}"="{tag_val}"](around:15000,{lat},{lon});
    );
    out center {limit * 2};
    """
    mirrors = [
        "https://overpass-api.de/api/interpreter",
        "https://overpass.kumi.systems/api/interpreter",
        "https://maps.mail.ru/osm/tools/overpass/api/interpreter"
    ]
    for url in mirrors:
        try:
            r = requests.post(
                url,
                data={"data": query},
                headers={"User-Agent": "AutoScrapePro/2.2"},
                timeout=18
            )
            if r.status_code == 200:
                elements = r.json().get("elements", [])
                if elements:
                    return elements
        except Exception:
            continue
    return []

with tab2:
    st.subheader("Live Local Business Lead Extractor & Website Status Auditor")
    c1, c2, c3 = st.columns([2, 2, 1])
    with c1:
        niche = st.selectbox(
            "Business Category",
            ["Restaurants", "Cafes & Bakeries", "Clinics & Hospitals", "Dentists", "Pharmacies", "Hotels", "Gyms & Fitness", "Banks"]
        )
    with c2:
        city = st.text_input("Target City / State / Country", value="Amritsar")
    with c3:
        lead_limit = st.selectbox("Max Leads", [15, 25, 50], index=0)

    if st.button("🔍 Extract & Audit Live Business Leads", type="primary"):
        category_tags = {
            "Restaurants": ("amenity", "restaurant"),
            "Cafes & Bakeries": ("amenity", "cafe"),
            "Clinics & Hospitals": ("amenity", "clinic"),
            "Dentists": ("amenity", "dentist"),
            "Pharmacies": ("amenity", "pharmacy"),
            "Hotels": ("tourism", "hotel"),
            "Gyms & Fitness": ("leisure", "fitness_centre"),
            "Banks": ("amenity", "bank"),
        }
        tag_key, tag_val = category_tags[niche]

        with st.spinner(f"Locating {city} & scanning live {niche.lower()}..."):
            lat, lon, resolved_name = geocode_location(city)

            if lat is None:
                st.error(f"Could not locate '{city}'. Try a valid city name like 'Patna', 'Jaipur', 'Amritsar', or 'Delhi'.")
            else:
                elements = fetch_overpass_leads(lat, lon, tag_key, tag_val, lead_limit)
                leads = []
                seen_names = set()

                for el in elements:
                    tags = el.get("tags", {})
                    name = tags.get("name")
                    if not name or name.lower() in seen_names:
                        continue
                    seen_names.add(name.lower())

                    street = tags.get("addr:street") or tags.get("addr:suburb") or tags.get("addr:district") or ""
                    phone = tags.get("phone") or tags.get("contact:phone") or tags.get("mobile") or "Not Listed"
                    website = tags.get("website") or tags.get("contact:website") or tags.get("url") or ""
                    status = "Has Website" if website else "No Website (Hot Lead 🔥)"

                    leads.append({
                        "Business Name": f"{name} ({street})" if street else name,
                        "Location": resolved_name,
                        "Category": niche,
                        "Phone": phone,
                        "Website": website if website else "—",
                        "Outreach Priority": status
                    })
                    if len(leads) >= lead_limit:
                        break

                if leads:
                    df_leads = pd.DataFrame(leads)
                    hot_count = len(df_leads[df_leads["Outreach Priority"].str.contains("Hot Lead")])
                    st.success(f"✅ Live-extracted {len(df_leads)} {niche.lower()} in {resolved_name} ({hot_count} without a website!)")
                    st.dataframe(df_leads, use_container_width=True)

                    st.download_button(
                        label="📥 Export Leads to Excel (.xlsx)",
                        data=to_excel_bytes(df_leads, "Business_Leads"),
                        file_name=f"{resolved_name.split(',')[0].lower().replace(' ', '_')}_{tag_val}_leads.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                else:
                    st.warning(f"No live {niche.lower()} returned right now for '{resolved_name}'. Try a nearby major city.")
