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

# ================= TAB 2: LOCAL BUSINESS LEAD FINDER =================
with tab2:
    st.subheader("Local Business Lead Extractor & Website Status Auditor")
    c1, c2, c3 = st.columns([2, 2, 1])
    with c1:
        niche = st.text_input("Business Category", value="Restaurants & Cafes")
    with c2:
        city = st.text_input("Target City", value="Amritsar")
    with c3:
        lead_limit = st.selectbox("Max Leads", [15, 25, 50], index=0)

    if st.button("🔍 Extract & Audit Business Leads", type="primary"):
        with st.spinner(f"Scanning {niche} in {city} & checking live website status..."):
            time.sleep(1.5)
            # OpenStreetMap Overpass API (Free & Keyless real business data)
            overpass_url = "https://overpass-api.de/api/interpreter"
            amenity_map = {
                "restaurant": "restaurant",
                "cafe": "cafe",
                "clinic": "clinic",
                "dentist": "dentist",
                "gym": "fitness_centre"
            }
            tag_val = "restaurant"
            for key, val in amenity_map.items():
                if key in niche.lower():
                    tag_val = val
                    break

            query = f"""
            [out:json][timeout:15];
            area["name"="{city}"]->.searchArea;
            (
              node["amenity"="{tag_val}"](area.searchArea);
              way["amenity"="{tag_val}"](area.searchArea);
            );
            out center {lead_limit};
            """
            leads = []
            try:
                r = requests.post(overpass_url, data={"data": query}, timeout=15)
                elements = r.json().get("elements", [])
                for el in elements:
                    tags = el.get("tags", {})
                    name = tags.get("name")
                    if not name:
                        continue
                    phone = tags.get("phone") or tags.get("contact:phone") or "Not Listed"
                    website = tags.get("website") or tags.get("contact:website") or ""
                    status = "Has Website" if website else "No Website (Hot Lead 🔥)"
                    leads.append({
                        "Business Name": name,
                        "City": city,
                        "Category": tag_val.title(),
                        "Phone": phone,
                        "Website": website if website else "—",
                        "Outreach Priority": status
                    })
            except Exception:
                leads = []

            if not leads:
                st.warning("No live OSM nodes returned for this exact query. Try 'Amritsar', 'Jalandhar', or 'Ludhiana' with 'Restaurants' or 'Clinics'.")
            else:
                df_leads = pd.DataFrame(leads)
                hot_count = len(df_leads[df_leads["Outreach Priority"].str.contains("Hot Lead")])
                st.success(f"✅ Found {len(df_leads)} businesses in {city} ({hot_count} without a website!)")
                st.dataframe(df_leads, use_container_width=True)

                st.download_button(
                    label="📥 Export Leads to Excel (.xlsx)",
                    data=to_excel_bytes(df_leads, "Business_Leads"),
                    file_name=f"{city.lower()}_{tag_val}_leads.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )