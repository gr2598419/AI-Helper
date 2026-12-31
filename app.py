import streamlit as st
import pandas as pd
from urllib.parse import quote_plus
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

st.set_page_config(
    page_title="Free RE Skip Trace + Comps + ARV",
    page_icon="🏠",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Better contrast CSS
st.markdown("""
<style>
    .stApp {
        background-color: #0f172a;
        color: #f1f5f9;
    }
    h1, h2, h3, h4 {
        color: #38bdf8 !important;
    }
    .stTextInput > div > div > input {
        background-color: #1e293b;
        color: #f8fafc;
        border: 1px solid #334155;
    }
    .stNumberInput > div > div > input {
        background-color: #1e293b;
        color: #f8fafc;
    }
    .stButton > button {
        background-color: #0ea5e9;
        color: white;
        border-radius: 8px;
        font-weight: 600;
        border: none;
    }
    .stButton > button:hover {
        background-color: #0284c7;
        color: white;
    }
    .stSuccess {
        background-color: #064e3b;
        color: #6ee7b7;
    }
    .stInfo {
        background-color: #1e3a5f;
        color: #93c5fd;
    }
    .stWarning {
        background-color: #713f12;
        color: #fcd34d;
    }
    .result-card {
        background-color: #1e293b;
        padding: 16px;
        border-radius: 10px;
        border-left: 5px solid #0ea5e9;
        margin-bottom: 12px;
    }
    a {
        color: #38bdf8 !important;
        text-decoration: none;
        font-weight: 500;
    }
    a:hover {
        color: #7dd3fc !important;
        text-decoration: underline;
    }
</style>
""", unsafe_allow_html=True)

st.title("🏠 Free US Property Skip-Trace + Comps + ARV")
st.caption("Free tool • Public sources only • Results shown inside the app")

ASSESSOR_LINKS = {
    "CA": {
        "Riverside": "https://www.rivcoview.com/",
        "Los Angeles": "https://portal.assessor.lacounty.gov/",
        "San Bernardino": "https://www.sbcounty.gov/assessor/",
        "Orange": "https://www.ocgov.com/gov/assessor/",
        "San Diego": "https://arcc.sdcounty.ca.gov/",
        "Sacramento": "https://assessor.saccounty.gov/",
        "default": "https://www.google.com/search?q={city}+{state}+county+assessor+property+search"
    },
    "TX": {
        "Harris": "https://www.hcad.org/",
        "Dallas": "https://www.dallascad.org/",
        "Tarrant": "https://www.tad.org/",
        "Travis": "https://www.traviscad.org/",
        "Bexar": "https://www.bcad.org/",
        "default": "https://www.google.com/search?q={city}+{state}+appraisal+district"
    },
    "FL": {
        "Miami-Dade": "https://www.miamidade.gov/pa/",
        "Broward": "https://www.bcpa.net/",
        "Palm Beach": "https://www.pbcgov.org/papa/",
        "Orange": "https://www.ocpafl.org/",
        "Hillsborough": "https://www.hcpafl.org/",
        "default": "https://www.google.com/search?q={city}+{state}+property+appraiser"
    },
    "NY": {
        "New York": "https://a836-pts-access.nyc.gov/care/search/commonsearch.aspx?mode=address",
        "default": "https://www.google.com/search?q={city}+{state}+tax+assessor"
    },
    "default": "https://www.google.com/search?q={city}+{state}+county+assessor+OR+appraisal+OR+property+search"
}

def get_assessor_link(city, state):
    state = state.upper()
    city_lower = city.lower()
    if state in ASSESSOR_LINKS:
        state_dict = ASSESSOR_LINKS[state]
        for key, url in state_dict.items():
            if key.lower() in city_lower or city_lower in key.lower():
                return url
        if "default" in state_dict:
            return state_dict["default"].format(city=quote_plus(city), state=state)
    return ASSESSOR_LINKS["default"].format(city=quote_plus(city), state=state)

def make_skip_trace_links(owner, city="", state=""):
    query = f"{owner} {city} {state}".strip()
    encoded = quote_plus(query)
    return {
        "TruePeopleSearch": f"https://www.truepeoplesearch.com/results?name={encoded}",
        "FastPeopleSearch": f"https://www.fastpeoplesearch.com/name/{encoded.replace(' ', '-')}",
        "ThatsThem": f"https://thatsthem.com/name/{encoded}",
        "Whitepages": f"https://www.whitepages.com/name/{encoded}",
        "Google Search": f"https://www.google.com/search?q={encoded}+phone+OR+email",
        "Facebook": f"https://www.facebook.com/search/top?q={encoded}",
    }

def make_comps_links(city, state, zip_code=""):
    return {
        "Redfin Sold (3 months)": f"https://www.redfin.com/city/{quote_plus(city)}/{state}/filter/include=sold-3mo,property-type=house",
        "Zillow Recently Sold": f"https://www.zillow.com/{quote_plus(city.lower().replace(' ', '-'))}-{state.lower()}/sold/",
        "Realtor.com Sold": f"https://www.realtor.com/realestateandhomes-search/{quote_plus(city)}_{state}/show-recently-sold",
    }

def create_excel_with_hyperlinks(df):
    wb = Workbook()
    ws = wb.active
    ws.title = "Skip Trace Results"
    header_fill = PatternFill(start_color="0ea5e9", end_color="0ea5e9", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    
    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
    
    for row_idx, row in enumerate(df.itertuples(index=False), 2):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if isinstance(value, str) and value.startswith("http"):
                cell.hyperlink = value
                cell.font = Font(color="0284c7", underline="single")
                cell.value = "Open Link"
    
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column].width = min(max_length + 2, 40)
    
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer

tab1, tab2, tab3 = st.tabs(["🔍 Single Property", "📂 Bulk CSV", "📈 ARV Calculator"])

# ==================== TAB 1 ====================
with tab1:
    st.subheader("Single Property Lookup")
    
    col1, col2 = st.columns(2)
    with col1:
        address = st.text_input("Street Address", placeholder="20344 Stanford Ave")
        city = st.text_input("City", placeholder="Riverside")
        state = st.text_input("State (2-letter)", placeholder="CA", max_chars=2).upper()
        zip_code = st.text_input("ZIP (optional)", placeholder="92507")
    with col2:
        owner = st.text_input("Owner Name (from Assessor)", placeholder="John Smith or ABC LLC")
        st.info("First look up the property on the county assessor to get the exact owner name.")

    if st.button("Generate Results", type="primary", use_container_width=True):
        if not city or not state:
            st.error("City and State are required.")
        else:
            st.success("Results generated successfully")
            
            # Assessor Card
            st.markdown("### 📋 County Assessor")
            assessor_url = get_assessor_link(city, state)
            st.markdown(f"""
            <div class="result-card">
                <strong>Assessor / Property Search</strong><br>
                <a href="{assessor_url}" target="_blank">→ Open Assessor Portal</a>
            </div>
            """, unsafe_allow_html=True)

            # Skip Trace Cards
            if owner:
                st.markdown("### 🔍 Skip Trace Results")
                links = make_skip_trace_links(owner, city, state)
                
                cols = st.columns(2)
                for idx, (name, url) in enumerate(links.items()):
                    with cols[idx % 2]:
                        st.markdown(f"""
                        <div class="result-card">
                            <strong>{name}</strong><br>
                            <a href="{url}" target="_blank">→ Open Search</a>
                        </div>
                        """, unsafe_allow_html=True)
            else:
                st.warning("Enter the Owner Name to generate skip trace links.")

            # Comps Cards
            st.markdown("### 📊 Sold Comps")
            comps = make_comps_links(city, state, zip_code)
            for name, url in comps.items():
                st.markdown(f"""
                <div class="result-card">
                    <strong>{name}</strong><br>
                    <a href="{url}" target="_blank">→ Open Sold Listings</a>
                </div>
                """, unsafe_allow_html=True)

# ==================== TAB 2 ====================
with tab2:
    st.subheader("Bulk Mode – Upload CSV")
    st.markdown("Required columns: `address`, `city`, `state`  \nOptional column: `owner`")
    
    uploaded_file = st.file_uploader("Upload your CSV file", type=["csv"])
    
    if uploaded_file:
        try:
            df = pd.read_csv(uploaded_file)
            st.write("File Preview:")
            st.dataframe(df.head(8), use_container_width=True)
            
            if st.button("Process Bulk List", type="primary", use_container_width=True):
                results = []
                for _, row in df.iterrows():
                    owner = str(row.get("owner", "")).strip()
                    city = str(row.get("city", "")).strip()
                    state = str(row.get("state", "")).strip().upper()
                    address = str(row.get("address", "")).strip()
                    
                    item = {
                        "Address": address,
                        "City": city,
                        "State": state,
                        "Owner": owner,
                        "Assessor": get_assessor_link(city, state)
                    }
                    if owner:
                        links = make_skip_trace_links(owner, city, state)
                        item["TruePeopleSearch"] = links["TruePeopleSearch"]
                        item["FastPeopleSearch"] = links["FastPeopleSearch"]
                        item["Google"] = links["Google Search"]
                        item["Whitepages"] = links["Whitepages"]
                    results.append(item)
                
                result_df = pd.DataFrame(results)
                st.success(f"Processed {len(result_df)} properties")
                st.dataframe(result_df, use_container_width=True)
                
                excel_buffer = create_excel_with_hyperlinks(result_df)
                st.download_button(
                    label="📥 Download Excel (clickable links)",
                    data=excel_buffer,
                    file_name="skip_trace_results.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
        except Exception as e:
            st.error(f"Error processing file: {e}")

# ==================== TAB 3 ====================
with tab3:
    st.subheader("📈 Conservative ARV Calculator")
    st.caption("Uses your comps + 97% safety factor (good for hard money deals)")
    
    st.markdown("#### Subject Property")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        subj_sqft = st.number_input("Subject Sq Ft", min_value=100, value=1500, step=50)
    with c2:
        subj_beds = st.number_input("Beds", min_value=1, value=3)
    with c3:
        subj_baths = st.number_input("Baths", min_value=1.0, value=2.0, step=0.5)
    with c4:
        safety = st.slider("Safety Factor %", 90, 100, 97) / 100
    
    st.markdown("#### Enter 3–5 Sold Comps")
    comps_data = []
    for i in range(1, 6):
        with st.expander(f"Comp #{i}", expanded=(i <= 3)):
            col_a, col_b, col_c = st.columns(3)
            with col_a:
                price = st.number_input(f"Sold Price #{i}", min_value=0, value=0, step=1000, key=f"p{i}")
            with col_b:
                sqft = st.number_input(f"Sq Ft #{i}", min_value=0, value=0, step=50, key=f"s{i}")
            with col_c:
                notes = st.text_input(f"Notes #{i}", placeholder="Renovated, same area", key=f"n{i}")
            if price > 0 and sqft > 0:
                comps_data.append({"price": price, "sqft": sqft, "notes": notes})
    
    if st.button("Calculate Conservative ARV", type="primary", use_container_width=True):
        if len(comps_data) < 3:
            st.warning("Please enter at least 3 comps.")
        else:
            pps = [c["price"] / c["sqft"] for c in comps_data]
            avg_pps = sum(pps) / len(pps)
            raw_arv = avg_pps * subj_sqft
            conservative_arv = raw_arv * safety
            
            st.success("ARV Calculated Successfully")
            
            m1, m2, m3 = st.columns(3)
            m1.metric("Average $/SqFt", f"${avg_pps:,.0f}")
            m2.metric("Raw ARV", f"${raw_arv:,.0f}")
            m3.metric(f"Conservative ARV ({int(safety*100)}%)", f"${conservative_arv:,.0f}")
            
            st.markdown("#### Comp Summary")
            summary_df = pd.DataFrame(comps_data)
            summary_df["$/SqFt"] = (summary_df["price"] / summary_df["sqft"]).round(0)
            st.dataframe(summary_df, use_container_width=True)

st.markdown("---")
st.caption("Free tool using only public sources • No data is stored • Always follow TCPA rules when contacting owners")
