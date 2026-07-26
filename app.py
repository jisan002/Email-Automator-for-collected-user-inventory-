import streamlit as st
import pandas as pd
import requests
import smtplib
from email.mime.text import MIMEText
import time
import os

OLLAMA_URL = "http://localhost:11434"

st.set_page_config(page_title="Smart Recommendation Mailer", page_icon="📧", layout="wide")

st.title("📧 Smart Product Recommendation Mailer")
st.caption("Reads inventory Excel → finds nearby-price products per viewer → Gemma writes the email → sends it automatically.")

PRICE_RANGE_PCT = 20  # fixed "nearby price" band

# ---------- Ensure Dummy Data Exists ----------
def ensure_dummy_data():
    filename = "dummy_inventory.xlsx"
    if not os.path.exists(filename):
        data = {
            "Product": ["Sony WH-1000XM5", "Bose QuietComfort 45", "Apple AirPods Max", "JBL Live 660NC", "Anker Soundcore Q30", "Samsung Galaxy S24", "iPhone 15", "Google Pixel 8"],
            "Category": ["Headphones", "Headphones", "Headphones", "Headphones", "Headphones", "Phones", "Phones", "Phones"],
            "Description": ["Noise canceling wireless headphones", "Comfortable over-ear ANC headphones", "Premium aluminum over-ear headphones", "Wireless over-ear NC headphones", "Budget active noise canceling headphones", "Latest flagship Android smartphone", "Apple flagship smartphone with A16 chip", "Google AI-powered smartphone"],
            "Price_BDT": [38000, 35000, 65000, 15000, 9000, 95000, 110000, 85000],
            "Viewer_Email": ["test1@example.com", "test1@example.com", "test2@example.com", "test2@example.com", "test3@example.com", "test3@example.com", "test1@example.com", "test2@example.com"],
            "Viewer_Name": ["Rahim", "Rahim", "Karim", "Karim", "Nusrat", "Nusrat", "Rahim", "Karim"]
        }
        df_dummy = pd.DataFrame(data)
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df_dummy.to_excel(writer, sheet_name="Inventory", index=False)

ensure_dummy_data()

# ---------- Sidebar: Setup ----------
with st.sidebar:
    st.header("⚙️ Setup")
    st.subheader("Gemma (local via Ollama)")

    ollama_models = []
    ollama_up = False
    try:
        r = requests.get(f"{OLLAMA_URL}/api/tags", timeout=2)
        r.raise_for_status()
        ollama_up = True
        ollama_models = sorted(
            m["name"] for m in r.json().get("models", []) if "gemma" in m["name"].lower()
        )
    except Exception:
        ollama_up = False

    if ollama_up:
        st.success("Ollama is running ✅")
    else:
        st.error("Can't reach Ollama at localhost:11434. Run `ollama serve` or open the Ollama desktop app, then reload.")

    if ollama_models:
        model_name = st.selectbox(
            "Gemma model (pulled locally)",
            ollama_models,
            index=0,
            help="Detected from your local Ollama library.",
        )
    else:
        model_name = st.text_input(
            "Gemma model name",
            value="gemma2:2b",
            help="No local Gemma model detected yet. Run: ollama pull gemma2:2b in your terminal.",
        )

    st.subheader("Sender email (Gmail)")
    sender_email = st.text_input("Your Gmail address")
    sender_app_password = st.text_input(
        "Gmail App Password",
        type="password",
        help="Generate a 16-character App Password at myaccount.google.com/apppasswords (requires 2-Step Verification).",
    )

    st.divider()
    uploaded_file = st.file_uploader("Upload inventory Excel (.xlsx)", type=["xlsx"])
    st.caption("No file uploaded? The auto-generated dummy_inventory.xlsx will be used.")

# ---------- Load Data ----------
@st.cache_data
def load_default():
    return pd.read_excel("dummy_inventory.xlsx", sheet_name="Inventory")

if uploaded_file:
    df = pd.read_excel(uploaded_file, sheet_name="Inventory")
else:
    df = load_default()

required_cols = {"Product", "Category", "Description", "Price_BDT", "Viewer_Email", "Viewer_Name"}
missing = required_cols - set(df.columns)
if missing:
    st.error(f"Excel is missing required columns: {missing}")
    st.stop()

st.subheader("📦 Inventory")
st.dataframe(df, use_container_width=True, hide_index=True)

# ---------- Build Recommendations ----------
def find_recommendations(df, viewed_row, pct):
    same_category = df[(df["Category"] == viewed_row["Category"]) & (df["Product"] != viewed_row["Product"])]
    low = viewed_row["Price_BDT"] * (1 - pct / 100)
    high = viewed_row["Price_BDT"] * (1 + pct / 100)
    return same_category[(same_category["Price_BDT"] >= low) & (same_category["Price_BDT"] <= high)]

st.subheader("👀 Viewer Activity → Recommendations")

viewers = df["Viewer_Email"].unique()
viewer_plans = {}

for email in viewers:
    viewer_rows = df[df["Viewer_Email"] == email]
    plan = []
    for _, viewed_row in viewer_rows.iterrows():
        recs = find_recommendations(df, viewed_row, PRICE_RANGE_PCT)
        if not recs.empty:
            plan.append((viewed_row, recs))
    if plan:
        viewer_plans[email] = plan

for email, plan in viewer_plans.items():
    name = df[df["Viewer_Email"] == email]["Viewer_Name"].iloc[0]
    with st.expander(f"{name} ({email}) — {len(plan)} viewed item(s) with nearby recommendations"):
        for viewed_row, recs in plan:
            st.markdown(f"**Viewed:** {viewed_row['Product']} — {viewed_row['Price_BDT']:,} BDT")
            st.dataframe(recs[["Product", "Description", "Price_BDT"]], hide_index=True, use_container_width=True)

st.divider()

# ---------- Gemma Email Generation ----------
def build_prompt(name, viewed_row, recs):
    rec_lines = "\n".join(
        f"- {r['Product']} ({r['Price_BDT']:,} BDT): {r['Description']}"
        for _, r in recs.iterrows()
    )
    return f"""You are an email copywriter for a Bangladeshi electronics retailer.
Write a short, warm, persuasive recommendation email in English (max 150 words).

Customer name: {name}
They recently viewed: {viewed_row['Product']} ({viewed_row['Price_BDT']:,} BDT) - {viewed_row['Description']}

Recommend these similarly-priced alternatives from our stock:
{rec_lines}

Rules:
- Friendly, concise, no markdown, plain email text.
- First line must be exactly: Subject: <subject text>
- Then a blank line, then the email body.
- End with a short call to action.
"""

def generate_email(model_name, name, viewed_row, recs):
    prompt = build_prompt(name, viewed_row, recs)
    resp = requests.post(
        f"{OLLAMA_URL}/api/generate",
        json={"model": model_name, "prompt": prompt, "stream": False},
        timeout=120,
    )
    resp.raise_for_status()
    return resp.json()["response"].strip()

def split_subject_body(email_text):
    lines = email_text.splitlines()
    if lines and lines[0].lower().startswith("subject:"):
        subject = lines[0][len("subject:"):].strip()
        body = "\n".join(lines[1:]).strip()
        return subject, body
    return "A recommendation for you", email_text

# ---------- Real SMTP Sending ----------
def send_email(sender_email, sender_app_password, to_email, subject, body):
    msg = MIMEText(body)
    msg["Subject"] = subject
    msg["From"] = sender_email
    msg["To"] = to_email
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(sender_email, sender_app_password)
        server.sendmail(sender_email, [to_email], msg.as_string())

# ---------- Run ----------
st.subheader("✉️ Generate & Send Emails")

ready = ollama_up and bool(model_name) and bool(sender_email) and bool(sender_app_password)
if not ready:
    st.info("💡 Make sure Ollama is running with a Gemma model pulled, and fill in your Gmail sender credentials in the sidebar.")

if st.button("🚀 Generate with Gemma & send emails now", type="primary", disabled=not ready):
    results = []
    for email, plan in viewer_plans.items():
        name = df[df["Viewer_Email"] == email]["Viewer_Name"].iloc[0]
        st.markdown(f"### {name} — {email}")
        for viewed_row, recs in plan:
            try:
                with st.spinner(f"Gemma writing email about {viewed_row['Product']}..."):
                    raw_email = generate_email(model_name, name, viewed_row, recs)
                subject, body = split_subject_body(raw_email)
                st.text_area(
                    f"Sent — viewed item: {viewed_row['Product']}",
                    value=f"Subject: {subject}\n\n{body}",
                    height=200,
                    key=f"{email}_{viewed_row['Product']}",
                )
                with st.spinner(f"Sending to {email}..."):
                    send_email(sender_email, sender_app_password, email, subject, body)
                st.success(f"✅ Sent to {email}")
                results.append((email, viewed_row["Product"], "sent"))
            except Exception as e:
                st.error(f"❌ Failed for {email} / {viewed_row['Product']}: {e}")
                results.append((email, viewed_row["Product"], f"failed: {e}"))
            time.sleep(0.5)

    st.divider()
    st.subheader("📊 Run summary")
    st.dataframe(pd.DataFrame(results, columns=["Viewer", "Viewed Product", "Status"]), hide_index=True, use_container_width=True)

st.divider()
st.caption(
    "Gemma runs 100% locally via Ollama. Emails are sent via Gmail SMTP using an App Password."
)