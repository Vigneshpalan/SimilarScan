import streamlit as st
import pandas as pd
from rapidfuzz import fuzz
import io

st.set_page_config(page_title="SimilarScan", page_icon="🔍", layout="centered")

st.markdown("""
<style>
.block-container { padding-top: 2rem; }
h1 { color: #ff6b35; }
</style>
""", unsafe_allow_html=True)

st.title("🔍 SimilarScan")
st.caption("Find fuzzy duplicate rows in your Excel file")

def normalize(s):
    s = str(s).lower().strip()
    for a, b in [("rd","road"),("st","street"),("blr","bangalore"),
                 ("bengaluru","bangalore"),("banglore","bangalore"),("."," "),(",", " ")]:
        s = s.replace(a, b)
    return " ".join(s.split())

def similarity(a, b):
    return fuzz.token_set_ratio(normalize(a), normalize(b))

class UnionFind:
    def __init__(self, n): self.p = list(range(n))
    def find(self, x):
        while self.p[x] != x:
            self.p[x] = self.p[self.p[x]]; x = self.p[x]
        return x
    def union(self, x, y): self.p[self.find(x)] = self.find(y)

def detect_groups(values, threshold):
    n = len(values)
    uf = UnionFind(n)
    for i in range(n):
        for j in range(i+1, n):
            if similarity(values[i], values[j]) >= threshold:
                uf.union(i, j)
    clusters = {}
    for i in range(n):
        clusters.setdefault(uf.find(i), []).append(i)
    return [g for g in clusters.values() if len(g) > 1]

uploaded = st.file_uploader("Upload Excel or CSV", type=["xlsx","xls","csv"])

if not uploaded:
    st.info("👆 Upload a file to get started")
    st.stop()

df = pd.read_csv(uploaded) if uploaded.name.endswith(".csv") else pd.read_excel(uploaded)
st.success(f"Loaded **{len(df)} rows** · {len(df.columns)} columns")

col, threshold = st.columns([2,1])
with col:
    column = st.selectbox("Column to analyze", df.columns.tolist())
with threshold:
    thresh = st.slider("Similarity %", 60, 99, 85)

with st.expander("Preview (first 5 rows)"):
    st.dataframe(df[[column]].head(), use_container_width=True)

if st.button("▶ Run Similarity Scan", type="primary", use_container_width=True):
    values = df[column].fillna("").astype(str).tolist()
    with st.spinner("Scanning..."):
        groups = detect_groups(values, thresh)

    if not groups:
        st.warning(f"No similar entries found above {thresh}%. Try lowering the threshold.")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("Groups Found", len(groups))
        c2.metric("Similar Rows", sum(len(g) for g in groups))
        c3.metric("Threshold", f"{thresh}%")

        result_rows = []
        for gi, g in enumerate(groups, 1):
            for idx in g:
                result_rows.append({"Group": gi, "Row #": idx + 2, column: values[idx]})
            result_rows.append({"Group": "", "Row #": "", column: ""})

        result_df = pd.DataFrame(result_rows)

        for gi, g in enumerate(groups, 1):
            with st.expander(f"Group {gi} — {len(g)} similar entries", expanded=True):
                for idx in g:
                    st.markdown(f"`row {idx+2}` &nbsp;&nbsp; {values[idx]}", unsafe_allow_html=True)

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            result_df.to_excel(writer, index=False, sheet_name="Similar Groups")
        st.download_button(
            "⬇ Download Results as Excel",
            data=buf.getvalue(),
            file_name="similar_groups.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
