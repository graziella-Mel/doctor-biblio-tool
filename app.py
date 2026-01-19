import streamlit as st
import pandas as pd
import io
import zipfile

from logic import (
    getCandidates,
    buildBibliometricsExcel,
    buildBibliometricsExcelMerged,
)


st.set_page_config(page_title="Doctor Bibliometrics Finder", layout="centered")

st.title("Doctor Bibliometrics Finder (Semantic Scholar)")
st.caption("Search an author → select the correct profile → download a detailed Excel (publications, summary, co-authors).")

with st.sidebar:
    st.subheader("Settings")
    candidateLimit = st.slider("Candidate profiles", 1, 10, 5)
    maxPapers = st.number_input(
        "Max papers to retrieve (0 = all)",
        min_value=0,
        max_value=10000,
        value=500,
        step=100,
        help="Some authors have thousands of papers; limiting speeds up generation."
    )
    previewRows = st.slider("Preview rows in table", 10, 200, 50)

    st.divider()
    searchSource = st.selectbox(
        "Search source",
        options=["Semantic Scholar"],
        index=0,
    )

    # st.write("**API key**")
    # st.write("- Set env var `S2_API_KEY` or use Streamlit secrets.")
    # st.write("- If you use secrets: create `.streamlit/secrets.toml` with `S2_API_KEY = \"...\"`.")

# Optional: read Streamlit secrets and map to env var for logic.py
# This lets you keep logic.py using os.getenv("S2_API_KEY") without importing streamlit there.
if "S2_API_KEY" in st.secrets and not st.session_state.get("_envKeySet", False):
    import os
    os.environ["S2_API_KEY"] = st.secrets["S2_API_KEY"]
    st.session_state["_envKeySet"] = True

with st.form("searchForm"):
    name = st.text_input("Doctor name", placeholder="e.g., Tarek Smayra")
    submitted = st.form_submit_button("Search")

if submitted:
    if not name.strip():
        st.error("Please enter a name.")
        st.stop()

    with st.spinner("Searching..."):
        q = name.strip()
        candidates = getCandidates(q, limit=candidateLimit)

    if not candidates:
        st.warning("No authors found. Try a different spelling or add a middle name.")
        st.stop()

    st.session_state["candidates"] = candidates
    st.session_state["selectedIdxs"] = []
    st.session_state.pop("result", None)
    st.session_state.pop("batchResult", None)

if "candidates" in st.session_state:
    candidates = st.session_state["candidates"]

    # def formatCandidate(a):
    #     aff = "; ".join(a.get("affiliations", []) or [])
    #     return (
    #         f'{a.get("name")} | '
    #         f'papers={a.get("paperCount")} | '
    #         f'citations={a.get("citationCount")} | '
    #         f'hIndex={a.get("hIndex")} | '
    #         f'{aff}'
    #     )
    def formatCandidate(a):
        latestYear = a.get("latestYear", "")
        topVenues = a.get("topVenues", "")
        topCoauthors = a.get("topCoauthors", "")

        line1 = f'{a.get("name")} | papers={a.get("paperCount")} | citations={a.get("citationCount")} | hIndex={a.get("hIndex")}'
        line3 = f'Latest year: {latestYear} | Top venues: {topVenues}' if latestYear or topVenues else ""
        line4 = f'Top co-authors: {topCoauthors}' if topCoauthors else ""

        parts = [line1]
        if line3:
            parts.append(line3)
        if line4:
            parts.append(line4)

        # Streamlit multiselect labels can contain newlines
        return "\n".join(parts)


    labels = [formatCandidate(a) for a in candidates]
    # Checkbox-based selection with a Select All option
    selectedIdxsPrev = st.session_state.get("selectedIdxs", [])
    keys = [f"cand_{a.get('authorId') or i}" for i, a in enumerate(candidates)]

    selectAll = st.checkbox(
        "Select all profiles",
        value=(len(labels) > 0 and len(selectedIdxsPrev) == len(labels))
    )

    # If Select All is on, force-check all item checkboxes via session_state before rendering
    if selectAll:
        for key in keys:
            st.session_state[key] = True

    checked_indices = []
    for i, a in enumerate(candidates):
        key = keys[i]
        # Rely on session_state for the value; avoid passing a default to prevent warnings
        checked = st.checkbox(labels[i], key=key)
        if checked:
            checked_indices.append(i)

    st.session_state["selectedIdxs"] = checked_indices
    selectedAuthors = [candidates[i] for i in checked_indices] if checked_indices else []

    if selectedAuthors:
        c1, c2 = st.columns([1, 2])
        with c1:
            st.write("**authorId(s)**")
            st.code("\n".join([a.get("authorId", "") for a in selectedAuthors]))
        with c2:
            st.write("**Profile URL(s)**")
            for a in selectedAuthors:
                st.write(a.get("url", ""))

    if st.button("Generate detailed Excel", type="primary"):
        if not selectedAuthors:
            st.error("Please select at least one author.")
            st.stop()

        mp = None if int(maxPapers) == 0 else int(maxPapers)

        if len(selectedAuthors) == 1:
            author = selectedAuthors[0]
            with st.spinner("Fetching papers + computing metrics + building Excel..."):
                excelBytes, filename, rows, summary, coAuthorsAgg, retrievalIso = buildBibliometricsExcel(author, maxPapers=mp)

            st.session_state["result"] = {
                "excelBytes": excelBytes,
                "filename": filename,
                "rows": rows,
                "summary": summary,
                "coAuthorsAgg": coAuthorsAgg,
                "retrievalIso": retrievalIso,
                "authorName": author.get("name", ""),
            }
            st.session_state.pop("batchResult", None)
        else:
            with st.spinner("Merging authors, deduplicating papers, and computing metrics..."):
                excelBytes, filename, rows, summary, coAuthorsAgg, retrievalIso = buildBibliometricsExcelMerged(selectedAuthors, maxPapers=mp)

            st.session_state["result"] = {
                "excelBytes": excelBytes,
                "filename": filename,
                "rows": rows,
                "summary": summary,
                "coAuthorsAgg": coAuthorsAgg,
                "retrievalIso": retrievalIso,
                "authorName": "Merged selection",
            }
            st.session_state.pop("batchResult", None)

if "result" in st.session_state:
    r = st.session_state["result"]

    st.success(f'Generated for **{r["authorName"]}** — {len(r["rows"])} papers.')

    st.subheader("Summary (preview)")
    summaryDf = pd.DataFrame([{"metric": k, "value": v} for k, v in r["summary"].items()])
    st.dataframe(summaryDf, use_container_width=True, height=280)

    st.subheader("Publications (preview)")
    df = pd.DataFrame(r["rows"]).head(int(previewRows))
    # Hide paperId in the UI preview; keep it in Excel only
    df = df.drop(columns=["paperId"], errors="ignore")
    # Use the provided "index" column as the table index to avoid duplicate index display
    if "index" in df.columns:
        df = df.set_index("index")
    st.dataframe(df, use_container_width=True, height=360)

    st.subheader("Co-authors (top 30)")
    coDf = pd.DataFrame(r["coAuthorsAgg"]).head(30)
    st.dataframe(coDf, use_container_width=True, height=260)

    st.download_button(
        "Download Excel",
        data=r["excelBytes"],
        file_name=r["filename"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# Optional: batch ZIP export could be added as a separate action

st.divider()
st.caption("Disclaimer: Automatically generated from Semantic Scholar. Please verify identity (name collisions) and publication data.")
