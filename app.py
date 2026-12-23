"""
Voter list PDF -> Excel  (Streamlit front end)
Run:  py -3 -m streamlit run app.py
"""
import io
import time

import pandas as pd
import streamlit as st

import voter_pdf_to_excel as vx

st.set_page_config(page_title="Voter list to Excel", page_icon=":material/how_to_vote:",
                   layout="wide")

st.title("Voter list PDF to Excel")
st.caption("Upload an electoral roll PDF. Every voter card is read and turned into one Excel row.")

uploaded = st.file_uploader("Select voter list PDF", type="pdf")

if uploaded is None:
    st.session_state.pop("result", None)
    st.stop()


# ---- helpers ----
@st.cache_data(max_entries=20, show_spinner=False)
def scan_pdf(file_id, _pdf_bytes):
    """Page count, pages with EPIC numbers in their text, and scanned (image-only) pages."""
    doc = vx.fitz.open(stream=_pdf_bytes, filetype="pdf")
    voter_pages, scanned_pages = [], []
    for i, page in enumerate(doc, start=1):
        words = page.get_text("words")
        if len(words) < vx.MIN_TEXT_WORDS:
            scanned_pages.append(i)
        elif any(vx.EPIC_RE.match(w[4]) for w in words):
            voter_pages.append(i)
    return len(doc), voter_pages, scanned_pages


@st.cache_data(max_entries=300, show_spinner=False)
def render_page(file_id, _pdf_bytes, pno):
    doc = vx.fitz.open(stream=_pdf_bytes, filetype="pdf")
    return doc[pno - 1].get_pixmap(dpi=110).tobytes("png")


def to_ranges(pages):
    """[1, 2, 3, 7] -> '1-3, 7'"""
    out, pages = [], sorted(pages)
    i = 0
    while i < len(pages):
        j = i
        while j + 1 < len(pages) and pages[j + 1] == pages[j] + 1:
            j += 1
        out.append(str(pages[i]) if i == j else f"{pages[i]}-{pages[j]}")
        i = j + 1
    return ", ".join(out)


def parse_pages(text, total):
    """'1-2, 30' -> {1, 2, 30}. Raises ValueError with a readable message."""
    pages = set()
    for part in text.replace(" ", "").split(","):
        if not part:
            continue
        try:
            if "-" in part:
                a, b = (int(x) for x in part.split("-", 1))
                pages.update(range(min(a, b), max(a, b) + 1))
            else:
                pages.add(int(part))
        except ValueError:
            raise ValueError(f"'{part}' is not a page number or range") from None
    bad = sorted(p for p in pages if not 1 <= p <= total)
    if bad:
        raise ValueError(f"Page {bad[0]} is outside the PDF (1–{total})")
    return pages


pdf_bytes = uploaded.getvalue()
file_id = uploaded.file_id
with st.spinner("Reading PDF pages..."):
    total_pages, voter_pages, scanned_pages = scan_pdf(file_id, pdf_bytes)
if scanned_pages:
    # image pages can't be checked without OCR: suggest skipping the usual cover pages
    suggested = sorted(set(range(1, min(vx.SKIP_FIRST_PAGES, total_pages) + 1))
                       | (set(range(1, total_pages + 1)) - set(voter_pages) - set(scanned_pages)))
    st.info(f"This PDF is a scanned image ({len(scanned_pages)} of {total_pages} pages have no "
            "text). Those pages will be read with OCR, which takes about 1 second per page. "
            "Check the preview and skip the cover, map and summary pages.",
            icon=":material/document_scanner:")
else:
    suggested = sorted(set(range(1, total_pages + 1)) - set(voter_pages))

# ---- preview + skip pages ----
view_col, ctrl_col = st.columns([3, 2], gap="large")

with ctrl_col:
    with st.container(border=True):
        st.subheader("Pages to skip")
        skip_text = st.text_input(
            "Page numbers to skip",
            value=to_ranges(suggested),
            key=f"skip_{file_id}",
            placeholder="e.g. 1-2, 30",
            help="Comma separated page numbers or ranges. These pages are not scanned.",
        )
        if scanned_pages:
            st.caption(f"Suggested: first {vx.SKIP_FIRST_PAGES} pages → "
                       f"**{to_ranges(suggested) or 'none'}**")
        else:
            st.caption(f"Suggested from the PDF: pages without voter cards → "
                       f"**{to_ranges(suggested) or 'none'}**")
        try:
            skip = parse_pages(skip_text, total_pages)
        except ValueError as exc:
            st.error(str(exc), icon=":material/error:")
            skip = None

        if skip is not None:
            read_count = total_pages - len(skip)
            st.caption(f"{total_pages} pages in PDF · {len(skip)} skipped · "
                       f"**{read_count} will be scanned**")
        run = st.button("Extract voters", type="primary", icon=":material/play_arrow:",
                        width="stretch", disabled=skip is None or skip == set(range(1, total_pages + 1)))

with view_col:
    with st.container(horizontal=True, vertical_alignment="bottom"):
        pno = st.number_input("Preview page", min_value=1, max_value=total_pages, value=1,
                              step=1, key=f"page_{file_id}")
        if skip is not None and pno in skip:
            st.badge("Skipped", icon=":material/block:", color="red")
        else:
            st.badge("Will be scanned", icon=":material/check:", color="green")
        if pno in voter_pages:
            st.badge("Has voter cards", color="blue")
        elif pno in scanned_pages:
            st.badge("Scanned image: OCR", icon=":material/document_scanner:", color="violet")
    st.image(render_page(file_id, pdf_bytes, int(pno)), width="stretch",
             alt=f"Page {pno} of {total_pages} of the uploaded voter list")

# ---- process (only when the button is pressed; reruns reuse the result) ----
result = st.session_state.get("result")
if result is not None and result["file_id"] != file_id:
    st.session_state.pop("result", None)
    result = None

if run and skip is not None:
    start = time.time()
    with st.status(f"Processing **{uploaded.name}**...", expanded=True) as status:
        bar = st.progress(0.0, text="Opening PDF...")
        log = st.empty()

        def on_progress(done, total, voters):
            bar.progress(done / total, text=f"Page {done} of {total}  ·  {voters} voters found")
            if done:
                log.caption(f"Finished page {done}")

        try:
            rows = vx.extract(pdf_bytes=pdf_bytes, progress=on_progress, skip_pages=skip)
        except Exception as exc:
            status.update(label="Could not read this PDF", state="error")
            st.error(f"{type(exc).__name__}: {exc}", icon=":material/error:")
            st.stop()

        if not rows:
            status.update(label="No voter cards found", state="error")
            doc = vx.fitz.open(stream=pdf_bytes, filetype="pdf")
            scanned = [p for p in range(1, total_pages + 1) if p not in skip]
            no_text = [p for p in scanned if len(doc[p - 1].get_text("words")) < 20]
            if not scanned:
                st.warning("Every page is in the skip list, so nothing was scanned.",
                           icon=":material/warning:")
            elif len(no_text) == len(scanned):
                st.warning("These pages are scanned images and OCR found no voter ID numbers "
                           "on them. Check that the skip list leaves the voter pages in.",
                           icon=":material/warning:")
            else:
                sample = doc[scanned[0] - 1].get_text("words")[:15]
                st.warning(f"No EPIC numbers (like ABC1234567) were found on pages "
                           f"{to_ranges(scanned)}. First words on page {scanned[0]}: "
                           f"`{' '.join(w[4] for w in sample)}`", icon=":material/warning:")
            st.stop()

        xlsx = io.BytesIO()
        vx.save_excel(rows, xlsx)
        secs = time.time() - start
        status.update(label=f"Done: {len(rows)} voters extracted in {secs:.1f} s",
                      state="complete", expanded=False)

    frame = pd.DataFrame(rows, columns=vx.COLUMNS)
    for col in ("Serial No", "Age"):          # blanks become <NA> instead of mixed str/int
        frame[col] = pd.to_numeric(frame[col], errors="coerce").astype("Int64")
    result = {"file_id": file_id, "name": uploaded.name, "skip": skip,
              "df": frame, "xlsx": xlsx.getvalue()}
    st.session_state["result"] = result
    st.toast(f"{len(rows)} voters extracted", icon=":material/check_circle:")

if result is None:
    st.info("Check the pages on the left, adjust the skip list, then press **Extract voters**.",
            icon=":material/info:")
    st.stop()

st.divider()
if skip is not None and result["skip"] != skip:
    st.warning("The skip list changed since this extraction. Press **Extract voters** again "
               "to update the results.", icon=":material/warning:")

df = result["df"]
out_name = result["name"].rsplit(".", 1)[0] + ".xlsx"

# ---- summary ----
serials = df["Serial No"].tolist()
serial_gaps = sum(1 for a, b in zip(serials, serials[1:]) if b != a + 1)
review_mask = ((df["Relative Name"] == "") | (df["Name"] == "") |
               (pd.to_numeric(df["Age"], errors="coerce").fillna(0).lt(18)) |
               (~df["Gender"].isin(["Male", "Female", "Third Gender"])) |
               (df["Note"].fillna("") != ""))

cols = st.columns(4)
cols[0].metric("Voters", f"{len(df):,}", border=True)
cols[1].metric("Pages with voters", df["Page"].nunique(), border=True)
cols[2].metric("Male / Female", f"{(df['Gender'] == 'Male').sum()} / {(df['Gender'] == 'Female').sum()}",
               border=True)
cols[3].metric("Need review", int(review_mask.sum()), border=True)

with st.container(horizontal=True, vertical_alignment="center"):
    st.download_button("Download Excel", result["xlsx"], file_name=out_name,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       icon=":material/download:", type="primary")
    if serial_gaps:
        st.badge(f"{serial_gaps} serial number gaps", icon=":material/warning:", color="orange")
    else:
        st.badge(f"Serials 1–{len(df)} continuous", icon=":material/check:", color="green")
    st.badge(f"{(df['House Number'] == '').sum()} without house number", color="gray")

if df["Assembly Constituency"].iloc[0]:
    st.caption(f"{df['Assembly Constituency'].iloc[0]}  ·  Part {df['Part No'].iloc[0]}")

# ---- data ----
all_tab, review_tab = st.tabs([f"All voters ({len(df)})",
                               f"Need review ({int(review_mask.sum())})"])

col_cfg = {
    "Serial No": st.column_config.NumberColumn(pinned=True, format="%d"),
    "EPIC No": st.column_config.TextColumn(pinned=True),
    "Age": st.column_config.NumberColumn(format="%d"),
}

with all_tab:
    with st.container(horizontal=True):
        query = st.text_input("Search", placeholder="Name, EPIC, house number...",
                              label_visibility="collapsed", icon=":material/search:")
        gender = st.segmented_control("Gender", ["Male", "Female", "Third Gender"],
                                      label_visibility="collapsed")
    view = df
    if query:
        q = query.lower()
        view = view[view.astype(str).apply(lambda c: c.str.lower().str.contains(q, regex=False))
                    .any(axis=1)]
    if gender:
        view = view[view["Gender"] == gender]
    st.dataframe(view, hide_index=True, column_config=col_cfg, height=560)
    if query or gender:
        st.caption(f"Showing {len(view)} of {len(df)} voters")

with review_tab:
    if review_mask.any():
        st.caption("Rows with a missing name or relative, age under 18, unknown gender, or "
                   "a note (for example a surname the PDF itself spells two ways). "
                   "Check these against the PDF page shown. Values are kept as printed.")
        st.dataframe(df[review_mask], hide_index=True, column_config=col_cfg)
    else:
        st.success("Every row has a name, relative, valid age and gender.",
                   icon=":material/check_circle:")
