"""
Dashboard: type an ISBN, click a button, and the book gets looked up
and saved to books.xlsx.

Run with:
    streamlit run dashboard.py
"""

import html as html_lib
import os

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from book_lookup import get_book_info, format_isbn

FILENAME = "books.xlsx"

st.set_page_config(page_title="Book Lookup", page_icon="📚")
st.title("📚 Book Lookup Dashboard")
st.write("Enter an ISBN below to look it up and save it to your Excel file.")

isbn = st.text_input("ISBN (no dashes)", placeholder="e.g. 9780670016617")

if st.button("Add Book"):
    if not isbn.strip():
        st.warning("Please enter an ISBN.")
    else:
        with st.spinner("Looking up book..."):
            info = get_book_info(isbn.strip())

        if info is None:
            st.error(f"No book found for ISBN {isbn}")
        else:
            row = {
                "Title": info["title"],
                "Author": ", ".join(info["authors"]) if info["authors"] else "Unknown",
                "Publisher": info["publisher"],
                "Year": info["publish_year"],
                "Edition": info["edition"],
                "ISBN": format_isbn(isbn.strip()),
            }
            new_df = pd.DataFrame([row], columns=["Title", "Author", "Publisher", "Year", "Edition", "ISBN"])

            if os.path.exists(FILENAME):
                existing_df = pd.read_excel(FILENAME, dtype={"ISBN": str})
                combined = pd.concat([existing_df, new_df], ignore_index=True)
                combined["_isbn_digits"] = combined["ISBN"].astype(str).str.replace("-", "", regex=False)
                combined = combined.drop_duplicates(subset="_isbn_digits", keep="first").drop(columns="_isbn_digits")
            else:
                combined = new_df

            combined.to_excel(FILENAME, index=False)
            st.success(f"Added '{info['title']}' — {FILENAME} now has {len(combined)} books")

st.divider()

if os.path.exists(FILENAME):
    df = pd.read_excel(FILENAME, dtype={"ISBN": str})
    df = df.iloc[::-1].reset_index(drop=True)

    st.subheader("Copy a Row")
    st.caption("Click Copy to copy that row's details to your clipboard.")

    rows_html = ""
    for i, row in df.iterrows():
        row_text = "\t".join(str(v) if pd.notna(v) else "" for v in row)
        row_text_escaped = html_lib.escape(row_text).replace("'", "&#39;")
        label = html_lib.escape(f"{row['Title']} — {row['Author']}")
        rows_html += f"""
        <div style="margin-bottom:14px; padding:10px 14px; border:1px solid #e0e0e0; border-radius:8px;">
          <div style="display:flex; justify-content:space-between; align-items:center; gap:12px;">
            <div style="font-family:sans-serif; font-size:14px;"><b>{label}</b></div>
            <button onclick="copyRowText(this, '{row_text_escaped}')"
              style="padding:4px 12px; border-radius:6px; border:1px solid #ccc; background:#f5f5f5; cursor:pointer; font-family:sans-serif; font-size:13px;">
              Copy
            </button>
          </div>
        </div>
        """

    copy_script = """
    <script>
    function copyRowText(btn, text) {
        function done() {
            btn.innerText = 'Copied!';
            setTimeout(() => btn.innerText = 'Copy', 1500);
        }
        if (navigator.clipboard && window.isSecureContext) {
            navigator.clipboard.writeText(text).then(done).catch(() => fallbackCopy(text, done));
        } else {
            fallbackCopy(text, done);
        }
    }
    function fallbackCopy(text, done) {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.style.position = 'fixed';
        ta.style.left = '-9999px';
        document.body.appendChild(ta);
        ta.focus();
        ta.select();
        try {
            document.execCommand('copy');
            done();
        } catch (err) {
            alert('Copy failed. Please select and copy the text manually.');
        }
        document.body.removeChild(ta);
    }
    </script>
    """

    components.html(
        f"<div style='font-family:sans-serif;'>{rows_html}</div>{copy_script}",
        height=min(80 * len(df) + 20, 600),
        scrolling=True,
    )

    st.divider()
    st.subheader("Current Library")
    st.dataframe(df, use_container_width=True)
    st.caption(f"{len(df)} books in {FILENAME}")
else:
    st.info("No books added yet.")
