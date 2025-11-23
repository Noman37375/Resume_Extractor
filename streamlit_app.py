import streamlit as st
import io
import json
import pdfplumber
import openpyxl

# Reuse agent, Runner and config from the main app
from app.app import agent, Runner, config

HEADERS = [
    "Candidate Name", "Phone No.", "Email", "Education",
    "Program", "Institution", "Location", "Programming Skills", "Experience"
]


def extract_text_from_uploaded(uploaded_file):
    try:
        file_bytes = uploaded_file.read()
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            text = ""
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
        return text, None
    except Exception as e:
        return None, str(e)


def build_excel_bytes(results):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Candidates"
    ws.append(HEADERS)

    for data in results:
        row = [data.get(h, "") for h in HEADERS]
        ws.append(row)

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def parse_agent_output(raw_output):
    raw_output = raw_output.strip()
    if raw_output.startswith('```json'):
        raw_output = raw_output[len('```json'):].strip()
    if raw_output.endswith('```'):
        raw_output = raw_output[:-3].strip()
    # Try to load JSON
    try:
        return json.loads(raw_output), None
    except Exception as e:
        return None, str(e)


def main():
    st.set_page_config(page_title="Resume Extractor", layout="centered")
    st.title("Resume Extractor")

    st.markdown("Upload one or more PDF resumes; after processing you'll get an Excel download.")

    uploaded_files = st.file_uploader("Upload PDFs", type=["pdf"], accept_multiple_files=True)

    if st.button("Process uploaded PDFs"):
        if not uploaded_files:
            st.warning("Please upload at least one PDF file.")
            return

        results = []
        errors = []
        progress_bar = st.progress(0)

        for idx, uf in enumerate(uploaded_files):
            st.write(f"Processing: `{uf.name}`")
            text, err = extract_text_from_uploaded(uf)
            if err:
                st.error(f"Could not read `{uf.name}`: {err}")
                errors.append((uf.name, err))
                progress_bar.progress(int((idx + 1) / len(uploaded_files) * 100))
                continue

            # Send to the agent
            try:
                with st.spinner(f"Running extraction for {uf.name}..."):
                    result = Runner.run_sync(agent, text, run_config=config)

                parsed, perr = parse_agent_output(result.final_output)
                if perr:
                    st.error(f"Could not parse agent output for `{uf.name}`: {perr}")
                    errors.append((uf.name, perr))
                else:
                    results.append(parsed)

            except Exception as e:
                st.error(f"Error processing `{uf.name}`: {e}")
                errors.append((uf.name, str(e)))

            progress_bar.progress(int((idx + 1) / len(uploaded_files) * 100))

        if results:
            bio = build_excel_bytes(results)
            st.success(f"Processed {len(results)} resumes. {len(errors)} errors.")
            st.download_button(
                label="Download Excel",
                data=bio,
                file_name="candidates.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        if errors:
            st.warning("Some files failed to process; see messages above.")


if __name__ == '__main__':
    main()
