import streamlit as st
import utils

st.set_page_config(
    page_title="PDF Table to Excel Extractor",
    page_icon="📊",
    layout="wide"
)

def main():
    st.title("📊 PDF Table to Excel Extractor")
    st.markdown("""
    Upload a **flat image PDF** (scanned document) and extract tables directly into Excel.
    This tool uses **PaddleOCR** to detect text and tables within the images of the PDF.
    """)

    # Sidebar for configuration
    st.sidebar.header("Configuration")
    
    with st.sidebar.expander("Advanced Settings", expanded=True):
        st.markdown("**Core Algorithms**")
        borderless_tables = st.checkbox("Borderless Tables", value=False, help="Enable if your tables do not have visible grid lines.")
        implicit_rows = st.checkbox("Implicit Rows", value=False, help="Enable if rows are defined by whitespace rather than lines.")
        
        st.markdown("**Image Preprocessing**")
        do_preprocessing = st.checkbox("Enhance Images", value=True, help="Apply contrast and thresholding to improve OCR on scanned docs.")

        st.markdown("**Domain Logic**")
        use_port_intelligence = st.checkbox("Port Intelligence Mode", value=True, help="Enable specialized processing for Port Position Reports (e.g. Status enrichment, segmentation).")


    # File Uploader
    uploaded_file = st.file_uploader("Upload a PDF file", type=["pdf"])

    # Initialize session state for storage
    if "extracted_data" not in st.session_state:
        st.session_state.extracted_data = {}

    if uploaded_file is not None:
        st.info(f"File uploaded: {uploaded_file.name}")
        
        # Action Button to Extract
        if st.button("Extract Tables", type="primary"):
            with st.spinner("Processing... This may take a while for large files (OCR is heavy!)"):
                try:
                    config = {
                        "borderless_tables": borderless_tables,
                        "implicit_rows": implicit_rows,
                        "do_preprocessing": do_preprocessing
                    }
                    # Extract raw data
                    raw_data = utils.extract_tables_from_pdf(uploaded_file, config=config)
                    
                    if use_port_intelligence:
                         st.session_state.extracted_data = utils.PortReportProcessor.process_data(raw_data)
                         st.success("Extraction & Port Intelligence Processing Complete!")
                    else:
                         st.session_state.extracted_data = raw_data
                         st.success("Extraction Complete!")
                    
                except Exception as e:
                    st.error(f"An error occurred during processing: {str(e)}")
                    st.exception(e)
        
        # Display Editors if data exists
        if st.session_state.extracted_data:
            if "Enriched_Master_List" in st.session_state.extracted_data and use_port_intelligence:
                st.info("💡 Data has been merged into a Master List based on Port Operations logic.")

            st.divider()
            st.header("📝 Review and Edit Tables")
            st.write("Edit the tables below. You can change values, and add/remove rows. All changes are saved automatically before download.")
            
            # Create a copy of keys to iterate to avoid runtime issues if we modify dictionary structure (though we won't here)
            sheet_names = list(st.session_state.extracted_data.keys())
            
            if not sheet_names:
                st.warning("No tables were found in the document.")
            
            for sheet_name in sheet_names:
                st.subheader(f"Table: {sheet_name}")
                
                # Interactive Data Editor
                # users can add rows (num_rows="dynamic")
                edited_df = st.data_editor(
                    st.session_state.extracted_data[sheet_name],
                    num_rows="dynamic",
                    key=f"editor_{sheet_name}", # Unique key for each editor
                    use_container_width=True
                )
                
                # Update session state with the edited dataframe
                st.session_state.extracted_data[sheet_name] = edited_df
            
            st.divider()
            st.header("📥 Download Final Excel")
            
            # Generate Excel bytes from the CURRENT session state (which includes edits)
            excel_data = utils.convert_dfs_to_excel(st.session_state.extracted_data)
            
            st.download_button(
                label="Download Excel File",
                data=excel_data,
                file_name=f"{uploaded_file.name.replace('.pdf', '')}_extracted.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )

if __name__ == "__main__":
    main()
