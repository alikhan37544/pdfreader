import tempfile
import os
import cv2
import numpy as np
from pdf2image import convert_from_path
from img2table.document import Image
from img2table.ocr import PaddleOCR
import pandas as pd
import io

def preprocess_image(image):
    """
    Preprocesses a PIL image for better OCR accuracy.
    Converts to grayscale and applies adaptive thresholding.
    """
    # Convert PIL Image to numpy array
    img_array = np.array(image)
    
    # Convert to grayscale
    gray = cv2.cvtColor(img_array, cv2.COLOR_RGB2GRAY)
    
    # Apply adaptive thresholding to handle varying lighting/contrast
    # This binarizes the image, making text stand out
    thresh = cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 11, 2
    )
    
    # In some cases, denoising might be needed, but adaptive threshold is usually good for docs
    return thresh

def extract_tables_from_pdf(uploaded_file, config=None):
    """
    Extracts tables from an uploaded PDF file and returns them as a dictionary of DataFrames.
    
    Args:
        uploaded_file: The uploaded PDF file object from Streamlit.
        config: Dictionary of configuration options.
        
    Returns:
        dict: A dictionary where keys are sheet names (e.g., "Page_1_Table_1") and values are Pandas DataFrames.
    """
    if config is None:
        config = {}
    
    do_preprocessing = config.get("do_preprocessing", True)
    borderless_tables = config.get("borderless_tables", False)
    implicit_rows = config.get("implicit_rows", False)

    # Create a temporary file to save the uploaded PDF
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
        tmp_pdf.write(uploaded_file.getvalue())
        tmp_pdf_path = tmp_pdf.name
    
    try:
        # Initialize OCR (PaddleOCR)
        ocr = PaddleOCR(lang="en")
        
        # Convert PDF to images
        images = convert_from_path(tmp_pdf_path, dpi=300)
        
        extracted_data = {}
        
        for i, page_image in enumerate(images):
            # Preprocess image if requested
            if do_preprocessing:
                processed_img_array = preprocess_image(page_image)
                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp_img:
                    cv2.imwrite(tmp_img.name, processed_img_array)
                    tmp_img_path = tmp_img.name
            else:
                with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp_img:
                    page_image.save(tmp_img.name)
                    tmp_img_path = tmp_img.name

            try:
                # Initialize Image document
                doc = Image(src=tmp_img_path, detect_rotation=False)

                # Extract tables
                tables = doc.extract_tables(
                    ocr=ocr,
                    implicit_rows=implicit_rows,
                    borderless_tables=borderless_tables,
                    min_confidence=50
                )
                
                # Collect tables into the dictionary
                if tables:
                    # img2table returns a list of tables for Image objects, 
                    # but a dict {page: tables} for PDF objects.
                    # Since we are using Image, it should be a list.
                    if isinstance(tables, dict):
                        page_tables = tables.get(0, [])
                    else:
                        page_tables = tables
                        
                    for idx, table in enumerate(page_tables):
                        df = table.df
                        sheet_name = f"Page_{i+1}_Table_{idx+1}"
                        extracted_data[sheet_name] = df
            
            finally:
                if os.path.exists(tmp_img_path):
                    os.remove(tmp_img_path)
        
        return extracted_data

    finally:
        # Cleanup temporary PDF
        if os.path.exists(tmp_pdf_path):
            os.remove(tmp_pdf_path)

def convert_dfs_to_excel(dfs_dict):
    """
    Converts a dictionary of DataFrames to an Excel file in bytes.
    
    Args:
        dfs_dict: Dictionary where keys are sheet names and values are DataFrames.
        
    Returns:
        bytes: The Excel file content in bytes.
    """
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_excel:
        tmp_excel_path = tmp_excel.name

    try:
        with pd.ExcelWriter(tmp_excel_path, engine='xlsxwriter') as writer:
            if not dfs_dict:
                pd.DataFrame(["No tables found"]).to_excel(writer, sheet_name="Result", index=False)
            else:
                for sheet_name, df in dfs_dict.items():
                    # Truncate sheet name to 31 chars (Excel limit)
                    safe_sheet_name = sheet_name[:31]
                    df.to_excel(writer, sheet_name=safe_sheet_name, index=False)
        
        # Read the Excel file back into bytes
        with open(tmp_excel_path, "rb") as f:
            excel_bytes = f.read()

        return excel_bytes

    finally:
        if os.path.exists(tmp_excel_path):
            os.remove(tmp_excel_path)

import hashlib
from datetime import datetime

class PortReportProcessor:
    """
    Processor for Port Daily Position Reports.
    Handles cleaning, segmentation, and enrichment of extracted data.
    """
    
    @staticmethod
    def process_data(dfs_dict):
        """
        Main entry point to process the extracted dictionary of dataframes.
        """
        processed_data = {}
        all_vessel_rows = []
        
        for sheet_name, df in dfs_dict.items():
            # 1. Clean Data
            df = PortReportProcessor.clean_dataframe(df)
            
            # 2. Segment Data (Split by headers like ANCHORAGE, EXPECTED)
            # This returns a list of dataframes with 'vessel_status' added
            segmented_dfs = PortReportProcessor.segment_dataframe(df)
            
            for seg_df in segmented_dfs:
                # 3. Enrich Data
                seg_df = PortReportProcessor.enrich_dataframe(seg_df)
                
                # Store in a way that we can group them later? 
                # For now, let's keep the sheet structure somewhat but maybe grouped by Status
                if not seg_df.empty:
                    # status = seg_df['vessel_status'].iloc[0] if 'vessel_status' in seg_df.columns else "UNKNOWN"
                    # processed_data[f"{sheet_name}_{status}"] = seg_df
                    all_vessel_rows.append(seg_df)

        # Merge all into one master dataframe for the "Enriched" view
        if all_vessel_rows:
            master_df = pd.concat(all_vessel_rows, ignore_index=True)
            return {"Enriched_Master_List": master_df}
        else:
            return dfs_dict # Return original if nothing happened

    @staticmethod
    def clean_dataframe(df):
        """
        Removes duplicate columns and sanitizes strings.
        """
        # A. Deduplicate Columns
        # Simple check: if Col A and Col B have same name or identical content
        # For now, let's just handle "Unname" or duplicate names if pandas didn't handle them
        # Pandas handles duplicate names by adding .1, .2. We can check if content is identical.
        
        # Drop columns that are all NaN
        df = df.dropna(axis=1, how='all')
        
        # B. Sanitize Strings (Remove \n)
        df = df.replace(r'\n', ' ', regex=True)
        df = df.replace(r'\r', ' ', regex=True)
        
        # Strip whitespace from string columns
        df = df.apply(lambda x: x.str.strip() if x.dtype == "object" else x)
        
        return df

    @staticmethod
    def segment_dataframe(df):
        """
        Splits a dataframe based on section headers found in rows.
        Keywords: ANCHORAGE, EXPECTED, BERTH
        """
        segments = []
        
        # Heuristic: Scan first few columns for keywords
        # We assume the table might contain rows that are actually headers.
        
        # Keywords to look for
        keywords = {
            "ANCHORAGE": "ANCHORED",
            "EXPECTED": "EXPECTED",
            "BERTH": "BERTHED",
            "AT BERTH": "BERTHED",
            "WAITING": "ANCHORED"
        }
        
        current_status = "UNKNOWN"
        start_idx = 0
        
        # Convert to string for searching
        # content_str = df.to_string() 
        # This is expensive. Let's iterate rows.
        
        # We'll assign a 'vessel_status' column
        # But wait, if the structure changes (columns shift), we should split the DF.
        # For simplicity in this iteration, we assume columns align enough or we force them.
        # Actually, user said columns shift. So we MUST split df.
        
        row_indices = []
        split_types = []
        
        # Find split points
        for idx, row in df.iterrows():
            row_str = " ".join(row.astype(str)).upper()
            for key, status in keywords.items():
                 # Check if the keyword is a dominant part of the row (e.g. "ANCHORAGE VESSELS")
                 if key in row_str and len(row_str) < 100: # Heuristic: Headers are usually shortish
                     row_indices.append(idx)
                     split_types.append(status)
                     break
        
        if not row_indices:
            # No segmentation found, return as is (maybe default to Unknown or whatever the file suggests)
            # Try to infer from sheet name if possible? For now, just return.
            # Add status column as UNKNOWN
            df['vessel_status'] = "UNKNOWN" 
            return [df]

        # Slice dataframe
        last_idx = 0
        last_status = "UNKNOWN"  # Or maybe the first section is implicitly something?
        
        # If the first split is NOT at index 0, the data before it belongs to... something.
        # Often the first header IS at index 0 or similar.
        
        for i, split_idx in enumerate(row_indices):
            # Data block before this header
            if split_idx > last_idx:
                segment = df.iloc[last_idx:split_idx].copy()
                if not segment.empty:
                    segment['vessel_status'] = last_status
                    segments.append(segment)
            
            # Update status for next block
            last_status = split_types[i]
            last_idx = split_idx + 1 # Skip the header row itself
            
        # Last block
        if last_idx < len(df):
            segment = df.iloc[last_idx:].copy()
            segment['vessel_status'] = last_status
            segments.append(segment)
            
        return segments

    @staticmethod
    def enrich_dataframe(df):
        """
        Adds computed columns and defaults.
        """
        if df.empty:
            return df

        # 1. Visit ID
        # Hash of Vessel Name + Status (or time if available)
        # Find 'Vessel Name' column - it might be named differently
        # heuristic search for column name
        vessel_col = None
        for col in df.columns:
            if "VESSEL" in str(col).upper():
                vessel_col = col
                break
        
        if vessel_col:
            # Generate ID
            df['visit_id'] = df.apply(lambda row: hashlib.md5(f"{row[vessel_col]}{row.get('vessel_status', '')}".encode()).hexdigest()[:8], axis=1)
        else:
            df['visit_id'] = "UNKNOWN"

        # 2. Defaults
        # Remarks
        remarks_col = None
        for col in df.columns:
            if "REMARK" in str(col).upper():
                remarks_col = col
                break
        
        if remarks_col:
            df[remarks_col] = df[remarks_col].replace('', 'Normal operation').replace('nan', 'Normal operation')
            df[remarks_col] = df[remarks_col].fillna('Normal operation')

        # 3. Cargo Units
        # Search for Cargo Qty
        qty_col = None
        for col in df.columns:
            if "QTY" in str(col).upper() or "QUANTITY" in str(col).upper():
                qty_col = col
                break
        
        if qty_col:
            # We are just adding a unit column, not modifying the number
            df['quantity_unit'] = "MT"

        # 4. Confidence Score (Mock)
        df['extraction_confidence'] = "High" # Placeholder
        
        return df
