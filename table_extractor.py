import os
import sys
import json
import logging
import pandas as pd
import pdfplumber
from docx import Document
from openpyxl.utils import get_column_letter
from img2table.document import PDF as I2T_PDF, Image as I2T_Image
from img2table.ocr import EasyOCR
from typing import List, Dict, Any

class TableExtractor:
    def __init__(self, log_level=logging.INFO):
        self.logger = logging.getLogger("TableExtractor")
        if not self.logger.handlers:
            handler = logging.StreamHandler()
            formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
            handler.setFormatter(formatter)
            self.logger.addHandler(handler)
        self.logger.setLevel(log_level)
        self.metadata = {
            "total_pages": 0,
            "total_tables": 0,
            "tables_per_page": {},
            "extraction_type": "Native",
            "confidence_score": 1.0
        }

    def _clean_dataframe(self, df: pd.DataFrame) -> pd.DataFrame:
        """Removes empty rows and columns from a DataFrame."""
        df = df.dropna(how='all').dropna(axis=1, how='all')
        return df

    def extract_from_spreadsheet(self, file_path: str) -> List[Dict[str, Any]]:
        """Extracts tables from XLSX or CSV using pandas."""
        self.logger.info(f"Extracting tables from spreadsheet: {file_path}")
        extracted_tables = []
        try:
            _, ext = os.path.splitext(file_path)
            ext = ext.lower()

            self.metadata["total_pages"] = 1
            self.metadata["extraction_type"] = "Native"

            if ext == '.csv':
                df = pd.read_csv(file_path)
                df = self._clean_dataframe(df)
                if not df.empty:
                    extracted_tables.append({
                        "page": 1,
                        "table_index": 1,
                        "df": df
                    })
                    self.metadata["total_tables"] = 1
                    self.metadata["tables_per_page"]["1"] = 1
            else: # .xlsx
                xl = pd.ExcelFile(file_path)
                self.metadata["total_pages"] = len(xl.sheet_names)
                table_count = 0
                for i, sheet_name in enumerate(xl.sheet_names):
                    df = pd.read_excel(xl, sheet_name=sheet_name)
                    df = self._clean_dataframe(df)
                    if not df.empty:
                        table_count += 1
                        extracted_tables.append({
                            "page": i + 1,
                            "table_index": 1, # One table per sheet usually
                            "df": df
                        })
                        self.metadata["tables_per_page"][str(i+1)] = 1
                self.metadata["total_tables"] = table_count

            self.metadata["confidence_score"] = 1.0 if len(extracted_tables) > 0 else 0.0

        except Exception as e:
            self.logger.error(f"Error extracting from spreadsheet: {e}")
            raise

        return extracted_tables

    def extract_with_ocr(self, file_path: str) -> List[Dict[str, Any]]:
        """Extracts tables from scanned PDFs or images using img2table and EasyOCR."""
        self.logger.info(f"Extracting tables with OCR: {file_path}")
        extracted_tables = []
        try:
            _, ext = os.path.splitext(file_path)
            ext = ext.lower()

            ocr = EasyOCR(lang=["en"])

            if ext == '.pdf':
                doc = I2T_PDF(file_path)
            else:
                doc = I2T_Image(file_path)

            # Extract tables
            # implicit_rows/cols helps with borderless tables
            tables = doc.extract_tables(ocr=ocr, implicit_rows=True, borderless_tables=True)

            self.metadata["extraction_type"] = "OCR"

            total_tables = 0

            # img2table returns dict {page_index: [Table, ...]} for PDF
            # or [Table, ...] for Image
            if isinstance(tables, dict):
                self.metadata["total_pages"] = len(tables)
                for page_idx, page_tables in tables.items():
                    valid_on_page = 0
                    for table in page_tables:
                        df = table.df
                        df = self._clean_dataframe(df)
                        if not df.empty:
                            valid_on_page += 1
                            total_tables += 1
                            extracted_tables.append({
                                "page": page_idx + 1,
                                "table_index": valid_on_page,
                                "df": df
                            })
                    self.metadata["tables_per_page"][str(page_idx + 1)] = valid_on_page
            else:
                self.metadata["total_pages"] = 1
                valid_count = 0
                for table in tables:
                    df = table.df
                    df = self._clean_dataframe(df)
                    if not df.empty:
                        valid_count += 1
                        total_tables += 1
                        extracted_tables.append({
                            "page": 1,
                            "table_index": valid_count,
                            "df": df
                        })
                self.metadata["tables_per_page"]["1"] = valid_count

            self.metadata["total_tables"] = total_tables
            # Heuristic for OCR confidence
            self.metadata["confidence_score"] = 0.85 if total_tables > 0 else 0.0

        except Exception as e:
            self.logger.error(f"Error extracting with OCR: {e}")
            raise

        return extracted_tables

    def save_to_excel(self, extracted_tables: List[Dict[str, Any]], output_path: str):
        """Saves extracted tables to an Excel workbook with specific naming and formatting."""
        self.logger.info(f"Saving tables to Excel: {output_path}")
        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                for table_info in extracted_tables:
                    page_num = table_info["page"]
                    table_idx = table_info["table_index"]
                    df = table_info["df"]

                    sheet_name = f"Page_{page_num}_Table_{table_idx}"
                    # Excel sheet name limit is 31 chars
                    sheet_name = sheet_name[:31]

                    df.to_excel(writer, sheet_name=sheet_name, index=False)

                    # Auto-adjust column widths
                    worksheet = writer.sheets[sheet_name]
                    for idx, col in enumerate(df.columns):
                        series = df[col]
                        # Calculate max length of data in column
                        max_len = max(
                            series.astype(str).map(len).max(),
                            len(str(series.name))
                        ) + 2
                        col_letter = get_column_letter(idx + 1)
                        worksheet.column_dimensions[col_letter].width = min(max_len, 50) # Cap at 50

        except Exception as e:
            self.logger.error(f"Error saving to Excel: {e}")
            raise

    def get_metadata(self) -> Dict[str, Any]:
        """Returns the collected metadata."""
        return self.metadata

    def extract_from_docx(self, file_path: str) -> List[Dict[str, Any]]:
        """Extracts tables from a DOCX file using python-docx."""
        self.logger.info(f"Extracting tables from DOCX: {file_path}")
        extracted_tables = []
        try:
            doc = Document(file_path)
            self.metadata["total_pages"] = 1  # docx doesn't easily expose page numbers without rendering
            self.metadata["extraction_type"] = "Native"

            table_count = 0
            for i, table in enumerate(doc.tables):
                data = []
                for row in table.rows:
                    data.append([cell.text.strip() for cell in row.cells])

                if not data:
                    continue

                header = data[0]
                rows = data[1:]

                # Handle merged cells which might result in duplicate text in python-docx
                # (Simple deduplication or preservation is tricky, we'll use pandas default)
                df = pd.DataFrame(rows, columns=header)
                df = self._clean_dataframe(df)

                if not df.empty:
                    table_count += 1
                    extracted_tables.append({
                        "page": 1, # Default to 1 for DOCX
                        "table_index": table_count,
                        "df": df
                    })

            self.metadata["tables_per_page"]["1"] = table_count
            self.metadata["total_tables"] = table_count
            self.metadata["confidence_score"] = 1.0 if table_count > 0 else 0.0

        except Exception as e:
            self.logger.error(f"Error extracting from DOCX: {e}")
            raise

        return extracted_tables

    def extract_from_pdf(self, file_path: str) -> List[Dict[str, Any]]:
        """Extracts tables from a native text-based PDF using pdfplumber."""
        self.logger.info(f"Extracting tables from native PDF: {file_path}")
        extracted_tables = []
        try:
            with pdfplumber.open(file_path) as pdf:
                self.metadata["total_pages"] = len(pdf.pages)
                self.metadata["extraction_type"] = "Native"

                for i, page in enumerate(pdf.pages):
                    tables = page.extract_tables()
                    valid_tables_count = 0
                    for j, table in enumerate(tables):
                        if not table or len(table) < 1:
                            continue

                        # Use first row as header
                        header = table[0]
                        data = table[1:]

                        df = pd.DataFrame(data, columns=header)
                        df = self._clean_dataframe(df)

                        if not df.empty:
                            valid_tables_count += 1
                            extracted_tables.append({
                                "page": i + 1,
                                "table_index": valid_tables_count,
                                "df": df
                            })

                    self.metadata["tables_per_page"][str(i + 1)] = valid_tables_count
                    self.metadata["total_tables"] += valid_tables_count

            # Simple heuristic for confidence: 1.0 for native if tables found
            if self.metadata["total_tables"] == 0:
                self.metadata["confidence_score"] = 0.0

        except Exception as e:
            self.logger.error(f"Error extracting from PDF: {e}")
            raise

        return extracted_tables

def main():
    import argparse
    parser = argparse.ArgumentParser(description="Extract tables from various file formats to Excel.")
    parser.add_argument("input", help="Path to input file (PDF, DOCX, XLSX, CSV, PNG, JPG)")
    parser.add_argument("-o", "--output", help="Path to output Excel file")

    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(json.dumps({"status": "error", "message": f"File not found: {args.input}"}))
        sys.exit(1)

    extractor = TableExtractor()
    _, ext = os.path.splitext(args.input)
    ext = ext.lower()

    try:
        tables = []
        if ext == ".pdf":
            # Try native first
            tables = extractor.extract_from_pdf(args.input)
            if not tables:
                # Fallback to OCR if no tables found in native
                extractor = TableExtractor() # Reset metadata
                tables = extractor.extract_with_ocr(args.input)
        elif ext in [".docx"]:
            tables = extractor.extract_from_docx(args.input)
        elif ext in [".xlsx", ".csv"]:
            tables = extractor.extract_from_spreadsheet(args.input)
        elif ext in [".png", ".jpg", ".jpeg"]:
            tables = extractor.extract_with_ocr(args.input)
        else:
            print(json.dumps({"status": "error", "message": f"Unsupported file extension: {ext}"}))
            sys.exit(1)

        if not tables:
            print(json.dumps({
                "status": "success",
                "message": "No tables found in the file.",
                "metadata": extractor.get_metadata()
            }, indent=4))
            sys.exit(0)

        output_path = args.output if args.output else os.path.splitext(args.input)[0] + "_tables.xlsx"
        extractor.save_to_excel(tables, output_path)

        # Save metadata to json
        metadata_path = "metadata.json"
        with open(metadata_path, "w") as f:
            json.dump(extractor.get_metadata(), f, indent=4)

        print(json.dumps({
            "status": "success",
            "output_file_path": os.path.abspath(output_path),
            "metadata": extractor.get_metadata()
        }, indent=4))

    except Exception as e:
        print(json.dumps({"status": "error", "message": str(e)}))
        sys.exit(1)

if __name__ == "__main__":
    main()
