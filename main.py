import os
import shutil
import pandas as pd
from pptx import Presentation
from io import BytesIO
import zipfile
import tempfile


class PPTXExtractor:
    def __init__(self, pptx_path):
        self.pptx_path = pptx_path
        self.output_folder = f"{self.pptx_path}_extracted"
        self.prs = Presentation(pptx_path)
        self._setup_folders()
        
    def _setup_folders(self):
        if os.path.exists(self.output_folder):
            shutil.rmtree(self.output_folder)
        os.makedirs(self.output_folder)

        self.text_folder = os.path.join(self.output_folder, "Text")
        self.images_folder = os.path.join(self.output_folder, "Images")
        self.media_folder = os.path.join(self.output_folder, "Media")
        self.tables_folder = os.path.join(self.output_folder, "Tables")
        self.charts_folder = os.path.join(self.output_folder, "Charts")

        for folder in [
            self.text_folder, self.images_folder, self.media_folder, 
            self.tables_folder, self.charts_folder
        ]:
            os.makedirs(folder, exist_ok=True)
    
    def extract_text(self, slide, slide_num):
        slide_text = [shape.text.strip() for shape in slide.shapes if hasattr(shape, "text") and shape.text.strip()]
        text_file_path = os.path.join(self.text_folder, f"slide_{slide_num}.txt")
        with open(text_file_path, "w", encoding="utf-8") as text_file:
            text_file.write("\n\n".join(slide_text))
    
    def extract_images(self, slide, slide_num):
        for j, shape in enumerate(slide.shapes):
            if hasattr(shape, "image"):
                image = shape.image
                image_bytes = BytesIO(image.blob)
                img_format = image.ext if image.ext in ["png", "jpg", "jpeg"] else "png"
                img_path = os.path.join(self.images_folder, f"slide_{slide_num}_img_{j}.{img_format}")
                with open(img_path, "wb") as img_file:
                    img_file.write(image_bytes.getvalue())
    
    def extract_tables(self, slide, slide_num):
        for j, shape in enumerate(slide.shapes):
            if shape.has_table:
                table_data = [[cell.text.strip() for cell in row.cells] for row in shape.table.rows]
                table_df = pd.DataFrame(table_data)
                table_csv_path = os.path.join(self.tables_folder, f"slide_{slide_num}_table_{j}.csv")
                table_df.to_csv(table_csv_path, index=False, encoding="utf-8")

    def extract_charts(self):
        """Extract Charts from the PPTX archive."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            # Extract from original PPTX without renaming
            with zipfile.ZipFile(self.pptx_path, "r") as pptx_zip:
                files = [f for f in pptx_zip.namelist()
                        if f.startswith("ppt/embeddings/") and
                        f.split(".")[-1].lower() in {"xlsx"}]
                for file in files:
                    pptx_zip.extract(file, tmp_dir)
                    source_path = os.path.join(tmp_dir, file)
                    # Convert XLSX to CSV
                    df = pd.read_excel(source_path, sheet_name=None)  # Load all sheets
                    for sheet_name, sheet_df in df.items():
                        filename = f"chart_{os.path.basename(file).replace('.xlsx', f'_{sheet_name}.csv')}"
                        dest_path = os.path.join(self.charts_folder, filename)
                        sheet_df.to_csv(dest_path, index=False)
                        # print(f"Converted and saved: {filename}")

    def extract_media(self):
        """Extract video and audio files from the PPTX archive."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            # Extract from original PPTX without renaming
            with zipfile.ZipFile(self.pptx_path, "r") as pptx_zip:
                media_files = [f for f in pptx_zip.namelist()
                              if f.startswith("ppt/media/") and
                              f.split(".")[-1].lower() in {"mp4", "avi", "wmv", "mp3", "wav", "m4a"}]
                for media_file in media_files:
                    # Preserve original directory structure
                    pptx_zip.extract(media_file, tmp_dir)
                    source_path = os.path.join(tmp_dir, media_file)
                    # Create unique filename with slide context
                    filename = f"media_{os.path.basename(media_file)}"
                    dest_path = os.path.join(self.media_folder, filename)
                    shutil.move(source_path, dest_path)
                    # print(f"Extracted media file: {filename}")
    
    def extract_all(self):
        for i, slide in enumerate(self.prs.slides, start=1):
            self.extract_text(slide, i)
            self.extract_images(slide, i)
            self.extract_tables(slide, i)
        self.extract_charts()
        self.extract_media()
        # print(f"Extraction completed! Check '{self.output_folder}' for results.")


if __name__ == "__main__":
    pptx_file = "sample.pptx"  # Path to your PPTX file
    extractor = PPTXExtractor(pptx_file)
    extractor.extract_all()