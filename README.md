# ComprehensivePPTXExtractor

A Python script that extracts content from a PowerPoint (`.pptx`) file into separate folders.

## What It Extracts

| Folder | Contents |
|---|---|
| `Text/` | One `.txt` file per slide |
| `Images/` | Pictures from slides |
| `Tables/` | Slide tables as `.csv` files |
| `Charts/` | Sheets from embedded `.xlsx` workbooks (such as chart data) as `.csv` files |
| `Media/` | Audio and video stored in the file (`.mp4`, `.avi`, `.wmv`, `.mp3`, `.wav`, `.m4a`) |

## Requirements

You need Python 3. Install the required packages:

```bash
pip install python-pptx pandas openpyxl
```

## How to Use

1. Place your presentation in the folder you run the script from.
2. Rename it to `sample.pptx`, or change `pptx_file` in `main.py`.
3. Run:

```bash
python main.py
```

The results are saved in `sample.pptx_extracted/`. The script prints no message when it finishes.

You can also use it in your own code:

```python
from main import PPTXExtractor

PPTXExtractor("presentation.pptx").extract_all()
```

## Good to Know

- **The output folder is deleted and recreated** as soon as `PPTXExtractor` is created. Move any files you want to keep out of it first.
- Text, images and tables inside grouped shapes are not extracted.
- Table text is saved in `Tables/`. The CSV files start with an extra row of column numbers.
- Images other than PNG and JPEG are given a `.png` extension but are not converted.
- Speaker notes are not extracted.
