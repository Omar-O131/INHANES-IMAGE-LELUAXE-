# projent_raname_inhanes_image

A Python project for downloading product images from an Excel sheet, processing them into 800x800 PNG gallery assets, and generating a static HTML gallery.

## Project structure

- `download_images.py` — downloads images from URLs listed in `Item.xlsx`, cleans names, resizes and templates them, and writes reports.
- `generate_gallery.py` — reads the same Excel sheet and generates `index.html` based on available templated images.
- `Item.xlsx` — source Excel file with the product list.
- `index.html` — generated gallery output.
- `style.css` — custom gallery styling.

## Usage

1. Install Python dependencies:

```bash
pip install pandas requests pillow openpyxl
```

2. Confirm that `Item.xlsx` exists in the project root and that the sheet name and column names match the values in the scripts.

3. Run the download script:

```bash
python download_images.py
```

4. Run the gallery generator:

```bash
python generate_gallery.py
```

5. Open `index.html` in a browser.

## GitHub and contact

- Repository: https://github.com/Omar-O131/projent_raname_inhanes_image
- Author: [Omar-O131](https://github.com/Omar-O131)
- Email: omartahaghannam@gmail.com

## Notes

The project currently uses absolute paths in the scripts. Update `EXCEL_PATH`, `PROJECT_ROOT`, and directory constants if you move the project folder.
