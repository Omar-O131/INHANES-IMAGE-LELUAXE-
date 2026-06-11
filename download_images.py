import csv
import re
import time
from pathlib import Path

import pandas as pd
import requests
from PIL import Image


EXCEL_PATH = Path(r"C:\Users\oghan\OneDrive\Desktop\project\Item.xlsx")
SHEET_NAME = "Steve Madden Wallets"

ITEM_CODE_COLUMN = "Item Code"
ITEM_GROUP_COLUMN = "Item Group"
IMAGE_URL_COLUMN = "Image"

DOWNLOADED_DIR = Path(r"C:\Users\oghan\OneDrive\Desktop\project\downloaded_images")
TEMPLATED_DIR = Path(r"C:\Users\oghan\OneDrive\Desktop\project\templated_images")
REPORT_PATH = Path(r"C:\Users\oghan\OneDrive\Desktop\project\template_report.csv")
FAILED_REPORT_PATH = Path(r"C:\Users\oghan\OneDrive\Desktop\project\failed_urls.csv")

FINAL_WIDTH = 800
FINAL_HEIGHT = 800
BACKGROUND = (255, 255, 255)
MAX_WIDTH = 620
MAX_HEIGHT = 700
DOWNLOAD_RETRIES = 3
DOWNLOAD_TIMEOUT = 60

REQUEST_HEADERS = {
    "User-Agent": "Mozilla/5.0",
    "Accept": "image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8",
    "Referer": "https://leluxe.ps/",
}


def clean_name(name):
    name = str(name).strip()
    name = re.sub(r'[<>:"/\\|?*]+', "_", name)
    name = re.sub(r"\s+", " ", name)
    return name


def get_sheet_name(excel_path, expected_sheet_name):
    xls = pd.ExcelFile(excel_path)
    sheet_lookup = {sheet.strip(): sheet for sheet in xls.sheet_names}
    return sheet_lookup.get(expected_sheet_name.strip())


def get_extension_from_url(url):
    clean_url = str(url).split("?", 1)[0].lower()
    for ext in [".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp"]:
        if clean_url.endswith(ext):
            return ext
    return ".png"


def ensure_directories():
    DOWNLOADED_DIR.mkdir(parents=True, exist_ok=True)
    TEMPLATED_DIR.mkdir(parents=True, exist_ok=True)


def make_unique_path(path):
    if not path.exists():
        return path

    counter = 2
    while True:
        candidate = path.with_name(f"{path.stem}_{counter}{path.suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def download_with_retries(url, destination):
    last_error = None

    for attempt in range(1, DOWNLOAD_RETRIES + 1):
        try:
            response = requests.get(
                url,
                headers=REQUEST_HEADERS,
                timeout=DOWNLOAD_TIMEOUT,
            )
            response.raise_for_status()
            destination.write_bytes(response.content)
            return
        except Exception as exc:
            last_error = exc
            if attempt < DOWNLOAD_RETRIES:
                time.sleep(1)

    raise last_error


def open_image(path):
    with Image.open(path) as img:
        return img.convert("RGBA")


def resize_to_fit(image):
    width, height = image.size
    if width <= 0 or height <= 0:
        raise ValueError("Invalid image dimensions")

    scale = min(MAX_WIDTH / width, MAX_HEIGHT / height)
    new_width = max(1, int(round(width * scale)))
    new_height = max(1, int(round(height * scale)))
    return image.resize((new_width, new_height), Image.LANCZOS)


def create_template_image(downloaded_image_path, templated_image_path):
    original_img = open_image(downloaded_image_path)
    fitted_img = resize_to_fit(original_img)

    canvas = Image.new("RGBA", (FINAL_WIDTH, FINAL_HEIGHT), BACKGROUND + (255,))
    paste_x = (FINAL_WIDTH - fitted_img.width) // 2
    paste_y = (FINAL_HEIGHT - fitted_img.height) // 2

    if fitted_img.mode == "RGBA":
        canvas.alpha_composite(fitted_img, (paste_x, paste_y))
    else:
        canvas.paste(fitted_img, (paste_x, paste_y))

    canvas.convert("RGB").save(templated_image_path, format="PNG")
    return "original_only"


def write_csv(path, header, rows):
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        writer.writerows(rows)


def main():
    ensure_directories()

    actual_sheet_name = get_sheet_name(EXCEL_PATH, SHEET_NAME)
    if actual_sheet_name is None:
        raise ValueError(f"Sheet not found: {SHEET_NAME}")

    df = pd.read_excel(EXCEL_PATH, sheet_name=actual_sheet_name)
    df.columns = df.columns.str.strip()

    required_columns = [ITEM_CODE_COLUMN, ITEM_GROUP_COLUMN, IMAGE_URL_COLUMN]
    for column_name in required_columns:
        if column_name not in df.columns:
            raise ValueError(f"Missing column: {column_name}")

    report_rows = []
    failed_rows = []
    success_count = 0
    skipped_count = 0
    failed_count = 0

    for index, row in df.iterrows():
        excel_row = index + 2
        item_code = clean_name(row.get(ITEM_CODE_COLUMN, ""))
        item_group = clean_name(row.get(ITEM_GROUP_COLUMN, ""))
        image_url = str(row.get(IMAGE_URL_COLUMN, "")).strip()

        if not item_code:
            item_code = f"row_{excel_row}"
        if not item_group:
            item_group = "No Group"

        downloaded_path = ""
        templated_path = ""
        processing_mode = ""
        status = ""
        error_message = ""
        downloaded_file_path = None
        templated_file_path = None

        if not image_url or image_url.lower() == "nan":
            processing_mode = "skipped"
            status = "skipped"
            error_message = "Image URL is empty"
            skipped_count += 1
        else:
            try:
                download_group_dir = DOWNLOADED_DIR / item_group
                template_group_dir = TEMPLATED_DIR / item_group
                download_group_dir.mkdir(parents=True, exist_ok=True)
                template_group_dir.mkdir(parents=True, exist_ok=True)

                original_ext = get_extension_from_url(image_url)
                downloaded_file_path = make_unique_path(download_group_dir / f"{item_code}{original_ext}")
                templated_file_path = make_unique_path(template_group_dir / f"{item_code}.png")

                download_with_retries(image_url, downloaded_file_path)
                processing_mode = create_template_image(downloaded_file_path, templated_file_path)

                downloaded_path = str(downloaded_file_path)
                templated_path = str(templated_file_path)
                status = "success"
                success_count += 1
            except Exception as exc:
                downloaded_path = str(downloaded_file_path) if downloaded_file_path else ""
                templated_path = str(templated_file_path) if templated_file_path else ""
                processing_mode = "failed"
                status = "failed"
                error_message = str(exc)
                failed_count += 1
                failed_rows.append([excel_row, item_code, item_group, image_url, error_message])

        print(
            f"Excel Row: {excel_row} | "
            f"Item Code: {item_code} | "
            f"Image URL: {image_url} | "
            f"Downloaded Path: {downloaded_path} | "
            f"Templated Path: {templated_path} | "
            f"Processing Mode: {processing_mode} | "
            f"Status: {status}"
        )

        report_rows.append([
            excel_row,
            item_code,
            item_group,
            image_url,
            downloaded_path,
            templated_path,
            processing_mode,
            status,
            error_message,
        ])

    write_csv(
        REPORT_PATH,
        [
            "Excel Row",
            "Item Code",
            "Item Group",
            "Image URL",
            "Downloaded Image Path",
            "Templated Image Path",
            "Processing Mode",
            "Status",
            "Error Message",
        ],
        report_rows,
    )

    write_csv(
        FAILED_REPORT_PATH,
        [
            "Excel Row",
            "Item Code",
            "Item Group",
            "Image URL",
            "Error Message",
        ],
        failed_rows,
    )

    print(f"Total rows: {len(df)}")
    print(f"Success: {success_count}")
    print(f"Skipped: {skipped_count}")
    print(f"Failed: {failed_count}")
    print(f"Report path: {REPORT_PATH}")
    print(f"Failed report path: {FAILED_REPORT_PATH}")


if __name__ == "__main__":
    main()
