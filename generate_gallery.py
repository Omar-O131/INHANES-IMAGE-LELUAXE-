from html import escape
from pathlib import Path

from openpyxl import load_workbook


PROJECT_ROOT = Path(r"C:\Users\oghan\OneDrive\Desktop\project")
EXCEL_PATH = PROJECT_ROOT / "Item.xlsx"
SHEET_NAME = "Steve Madden Wallets"
IMAGES_DIR = PROJECT_ROOT / "templated_images" / "Steve Madden Wallets"
OUTPUT_HTML = PROJECT_ROOT / "index.html"
OUTPUT_CSS = PROJECT_ROOT / "style.css"

ITEM_CODE_COLUMN = "Item Code"
ITEM_GROUP_COLUMN = "Item Group"
IMAGE_COLUMN = "Image" 


TITLE = "Nine West Product Gallery"
CSS_FILE = "style.css"


HTML_TEMPLATE = """<!DOCTYPE html>s
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{title}</title>
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet" integrity="sha384-QWTKZyjpPEjISv5WaRU9OFeRpok6YctnYmDr5pNlyT2bRjXh0JMhjY6hW+ALEwIH" crossorigin="anonymous">
  <link rel="stylesheet" href="{css_file}">
</head>
<body>
  <div class="gallery-shell">
    <div class="container py-4 py-lg-5">
      <div class="gallery-header mx-auto mb-4 mb-lg-5">
        <div class="text-center">
          <p class="eyebrow mb-2">Excel Ordered Gallery</p>
          <h1 class="gallery-title mb-3">{title}</h1>
          <p class="gallery-subtitle mb-4">Products are shown in the exact same order as the <strong>Nine West</strong> sheet in <code>Item.xlsx</code>.</p>
        </div>

        <div class="summary-grid mb-4">
          <div class="summary-card">
            <span class="summary-label">Total Excel Rows</span>
            <strong class="summary-value">{total_rows}</strong>
          </div>
          <div class="summary-card">
            <span class="summary-label">Images Found</span>
            <strong class="summary-value summary-found">{images_found}</strong>
          </div>
          <div class="summary-card">
            <span class="summary-label">Images Missing</span>
            <strong class="summary-value summary-missing">{images_missing}</strong>
          </div>
        </div>

        <div class="search-wrap mx-auto">
          <input
            type="search"
            id="gallerySearch"
            class="form-control form-control-lg search-input"
            placeholder="Search by Item Code"
            aria-label="Search by Item Code"
          >
        </div>
      </div>

      <div id="galleryGrid" class="row g-3 g-lg-4">
{cards}
      </div>

      <div id="emptyState" class="empty-state d-none">
        <div class="empty-state-box">
          <h2 class="h5 mb-2">No matching products</h2>
          <p class="mb-0">Try a different item code in the search box.</p>
        </div>
      </div>
    </div>
  </div>

  <script>
    (function () {{
      const searchInput = document.getElementById("gallerySearch");
      const cards = Array.from(document.querySelectorAll(".product-card-col"));
      const emptyState = document.getElementById("emptyState");

      function applyFilter() {{
        const query = searchInput.value.trim().toLowerCase();
        let visibleCount = 0;

        cards.forEach((card) => {{
          const itemCode = card.dataset.itemCode;
          const matches = itemCode.includes(query);
          card.classList.toggle("d-none", !matches);
          if (matches) {{
            visibleCount += 1;
          }}
        }});

        emptyState.classList.toggle("d-none", visibleCount !== 0);
      }}

      searchInput.addEventListener("input", applyFilter);
    }})();
  </script>
</body>
</html>
"""


FOUND_CARD_TEMPLATE = """        <div class="col-6 col-md-4 col-xl-3 product-card-col" data-item-code="{item_code_lower}">
          <div class="card product-card h-100 border-0">
            <div class="card-topline">
              <span class="row-badge">Row {excel_row}</span>
              <span class="status-badge status-found">Image found</span>
            </div>
            <div class="product-image-wrap">
              <img src="{image_path}" class="product-image" alt="{item_code}">
            </div>
            <div class="card-body">
              <p class="row-meta mb-1">Row {excel_row}</p>
              <div class="item-code-label">Item Code</div>
              <div class="item-code">{item_code}</div>
            </div>
          </div>
        </div>"""


MISSING_CARD_TEMPLATE = """        <div class="col-6 col-md-4 col-xl-3 product-card-col" data-item-code="{item_code_lower}">
          <div class="card product-card product-card-missing h-100 border-0">
            <div class="card-topline">
              <span class="row-badge">Row {excel_row}</span>
              <span class="status-badge status-missing">Image missing</span>
            </div>
            <div class="product-image-wrap product-image-missing">
              <div class="missing-image-box">
                <div class="missing-icon">!</div>
                <div class="missing-title">Image missing</div>
                <div class="missing-path">{expected_path}</div>
              </div>
            </div>
            <div class="card-body">
              <p class="row-meta mb-1">Row {excel_row}</p>
              <div class="item-code-label">Item Code</div>
              <div class="item-code">{item_code}</div>
            </div>
          </div>
        </div>"""


STYLE_CONTENT = """body {
  margin: 0;
  font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;
  background: #eef1f4;
  color: #1f2933;
}

.gallery-shell {
  min-height: 100vh;
  background:
    radial-gradient(circle at top left, rgba(255, 255, 255, 0.9), transparent 30%),
    linear-gradient(180deg, #f7f8fa 0%, #edf1f4 100%);
}

.gallery-header {
  max-width: 980px;
}

.eyebrow {
  display: inline-block;
  padding: 0.35rem 0.75rem;
  border-radius: 999px;
  background: rgba(255, 255, 255, 0.88);
  color: #6b7280;
  font-size: 0.8rem;
  font-weight: 700;
  letter-spacing: 0.14em;
  text-transform: uppercase;
}

.gallery-title {
  font-size: clamp(2rem, 4vw, 3.4rem);
  font-weight: 700;
  letter-spacing: -0.04em;
}

.gallery-subtitle {
  color: #667085;
  font-size: 1rem;
}

.summary-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 1rem;
}

.summary-card {
  padding: 1rem 1.1rem;
  border-radius: 20px;
  background: rgba(255, 255, 255, 0.94);
  box-shadow: 0 8px 24px rgba(15, 23, 42, 0.05);
  text-align: center;
}

.summary-label {
  display: block;
  margin-bottom: 0.35rem;
  color: #667085;
  font-size: 0.86rem;
  font-weight: 600;
  text-transform: uppercase;
  letter-spacing: 0.08em;
}

.summary-value {
  font-size: 1.8rem;
  font-weight: 800;
  color: #101828;
}

.summary-found {
  color: #0f766e;
}

.summary-missing {
  color: #b42318;
}

.search-wrap {
  max-width: 520px;
}

.search-input {
  border: 1px solid rgba(148, 163, 184, 0.4);
  border-radius: 999px;
  padding-left: 1.25rem;
  padding-right: 1.25rem;
  background: rgba(255, 255, 255, 0.96);
  box-shadow: 0 10px 30px rgba(15, 23, 42, 0.06);
}

.search-input:focus {
  border-color: #cbd5e1;
  box-shadow: 0 0 0 0.25rem rgba(203, 213, 225, 0.35);
}

.product-card {
  border-radius: 24px;
  background: rgba(255, 255, 255, 0.96);
  box-shadow: 0 8px 24px rgba(15, 23, 42, 0.05);
  overflow: hidden;
}

.product-card-missing {
  background: linear-gradient(180deg, rgba(255, 247, 237, 0.95) 0%, rgba(255, 255, 255, 0.96) 100%);
  outline: 2px solid rgba(180, 35, 24, 0.12);
}

.card-topline {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 0.75rem;
  padding: 1rem 1rem 0;
}

.row-badge,
.status-badge {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border-radius: 999px;
  padding: 0.35rem 0.7rem;
  font-size: 0.76rem;
  font-weight: 700;
  letter-spacing: 0.04em;
}

.row-badge {
  background: #eef2f6;
  color: #475467;
}

.status-found {
  background: rgba(15, 118, 110, 0.12);
  color: #0f766e;
}

.status-missing {
  background: rgba(180, 35, 24, 0.12);
  color: #b42318;
}

.product-image-wrap {
  display: flex;
  align-items: center;
  justify-content: center;
  aspect-ratio: 1 / 1;
  padding: 1.25rem;
  background: #f8fafc;
}

.product-image {
  max-width: 100%;
  max-height: 100%;
  object-fit: contain;
  display: block;
}

.product-image-missing {
  background: repeating-linear-gradient(
    -45deg,
    #fff3f1,
    #fff3f1 14px,
    #ffe7e3 14px,
    #ffe7e3 28px
  );
}

.missing-image-box {
  width: 100%;
  min-height: 100%;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  text-align: center;
  color: #b42318;
  padding: 1rem;
}

.missing-icon {
  width: 52px;
  height: 52px;
  border-radius: 50%;
  display: grid;
  place-items: center;
  background: rgba(180, 35, 24, 0.12);
  font-size: 1.5rem;
  font-weight: 800;
  margin-bottom: 0.8rem;
}

.missing-title {
  font-size: 1rem;
  font-weight: 800;
}

.missing-path {
  margin-top: 0.55rem;
  font-size: 0.8rem;
  line-height: 1.4;
  color: #7a271a;
  word-break: break-word;
}

.card-body {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  min-height: 120px;
  padding: 0.8rem 1rem 1.25rem;
  text-align: center;
}

.row-meta {
  color: #667085;
  font-size: 0.82rem;
  font-weight: 600;
}

.item-code-label {
  color: #667085;
  font-size: 0.76rem;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.08em;
}

.item-code {
  text-align: center;
  font-size: 0.98rem;
  font-weight: 800;
  color: #243041;
  letter-spacing: 0.04em;
  word-break: break-word;
}

.empty-state {
  padding: 3rem 0 1rem;
}

.empty-state-box {
  max-width: 420px;
  margin: 0 auto;
  padding: 2rem;
  text-align: center;
  border-radius: 24px;
  background: rgba(255, 255, 255, 0.9);
  color: #667085;
  box-shadow: 0 8px 24px rgba(15, 23, 42, 0.05);
}

@media (max-width: 767.98px) {
  .summary-grid {
    grid-template-columns: 1fr;
  }
}

@media (max-width: 575.98px) {
  .product-card {
    border-radius: 18px;
  }

  .card-topline {
    flex-direction: column;
    align-items: flex-start;
    padding: 0.85rem 0.85rem 0;
  }

  .product-image-wrap {
    padding: 0.9rem;
  }

  .card-body {
    min-height: 108px;
    padding: 0.75rem 0.8rem 1rem;
  }

  .item-code {
    font-size: 0.88rem;
  }
}
"""


def clean_cell_text(value):
    if value is None:
        return ""

    text = str(value).strip()
    if text.lower() == "nan":
        return ""

    return text


def get_column_indexes(worksheet):
    headers = {}

    for column_index, cell in enumerate(worksheet[1], start=1):
        header_text = clean_cell_text(cell.value)
        if header_text and header_text not in headers:
            headers[header_text] = column_index

    missing_columns = []
    for column_name in (ITEM_CODE_COLUMN, ITEM_GROUP_COLUMN, IMAGE_COLUMN):
        if column_name not in headers:
            missing_columns.append(column_name)

    if missing_columns:
        raise ValueError(
            f"Missing required column(s) in sheet '{SHEET_NAME}': {', '.join(missing_columns)}"
        )

    return headers


def read_excel_rows():
    workbook = load_workbook(EXCEL_PATH, data_only=True)
    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f"Sheet not found exactly as required: {SHEET_NAME}")

    worksheet = workbook[SHEET_NAME]
    column_indexes = get_column_indexes(worksheet)
    rows = []

    for excel_row in range(2, worksheet.max_row + 1):
        item_code = clean_cell_text(
            worksheet.cell(row=excel_row, column=column_indexes[ITEM_CODE_COLUMN]).value
        )
        item_group = clean_cell_text(
            worksheet.cell(row=excel_row, column=column_indexes[ITEM_GROUP_COLUMN]).value
        )
        image_value = clean_cell_text(
            worksheet.cell(row=excel_row, column=column_indexes[IMAGE_COLUMN]).value
        )

        if not item_code and not item_group and not image_value:
            continue

        rows.append(
            {
                "excel_row": excel_row,
                "item_code": item_code,
                "item_group": item_group,
            }
        )

    return rows


def build_cards(rows):
    cards = []
    images_found = 0
    images_missing = 0

    for row in rows:
        item_code = row["item_code"] or f"row_{row['excel_row']}"
        expected_image = IMAGES_DIR / f"{item_code}.png"
        relative_path = expected_image.relative_to(PROJECT_ROOT).as_posix()

        if expected_image.exists():
            images_found += 1
            cards.append(
                FOUND_CARD_TEMPLATE.format(
                    excel_row=row["excel_row"],
                    item_code=escape(item_code),
                    item_code_lower=escape(item_code.lower()),
                    image_path=escape(relative_path),
                )
            )
        else:
            images_missing += 1
            cards.append(
                MISSING_CARD_TEMPLATE.format(
                    excel_row=row["excel_row"],
                    item_code=escape(item_code),
                    item_code_lower=escape(item_code.lower()),
                    expected_path=escape(relative_path),
                )
            )

    return "\n".join(cards), images_found, images_missing


def write_style_file():
    OUTPUT_CSS.write_text(STYLE_CONTENT, encoding="utf-8")


def generate_index_html():
    rows = read_excel_rows()
    cards_html, images_found, images_missing = build_cards(rows)

    html = HTML_TEMPLATE.format(
        title=escape(TITLE),
        css_file=escape(CSS_FILE),
        total_rows=len(rows),
        images_found=images_found,
        images_missing=images_missing,
        cards=cards_html,
    )

    OUTPUT_HTML.write_text(html, encoding="utf-8")
    return len(rows), images_found, images_missing


def main():
    if not IMAGES_DIR.exists():
        raise FileNotFoundError(f"Images folder not found: {IMAGES_DIR}")

    write_style_file()
    total_rows, images_found, images_missing = generate_index_html()
    print(
        f"Generated {OUTPUT_HTML} | "
        f"Total Excel rows: {total_rows} | "
        f"Images found: {images_found} | "
        f"Images missing: {images_missing}"
    )


if __name__ == "__main__":
    main()
