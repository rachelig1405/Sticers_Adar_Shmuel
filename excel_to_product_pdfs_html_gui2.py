import base64
import re
from pathlib import Path
from tkinter import Tk, Label, Entry, Button, filedialog, messagebox, StringVar
from tkinter.ttk import Progressbar

import pandas as pd
from jinja2 import Template
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook

# =========================
# שמות עמודות באקסל
# =========================
COL_SKU = " ITEM  NUMBER"          # מק"ט / קוד פנימי
COL_ITEM_NO = "STICKER ITEM NO"    # ITEM NO
COL_PCS = "OUTER"                  # PCS
COL_CBM = "CBM"                    # CBM
COL_BARCODE = "BARCODE"            # ברקוד EAN13 - 12/13 ספרות
COL_PHOTO = "PHOTO"                # נתיב תמונת מוצר במחשב

LOGO_PATH = Path(__file__).parent / "לוגו.png"

def safe_name(value: str) -> str:
    value = str(value).strip()
    value = re.sub(r'[\\/:*?"<>|]', "_", value)
    return value or "item"


def val(row, col, default=""):
    if col in row and pd.notna(row[col]):
        value = row[col]
        if isinstance(value, float) and value.is_integer():
            value = int(value)
        return str(value).strip()
    return default


def clean_digits(value: str) -> str:
    if value is None:
        return ""
    value = str(value).strip()
    if value.endswith(".0"):
        value = value[:-2]
    return re.sub(r"\D", "", value)


def local_file_to_data_uri(path_value: str) -> str:
    if not path_value:
        return ""

    path = Path(str(path_value).strip().strip('"'))
    if not path.exists():
        return ""

    ext = path.suffix.lower().replace(".", "")
    if ext == "jpg":
        ext = "jpeg"
    if ext not in ["png", "jpeg", "webp", "gif"]:
        ext = "png"

    data = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:image/{ext};base64,{data}"
def get_logo_data_uri():
    logo_path = Path(__file__).parent / "לוגו.jpeg"
    return local_file_to_data_uri(str(logo_path))

def barcode_url(barcode_value: str) -> str:
    digits = clean_digits(barcode_value)
    return f"https://barcode.tec-it.com/barcode.ashx?data={digits}&code=EAN13"


def html_to_pdf(html: str, output_pdf: Path):
    output_pdf.parent.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        page.set_content(html, wait_until="networkidle")
        page.pdf(
            path=str(output_pdf),
            print_background=True,
            prefer_css_page_size=True
        )
        browser.close()
def extract_excel_images_by_sku(excel_path: Path, output_folder: Path):
    wb = load_workbook(excel_path)
    ws = wb.active

    output_folder.mkdir(parents=True, exist_ok=True)

    image_map = {}

    # עמודת המק"ט אצלך היא A
    sku_column = 1

    for img in ws._images:
        anchor = img.anchor._from
        excel_row = anchor.row + 1

        sku = ws.cell(row=excel_row, column=sku_column).value
        if not sku:
            continue

        sku = safe_name(str(sku).replace(".0", ""))

        img_path = output_folder / f"{sku}.png"

        with open(img_path, "wb") as f:
            f.write(img._data())

        image_map[sku] = img_path

    return image_map


CARTON_HTML = """
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  @page {
    size: 1100px 780px;
    margin: 0;
  }
  

  body{
    margin:0;
    padding:0;
    width:1100px;
    height:780px;
    font-family:Arial, sans-serif;
    direction:ltr;
    background:white;
  }

  .page{
    width:1100px;
    height:780px;
    position:relative;
    padding:25px 45px;
    box-sizing:border-box;
  }

  .top{
    height:220px;
    position:relative;
  }

.product{
    position:absolute;
    top:35px;
    left:260px;
    width:260px;
    height:180px;
    object-fit:contain;
    z-index:2;
}

.logo{
    position:absolute;
    top:35px;
    left:560px;
    width:260px;
    height:180px;
    object-fit:contain;
    transform:none;
    z-index:1;
}

  .logo-text{
    position:absolute;
    top:62px;
    left:58%;
    transform:translateX(-50%);
    text-align:center;
    font-family:Arial, sans-serif;
  }

  .logo-main{
    font-size:58px;
    font-weight:bold;
    color:#1e73be;
    letter-spacing:1px;
  }

  .logo-sub{
    font-size:20px;
    font-weight:bold;
    color:#1e73be;
  }

  .bsd{
    position:absolute;
    top:10px;
    right:20px;
    font-size:34px;
    font-weight:bold;
    direction:rtl;
    z-index:100;
  }

  .item-row{
    position:absolute;
    top:335px;
    left:95px;
    font-size:70px;
    font-weight:400;
    white-space:nowrap;
  }

  .item-value{
    display:inline-block;
    min-width:420px;
    text-align:center;
    border-bottom:3px solid #000;
    margin-left:25px;
  }

  .pcs-row{
    position:absolute;
    top:455px;
    left:95px;
    font-size:68px;
    font-weight:400;
  }

  .pcs-value{
    display:inline-block;
    min-width:190px;
    text-align:center;
    border-bottom:3px solid #000;
    margin-left:60px;
  }

  .cbm-row{
    position:absolute;
    top:570px;
    left:95px;
    font-size:68px;
    font-weight:400;
  }

  .cbm-value{
    display:inline-block;
    min-width:260px;
    text-align:center;
    border-bottom:3px solid #000;
    margin-left:25px;
  }

  .barcode{
    position:absolute;
    top:455px;
    right:90px;
    width:360px;
    height:auto;
  }

  .bottom-code{
    position:absolute;
    bottom:40px;
    left:100px;
    font-size:70px;
    font-weight:400;
  }
</style>
</head>
<body>
<div class="page">

  <div class="top">
    <div class="bsd">בס"ד</div>

    {% if photo_data %}
      <img src="{{ photo_data }}" class="product">
    {% endif %}

   <img src="{{logo}}" class="logo">
  </div>

  <div class="item-row">
    ITEM NO:<span class="item-value">{{ item_no }}</span>
  </div>

  <div class="pcs-row">
    PCS:<span class="pcs-value">{{ pcs }}</span>
  </div>

  <div class="cbm-row">
    CBM:<span class="cbm-value">{{ cbm }}</span>
  </div>

  <img src="{{ barcode_url }}" class="barcode">

  <div class="bottom-code">{{ sku }}</div>

</div>
</body>
</html>
"""


BARCODES_84_HTML = """
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  @page {
    size: A4 portrait;
    margin: 3.2mm;
  }

  html, body {
    margin: 0;
    padding: 0;
    background: #ffffff;
    font-family: Arial, Helvetica, sans-serif;
  }

  .page {
    width: 203.6mm;
    height: 290.6mm;
    display: grid;
    grid-template-columns: repeat(6, 1fr);
    grid-template-rows: repeat(14, 1fr);
    column-gap: 1.1mm;
    row-gap: 0.55mm;
    box-sizing: border-box;
    overflow: hidden;
  }

  .label {
    width: 100%;
    height: 100%;
    text-align: center;
    box-sizing: border-box;
    overflow: hidden;
    padding-top: 0.25mm;
  }

  .item{
    font-size:10px;
    font-weight:400;
    line-height:1.1;
    white-space:nowrap;
    margin-bottom:1mm;
  }

  .barcode{
    width:25mm;
    height:12mm;
    object-fit:fill;
    display:block;
    margin:0 auto;
  }

  .sku{
    font-size:9px;
    font-weight:400;
    line-height:1.1;
    direction:ltr;
    margin-top:0.5mm;
    white-space:nowrap;
    text-align:center;
  }
</style>
</head>

<body>
  <div class="page">
    {% for i in range(84) %}
      <div class="label">
        <div class="item">ITEM NO:{{ item_no }}</div>
        <img class="barcode" src="{{ barcode_url }}">
        <div class="sku">{{ sku }} מק&quot;ט</div>
      </div>
    {% endfor %}
  </div>
</body>
</html>
"""


WARNING_HTML = """
<!DOCTYPE html>
<html dir="rtl">
<head>
<meta charset="utf-8">
<style>
@page {
  size: A4 landscape;
  margin: 4mm;
}

html, body {
  margin: 0;
  padding: 0;
  font-family: Arial, Helvetica, sans-serif;
  direction: rtl;
  color: #000;
  background:#fff;
}

.wrapper {
  width: 100%;
  height: 190mm;
  border: 3px solid #000;
  box-sizing: border-box;
  display: flex;
  padding: 10px 15px;
  overflow:hidden;
}

.right {
  width: 42%;
  padding-left: 18px;
  box-sizing: border-box;
  font-size: 25px;
  line-height: 1.35;
}

.left {
  width: 58%;
  box-sizing: border-box;
  font-size: 22px;
  line-height: 1.33;
}

.title {
  font-weight: bold;
  text-align: center;
  font-size: 25px;
  margin-bottom: 4px;
}

.bold {
  font-weight: bold;
}

.warning-title {
  font-weight: bold;
  font-size: 25px;
  text-align: center;
  margin: 6px 0;
}

.barcode-box {
  border: 4px solid #000;
  margin-top: 18px;
  padding: 10px 12px 8px;
  text-align: center;
  direction: ltr;
}

.item {
  font-size: 42px;
  line-height: 1;
  margin-bottom: 4px;
}

.barcode {
  width: 92%;
  height: 95px;
  object-fit: fill;
  display: block;
  margin: 0 auto;
}

.sku {
  font-size: 40px;
  line-height: 1.05;
  direction: rtl;
  margin-top: 4px;
}

ul {
  margin: 0;
  padding-right: 26px;
}

li {
  margin-bottom: 2px;
}

.section-title {
  font-weight: bold;
  text-align: center;
  font-size: 25px;
  margin: 8px 0 2px;
}
</style>
</head>

<body>
<div class="wrapper">

  <div class="right">
    <div>
      <span class="bold">יבואן:</span>
      שלום בן משה 26 בע"מ. ח.פ. 517009221
    </div>
    <div>
      <span class="bold">כתובת:</span>
      כפר מסריק&nbsp;&nbsp;
      <br/>
      <span class="bold">טלפון:</span> 077-2626260
    </div>

    <div class="warning-title">סחורה סוג א' תוצרת סין</div>

    <div>
      <span class="bold">אזהרת חנק:</span>
      המוצר עלול להכיל חלקים קטנים וחדים-
      ולכן עלול לגרום לחנק! אין להכניס את המוצר לפה!
      הרחק ממקורות חום ואש!
    </div>

    <div>
      <span class="bold">גיל מומלץ:</span>
      לא לשימוש ילדים מתחת גיל 3.
    </div>

    <div style="text-align:center;font-weight:bold;font-size:30px;margin-top:6px;">
      יצרן: B.T.F
    </div>

    <div class="barcode-box">
      <div class="item">ITEM NO: {{ item_no }}</div>
      <img class="barcode" src="{{ barcode_url }}">
      <div class="sku">{{ sku }} :מק&quot;ט</div>
    </div>
  </div>

  <div class="left">
    <div class="title">אזהרות והוראות</div>
    <ul>
      <li>יש להסיר ולהרחיק את כל חומרי האריזה ושקיות הניילון מהישג ידם של ילדים ותינוקות לפני השימוש במוצר.</li>
      <li>השימוש במוצר בהשגחת מבוגר בלבד.</li>
      <li>לפני השימוש יש לבדוק את החיבורים, ברגים, רכיבים אלקטרוניים, סוללות ומטען במידה וקיימים במוצר.</li>
      <li>במידה ונמצא פגם, אין להשתמש במוצר טרם החלפתו.</li>
      <li>תכנים וצבעים עשויים להיות שונים מהמוצג באריזה.</li>
      <li>במוצרים המכילים צלילים: אין להצמיד לאוזן, עלול לגרום נזק לשמיעה.</li>
      <li>אין לכוון לעיניים או לפנים כדי להימנע מפגיעה. אין לכוון על בעלי חיים.</li>
    </ul>

    <div class="section-title">שימוש בטוח בסוללות</div>
    <ul>
      <li>אין להטעין סוללות לא נטענות.</li>
      <li>יש להטעין סוללות תחת השגחת מבוגר.</li>
      <li>אין לערבב סוגים שונים של סוללות יחד או סוללות חדשות עם ישנות.</li>
      <li>יש להשתמש רק בסוללות מאותו הסוג כמומלץ.</li>
      <li>יש להכניס בטריות בקוטביות הנכונה (+/-).</li>
      <li>יש להשתמש בסוללות אלקליין בלבד.</li>
      <li>אין להשליך בטריות לאש, מפני סכנת פיצוץ.</li>
      <li>אין לחשוף את הסוללות למגע עם מים ורטיבות.</li>
      <li>הרחק את הסוללות מהישג ידם של ילדים. הסוללות רעילות ועלולות לגרום לכוויה במקרה של בליעה.</li>
    </ul>
  </div>

</div>
</body>
</html>
"""


def render_templates(row, product_dir: Path, photo_data: str = ""):
    sku = val(row, COL_SKU)
    item_no = val(row, COL_ITEM_NO)
    pcs = val(row, COL_PCS)
    cbm = val(row, COL_CBM)
    barcode_value = val(row, COL_BARCODE)

    context = {
        "sku": sku,
        "item_no": item_no,
        "pcs": pcs,
        "cbm": cbm,
        "barcode": clean_digits(barcode_value),
        "barcode_url": barcode_url(barcode_value),
        "photo_data": photo_data,
        "range": range,
        "logo": local_file_to_data_uri(str(LOGO_PATH)),
    }

    html_to_pdf(Template(CARTON_HTML).render(**context), product_dir / f"{safe_name(sku)}_carton_label.pdf")
    html_to_pdf(Template(BARCODES_84_HTML).render(**context), product_dir / f"{safe_name(sku)}_84_barcodes.pdf")
    html_to_pdf(Template(WARNING_HTML).render(**context), product_dir / f"{safe_name(sku)}_warnings.pdf")


def process_excel(excel_path: str, output_root: str, progress_callback=None):
    excel_path = Path(excel_path)
    output_root = Path(output_root)
    output_root.mkdir(parents=True, exist_ok=True)

    # חילוץ כל התמונות מהאקסל מראש
    extracted_images_dir = output_root / "_excel_images"
    image_map = extract_excel_images_by_sku(excel_path, extracted_images_dir)

    df = pd.read_excel(excel_path)
    df.columns = [str(c) for c in df.columns]

    required = [COL_SKU, COL_ITEM_NO, COL_PCS, COL_CBM, COL_BARCODE]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError("חסרות עמודות באקסל: " + ", ".join(missing))

    total = len(df)

    for idx, row in df.iterrows():
        sku = val(row, COL_SKU)
        item_no = val(row, COL_ITEM_NO)

        clean_sku = safe_name(sku)
        folder_name = clean_sku or safe_name(item_no) or f"row_{idx+1}"

        product_dir = output_root / folder_name
        product_dir.mkdir(parents=True, exist_ok=True)

        # לוקח תמונה שחולצה לפי המק"ט
        photo_path = image_map.get(clean_sku)
        photo_data = local_file_to_data_uri(str(photo_path)) if photo_path else ""

        render_templates(row, product_dir, photo_data=photo_data)

        if progress_callback:
            progress_callback(idx + 1, total)


def run_gui():
    root = Tk()
    root.title("יצירת PDF למוצרים מאקסל - HTML")
    root.geometry("680x250")

    excel_var = StringVar()
    out_var = StringVar()

    def browse_excel():
        path = filedialog.askopenfilename(
            title="בחר קובץ Excel",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if path:
            excel_var.set(path)

    def browse_output():
        path = filedialog.askdirectory(title="בחר תיקיית יעד")
        if path:
            out_var.set(path)

    Label(root, text="נתיב קובץ Excel:").pack(anchor="w", padx=12, pady=(12, 0))
    Entry(root, textvariable=excel_var, width=90).pack(padx=12)
    Button(root, text="בחר קובץ Excel", command=browse_excel).pack(pady=4)

    Label(root, text="תיקיית יעד ליצירת תיקיות המוצרים:").pack(anchor="w", padx=12, pady=(8, 0))
    Entry(root, textvariable=out_var, width=90).pack(padx=12)
    Button(root, text="בחר תיקיית יעד", command=browse_output).pack(pady=4)

    progress = Progressbar(root, orient="horizontal", length=600, mode="determinate")
    progress.pack(pady=12)

    def update_progress(done, total):
        progress["maximum"] = total
        progress["value"] = done
        root.update_idletasks()

    def start():
        if not excel_var.get() or not out_var.get():
            messagebox.showerror("שגיאה", "צריך לבחור קובץ Excel ותיקיית יעד")
            return

        try:
            process_excel(excel_var.get(), out_var.get(), update_progress)
            messagebox.showinfo("הסתיים", "הקבצים נוצרו בהצלחה")
        except Exception as e:
            messagebox.showerror("שגיאה", str(e))

    Button(root, text="התחל יצירה", command=start, height=2, width=22).pack(pady=4)

    root.mainloop()


if __name__ == "__main__":
    run_gui()
