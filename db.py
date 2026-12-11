# -*- coding: utf-8 -*-
"""Data layer for CCTV Category Manager (no UI code).

Same SQLite schema as the Kivy version, so an existing data/category.db
keeps working.
"""
import os
import re
import sqlite3
import json
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook

def clean_text(value):
    if value is None:
        return ""
    s = str(value).replace("\u200c", " ").replace("\xa0", " ")
    return re.sub(r"\s+", " ", s).strip()

def clean_code(value):
    s = clean_text(value)
    # Remove accidental Arabic/Persian diacritics such as the kasra-like mark
    # found in the sample code AHD-ِ205D283-2M.
    s = re.sub(r"[\u064B-\u065F\u0670]", "", s)
    return s.strip(" |")

def split_pipe_cell(value):
    s = clean_text(value)
    if not s:
        return []
    return [clean_text(x) for x in s.split("|") if clean_text(x)]

def extract_prefix(code):
    code = clean_code(code)
    if not code:
        return ""
    return clean_text(code.split("-", 1)[0]).upper()

def excel_number(value):
    """Coerce an Excel cell to a float, tolerating commas/zwnj/empty cells."""
    if value is None:
        return 0.0
    try:
        return float(value)
    except (ValueError, TypeError):
        try:
            return float(clean_text(value) or 0)
        except (ValueError, TypeError):
            return 0.0

def format_price(value):
    """Format a price in toman: no decimals, grouped in 3-digit sections."""
    try:
        v = int(round(float(value)))
    except (ValueError, TypeError):
        v = 0
    return f"{v:,}"


try:
    from jdatetime import GregorianToJalali

    def to_shamsi(dt=None):
        """Jalali date of dt (default: now), e.g. '1405/09/06'."""
        d = dt or datetime.now()
        j = GregorianToJalali(d.year, d.month, d.day)
        return f"{j.jyear:04d}/{j.jmonth:02d}/{j.jday:02d}"

except Exception:  # jdatetime missing -> fall back to Gregorian display
    def to_shamsi(dt=None):
        d = dt or datetime.now()
        return d.strftime("%Y/%m/%d")


def fa_digits(value):
    """Convert western digits to Persian digits (and , to the Persian comma)."""
    s = str(value)
    for d in "0123456789":
        s = s.replace(d, "۰۱۲۳۴۵۶۷۸۹"[int(d)])
    return s.replace(",", "٬")

def split_specifications(value):
    s = clean_text(value)
    if not s:
        return []
    # The workbook uses hyphens as separators between specification names.
    parts = re.split(r"\s*-\s*", s)
    return [clean_text(x) for x in parts if clean_text(x)]

class _CellValue:
    __slots__ = ("value",)
    def __init__(self, value):
        self.value = value

class _XlsSheet:
    """Expose an xlrd sheet with the same cell()/max_row API as an openpyxl sheet.

    xlrd (legacy .xls binary format) uses 0-based indexing while openpyxl's
    cell(row, col) is 1-based, so the adapter translates between the two.
    """
    def __init__(self, sheet):
        self._sheet = sheet
        self.max_row = sheet.nrows

    def cell(self, row, col):
        return _CellValue(self._sheet.cell_value(row - 1, col - 1))

def open_sheet(path):
    """Open the first sheet of an Excel workbook.

    Supports .xlsx/.xlsm via openpyxl and legacy .xls via xlrd. Returns
    (sheet, close) where sheet exposes the openpyxl-like cell()/max_row API
    and close() releases the underlying workbook.
    """
    if Path(path).suffix.lower() == ".xls":
        import xlrd
        book = xlrd.open_workbook(path)
        return _XlsSheet(book.sheet_by_index(0)), lambda: None
    wb = load_workbook(path, data_only=True, read_only=True)
    return wb[wb.sheetnames[0]], wb.close


def open_sheet_for_images(path):
    """Open an Excel workbook to access both data and images.

    Uses data_only=True so formula results are available, but does NOT use
    read_only mode so we can access drawing objects that contain embedded
    images. For .xls files, returns None since xlrd cannot extract images.
    """
    if Path(path).suffix.lower() == ".xls":
        return None, lambda: None
    
    try:
        # Load WITHOUT read_only to get drawings, BUT with data_only=True
        wb = load_workbook(path, data_only=True)  # No read_only, but keep calculated values
        ws = wb[wb.sheetnames[0]]
        
        def close():
            wb.close()
        
        return ws, close
    except Exception as e:
        print(f"Warning: Could not open workbook for images: {e}")
        return None, lambda: None


def find_category_rows(ws, source_path=None):
    """Find category-table rows from its own header, stopping at the next table.

    Extracts images from column D if available via openpyxl worksheet.
    Returns list of dicts with keys: prefix, name, code, specs, excel_row, image_path
    """
    rows = []
    in_category_table = False

    # Extract images from worksheet if possible (openpyxl only)
    image_map = {}
    try:
        import os
        pic_cat_dir = ensure_pic_cat_dir()

        # Try to get images - check multiple ways depending on openpyxl version
        img_objects = []

        # Method 1: Check _images attribute (older openpyxl)
        if hasattr(ws, '_images'):
            img_objects.extend(ws._images)

        # Method 2: Check drawings attribute (newer openpyxl)
        if hasattr(ws, '_drawings'):
            for drawing in ws._drawings:
                if hasattr(drawing, 'images'):
                    img_objects.extend(drawing.images)
                elif hasattr(drawing, '_images'):
                    img_objects.extend(drawing._images)

        # Method 3: Check for embedded images in various places
        if not img_objects and hasattr(ws, '_images'):
            img_objects = ws._images

        print(f"Found {len(img_objects)} image objects in category sheet")

        for img in img_objects:
            # Get the anchor cell reference
            anchor = getattr(img, 'anchor', None)
            if anchor is None:
                # Try different anchor names
                anchor = getattr(img, 'anchor2', None) or getattr(img, '_from', None)

            if anchor is None:
                continue

            # Different versions store anchors differently
            cell_ref = None
            if hasattr(anchor, '_from'):
                cell_ref = anchor._from
            elif hasattr(anchor, 'start'):
                cell_ref = anchor.start
            elif hasattr(anchor, '_to'):
                # For two-cell anchors, use the start
                cell_ref = anchor._from if hasattr(anchor, '_from') else None

            if cell_ref is None:
                continue

            col = getattr(cell_ref, 'col', None)
            row = getattr(cell_ref, 'row', None)

            if col is None or row is None:
                continue

            # Only process images from column D (col=3 in 0-based)
            if col != 3:
                continue

            # Convert to 1-based indexing and Excel column letter
            try:
                col_letter = chr(65 + col)
                cell_name = f"{col_letter}{row + 1}"
            except (ValueError, OverflowError):
                continue

            # Save the image to pic_cat directory with unique filename
            try:
                img_data = img._data()
                file_ext = getattr(img, 'extension', 'png')

                # Generate filename from category model name
                cat_name = extract_category_name(ws, row + 1)
                if cat_name:
                    filename = f"{cat_name}.{file_ext}"
                else:
                    filename = f"img_col{col}_row{row}.{file_ext}"
                filepath = os.path.join(pic_cat_dir, filename)

                if os.path.exists(filepath):
                    pass  # Already saved, skip
                else:
                    with open(filepath, 'wb') as f:
                        f.write(img_data)

                image_map[cell_name] = filepath
                print(f"Saved category image to {filepath} for cell {cell_name}")
            except Exception as e:
                print(f"Error saving category image: {e}")
    except Exception as e:
        print(f"Warning: Could not extract category images: {e}")

    for row_idx in range(1, ws.max_row + 1):
        b = clean_text(ws.cell(row_idx, 2).value)
        c = clean_text(ws.cell(row_idx, 3).value)
        if b == "دسته" and c == "نام دسته":
            in_category_table = True
            continue
        if not in_category_table:
            continue
        # Skip the next table's header row but keep reading subsequent rows.
        if b in ("مدل", "نوع") or (b == "ردیف" and c not in ("نام دسته", "")):
            continue
        code_parts = split_pipe_cell(ws.cell(row_idx, 2).value)
        code = clean_code(code_parts[0]) if code_parts else ""
        name = clean_text(ws.cell(row_idx, 3).value)
        specs = split_specifications(ws.cell(row_idx, 5).value)
        prefix = extract_prefix(code)

        # Check for image in column D (row_idx, 4)
        cell_name = f"D{row_idx}"
        image_path = image_map.get(cell_name, "")

        if prefix and name:
            rows.append({
                "prefix": prefix,
                "name": name,
                "code": code,
                "specs": specs,
                "excel_row": row_idx,
                "image_path": image_path,
            })
    return rows


def find_product_rows(ws, source_path=None):
    """Find product-table rows from its header, stopping at empty rows or next section.

    Expected header row (1-based): column B='مدل' (column C may be any label
    such as 'نوع', 'سنسور', 'برد' or 'تصویر'). The sheet may hold several
    such tables separated by empty rows; all of them are collected.
    Data columns (1-based):
      A: ردیف (row number)
      B: مدل (multi-line: model code, PCB, sensor, housing)
      C: سنسور / نوع
      D: تصویر (image or path)
      E: شرح (description/specs)
      F: قیمت مصرف/ ت (price)
    Returns (rows, invalid): rows are importable products; invalid lists
    rows that were skipped because they have no prefix or an empty model
    code, as dicts with keys: excel_row, model, reason.
    """
    rows = []
    invalid = []
    in_product_table = False
    header_row = None

    # Extract images from worksheet if possible (openpyxl only)
    image_map = {}
    try:
        import os
        pic_res_dir = ensure_pic_res_dir()
        
        # Try to get images - check multiple ways depending on openpyxl version
        img_objects = []
        
        # Method 1: Check _images attribute (older openpyxl)
        if hasattr(ws, '_images'):
            img_objects.extend(ws._images)
        
        # Method 2: Check drawings attribute (newer openpyxl)
        if hasattr(ws, '_drawings'):
            for drawing in ws._drawings:
                if hasattr(drawing, 'images'):
                    img_objects.extend(drawing.images)
                elif hasattr(drawing, '_images'):
                    img_objects.extend(drawing._images)
        
        # Method 3: Check for embedded images in various places
        if not img_objects and hasattr(ws, '_images'):
            img_objects = ws._images
        
        print(f"Found {len(img_objects)} image objects")
        
        for img in img_objects:
            # Get the anchor cell reference
            anchor = getattr(img, 'anchor', None)
            if anchor is None:
                # Try different anchor names
                anchor = getattr(img, 'anchor2', None) or getattr(img, '_from', None)
            
            if anchor is None:
                continue
            
            # Different versions store anchors differently
            cell_ref = None
            if hasattr(anchor, '_from'):
                cell_ref = anchor._from
            elif hasattr(anchor, 'start'):
                cell_ref = anchor.start
            elif hasattr(anchor, '_to'):
                # For two-cell anchors, use the start
                cell_ref = anchor._from if hasattr(anchor, '_from') else None
            
            if cell_ref is None:
                continue
                
            col = getattr(cell_ref, 'col', None)
            row = getattr(cell_ref, 'row', None)
            
            if col is None or row is None:
                continue
            
            # Only process images from column D (col=3 in 0-based)
            if col != 3:
                continue
            
            # Convert to 1-based indexing and Excel column letter
            try:
                col_letter = chr(65 + col)
                cell_name = f"{col_letter}{row + 1}"
            except (ValueError, OverflowError):
                continue
            
            # Save the image to pic_res directory with unique filename
            try:
                img_data = img._data()
                file_ext = getattr(img, 'extension', 'png')
                
                # Create a unique filename based on cell position
                                # Generate filename from product model name
                prod_name = extract_product_name(ws, row + 1)
                if prod_name:
                    filename = f"{prod_name}.{file_ext}"
                else:
                    filename = f"img_col{col}_row{row}.{file_ext}"
                filepath = os.path.join(pic_res_dir, filename)

                if os.path.exists(filepath):
                    pass  # Already saved, skip
                else:
                    with open(filepath, 'wb') as f:
                        f.write(img_data)
                
                image_map[cell_name] = filepath
                print(f"Saved image to {filepath} for cell {cell_name}")
            except Exception as e:
                print(f"Error saving image: {e}")
    except Exception as e:
        print(f"Warning: Could not extract images: {e}")

    for row_idx in range(1, ws.max_row + 1):
        b = clean_text(ws.cell(row_idx, 2).value)
        c = clean_text(ws.cell(row_idx, 3).value)

        # Detect product table header. Column B must be "مدل"; column C may be
        # "نوع"/"سنسور"/"برد"/"تصویر" etc., so it is not required.
        if b == "مدل":
            in_product_table = True
            header_row = row_idx
            continue

        if not in_product_table:
            continue

        # Empty model column ends the current section, but the sheet may
        # contain more product sections later (separated by empty rows and
        # a new header), so keep scanning instead of stopping.
        if not b:
            in_product_table = False
            continue

        # Skip sub-headers that might repeat
        if b in ("مدل", "نوع", "ردیف") and row_idx != header_row:
            continue

        # Parse model cell (column B) - multi-line
        # Get raw value first to preserve newlines, then split and clean each line
        raw_model = ws.cell(row_idx, 2).value
        if raw_model is None:
            continue
        raw_str = str(raw_model)
        # Split by newline first, then clean each line
        model_lines = [clean_text(line) for line in raw_str.split("\n") if clean_text(line)]

        if not model_lines:
            invalid.append({"excel_row": row_idx, "model": "",
                            "reason": "کد مدل خالی است"})
            continue

        # First line is the model code (e.g., "AHD-205D283-2M") - clean diacritics
        model_code = clean_code(model_lines[0])
        prefix = extract_prefix(model_code)

        # Remaining lines go to product_type (PCB, FH, housing, sensor, etc.)
        type_parts = []
        for line in model_lines[1:]:
            # Keep all detail lines as product_type info
            type_parts.append(line)
        product_type_combined = " | ".join(type_parts) if type_parts else ""

        # Description from column E (شرح)
        description = clean_text(ws.cell(row_idx, 5).value)

        # Prices (all in toman):
        #   F = قیمت مصرف/فروش (selling price), G = قیمت همکار (partner price)
        #   J = قیمت اولیه/تمام شده (purchase/original cost price)
        price = excel_number(ws.cell(row_idx, 6).value)
        partner_price = excel_number(ws.cell(row_idx, 7).value)
        purchase_price = excel_number(ws.cell(row_idx, 10).value)

        # Specs from description (split by / or -)
        specs = split_specifications(description)

        if prefix and model_code:
            # Check for image in column D (row_idx, 4)
            cell_name = f"D{row_idx}"
            image_path = image_map.get(cell_name, "")

            rows.append({
                "prefix": prefix,
                "model": model_code,
                "product_type": product_type_combined,
                "description": description,
                "price": price,
                "partner_price": partner_price,
                "purchase_price": purchase_price,
                "specs": specs,
                "excel_row": row_idx,
                "image_path": image_path,
            })
        else:
            # Row could not be imported: keep it so the UI can report which
            # products have no prefix / invalid model code.
            invalid.append({
                "excel_row": row_idx,
                "model": model_code or (model_lines[0] if model_lines else ""),
                "reason": "پیشوند ندارد" if model_code else "کد مدل نامعتبر است",
            })

    return rows, invalid


class CategoryDB:
    def __init__(self, path):
        self.path = str(path)
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        self.conn = sqlite3.connect(self.path)
        self.conn.row_factory = sqlite3.Row
        self.create_tables()
        self.migrate_products_table()

    def create_tables(self):
        self.conn.executescript("""
        PRAGMA foreign_keys = ON;
        CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code_prefix TEXT NOT NULL UNIQUE COLLATE NOCASE,
            category_name TEXT NOT NULL,
            original_code TEXT DEFAULT '',
            description TEXT DEFAULT '',
            image_path TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS category_fields (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category_id INTEGER NOT NULL,
            field_name TEXT NOT NULL,
            field_order INTEGER NOT NULL DEFAULT 1,
            is_required INTEGER NOT NULL DEFAULT 0,
            FOREIGN KEY(category_id) REFERENCES categories(id) ON DELETE CASCADE,
            UNIQUE(category_id, field_order)
        );
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category_id INTEGER NOT NULL,
            model TEXT NOT NULL,
            product_type TEXT DEFAULT '',
            description TEXT DEFAULT '',
            purchase_price REAL DEFAULT 0,
            customer_price REAL DEFAULT 0,
            partner_price REAL DEFAULT 0,
            price REAL DEFAULT 0,
            stock INTEGER DEFAULT 0,
            specs TEXT DEFAULT '{}',
            image_path TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            FOREIGN KEY(category_id) REFERENCES categories(id) ON DELETE CASCADE,
            UNIQUE(category_id, model)
        );
        """)
        self.conn.commit()

    def migrate_products_table(self):
        cur = self.conn.cursor()
        columns = [row[1] for row in cur.execute("PRAGMA table_info(products)").fetchall()]
        if 'product_type' not in columns:
            cur.execute("ALTER TABLE products ADD COLUMN product_type TEXT DEFAULT ''")
        if 'description' not in columns:
            cur.execute("ALTER TABLE products ADD COLUMN description TEXT DEFAULT ''")
        if 'purchase_price' not in columns:
            cur.execute("ALTER TABLE products ADD COLUMN purchase_price REAL DEFAULT 0")
        if 'customer_price' not in columns:
            cur.execute("ALTER TABLE products ADD COLUMN customer_price REAL DEFAULT 0")
        if 'partner_price' not in columns:
            cur.execute("ALTER TABLE products ADD COLUMN partner_price REAL DEFAULT 0")
        if 'image_path' not in columns:
            cur.execute("ALTER TABLE products ADD COLUMN image_path TEXT DEFAULT ''")
        self.conn.commit()

        # Migrate categories table to add image_path if missing
        cats_cols = [row[1] for row in cur.execute("PRAGMA table_info(categories)").fetchall()]
        if 'image_path' not in cats_cols:
            cur.execute("ALTER TABLE categories ADD COLUMN image_path TEXT DEFAULT ''")
            self.conn.commit()

    def import_categories(self, items):
        inserted = updated = 0
        cur = self.conn.cursor()
        now = datetime.now().isoformat(timespec="seconds")
        for item in items:
            existing = cur.execute(
                "SELECT id FROM categories WHERE code_prefix=?",
                (item["prefix"],)
            ).fetchone()
            if existing:
                cid = existing["id"]
                cur.execute("""UPDATE categories SET category_name=?, original_code=?,
                    image_path=?, updated_at=? WHERE id=?""",
                    (item["name"], item["code"], item.get("image_path", ""), now, cid))
                cur.execute("DELETE FROM category_fields WHERE category_id=?", (cid,))
                updated += 1
            else:
                cur.execute("""INSERT INTO categories
                    (code_prefix, category_name, original_code, image_path, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?)""",
                    (item["prefix"], item["name"], item["code"], item.get("image_path", ""), now, now))
                cid = cur.lastrowid
                inserted += 1
            for order, field_name in enumerate(item["specs"], 1):
                cur.execute("""INSERT INTO category_fields
                    (category_id, field_name, field_order, is_required)
                    VALUES (?, ?, ?, 0)""", (cid, field_name, order))

            # Save sample code as a product if it exists and is not empty
            sample_code = clean_code(item.get("code", "")).strip()
            if sample_code:
                specs_json = json.dumps([], ensure_ascii=False)
                cur.execute("""INSERT OR IGNORE INTO products
                    (category_id, model, product_type, description, specs, price,
                     partner_price, purchase_price, stock, image_path, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, 0, 0, 0, 0, ?, ?, ?)""",
                    (cid, sample_code, f"نمونه {item['name']}", sample_code,
                     specs_json, item.get("image_path", ""), now, now))

        self.conn.commit()
        # Count newly inserted sample products this run
        sample_count = cur.execute("""
            SELECT COUNT(*) FROM products p
            JOIN categories c ON p.category_id = c.id
            WHERE p.product_type LIKE 'نمونه%'
            AND c.updated_at = ?
        """, (now,)).fetchone()[0]
        return inserted, updated, sample_count

    def list_products(self, category_id=None, search=""):
        query = "SELECT p.*, c.code_prefix, c.category_name FROM products p JOIN categories c ON p.category_id = c.id"
        conditions = []
        params = []
        if category_id:
            conditions.append("p.category_id = ?")
            params.append(category_id)
        if search:
            q = f"%{search}%"
            conditions.append("(p.model LIKE ? OR c.category_name LIKE ? OR p.product_type LIKE ?)")
            params.extend([q, q, q])
        if conditions:
            query += " WHERE " + " AND ".join(conditions)
        query += " ORDER BY c.category_name, p.model"
        products = self.conn.execute(query, params).fetchall()
        result = []
        for p in products:
            result.append({
                "id": p["id"],
                "category_id": p["category_id"],
                "model": p["model"],
                "product_type": p["product_type"],
                "description": p["description"],
                "purchase_price": p["purchase_price"],
                "partner_price": p["partner_price"],
                "customer_price": p["customer_price"],
                "price": p["price"],
                "stock": p["stock"],
                "specs": p["specs"],
                "image_path": p["image_path"],
                "category_prefix": p["code_prefix"],
                "category_name": p["category_name"]
            })
        return result

    def save_product(self, product_id, category_id, model, product_type, description,
                     purchase_price, partner_price, price, stock, specs, image_path=""):
        now = datetime.now().isoformat(timespec="seconds")
        cur = self.conn.cursor()
        if product_id:
            cur.execute("""UPDATE products SET category_id=?, model=?, product_type=?, description=?,
                          purchase_price=?, partner_price=?, price=?, stock=?, specs=?, image_path=?, updated_at=?
                          WHERE id=?""",
                        (category_id, model, product_type, description,
                         purchase_price, partner_price, price, stock, specs, image_path, now, product_id))
        else:
            cur.execute("""INSERT INTO products (category_id, model, product_type, description,
                          purchase_price, partner_price, price, stock, specs, image_path, created_at, updated_at)
                          VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                        (category_id, model, product_type, description,
                         purchase_price, partner_price, price, stock, specs, image_path, now, now))
        self.conn.commit()

    def delete_product(self, product_id):
        cur = self.conn.cursor()
        cur.execute("DELETE FROM products WHERE id=?", (product_id,))
        self.conn.commit()

    def get_product(self, product_id):
        p = self.conn.execute(
            "SELECT * FROM products WHERE id=?",
            (product_id,)
        ).fetchone()
        if p:
            return {
                "id": p["id"],
                "category_id": p["category_id"],
                "model": p["model"],
                "product_type": p["product_type"],
                "description": p["description"],
                "purchase_price": p["purchase_price"],
                "partner_price": p["partner_price"],
                "customer_price": p["customer_price"],
                "price": p["price"],
                "stock": p["stock"],
                "specs": p["specs"]
            }
        return None

    def list_categories_for_dropdown(self):
        return self.conn.execute("SELECT id, code_prefix, category_name FROM categories ORDER BY code_prefix").fetchall()

    def list_categories(self, search=""):
        if search:
            q = f"%{search}%"
            cats = self.conn.execute("""SELECT * FROM categories
                WHERE code_prefix LIKE ? OR category_name LIKE ?
                ORDER BY code_prefix""", (q, q)).fetchall()
        else:
            cats = self.conn.execute("SELECT * FROM categories ORDER BY code_prefix").fetchall()
        result = []
        for c in cats:
            fields = self.conn.execute("""SELECT field_name FROM category_fields
                WHERE category_id=? ORDER BY field_order""", (c["id"],)).fetchall()
            result.append({
                "id": c["id"], "prefix": c["code_prefix"], "name": c["category_name"],
                "code": c["original_code"], "fields": [x["field_name"] for x in fields],
                "image_path": c["image_path"] if "image_path" in c.keys() else ""
            })
        return result

    def save_category(self, cid, prefix, name, code, fields, image_path=""):
        prefix = clean_text(prefix).upper()
        name = clean_text(name)
        code = clean_code(code)
        fields = [clean_text(x) for x in fields if clean_text(x)]
        if not prefix or not name:
            raise ValueError("پیشوند و نام دسته الزامی است.")
        now = datetime.now().isoformat(timespec="seconds")
        cur = self.conn.cursor()
        if cid:
            cur.execute("""UPDATE categories SET code_prefix=?, category_name=?,
                original_code=?, image_path=?, updated_at=? WHERE id=?""",
                (prefix, name, code, image_path, now, cid))
            cur.execute("DELETE FROM category_fields WHERE category_id=?", (cid,))
        else:
            cur.execute("""INSERT INTO categories
                (code_prefix, category_name, original_code, image_path, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)""", (prefix, name, code, image_path, now, now))
            cid = cur.lastrowid
        for order, field in enumerate(fields, 1):
            cur.execute("""INSERT INTO category_fields
                (category_id, field_name, field_order) VALUES (?, ?, ?)""",
                (cid, field, order))
        self.conn.commit()

    def delete_category(self, cid):
        self.conn.execute("DELETE FROM categories WHERE id=?", (cid,))
        self.conn.commit()

    def _reset_sequence(self, *tables):
        """Zero the AUTOINCREMENT counters so new rows start at 1 again."""
        if not tables:
            return
        try:
            marks = ",".join("?" for _ in tables)
            self.conn.execute(
                f"DELETE FROM sqlite_sequence WHERE name IN ({marks})", tables)
        except sqlite3.OperationalError:
            pass          # sqlite_sequence not created yet (database was empty)

    def reset_products(self):
        """Delete every product (categories stay) and restart the id counter.

        Returns the number of products removed.
        """
        cur = self.conn.cursor()
        n = cur.execute("SELECT COUNT(*) FROM products").fetchone()[0]
        cur.execute("DELETE FROM products")
        self._reset_sequence("products")
        self.conn.commit()
        return n

    def reset_categories(self):
        """Delete every category together with its fields and products.

        The AUTOINCREMENT counters are restarted so the tables are truly back
        to zero. Returns the number of categories removed.
        """
        cur = self.conn.cursor()
        n = cur.execute("SELECT COUNT(*) FROM categories").fetchone()[0]
        cur.execute("DELETE FROM products")
        cur.execute("DELETE FROM category_fields")
        cur.execute("DELETE FROM categories")
        self._reset_sequence("products", "category_fields", "categories")
        self.conn.commit()
        return n

    def import_products(self, items):
        """Save parsed product rows; returns (inserted, updated, skipped_models, samples).

        skipped_models is a list of model strings whose prefix was not found
        in the categories table.
        """
        inserted = updated = 0
        skipped_models = []
        cur = self.conn.cursor()
        now = datetime.now().isoformat(timespec="seconds")
        for item in items:
            cat = cur.execute(
                "SELECT id FROM categories WHERE code_prefix=? COLLATE NOCASE",
                (item["prefix"],)).fetchone()
            if not cat:
                skipped_models.append({
                    "model": item["model"],
                    "excel_row": item.get("excel_row", ""),
                })
                continue
            cid = cat["id"]
            existing = cur.execute(
                "SELECT id FROM products WHERE category_id=? AND model=?",
                (cid, item["model"])).fetchone()
            specs_json = json.dumps(item.get("specs", []), ensure_ascii=False)
            vals = (item["product_type"], item["description"], specs_json,
                    item.get("price", 0.0), item.get("partner_price", 0.0),
                    item.get("purchase_price", 0.0), item.get("image_path", ""))
            if existing:
                cur.execute("""UPDATE products SET product_type=?, description=?,
                    specs=?, price=?, partner_price=?, purchase_price=?, image_path=?, updated_at=?
                    WHERE id=?""", vals + (now, existing["id"]))
                updated += 1
            else:
                cur.execute("""INSERT INTO products (category_id, model, product_type,
                    description, specs, price, partner_price, purchase_price, stock,
                    image_path, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?)""",
                    (cid, item["model"]) + vals + (now, now))
                inserted += 1
        self.conn.commit()

        # Insert sample products for categories that ended up with no products
        sample_count = 0
        empty_cats = cur.execute("""
            SELECT c.id, c.category_name, c.image_path
            FROM categories c
            LEFT JOIN products p ON p.category_id = c.id
            WHERE p.id IS NULL
        """).fetchall()
        for cat in empty_cats:
            cur.execute("""INSERT INTO products
                (category_id, model, product_type, description, specs, price,
                 partner_price, purchase_price, stock, image_path, created_at, updated_at)
                VALUES (?, 'نمونه', 'نمونه محصول', '', '{}', 0, 0, 0, 0, ?, ?, ?)""",
                (cat["id"], cat["image_path"], now, now))
            sample_count += 1

        return inserted, updated, skipped_models, sample_count

    def close(self):
        self.conn.close()


def default_db_path():
    """data/category.db next to the program (same file the Kivy app used)."""
    return str(Path(__file__).parent / "data" / "category.db")


def default_pishfaktor_db_path():
    """data/pishfaktor.db next to the program (proforma invoices)."""
    return str(Path(__file__).parent / "data" / "pishfaktor.db")


def safe_filename(text, max_len=60):
    """Convert a product model/category name to a safe filesystem filename.

    Examples:
      'AHD-205D283-2M'         -> 'AHD-205D283-2M'
      'AHD-ِ205D283-2M'        -> 'AHD-205D283-2M'  (diacritics removed)
      'BOX-BOX10*10-PL'        -> 'BOX-BOX10-10-PL'  (* removed)
    """
    s = clean_code(text)          # remove diacritics & pipe chars
    s = re.sub(r"[^\w\s-]", "", s)   # keep only alphanums, whitespace, hyphen
    s = re.sub(r"\\s+", "_", s)            # collapse whitespace to single _
    return s[:max_len].strip("_") or "image"


def extract_product_name(ws, row_idx):
    """Extract and sanitise a product name from column B for use as image filename."""
    raw = ws.cell(row_idx, 2).value
    if not raw:
        return ""
    text = str(raw).split(chr(10))[0]    # first line is the model code
    return safe_filename(text)

def ensure_pic_res_dir():
    """Ensure the pic_res directory exists for storing product images."""
    pic_res_dir = Path(__file__).parent / "data" / "pic_res"
    pic_res_dir.mkdir(parents=True, exist_ok=True)
    return str(pic_res_dir)

def ensure_pic_cat_dir():
    """Ensure the pic_cat directory exists for storing category images."""
    pic_cat_dir = Path(__file__).parent / "data" / "pic_cat"
    pic_cat_dir.mkdir(parents=True, exist_ok=True)
    return str(pic_cat_dir)


def clear_product_images():
    """Delete all files in pic_res directory."""
    import shutil
    pic_res_dir = Path(__file__).parent / "data" / "pic_res"
    if pic_res_dir.exists():
        count = 0
        for f in pic_res_dir.iterdir():
            if f.is_file():
                f.unlink()
                count += 1
        return count
    return 0


def clear_category_images():
    """Delete all files in pic_cat directory."""
    import shutil
    pic_cat_dir = Path(__file__).parent / "data" / "pic_cat"
    if pic_cat_dir.exists():
        count = 0
        for f in pic_cat_dir.iterdir():
            if f.is_file():
                f.unlink()
                count += 1
        return count
    return 0


def extract_category_name(ws, row_idx):
    """Extract and sanitise a category name from column B for use as image filename."""
    raw = ws.cell(row_idx, 2).value
    if not raw:
        return ""
    text = str(raw).split(chr(10))[0]    # first line is the model code
    return safe_filename(text)


def number_to_int(value):
    """Leading integer of a proforma number ('۱۲' / '12b' -> 12; 0 when none)."""
    s = str(value or "")
    for i, ch in enumerate("۰۱۲۳۴۵۶۷۸۹"):
        s = s.replace(ch, str(i))
    m = re.match(r"\s*(\d+)", s)
    return int(m.group(1)) if m else 0


class PishfaktorDB:
    """Proforma invoices, stored in their own data/pishfaktor.db file.

    Numbers are assigned per applicant: each person has their own 1, 2, 3...
    sequence, so the next number is that person's highest existing number + 1
    (a person without proformas starts at 1).
    """

    def __init__(self, path):
        self.path = str(path)
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        self.conn = sqlite3.connect(self.path)
        self.conn.row_factory = sqlite3.Row
        self.create_tables()
        self._migrate()

    def create_tables(self):
        self.conn.executescript("""
        PRAGMA foreign_keys = ON;
        CREATE TABLE IF NOT EXISTS proformas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            number TEXT NOT NULL,
            applicant TEXT DEFAULT '',
            address TEXT DEFAULT '',
            invoice_date TEXT DEFAULT '',
            total REAL DEFAULT 0,
            logo_path TEXT DEFAULT '',
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS proforma_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            proforma_id INTEGER NOT NULL,
            row_no INTEGER NOT NULL,
            product_id INTEGER,
            model TEXT DEFAULT '',
            description TEXT DEFAULT '',
            quantity INTEGER NOT NULL DEFAULT 1,
            unit_price REAL NOT NULL DEFAULT 0,
            total_price REAL NOT NULL DEFAULT 0,
            FOREIGN KEY(proforma_id) REFERENCES proformas(id) ON DELETE CASCADE
        );
        """)
        self.conn.commit()

    def _migrate(self):
        """Add columns introduced after the schema was first shipped."""
        cols = [row[1] for row in self.conn.execute(
            "PRAGMA table_info(proformas)").fetchall()]
        if "logo_path" not in cols:
            self.conn.execute("ALTER TABLE proformas "
                              "ADD COLUMN logo_path TEXT DEFAULT ''")
            self.conn.commit()

    def next_proforma_number(self, applicant):
        """Next per-applicant sequence number (max existing + 1, or 1)."""
        applicant = clean_text(applicant)
        if not applicant:
            return 1
        rows = self.conn.execute(
            "SELECT number FROM proformas WHERE applicant=?",
            (applicant,)).fetchall()
        top = 0
        for r in rows:
            n = number_to_int(r["number"])
            if n > top:
                top = n
        return top + 1

    def save_proforma(self, number, applicant, address, invoice_date, items,
                      logo_path=""):
        """Save a proforma invoice and its line items (items in toman)."""
        now = datetime.now().isoformat(timespec="seconds")
        cur = self.conn.cursor()
        total = sum(float(i.get("total_price") or 0) for i in items)
        cur.execute("""INSERT INTO proformas
            (number, applicant, address, invoice_date, total, logo_path,
             created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)""",
            (number, applicant, address, invoice_date, total,
             logo_path, now))
        pid = cur.lastrowid
        for idx, item in enumerate(items, 1):
            cur.execute("""INSERT INTO proforma_items
                (proforma_id, row_no, product_id, model, description,
                 quantity, unit_price, total_price)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (pid, idx, item.get("product_id"), item.get("model", ""),
                 item.get("description", ""), int(item.get("quantity") or 1),
                 float(item.get("unit_price") or 0),
                 float(item.get("total_price") or 0)))
        self.conn.commit()
        return pid

    def list_proformas(self, search=""):
        if search:
            q = f"%{search}%"
            rows = self.conn.execute(
                "SELECT * FROM proformas WHERE number LIKE ? OR applicant LIKE ? "
                "OR invoice_date LIKE ? ORDER BY id DESC", (q, q, q)).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT * FROM proformas ORDER BY id DESC").fetchall()
        return [dict(r) for r in rows]

    def get_proforma_items(self, proforma_id):
        rows = self.conn.execute(
            "SELECT * FROM proforma_items WHERE proforma_id=? ORDER BY row_no",
            (proforma_id,)).fetchall()
        return [dict(r) for r in rows]

    def delete_proforma(self, proforma_id):
        self.conn.execute("DELETE FROM proforma_items WHERE proforma_id=?",
                          (proforma_id,))
        self.conn.execute("DELETE FROM proformas WHERE id=?", (proforma_id,))
        self.conn.commit()

    def close(self):
        self.conn.close()
