# -*- coding: utf-8 -*-
"""CCTV Category Manager - Flet version.

Run:   pip install -r requirements.txt
       python flet_app.py

Flet draws text with Flutter, so Persian letters are joined and ordered
correctly with no arabic-reshaper / python-bidi. Never call fa()-style
shaping on strings here.
"""
import os
from pathlib import Path

import flet as ft

import export
import settings as appsettings
from db import (CategoryDB, PishfaktorDB, default_db_path,
                default_pishfaktor_db_path, open_sheet, open_sheet_for_images,
                find_category_rows, find_product_rows, format_price, fa_digits,
                to_shamsi, clean_text, clear_product_images, clear_category_images)

NAVY = "#172554"
BLUE = "#2563EB"
GREEN = "#15803D"
RED = "#B91C1C"
ORANGE = "#EA580C"
MUTED = "#64748B"
BG = "#F3F6FB"

PERSIAN_DIGITS = "۰۱۲۳۴۵۶۷۸۹"

VERSION = "1.1.0"
CHANGELOG = [
    ("1.1.0", [
        "افزودن دکمه‌های «دسته پیش‌فرض» و «محصول پیش‌فرض» در تنظیمات",
        "امکان بارگذاری سریع داده‌ها از فایل‌های assets بدون انتخاب دستی",
        "نمایش ردیف اکسل محصولات نادیده‌گرفته‌شده هنگام وارد کردن",
        "افزودن صفحهٔ «درباره برنامه» با شماره نسخه و خلاصه تغییرات",
    ]),
    ("1.0.0", [
        "نسخه اولیه Flet با رابط گرافیکی کامل",
        "مدیریت دسته‌بندی‌ها و محصولات",
        "ورود داده از فایل اکسل (با پشتیبانی از تصویر)",
        "ایجاد پیش فاکتور با خروجی Excel و PDF",
    ]),
]


def parse_num(text):
    """'۱۲٬۵۰۰' / '12,500' -> 12500.0 (0.0 when empty or invalid)."""
    s = str(text or "")
    for sep in (",", "\u200c", "\u066c", "\u060c", "\u066b", " "):
        s = s.replace(sep, "")
    for i, ch in enumerate(PERSIAN_DIGITS):
        s = s.replace(ch, str(i))
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def money(v):
    return fa_digits(format_price(v))


def short(text, limit):
    s = str(text or "").replace("\n", " ")
    return s if len(s) <= limit else s[:limit - 1] + "…"


def main(page: ft.Page):
    db = CategoryDB(default_db_path())
    pif = PishfaktorDB(default_pishfaktor_db_path())
    cfg = appsettings.load()

    page.title = "مدیریت دسته‌بندی تجهیزات"
    page.rtl = True
    page.bgcolor = BG
    page.padding = 0
    page.window.width = 1100
    page.window.height = 760

    # Optional bundled font (put Vazirmatn-Regular.ttf in assets/).
    vazir = Path(__file__).parent / "assets" / "Vazirmatn-Regular.ttf"
    if vazir.exists():
        page.fonts = {"Vazir": str(vazir)}
        page.theme = ft.Theme(font_family="Vazir")

    picker = ft.FilePicker()
    page.services.append(picker)

    body = ft.Container(expand=True, padding=16)

    # ------------------------------------------------------------ helpers

    def dlg_width():
        try:
            return max(min(float(page.width) * 0.9, 600), 280)
        except Exception:
            return 560

    def close_dialog(*_):
        page.pop_dialog()

    def open_dialog(title, content, actions):
        dlg = ft.AlertDialog(modal=True, title=ft.Text(title, weight="bold"),
                             content=content, actions=actions)
        page.show_dialog(dlg)
        return dlg

    def alert(message, title="پیام برنامه"):
        open_dialog(title, ft.Text(message),
                    [ft.TextButton("باشه", on_click=close_dialog)])

    def notify(message):
        page.show_dialog(ft.SnackBar(ft.Text(message)))

    def btn(text, on_click, color=BLUE, icon=None, height=None):
        return ft.Button(text, icon=icon, on_click=on_click, bgcolor=color,
                         color="white", height=height)

    def field(label, value="", **kw):
        return ft.TextField(label=label, value=str(value or ""), dense=True,
                            border_radius=10, **kw)

    def confirm(message, on_yes):
        def yes(*_):
            page.pop_dialog()
            on_yes()
        open_dialog("تأیید", ft.Text(message), [
            ft.TextButton("انصراف", on_click=close_dialog),
            ft.TextButton("بله، حذف شود", on_click=yes,
                          style=ft.ButtonStyle(color=RED))])

    # ------------------------------------------------------ proforma export

    async def export_file(kind, proforma, items):
        """kind: 'xlsx' or 'pdf'. Asks where to save, then writes the file."""
        ext = kind
        safe = "".join(ch for ch in str(proforma.get("number") or "1")
                       if ch.isalnum() or ch in "-_") or "1"
        path = await picker.save_file(
            dialog_title="ذخیره خروجی", file_name=f"proforma_{safe}.{ext}",
            allowed_extensions=[ext])
        if not path:
            return
        if not path.lower().endswith("." + ext):
            path += "." + ext
        try:
            if kind == "xlsx":
                export.build_xlsx(path, proforma, items, cfg)
            else:
                export.build_pdf(path, proforma, items, cfg)
        except ImportError as ex:
            alert("کتابخانهٔ لازم نصب نیست:\n" + str(ex) +
                  "\n\nبزنید: pip install fpdf2 uharfbuzz pillow openpyxl")
            return
        except Exception as ex:
            alert("خطا در ساخت خروجی:\n" + str(ex))
            return

        def open_it(*_):
            try:
                os.startfile(path)            # Windows
            except Exception:
                pass
        acts = [ft.TextButton("بستن", on_click=close_dialog)]
        if hasattr(os, "startfile"):
            acts.insert(0, btn("باز کردن فایل", open_it, BLUE))
        open_dialog("خروجی ذخیره شد", ft.Text(path, selectable=True), acts)

    # --------------------------------------------------- Excel import (both)

    async def pick_excel():
        files = await picker.pick_files(
            dialog_title="انتخاب فایل اکسل",
            allowed_extensions=["xls", "xlsx", "xlsm"])
        return files[0].path if files else None

    async def import_categories_click(e):
        path = await pick_excel()
        if not path:
            return
        try:
            # Try to get images first, fall back to normal sheet if that fails
            ws_img, close_img = open_sheet_for_images(path)
            items = find_category_rows(ws_img, source_path=path)
            
            # If image extraction didn't work, try with normal read
            if not items:
                ws, close = open_sheet(path)
                items = find_category_rows(ws, source_path=path)
                close()
            
            if ws_img:
                close_img()
        except Exception as ex:
            alert("خطا در خواندن اکسل:\n" + str(ex))
            return
        if not items:
            alert("جدول دسته‌بندی پیدا نشد. سرستون‌های «دسته» و «نام دسته» لازم است.")
            return
        prefixes = [x["prefix"] for x in items]
        dup = sorted({p for p in prefixes if prefixes.count(p) > 1})
        lines = [f"• {x['prefix']} — {x['name']}" for x in items]
        warn = (f"هشدار: پیشوند تکراری در اکسل: {', '.join(dup)}\n"
                if dup else "")

        def do_import(*_):
            try:
                ins, upd, samples = db.import_categories(items)
            except Exception as ex:
                page.pop_dialog()
                alert("خطا هنگام ذخیره:\n" + str(ex))
                return
            page.pop_dialog()
            msg = (f"ورود دسته‌ها انجام شد.\n"
                   f"جدید: {ins}\n"
                   f"به‌روزرسانی‌شده: {upd}\n")
            if samples:
                msg += f"محصول نمونه برای دسته‌های خالی: {samples}"
            alert(msg)
        open_dialog(
            f"پیش‌نمایش: {len(items)} دسته",
            ft.Container(width=dlg_width(), height=320, content=ft.Column(
                [ft.Text(warn + "\n".join(lines))], scroll=ft.ScrollMode.AUTO)),
            [ft.TextButton("بازگشت", on_click=close_dialog),
             btn("ذخیره در دیتابیس", do_import, GREEN)])

    async def import_products_click(e):
        path = await pick_excel()
        if not path:
            return
        items, invalid = [], []
        try:
            # Try to get images first, fall back to normal sheet if that fails
            ws_img, close_img = open_sheet_for_images(path)
            items, invalid = find_product_rows(ws_img, source_path=path)
            
            # If image extraction didn't work, try with normal read
            if not items:
                ws, close = open_sheet(path)
                items, invalid = find_product_rows(ws, source_path=path)
                close()
            
            if ws_img:
                close_img()
        except Exception as ex:
            alert("خطا در خواندن اکسل:\n" + str(ex))
            return
        if not items:
            alert("جدول محصولات پیدا نشد. سرستون «مدل» لازم است.")
            return
        lines = [f"• {x['model']}" for x in items]
        if invalid:
            lines.append("")
            lines.append(f"ردیف‌های غیرقابل واردات ({len(invalid)}):")
            lines.extend(f"  • {x['model']} — {x['reason']}" for x in invalid)

        def do_import(*_):
            try:
                ins, upd, skip, samples = db.import_products(items)
            except Exception as ex:
                page.pop_dialog()
                alert("خطا هنگام ذخیره محصول:\n" + str(ex))
                return
            page.pop_dialog()
            msg = f"ورود محصولات انجام شد.\nجدید: {ins}\nبه‌روزرسانی‌شده: {upd}"
            if skip:
                msg += f"\n\nنادیده (پیشوند ثبت‌نشده):"
                for s in skip:
                    row_info = f" (ردیف اکسل: {s['excel_row']})" if s.get('excel_row') else ""
                    msg += f"\n  • {s['model']}{row_info}"
            alert(msg)

        open_dialog(
            f"پیش‌نمایش: {len(items)} محصول",
            ft.Container(width=dlg_width(), height=320, content=ft.Column(
                [ft.Text("\n".join(lines))], scroll=ft.ScrollMode.AUTO)),
            [ft.TextButton("بازگشت", on_click=close_dialog),
             btn("ذخیره در دیتابیس", do_import, GREEN)])

    # ------------------------------------------- default asset imports

    def import_default_categories(*_):
        """Load categories from the bundled assets/Dasteh.xlsx file."""
        path = str(Path(__file__).parent / "assets" / "Dasteh.xlsx")
        if not os.path.isfile(path):
            alert("فایل Dasteh.xlsx در پوشهٔ assets پیدا نشد.")
            return
        try:
            ws_img, close_img = open_sheet_for_images(path)
            items = find_category_rows(ws_img, source_path=path)
            if not items:
                ws, close = open_sheet(path)
                items = find_category_rows(ws, source_path=path)
                close()
            if ws_img:
                close_img()
        except Exception as ex:
            alert("خطا در خواندن فایل:\n" + str(ex))
            return
        if not items:
            alert("جدول دسته‌بندی پیدا نشد.")
            return
        try:
            ins, upd, samples = db.import_categories(items)
        except Exception as ex:
            alert("خطا هنگام ذخیره:\n" + str(ex))
            return
        msg = f"دسته‌های پیش‌فرض وارد شد.\nجدید: {ins}\nبه‌روزرسانی: {upd}"
        if samples:
            msg += f"\nمحصول نمونه: {samples}"
        alert(msg)

    def import_default_products(*_):
        """Load products from the bundled assets/product1.xlsx file."""
        path = str(Path(__file__).parent / "assets" / "product1.xlsx")
        if not os.path.isfile(path):
            alert("فایل product1.xlsx در پوشهٔ assets پیدا نشد.")
            return
        try:
            ws_img, close_img = open_sheet_for_images(path)
            items, invalid = find_product_rows(ws_img, source_path=path)
            if not items:
                ws, close = open_sheet(path)
                items, invalid = find_product_rows(ws, source_path=path)
                close()
            if ws_img:
                close_img()
        except Exception as ex:
            alert("خطا در خواندن فایل:\n" + str(ex))
            return
        if not items:
            alert("جدول محصولات پیدا نشد.")
            return
        try:
            ins, upd, skip, samples = db.import_products(items)
        except Exception as ex:
            alert("خطا هنگام ذخیره محصول:\n" + str(ex))
            return
        msg = f"محصولات پیش‌فرض وارد شد.\nجدید: {ins}\nبه‌روزرسانی: {upd}"
        if skip:
            msg += f"\nنادیده (پیشوند ثبت‌نشده): {len(skip)}"
        if samples:
            msg += f"\nمحصول نمونه: {samples}"
        alert(msg)

    def import_view():
        def confirm_clear_products():
            def go():
                count = clear_product_images()
                alert(f"تصاویر محصولات پاک شد.\n{fa_digits(count)} فایل حذف گردید.")
            confirm("آیا از پاک کردن تمام تصاویر محصولات مطمئن هستید؟\n\nاین عمل قابل بازگشت نیست.", go)

        def confirm_clear_categories():
            def go():
                count = clear_category_images()
                alert(f"تصاویر دسته‌ها پاک شد.\n{fa_digits(count)} فایل حذف گردید.")
            confirm("آیا از پاک کردن تمام تصاویر دسته‌ها مطمئن هستید؟\n\nاین عمل قابل بازگشت نیست.", go)

        return ft.Column([
            ft.Text("ورود از اکسل", size=20, weight="bold", color=NAVY),
            ft.Text("ابتدا دسته‌ها را وارد کنید؛ سپس محصولات (پیشوند کد مدل "
                    "باید در دسته‌ها ثبت شده باشد).", color=MUTED),
            btn("ورود دسته‌ها از اکسل", import_categories_click, BLUE,
                ft.Icons.UPLOAD_FILE),
            btn("ورود محصولات از اکسل", import_products_click, GREEN,
                ft.Icons.UPLOAD_FILE),
            ft.Divider(),
            ft.Text("پاکسازی تصاویر", size=14, weight="bold", color=RED),
            ft.Text("تصاویر ذخیره‌شده را از دیتابیس حذف می‌کند.", size=11, color=MUTED),
            btn("پاک کردن تصاویر محصولات", confirm_clear_products, RED,
                ft.Icons.DELETE_SWEEP),
            btn("پاک کردن تصاویر دسته‌ها", confirm_clear_categories, MUTED,
                ft.Icons.DELETE_SWEEP),
        ], spacing=14)

    # ------------------------------------------------------------ categories

    def category_view():
        search = field("جستجوی نام یا پیشوند دسته...")
        listing = ft.ListView(expand=True, spacing=6)
        count = ft.Text("", color=MUTED)

        # Helper to create thumbnail for categories with images
        def make_thumbnail(c):
            img_path = c.get("image_path", "")
            if img_path and os.path.isfile(img_path):
                try:
                    with open(img_path, "rb") as fh:
                        return ft.Image(src=fh.read(), width=50, height=50,
                                       fit=ft.BoxFit.CONTAIN)
                except Exception:
                    pass
            return None

        def refresh(*_):
            cats = db.list_categories(search.value.strip())
            count.value = f"تعداد دسته‌ها: {fa_digits(len(cats))}"
            items = []
            for c in cats:
                thumb = make_thumbnail(c)
                items.append(
                    ft.Card(
                        content=ft.Container(
                            padding=ft.Padding.symmetric(horizontal=12, vertical=8),
                            content=ft.Row([
                                thumb if thumb else ft.Container(width=50, height=50),
                                ft.Column([
                                    ft.Text(f"{c['prefix']} — {c['name']}",
                                            weight="bold", size=14),
                                    ft.Text(f"کد نمونه: {c.get('code', '')}",
                                            size=11, color=MUTED),
                                    ft.Text(f"مشخصات: {', '.join(c['fields']) or '—'}",
                                            size=10, color=MUTED),
                                ], spacing=2, expand=True),
                                ft.Row([
                                    btn("ویرایش", lambda e, cc=c: edit(cc), BLUE,
                                        ft.Icons.EDIT, height=26),
                                    btn("حذف", lambda e, cc=c: delete(cat_obj=cc), RED,
                                        ft.Icons.DELETE, height=26),
                                ], spacing=4)
                            ], spacing=10, vertical_alignment=ft.CrossAxisAlignment.CENTER))))
            listing.controls = items or [ft.Text("دسته‌ای یافت نشد.", color=MUTED)]
            page.update()

        def delete(*_, cat_obj=None):
            def go():
                db.delete_category(cat_obj["id"])
                refresh()
            confirm(f"دسته «{cat_obj['name']}» و محصولات آن حذف شود؟", go)

        def edit(c=None):
            c = c or {"id": None, "prefix": "", "name": "", "code": "",
                      "fields": [], "image_path": ""}
            prefix = field("پیشوند یکتa (مثل AHD)", c["prefix"])
            name = field("نام دسته", c["name"])
            code = field("كد نمونه كامل", c["code"])
            fields = field("مشخصات اختصاصi (هر مورد در یک خط)",
                           "\n".join(c.get("fields", [])), multiline=True,
                           min_lines=5, max_lines=10)

            # Image path field with picker
            img_path_label = ft.Text(
                c.get("image_path", "") or "بدون تصویر",
                color=MUTED, size=12, selectable=True)
            img_path_field = ft.TextField(
                value=c.get("image_path", ""),
                label="مسیر تصویر",
                hint_text="فایل PNG/JPG را انتخاب کنید",
                dense=True, border_radius=10, expand=True)

            async def choose_image(e):
                pic_cat_dir = os.path.join(os.path.dirname(default_db_path()), "pic_cat")
                try:
                    files = await picker.pick_files(
                        dialog_title="انتخاب تصویر دسته",
                        allowed_extensions=["png", "jpg", "jpeg"],
                        initial_directory=pic_cat_dir)
                except TypeError:
                    files = await picker.pick_files(
                        dialog_title="انتخاب تصویر دسته",
                        allowed_extensions=["png", "jpg", "jpeg"])
                if files:
                    src = files[0].path
                    if pic_cat_dir.lower() in src.lower():
                        img_path_field.value = src
                        img_path_label.value = os.path.basename(src)
                        page.update()
                        return
                    import shutil
                    dst_dir = pic_cat_dir
                    os.makedirs(dst_dir, exist_ok=True)
                    fname = os.path.basename(src)
                    counter = 1
                    base, ext = os.path.splitext(fname)
                    dst = os.path.join(dst_dir, fname)
                    while os.path.exists(dst):
                        dst = os.path.join(dst_dir, f"{base}_{counter}{ext}")
                        counter += 1
                    shutil.copy2(src, dst)
                    img_path_field.value = dst
                    img_path_label.value = os.path.basename(dst)
                    page.update()

            choose_img_btn = btn("انتخاب تصویر", choose_image, BLUE, ft.Icons.IMAGE)
            img_section = ft.Card(ft.Container(padding=12, content=ft.Column([
                ft.Text("تصویر دسته", weight="bold", color=NAVY),
                img_path_field,
                choose_img_btn,
                img_path_label
            ], spacing=8)))

            def save(*_):
                try:
                    db.save_category(c["id"], prefix.value, name.value,
                                     code.value, fields.value.split("\n"),
                                     img_path_field.value.strip())
                except Exception as ex:
                    msg = str(ex)
                    if "UNIQUE" in msg:
                        msg = "این پیشوند قبلاٌ ثبت شده است."
                    alert(msg)
                    return
                page.pop_dialog()
                refresh()

            open_dialog(
                "ویرایش دسته" if c["id"] else "دسته جدید",
                ft.Container(width=dlg_width(), content=ft.Column(
                    [prefix, name, code, fields, img_section], tight=False, spacing=10,
                    scroll=ft.ScrollMode.AUTO)),
                [ft.TextButton("انصراف", on_click=close_dialog),
                 btn("ذخیره", save, GREEN)])

        search.on_change = refresh
        refresh()
        return ft.Column([
            ft.Row([ft.Text("دسته‌بندی‌ها", size=20, weight="bold", color=NAVY),
                    btn("دسته جدید", lambda e: edit(), GREEN, ft.Icons.ADD)],
                   alignment=ft.MainAxisAlignment.SPACE_BETWEEN),
            search, count, listing], expand=True)

    # -------------------------------------------------------------- products

    def category_dropdown(on_select):
        opts = [ft.DropdownOption(key="", text="همهٔ دسته‌ها")] + [
            ft.DropdownOption(key=str(r["id"]),
                              text=f"{r['code_prefix']} — {r['category_name']}")
            for r in db.list_categories_for_dropdown()]
        return ft.Dropdown(label="فیلتر دسته", options=opts, value="",
                           dense=True, on_select=on_select, width=260)

    def product_view():
        search = field("جستجوی مدل، دسته یا نوع محصول...", expand=True)
        cat = category_dropdown(lambda e: refresh())
        listing = ft.ListView(expand=True, spacing=6)
        count = ft.Text("", color=MUTED)

        def refresh(*_):
            cid = int(cat.value) if cat.value else None
            prods = db.list_products(cid, search.value.strip())
            count.value = f"تعداد محصولات: {fa_digits(len(prods))}"

            # Helper to create thumbnail for products with images
            def make_thumbnail(p):
                img_path = p.get("image_path", "")
                if img_path and os.path.isfile(img_path):
                    try:
                        with open(img_path, "rb") as fh:
                            return ft.Image(src=fh.read(), width=50, height=50,
                                           fit=ft.BoxFit.CONTAIN)
                    except Exception:
                        pass
                return None

            listing.controls = [
                ft.Card(ft.ListTile(
                    leading=make_thumbnail(p),
                    title=ft.Text(f"مدل: {p['model']}", weight="bold"),
                    subtitle=ft.Text(
                        f"{p['category_name']} • قیمت: {money(p['price'])} "
                        f"تومان\\n{short(p['description'], 90)}"),
                    on_click=lambda e, p=p: edit(p))) for p in prods[:300]]
            page.update()
        def edit(p):
            model = field("مدل", p["model"])
            ptype = field("نوع / جزئیات", p["product_type"])
            desc = field("شرح", p["description"], multiline=True,
                         min_lines=3, max_lines=8)
            purchase = field("قیمت خرید", money(p["purchase_price"]))
            partner = field("قیمت همکار", money(p["partner_price"]))
            price = field("قیمت فروش", money(p["price"]))
            stock = field("موجودی", p["stock"] or 0)


            # Image path field with picker
            img_path_label = ft.Text(
                p.get("image_path", "") or "بدون تصویر",
                color=MUTED, size=12, selectable=True)
            img_path_field = ft.TextField(
                value=p.get("image_path", ""),
                label="مسیر تصویر",
                hint_text="فایل PNG/JPG را انتخاب کنید",
                dense=True, border_radius=10, expand=True)
            
            async def choose_image(e):
                # Default to pic_res folder so user can see existing images
                pic_res_dir = os.path.join(os.path.dirname(default_db_path()), "pic_res")
                try:
                    files = await picker.pick_files(
                        dialog_title="انتخاب تصویر محصول",
                        allowed_extensions=["png", "jpg", "jpeg"],
                        initial_directory=pic_res_dir)
                except TypeError:
                    # Flet version may not support initial_directory
                    files = await picker.pick_files(
                        dialog_title="انتخاب تصویر محصول",
                        allowed_extensions=["png", "jpg", "jpeg"])
                if files:
                    src = files[0].path
                    # If source is already in pic_res, use it directly
                    if pic_res_dir.lower() in src.lower():
                        img_path_field.value = src
                        img_path_label.value = os.path.basename(src)
                        page.update()
                        return
                    import shutil
                    dst_dir = pic_res_dir
                    os.makedirs(dst_dir, exist_ok=True)
                    fname = os.path.basename(src)
                    counter = 1
                    base, ext = os.path.splitext(fname)
                    dst = os.path.join(dst_dir, fname)
                    while os.path.exists(dst):
                        dst = os.path.join(dst_dir, f"{base}_{counter}{ext}")
                        counter += 1
                    shutil.copy2(src, dst)
                    img_path_field.value = dst
                    img_path_label.value = os.path.basename(dst)
                    page.update()
            
            choose_img_btn = btn("انتخاب تصویر", choose_image, BLUE, ft.Icons.IMAGE)

            # Image section - separate card for visibility
            img_section = ft.Card(ft.Container(padding=12, content=ft.Column([
                ft.Text("تصویر محصول", weight="bold", color=NAVY),
                img_path_field,
                choose_img_btn,
                img_path_label
            ], spacing=8)))
            def save(*_):
                if not model.value.strip():
                    alert("مدل نباید خالی باشد.")
                    return
                try:
                    db.save_product(
                        p["id"], p["category_id"], model.value.strip(),
                        ptype.value.strip(), desc.value.strip(),
                        parse_num(purchase.value), parse_num(partner.value),
                        parse_num(price.value), int(parse_num(stock.value)),
                        p["specs"], img_path_field.value.strip())
                except Exception as ex:
                    alert(str(ex))
                    return
                page.pop_dialog()
                refresh()

            def delete(*_):
                def go():
                    db.delete_product(p["id"])
                    page.pop_dialog()
                    refresh()
                confirm(f"محصول {p['model']} حذف شود؟", go)

            open_dialog(
                "ویرایش محصول",
                ft.Container(width=dlg_width(), content=ft.Column(
                    [model, ptype, desc, purchase, partner, price, stock, img_section],
                    tight=False, spacing=12, scroll=ft.ScrollMode.AUTO)),
                [ft.TextButton("حذف", on_click=delete,
                               style=ft.ButtonStyle(color=RED)),
                 ft.TextButton("انصراف", on_click=close_dialog),
                 btn("ذخیره", save, GREEN)])

        search.on_change = refresh
        refresh()
        return ft.Column([
            ft.Text("لیست محصولات", size=20, weight="bold", color=NAVY),
            ft.Row([search, cat]), count, listing], expand=True)

    # -------------------------------------------------------------- proforma

    # Rows live here so they survive switching tabs.
    state = {"rows": [], "head": {"number": "", "date": "",
                                   "applicant": "", "address": "",
                                   "logo_path": ""}}

    def proforma_view():
        rows = state["rows"]
        head = state["head"]
        if not head["date"]:
            head["date"] = to_shamsi()
        number = field("شماره پیش فاکتور", head["number"],
                       helper="به‌صورت خودکار بر اساس نام متقاضی تعیین می‌شود")
        date = field("تاریخ", head["date"])
        applicant = field("نام متقاضی", head["applicant"])
        address = field("آدرس", head["address"])
        for key, tf in (("number", number), ("date", date),
                        ("address", address)):
            tf.on_change = lambda e, key=key: head.__setitem__(
                key, e.control.value)

        def applicant_changed(e):
            head["applicant"] = e.control.value
            name = head["applicant"].strip()
            number.value = str(pif.next_proforma_number(name)) if name else ""
            head["number"] = number.value
            page.update()

        applicant.on_change = applicant_changed
        number.col = {"xs": 6, "md": 3}
        date.col = {"xs": 6, "md": 3}
        applicant.col = {"xs": 12, "md": 3}
        address.col = {"xs": 12, "md": 3}
        percent = field("درصد", "20", width=90)
        exclude = field("بجز ردیف", "", width=110)
        total_text = ft.Text("", size=15, weight="bold", color=NAVY)
        rows_col = ft.Column(spacing=8)

        def update_total():
            total = sum(float(r.get("total_price") or 0) for r in rows)
            total_text.value = f"جمع کل: {money(total)} تومان"

        # Column widths (RTL: the first column is drawn at the right edge).
        W_ROW, W_MODEL, W_QTY, W_UNIT, W_TOTAL, W_X = 56, 140, 84, 140, 140, 48

        def table_width():
            try:
                return max(float(page.width) - 32, 860)
            except Exception:
                return 960

        def txt(value, width=None, bold=False, color=None, expand=False):
            return ft.Container(
                width=width, expand=expand,
                content=ft.Text(value, weight="bold" if bold else None,
                                color=color, text_align=ft.TextAlign.CENTER))

        def header_row():
            return ft.Container(
                bgcolor="#DBEAFE", border_radius=10,
                padding=ft.Padding.symmetric(horizontal=8, vertical=12),
                content=ft.Row([
                    txt("ردیف", W_ROW, True, NAVY),
                    txt("مدل", W_MODEL, True, NAVY),
                    txt("شرح", None, True, NAVY, expand=True),
                    txt("مقدار", W_QTY, True, NAVY),
                    txt("واحد (تومان)", W_UNIT, True, NAVY),
                    txt("قیمت کل", W_TOTAL, True, NAVY),
                    ft.Container(width=W_X),
                ], spacing=6))

        def row_card(i, r):
            """Table line: ردیف | مدل | شرح | مقدار | واحد | قیمت کل."""
            model = ft.TextField(value=r["model"], dense=True,
                                 border_radius=8, text_size=13, width=W_MODEL,
                                 text_align=ft.TextAlign.CENTER,
                                 hint_text="مدل")
            desc = ft.TextField(value=r["description"], multiline=True,
                                min_lines=1, max_lines=5, dense=True,
                                border_radius=8, text_size=13, expand=True)
            qty = ft.TextField(value=str(r["quantity"]), dense=True,
                               border_radius=8, text_size=13, width=W_QTY,
                               text_align=ft.TextAlign.CENTER)
            price = ft.TextField(value=money(r["unit_price"]), dense=True,
                                 border_radius=8, text_size=13, width=W_UNIT,
                                 text_align=ft.TextAlign.CENTER)
            line_total = ft.Text(money(r["total_price"]), weight="bold",
                                 color=GREEN, text_align=ft.TextAlign.CENTER)

            def changed(e):
                r["model"] = model.value
                r["description"] = desc.value
                q = max(int(parse_num(qty.value)), 0)
                p = max(parse_num(price.value), 0.0)
                r["quantity"], r["unit_price"] = q, p
                r["total_price"] = q * p
                line_total.value = money(r["total_price"])
                update_total()
                page.update()

            def tidy(e):
                price.value = money(parse_num(price.value))
                page.update()

            model.on_change = changed
            desc.on_change = changed
            qty.on_change = changed
            price.on_change = changed
            price.on_blur = tidy
            return ft.Container(
                bgcolor="white", border_radius=10,
                border=ft.Border.all(1, "#E2E8F0"),
                padding=ft.Padding.symmetric(horizontal=8, vertical=8),
                content=ft.Row([
                    txt(fa_digits(i + 1), W_ROW),
                    model,
                    desc, qty, price,
                    ft.Container(width=W_TOTAL, content=line_total),
                    ft.IconButton(ft.Icons.DELETE, icon_color=RED,
                                  tooltip="حذف ردیف", width=W_X,
                                  on_click=lambda e, i=i: remove_row(i)),
                ], spacing=6, vertical_alignment=ft.CrossAxisAlignment.CENTER))

        def refresh():
            rows_col.controls = [row_card(i, r) for i, r in enumerate(rows)] or [
                ft.Container(padding=12, content=ft.Text(
                    "ردیفی اضافه نشده است؛ «افزودن ردیف» را بزنید.",
                    color=MUTED))]
            update_total()
            page.update()

        def remove_row(i):
            def go():
                rows.pop(i)
                refresh()
            confirm(f"ردیف {fa_digits(i + 1)} حذف شود؟", go)

        def add_manual_row(*_):
            """Add an empty manual row to the proforma."""
            rows.append({"product_id": None, "model": "", "description": "",
                         "quantity": 1, "unit_price": 0, "total_price": 0})
            refresh()

        def add_row(*_):
            if not db.list_products():
                alert("محصولی ثبت نشده است. ابتدا از «ورود از اکسل» دسته‌ها و "
                      "محصولات را وارد کنید.")
                return
            sel = {"p": None}
            search = field("جستجوی مدل، دسته یا نوع محصول...")
            cat = category_dropdown(lambda e: refill())
            cat.width = None
            listing = ft.ListView(spacing=2)
            qty = field("مقدار", "1", width=100)
            price = field("قیمت واحد (تومان)", "۰", width=220)
            caption = ft.Text("محصول را انتخاب کنید", weight="bold",
                              color=NAVY)

            def refill(*_):
                cid = int(cat.value) if cat.value else None
                found = db.list_products(cid, search.value.strip())[:80]
                listing.controls = [ft.ListTile(
                    title=ft.Text(p["model"]),
                    subtitle=ft.Text(f"{p['category_name']} • "
                                     f"{money(p['price'])} تومان"),
                    selected=bool(sel["p"] and sel["p"]["id"] == p["id"]),
                    on_click=lambda e, p=p: pick(p)) for p in found] or [
                    ft.Text("محصولی یافت نشد.", color=MUTED)]
                page.update()

            def pick(p):
                sel["p"] = p
                qty.value = "1"
                price.value = money(p["price"])
                caption.value = f"انتخاب‌شده: {p['model']} (مقدار و قیمت را بنویسید)"
                refill()
                p = sel["p"]
                if not p:
                    alert("ابتدا یک محصول انتخاب کنید.")
                    return
                q = int(parse_num(qty.value)) or 1
                up = max(parse_num(price.value), 0)
                rows.append({"product_id": p["id"], "model": p["model"],
                             "description": p.get("description") or "",
                             "quantity": q, "unit_price": up,
                             "total_price": q * up})
                page.pop_dialog()
                refresh()

            search.on_change = refill
            refill()
            open_dialog(
                "افزودن ردیف",
                ft.Container(width=dlg_width(), content=ft.Column([
                    search, cat,
                    ft.Container(height=240, content=listing,
                                 border=ft.Border.all(1, "#CBD5E1"),
                                 border_radius=8),
                    caption, ft.Row([qty, price], wrap=True)],
                    tight=True, spacing=10, scroll=ft.ScrollMode.AUTO)),
                [ft.TextButton("بستن", on_click=close_dialog),
                 btn("افزودن ردیف", add_row, GREEN)])

        def add_install(*_):
            pct = parse_num(percent.value) or 20.0
            ex = int(parse_num(exclude.value)) or None
            base = sum(float(r["total_price"] or 0)
                       for i, r in enumerate(rows, 1) if i != ex)
            amount = base * pct / 100.0
            rows.append({"product_id": None, "model": "هزینه نصب",
                         "description": "نصب و راه اندازی سیستم ها",
                         "quantity": 1, "unit_price": amount,
                         "total_price": amount})
            refresh()

        # Small logo preview + an "افزودن لوگو" button, placed next to the
        # "registered proformas" button. The chosen path is stored per proforma
        # in the database (it is not displayed anywhere).
        logo_preview = ft.Container(
            width=46, height=30, bgcolor="#F1F5F9", border_radius=6,
            border=ft.Border.all(1, "#E2E8F0"),
            alignment=ft.Alignment.CENTER, content=None)

        def refresh_logo_preview():
            p = head.get("logo_path", "")
            if p and os.path.isfile(p):
                try:
                    with open(p, "rb") as fh:
                        logo_preview.content = ft.Image(
                            src=fh.read(), height=24, fit=ft.BoxFit.CONTAIN)
                        return
                except Exception:
                    pass
            logo_preview.content = ft.Icon(ft.Icons.ADD_A_PHOTO_OUTLINED,
                                          size=18, color=MUTED)

        async def add_logo_click(e):
            files = await picker.pick_files(
                dialog_title="انتخاب لوگوی پیش فاکتور",
                allowed_extensions=["png", "jpg", "jpeg"])
            if files:
                head["logo_path"] = files[0].path
                refresh_logo_preview()
                page.update()

        refresh_logo_preview()

        def save(*_):
            if not applicant.value.strip():
                alert("نام متقاضی را وارد کنید.")
                return
            if not rows:
                alert("حداقل یک ردیف به پیش فاکتور اضافه کنید.")
                return
            # شماره بر اساس نام متقاضی تعیین می‌شود؛ اگر خالی باشد،
            # بعدی‌شمارهٔ همان شخص به‌کار می‌رود.
            num = number.value.strip() or str(
                pif.next_proforma_number(applicant.value.strip()))
            number.value = num
            head["number"] = num
            try:
                pif.save_proforma(num, applicant.value.strip(),
                                  address.value.strip(), date.value.strip(),
                                  rows, head.get("logo_path", ""))
            except Exception as ex:
                alert("خطا هنگام ثبت پیش فاکتور:\n" + str(ex))
                return
            alert(f"پیش فاکتور شماره {num} با "
                  f"{fa_digits(len(rows))} ردیف ثبت شد.")
            rows.clear()
            number.value, applicant.value, address.value = "", "", ""
            date.value = to_shamsi()
            head.update(number="", applicant="", address="", date=date.value,
                        logo_path="")
            refresh()

        def history(*_):
            search = field("جستجو بر اساس شماره، نام یا تاریخ...")
            listing = ft.ListView(spacing=2)

            def refill(*_):
                items = pif.list_proformas(search.value.strip())
                listing.controls = [ft.ListTile(
                    title=ft.Text(f"شماره {p['number']} • {p['applicant'] or '—'}"),
                    subtitle=ft.Text(f"{p['invoice_date'] or '—'} • جمع: "
                                     f"{money(p['total'])} تومان"),
                    on_click=lambda e, p=p: view(p, refill)) for p in items
                ] or [ft.Text("پیش‌فاکتوری یافت نشد.", color=MUTED)]
                page.update()

            search.on_change = refill
            refill()
            open_dialog(
                "پیش فاکتورهای ثبت شده",
                ft.Container(width=dlg_width(), content=ft.Column([
                    search, ft.Container(height=320, content=listing)],
                    tight=True, spacing=8)),
                [ft.TextButton("بستن", on_click=close_dialog)])

        def view(p, after_delete):
            items = pif.get_proforma_items(p["id"])
            lines = [f"{fa_digits(it['row_no'])}. {it['model']} — "
                     f"{short(it['description'], 60)} — "
                     f"{fa_digits(it['quantity'])} × {money(it['unit_price'])}"
                     f" = {money(it['total_price'])} تومان" for it in items]
            text = (f"تاریخ: {p['invoice_date'] or '—'}\n"
                    f"نام متقاضی: {p['applicant'] or '—'}\n"
                    + (f"آدرس: {p['address']}\n" if p.get("address") else "")
                    + "\n" + "\n".join(lines)
                    + f"\n\nجمع کل: {money(p['total'])} تومان")

            def delete(*_):
                def go():
                    pif.delete_proforma(p["id"])
                    page.pop_dialog()     # details dialog
                    after_delete()
                confirm(f"پیش فاکتور شماره {p['number']} حذف شود؟", go)

            async def x_xlsx(e):
                await export_file("xlsx", p, items)

            async def x_pdf(e):
                await export_file("pdf", p, items)

            def copy(*_):
                page.pop_dialog()  # Close detail dialog
                rows.clear()
                for i, it in enumerate(items, 1):
                    rows.append({
                        "product_id": it.get("product_id"),
                        "model": it.get("model", ""),
                        "description": it.get("description", ""),
                        "quantity": it.get("quantity", 1),
                        "unit_price": it.get("unit_price", 0),
                        "total_price": it.get("total_price", 0)
                    })
                number.value, applicant.value, address.value = "", "", ""
                date.value = to_shamsi()
                head.update(number="", applicant="", address="",
                            date=date.value,
                            logo_path=p.get("logo_path", ""))
                go("proforma")
                refresh()

            open_dialog(
                f"پیش فاکتور شماره {p['number']}",
                ft.Container(width=dlg_width(), height=360, content=ft.Column(
                    [ft.Text(text, selectable=True)],
                    scroll=ft.ScrollMode.AUTO)),
                [ft.TextButton("حذف", on_click=delete,
                               style=ft.ButtonStyle(color=RED)),
                 ft.TextButton("اکسل", on_click=x_xlsx),
                 ft.TextButton("PDF", on_click=x_pdf),
                 ft.TextButton("کپی", on_click=copy),
                 ft.TextButton("بستن", on_click=close_dialog)])

        def current_proforma():
            return {"number": number.value.strip(),
                    "applicant": applicant.value.strip(),
                    "address": address.value.strip(),
                    "invoice_date": date.value.strip(),
                    "logo_path": head.get("logo_path", ""),
                    "total": sum(float(r.get("total_price") or 0)
                                 for r in rows)}

        async def export_xlsx_click(e):
            if not rows:
                alert("ابتدا حداقل یک ردیف به پیش فاکتور اضافه کنید.")
                return
            await export_file("xlsx", current_proforma(), rows)

        async def export_pdf_click(e):
            if not rows:
                alert("ابتدا حداقل یک ردیف به پیش فاکتور اضافه کنید.")
                return
            await export_file("pdf", current_proforma(), rows)

        # Scrollable content on top, pinned save/total bar at the bottom.
        # (No expand=True children inside wrapping Rows: that collapses them
        # to zero width and hides the fields.)
        scroll_part = ft.Column([
            ft.Text("ایجاد پیش فاکتور جدید", size=20, weight="bold",
                    color=NAVY),
            ft.ResponsiveRow([number, date, applicant, address]),
            ft.Row([btn("افزودن ردیف", add_row, GREEN, ft.Icons.ADD),
                    btn("افزودن دستی", add_manual_row, ORANGE, ft.Icons.EDIT),
                    btn("پیش فاکتورهای ثبت شده", history, NAVY,
                        ft.Icons.HISTORY),
                    logo_preview,
                    btn("افزودن لوگو", add_logo_click, BLUE,
                        ft.Icons.ADD_A_PHOTO)], wrap=True, spacing=8),
            ft.Row([ft.Container(width=table_width(), content=ft.Column(
                [header_row(), rows_col], spacing=8))],
                scroll=ft.ScrollMode.AUTO),
            ft.Row([btn("هزینه نصب", add_install, BLUE), percent, exclude],
                   wrap=True),
        ], scroll=ft.ScrollMode.AUTO, expand=True, spacing=10)
        bottom = ft.Row([
            btn("ثبت پیش فاکتور", save, GREEN, ft.Icons.SAVE),
            btn("خروجی اکسل", export_xlsx_click, BLUE, ft.Icons.TABLE_CHART),
            btn("خروجی PDF", export_pdf_click, RED, ft.Icons.PICTURE_AS_PDF),
            total_text], wrap=True, spacing=10, run_spacing=6,
            alignment=ft.MainAxisAlignment.SPACE_BETWEEN)
        refresh_later[0] = refresh
        return ft.Column([scroll_part, bottom], expand=True, spacing=10)

    refresh_later = [None]

    # -------------------------------------------------------- settings page

    def settings_view():
        notes = field("توضیحات پایین پیش فاکتور — بخش اول (هر مورد در یک خط)",
                      cfg.get("notes", ""), multiline=True, min_lines=3,
                      max_lines=6)
        notes2 = field("توضیحات پایین پیش فاکتور — بخش دوم (هر مورد در یک خط)",
                       cfg.get("notes2", ""), multiline=True, min_lines=3,
                       max_lines=6)

        def logo_controls(key):
            """Path text + pick/remove buttons for one logo setting."""
            logo_text = ft.Text(cfg.get(key) or "لوگو انتخاب نشده است",
                                color=MUTED, selectable=True)

            async def choose_logo(e):
                files = await picker.pick_files(
                    dialog_title="انتخاب لوگو",
                    allowed_extensions=["png", "jpg", "jpeg"])
                if not files:
                    return
                cfg[key] = files[0].path
                appsettings.save(cfg)
                logo_text.value = cfg[key]
                page.update()

            def clear_logo(*_):
                cfg[key] = ""
                appsettings.save(cfg)
                logo_text.value = "لوگو انتخاب نشده است"
                page.update()

            return [logo_text, ft.Row([
                btn("انتخاب لوگو", choose_logo, BLUE, ft.Icons.IMAGE),
                ft.TextButton("حذف لوگو", on_click=clear_logo)], wrap=True)]

        def save_notes(*_):
            cfg["notes"] = notes.value
            cfg["notes2"] = notes2.value
            appsettings.save(cfg)
            notify("ذخیره شد.")

        def do_reset_categories(*_):
            def yes():
                n = db.reset_categories()
                notify(f"ریست انجام شد: {fa_digits(n)} دسته و همهٔ محصولات "
                       f"و فیلدهای آن‌ها پاک شدند.")
            confirm("با «ریست دسته‌ها» تمام دسته‌ها به‌همراه همهٔ محصولات و "
                    "فیلدهای آن‌ها برای همیشه پاک می‌شوند و دیتابیس صفر "
                    "می‌گردد.\n\nاین عمل قابل بازگشت نیست. ادامه می‌دهید؟", yes)

        def do_reset_products(*_):
            def yes():
                n = db.reset_products()
                notify(f"ریست انجام شد: {fa_digits(n)} محصول پاک شد "
                       f"(دسته‌ها باقی ماندند).")
            confirm("با «ریست محصولات» تمام محصولات برای همیشه پاک می‌شوند؛ "
                    "دسته‌ها دست‌نخورده باقی می‌مانند.\n\nاین عمل قابل بازگشت "
                    "نیست. ادامه می‌دهید؟", yes)

        def section(title, *controls):
            return ft.Card(ft.Container(padding=14, content=ft.Column(
                [ft.Text(title, weight="bold", color=NAVY)] + list(controls),
                spacing=10)))

        return ft.Column([
            section("اطلاعات پایه",
                    ft.Row([btn("دسته‌بندی‌ها", lambda e: go("categories"),
                                NAVY, ft.Icons.CATEGORY),
                            btn("ورود از اکسل", lambda e: go("import"),
                                NAVY, ft.Icons.UPLOAD_FILE)], wrap=True)),
            section("لوگوی برنامه (فقط صفحهٔ شروع)",
                    *logo_controls("app_logo_path")),
            section("لوگوی پیش فاکتور",
                    ft.Text("لوگوی پیش فاکتور برای هر پیش‌فاکتور، جداگانه در "
                            "«بخش پیش فاکتور» انتخاب می‌شود (از لوگوهای پیش‌فرض "
                            "یا یک لوگوی دلخواه).", color=MUTED)),
            section("توضیحات پایین پیش فاکتور", notes, notes2,
                    btn("ذخیره", save_notes, GREEN, ft.Icons.SAVE)),
            section("ریست دیتابیس",
                    ft.Text("پاک کردن کامل و برگشت‌ناپذیر داده‌ها؛ برای شروع "
                            "از صفر استفاده شود.", size=12, color=MUTED),
                    ft.Row([btn("ریست دسته‌ها", do_reset_categories, RED,
                                ft.Icons.DELETE_FOREVER),
                            btn("ریست محصولات", do_reset_products, ORANGE,
                                ft.Icons.DELETE_FOREVER)],
                           wrap=True, spacing=10)),
            section("داده‌های پیش‌فرض",
                    ft.Text("برای شروع سریع بدون فایل اکسل، دسته‌ها و محصولات "
                            "پیش‌فرض را از فایل‌های همراه برنامه وارد کنید.",
                           size=12, color=MUTED),
                    ft.Row([btn("دسته پیش‌فرض", import_default_categories,
                                BLUE, ft.Icons.CATEGORY),
                            btn("محصول پیش‌فرض", import_default_products,
                                GREEN, ft.Icons.INVENTORY_2)],
                           wrap=True, spacing=10)),
            section("درباره برنامه",
                    ft.Row([btn("درباره برنامه", lambda e: go("about"),
                                BLUE, ft.Icons.INFO),
                            ft.Text(f"نسخه {VERSION}", color=MUTED, size=12)],
                           spacing=10)),
        ], scroll=ft.ScrollMode.AUTO, expand=True, spacing=12)

    # ------------------------------------------------------------ about page

    def about_view():
        lines = [
            ft.Text(f"سیستم مدیریت دوربین مداربسته", size=20, weight="bold",
                    color=NAVY),
            ft.Text(f"نسخه {VERSION}", size=14, color=BLUE, weight="bold"),
            ft.Divider(),
            ft.Text("تغییرات:", size=14, weight="bold", color=NAVY),
        ]
        for ver, changes in CHANGELOG:
            lines.append(ft.Text(f"نسخه {ver}", size=13, weight="bold"))
            for ch in changes:
                lines.append(ft.Row([
                    ft.Text("•", color=MUTED),
                    ft.Text(ch, size=12),
                ], spacing=6))
            lines.append(ft.Container(height=8))
        return ft.Column(lines, scroll=ft.ScrollMode.AUTO, expand=True,
                         spacing=6)

    # ------------------------------------------------------------- home page

    def home_view():
        logo = None
        path = cfg.get("app_logo_path") or ""
        if path and os.path.isfile(path):
            try:
                with open(path, "rb") as fh:
                    logo = ft.Image(src=fh.read(), height=110,
                                    fit=ft.BoxFit.CONTAIN)
            except Exception:
                logo = None
        if logo is None:
            logo = ft.Container(
                height=110, width=240, border_radius=12, bgcolor="#E2E8F0",
                alignment=ft.Alignment.CENTER,
                content=ft.Text("محل لوگو (از تنظیمات اولیه انتخاب شود)",
                                color=MUTED, size=12,
                                text_align=ft.TextAlign.CENTER))

        def tile(icon, label, target, color):
            return ft.Container(
                width=210, height=130, bgcolor="white", border_radius=16,
                ink=True, on_click=lambda e: go(target),
                shadow=ft.BoxShadow(blur_radius=10, color="#33000000"),
                content=ft.Column([
                    ft.Icon(icon, size=42, color=color),
                    ft.Text(label, size=17, weight="bold", color=NAVY)],
                    alignment=ft.MainAxisAlignment.CENTER,
                    horizontal_alignment=ft.CrossAxisAlignment.CENTER,
                    spacing=10))

        return ft.Column([
            ft.Text("سیستم مدیریت دوربین مداربسته", size=30, weight="bold",
                    color=NAVY, text_align=ft.TextAlign.CENTER),
            logo,
            ft.Container(height=10),
            ft.Row([
                tile(ft.Icons.RECEIPT_LONG, "پیش فاکتور", "proforma", GREEN),
                tile(ft.Icons.INVENTORY_2, "محصولات", "products", BLUE),
                tile(ft.Icons.SETTINGS, "تنظیمات اولیه", "settings", MUTED),
            ], wrap=True, spacing=20, run_spacing=20,
                alignment=ft.MainAxisAlignment.CENTER),
            ft.Container(expand=True),
            ft.TextButton(f"درباره برنامه  |  نسخه {VERSION}",
                          icon=ft.Icons.INFO,
                          style=ft.ButtonStyle(color=MUTED),
                          on_click=lambda e: go("about")),
        ], scroll=ft.ScrollMode.AUTO, expand=True, spacing=18,
            horizontal_alignment=ft.CrossAxisAlignment.CENTER)

    # ------------------------------------------------------------ navigation

    #: name -> (builder, title, parent page for the back button)
    pages = {
        "home": (home_view, "", None),
        "proforma": (proforma_view, "پیش فاکتور", "home"),
        "products": (product_view, "محصولات", "home"),
        "settings": (settings_view, "تنظیمات اولیه", "home"),
        "categories": (category_view, "دسته‌بندی‌ها", "settings"),
        "import": (import_view, "ورود از اکسل", "settings"),
        "about": (about_view, "درباره برنامه", "home"),
    }

    def go(name):
        builder, title, parent = pages[name]
        view = builder()
        if parent:
            top = ft.Row([
                ft.Button("بازگشت", icon=ft.Icons.ARROW_FORWARD,
                          on_click=lambda e, p=parent: go(p))])
            body.content = ft.Column([top, view], expand=True, spacing=10)
        else:
            body.content = view
        page.update()
        if name == "proforma" and refresh_later[0]:
            refresh_later[0]()

    page.add(ft.SafeArea(body, expand=True))
    go("home")
    page.on_close = lambda e: (db.close(), pif.close())


if __name__ == "__main__":
    ft.run(main)
