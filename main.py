import json
import os
import re
import time
from collections import defaultdict
from datetime import datetime
from typing import List, Optional

import pyautogui
import pygetwindow as gw
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from openpyxl import Workbook, load_workbook
from pydantic import BaseModel

app = FastAPI()

# --- CONFIGURATION (Calibrate once on your POS laptop) ---
PETPOOJA_WINDOW_TITLE = "Petpooja"
SEARCH_BOX_X, SEARCH_BOX_Y = 450, 120         # Petpooja "Search Item" box
CUST_NAME_X, CUST_NAME_Y = 820, 120           # Petpooja "Customer Name" box
CUST_PHONE_X, CUST_PHONE_Y = 980, 120         # Petpooja "Customer Phone" box
CASH_BTN_X, CASH_BTN_Y = 950, 680             # Petpooja "Cash" payment option
UPI_BTN_X, UPI_BTN_Y = 1040, 680              # Petpooja "UPI / Other" payment option
GENERATE_BILL_X, GENERATE_BILL_Y = 1150, 720  # Petpooja "Save & Print / Generate Bill" button

DOUBLE_WAFFLE_BOX_NAME = "Double Waffle Box"  # Exact name in Petpooja
SINGLE_WAFFLE_BOX_NAME = "Single Waffle Box"  # Exact name in Petpooja
CARRY_BAG_NAME = "Carry Bag"                  # Exact name in Petpooja

CONFIG_FILE = "config.json"
EXCEL_FILE = "orders_log.xlsx"
LOCAL_EXCEL_FILE = "local_cash_memos.xlsx"
LOCAL_COUNTER_FILE = "local_bill_counter.json"

TYPE_DELAY = 0.03
DROPDOWN_WAIT = 0.35

pyautogui.PAUSE = 0.1
pyautogui.FAILSAFE = True  # Move mouse to top-left corner to abort anytime


class CartItem(BaseModel):
    name: str
    qty: int
    price: float
    is_waffle: bool = False
    spread: Optional[str] = None


class OrderRequest(BaseModel):
    customer_name: str
    customer_phone: Optional[str] = ""
    payment_mode: str = "Cash"
    items: List[CartItem]
    is_takeout: bool = False
    add_carry_bag: bool = False
    total_amount: float


class ShopDetailsUpdate(BaseModel):
    name: str
    address_line_1: str
    address_line_2: str
    phone: str
    fssai_number: str
    paper_width_mm: int = 80


class CounterUpdate(BaseModel):
    last_bill_no: int


def get_counter_value() -> int:
    if os.path.exists(LOCAL_COUNTER_FILE):
        try:
            with open(LOCAL_COUNTER_FILE, "r") as f:
                return int(json.load(f).get("last_bill_no", 0))
        except Exception:
            return 0
    return 0


def set_counter_value(val: int):
    with open(LOCAL_COUNTER_FILE, "w") as f:
        json.dump({"last_bill_no": max(0, int(val))}, f)


def get_next_local_bill_no() -> str:
    next_num = get_counter_value() + 1
    set_counter_value(next_num)
    return f"CM-{next_num:03d}"


def focus_petpooja():
    windows = gw.getWindowsWithTitle(PETPOOJA_WINDOW_TITLE)
    if not windows:
        raise RuntimeError(f"Window containing '{PETPOOJA_WINDOW_TITLE}' not found.")
    win = windows[0]
    if win.isMinimized:
        win.restore()
    win.activate()
    time.sleep(0.3)


def fill_field(x: int, y: int, text: str):
    pyautogui.click(x, y)
    pyautogui.hotkey("ctrl", "a")
    pyautogui.press("backspace")
    pyautogui.write(text, interval=TYPE_DELAY)
    time.sleep(0.15)


def add_item_in_petpooja(item_name: str, qty: int):
    for _ in range(qty):
        pyautogui.click(SEARCH_BOX_X, SEARCH_BOX_Y)
        pyautogui.hotkey("ctrl", "a")
        pyautogui.press("backspace")
        pyautogui.write(item_name, interval=TYPE_DELAY)
        time.sleep(DROPDOWN_WAIT)
        pyautogui.press("enter")
        time.sleep(0.15)


def compute_packaging_summary(order: OrderRequest) -> str:
    pkg_parts = []
    if order.is_takeout:
        total_waffles = sum(i.qty for i in order.items if i.is_waffle)
        double_boxes = total_waffles // 2
        single_boxes = total_waffles % 2
        if double_boxes > 0:
            pkg_parts.append(f"{double_boxes}x {DOUBLE_WAFFLE_BOX_NAME}")
        if single_boxes > 0:
            pkg_parts.append(f"{single_boxes}x {SINGLE_WAFFLE_BOX_NAME}")
    if order.add_carry_bag:
        pkg_parts.append(f"1x {CARRY_BAG_NAME}")
    return ", ".join(pkg_parts)


def log_order_to_excel(
    order_id: str,
    order: OrderRequest,
    packaging_summary: str,
    excel_path: str = EXCEL_FILE,
    sheet_title: str = "Orders",
):
    headers = [
        "Bill / Order ID",
        "Timestamp",
        "Customer Name",
        "Phone",
        "Payment Mode",
        "Items",
        "Takeout",
        "Carry Bag",
        "Packaging Added",
        "Total Amount (INR)",
    ]

    if os.path.exists(excel_path):
        wb = load_workbook(excel_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_title
        ws.append(headers)

    items_str = "; ".join(
        f"{i.qty}x {i.name}{' [' + i.spread + ']' if i.spread else ''} (₹{i.price * i.qty:.0f})"
        for i in order.items
    )
    ws.append([
        order_id,
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        order.customer_name.strip(),
        order.customer_phone.strip() if order.customer_phone else "",
        order.payment_mode,
        items_str,
        "Yes" if order.is_takeout else "No",
        "Yes" if order.add_carry_bag else "No",
        packaging_summary or "None",
        round(order.total_amount, 2),
    ])
    wb.save(excel_path)


# --- PAGE ROUTES ---
@app.get("/")
def serve_ui():
    return FileResponse("index.html")


@app.get("/admin")
def serve_admin_ui():
    return FileResponse("admin.html")


@app.get("/config")
def get_config():
    if not os.path.exists(CONFIG_FILE):
        raise HTTPException(status_code=404, detail="config.json not found")
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


@app.get("/mouse-pos")
def get_mouse_position():
    x, y = pyautogui.position()
    return {"x": x, "y": y}


# --- ADMIN API ROUTES ---
@app.get("/api/admin/sales")
def get_daily_sales(date: Optional[str] = None, source: str = "local"):
    target_date = date or datetime.now().strftime("%Y-%m-%d")

    files_to_read = []
    if source in ("local", "all"):
        files_to_read.append(("Local", LOCAL_EXCEL_FILE))
    if source in ("petpooja", "all"):
        files_to_read.append(("Petpooja", EXCEL_FILE))

    orders = []
    item_counts = defaultdict(int)
    cash_total = 0.0
    upi_total = 0.0
    cash_count = 0
    upi_count = 0

    for label, path in files_to_read:
        if not os.path.exists(path):
            continue
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[1]:
                continue
            ts = str(row[1])
            if not ts.startswith(target_date):
                continue

            amt = float(row[9] or 0)
            pay_mode = str(row[4] or "Cash")
            if pay_mode.lower() == "upi":
                upi_total += amt
                upi_count += 1
            else:
                cash_total += amt
                cash_count += 1

            items_text = str(row[5] or "")
            for part in items_text.split(";"):
                part = part.strip()
                match = re.match(r"^(\d+)x\s+(.+?)\s*\(₹[\d.]+\)$", part)
                if match:
                    qty = int(match.group(1))
                    name = match.group(2).strip()
                    item_counts[name] += qty

            orders.append({
                "source": label,
                "order_id": str(row[0] or ""),
                "time": ts.split(" ")[1] if " " in ts else ts,
                "customer_name": str(row[2] or ""),
                "phone": str(row[3] or ""),
                "payment_mode": pay_mode,
                "items": items_text,
                "packaging": str(row[8] or "None"),
                "total_amount": round(amt, 2),
            })

    orders.reverse()
    top_items = sorted(
        [{"name": k, "qty": v} for k, v in item_counts.items()],
        key=lambda x: x["qty"],
        reverse=True,
    )

    return {
        "date": target_date,
        "last_bill_no": get_counter_value(),
        "summary": {
            "total_orders": len(orders),
            "total_revenue": round(cash_total + upi_total, 2),
            "cash_total": round(cash_total, 2),
            "cash_count": cash_count,
            "upi_total": round(upi_total, 2),
            "upi_count": upi_count,
        },
        "item_breakdown": top_items,
        "orders": orders,
    }


@app.delete("/api/admin/bill/{source}/{order_id}")
def delete_bill(source: str, order_id: str):
    path = LOCAL_EXCEL_FILE if source.lower() == "local" else EXCEL_FILE
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="Excel file not found")

    try:
        wb = load_workbook(path)
        ws = wb.active
        deleted = False
        for row_idx in range(2, ws.max_row + 1):
            if str(ws.cell(row=row_idx, column=1).value) == order_id:
                ws.delete_rows(row_idx, 1)
                deleted = True
                break
        if not deleted:
            raise HTTPException(status_code=404, detail="Bill ID not found")
        wb.save(path)
        return {"status": "ok", "deleted": order_id}
    except PermissionError:
        raise HTTPException(status_code=409, detail=f"Close {path} in Excel before deleting a bill.")


@app.get("/api/admin/download/{source}")
def download_excel(source: str):
    path = LOCAL_EXCEL_FILE if source.lower() == "local" else EXCEL_FILE
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail=f"{path} does not exist yet.")
    return FileResponse(path, filename=path, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.post("/api/admin/counter")
def update_counter(payload: CounterUpdate):
    set_counter_value(payload.last_bill_no)
    return {"status": "ok", "last_bill_no": get_counter_value()}


@app.post("/api/admin/shop-details")
def update_shop_details(details: ShopDetailsUpdate):
    if not os.path.exists(CONFIG_FILE):
        raise HTTPException(status_code=404, detail="config.json not found")
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    cfg["shop_details"] = details.model_dump()
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)
    return {"status": "ok"}


# --- BILLING ROUTES ---
@app.post("/local-bill")
def create_local_bill(order: OrderRequest):
    if not order.customer_name.strip():
        raise HTTPException(status_code=400, detail="Customer name is required")
    if not order.items:
        raise HTTPException(status_code=400, detail="Cart is empty")

    bill_no = get_next_local_bill_no()
    timestamp = datetime.now().strftime("%d/%m/%Y %I:%M %p")
    pkg_summary = compute_packaging_summary(order)

    excel_warning = None
    try:
        log_order_to_excel(
            bill_no,
            order,
            pkg_summary,
            excel_path=LOCAL_EXCEL_FILE,
            sheet_title="Local Cash Memos",
        )
    except PermissionError:
        excel_warning = f"Cash memo generated, but {LOCAL_EXCEL_FILE} is open in Excel. Close Excel to allow saving."

    return {
        "status": "ok",
        "mode": "local",
        "order_id": bill_no,
        "timestamp": timestamp,
        "customer_name": order.customer_name.strip(),
        "customer_phone": order.customer_phone.strip() if order.customer_phone else "",
        "payment_mode": order.payment_mode,
        "total_amount": order.total_amount,
        "packaging": pkg_summary or "None",
        "excel_warning": excel_warning,
    }


@app.post("/push-order")
def push_order(order: OrderRequest):
    if not order.customer_name.strip():
        raise HTTPException(status_code=400, detail="Customer name is required")
    if not order.items:
        raise HTTPException(status_code=400, detail="Cart is empty")

    order_id = f"WC-{datetime.now().strftime('%Y%m%d-%H%M%S')}"

    try:
        focus_petpooja()

        fill_field(CUST_NAME_X, CUST_NAME_Y, order.customer_name.strip())
        if order.customer_phone and order.customer_phone.strip():
            fill_field(CUST_PHONE_X, CUST_PHONE_Y, order.customer_phone.strip())

        total_waffles = 0
        for item in order.items:
            add_item_in_petpooja(item.name, item.qty)
            if item.is_waffle:
                total_waffles += item.qty

        pkg_parts = []
        if order.is_takeout:
            double_boxes = total_waffles // 2
            single_boxes = total_waffles % 2

            if double_boxes > 0:
                add_item_in_petpooja(DOUBLE_WAFFLE_BOX_NAME, double_boxes)
                pkg_parts.append(f"{double_boxes}x {DOUBLE_WAFFLE_BOX_NAME}")
            if single_boxes > 0:
                add_item_in_petpooja(SINGLE_WAFFLE_BOX_NAME, single_boxes)
                pkg_parts.append(f"{single_boxes}x {SINGLE_WAFFLE_BOX_NAME}")

        if order.add_carry_bag:
            add_item_in_petpooja(CARRY_BAG_NAME, 1)
            pkg_parts.append(f"1x {CARRY_BAG_NAME}")

        time.sleep(0.2)
        if order.payment_mode.lower() == "upi":
            pyautogui.click(UPI_BTN_X, UPI_BTN_Y)
        else:
            pyautogui.click(CASH_BTN_X, CASH_BTN_Y)

        time.sleep(0.2)
        pyautogui.click(GENERATE_BILL_X, GENERATE_BILL_Y)

        excel_warning = None
        try:
            log_order_to_excel(order_id, order, ", ".join(pkg_parts))
        except PermissionError:
            excel_warning = "Bill sent to Petpooja, but orders_log.xlsx is open in Excel. Close Excel to allow saving."

        return {
            "status": "ok",
            "mode": "petpooja",
            "order_id": order_id,
            "customer_name": order.customer_name.strip(),
            "payment_mode": order.payment_mode,
            "total_amount": order.total_amount,
            "packaging": ", ".join(pkg_parts) or "None",
            "excel_warning": excel_warning,
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))