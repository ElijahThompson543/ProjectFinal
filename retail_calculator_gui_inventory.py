#!/usr/bin/env python3
"""
Retail Calculator GUI (Tkinter) with Excel Inventory & Multi-Currency Cash Keypad

Features
--------
- Load inventory from an Excel .xlsx file.
  * Sheet must have columns in row 1 exactly:
    Name | Remaining products left | Price
- Inventory table with search filter and quantity field.
- Cart table with add / remove / clear cart.
- Tax rate persisted to a small text file (tax_rate.cfg).
- Payment selector: Cash / Card radio buttons above a large CHECKOUT button.
- Card checkout: goes directly to receipt.
- Cash checkout: opens a cash keypad popup with denomination buttons
  whose values depend on the selected currency.
- Cash keypad also has a "Custom" button to enter any amount.
- On successful Sale, it:
  * saves a receipt text file in ./receipts/
  * shows a receipt window
  * writes updated remaining inventory back into the Excel file
  * clears the cart
- "Change Currency" button:
  * Lets user pick a currency (by code) from a list.
  * Changes the currency symbol in all money labels and receipts.
  * Changes the cash keypad denominations to common notes/coins for that currency.
- "Template" button:
  * Creates/opens `inventory_template.xlsx` in the app folder.
  * Template has an `Inventory` sheet and an `Instructions` sheet explaining usage.

Dependencies
------------
- Python 3
- Tkinter (bundled with standard CPython on Windows)
- openpyxl:  pip install openpyxl

Run
---
Save this file as retail_calculator_gui_inventory.py and run:
    python retail_calculator_gui_inventory.py

Then use "Load Inventory (.xlsx)" to select your inventory file.
"""
## Import all packages for functions of the applications ##

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP, getcontext
from typing import List, Optional, Dict

import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

# External dependency
try:
    import openpyxl
except ImportError:
    openpyxl = None

# ----- decimal / money helpers -----

getcontext().prec = 28


def D(x: str | float | int) -> Decimal:
    return Decimal(str(x))


def money(x: Decimal) -> Decimal:
    return x.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


# ----- currency configuration -----

CURRENCY_INFO: Dict[str, Dict[str, object]] = {
    "USD": {
        "name": "United States dollar",
        "symbol": "$",
        # Typical US notes + coins
        "denoms": [
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
            "0.25",
            "0.10",
            "0.05",
            "0.01",
        ],
    },
    "EUR": {
        "name": "Euro",
        "symbol": "€",
        # Common euro banknotes and coins
        "denoms": [
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
            "0.10",
            "0.05",
            "0.02",
            "0.01",
        ],
    },
    "GBP": {
        "name": "Pound sterling",
        "symbol": "£",
        "denoms": [
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
            "0.10",
            "0.05",
            "0.02",
            "0.01",
        ],
    },
    "JPY": {
        "name": "Japanese yen",
        "symbol": "¥",
        # No fractional yen
        "denoms": [
            "10000",
            "5000",
            "2000",
            "1000",
            "500",
            "100",
            "50",
            "10",
            "5",
            "1",
        ],
    },
    "CNY": {
        "name": "Chinese yuan",
        "symbol": "¥",
        "denoms": [
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
            "0.50",
            "0.10",
        ],
    },
    "AUD": {
        "name": "Australian dollar",
        "symbol": "$",
        "denoms": [
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
            "0.10",
            "0.05",
        ],
    },
    "CAD": {
        "name": "Canadian dollar",
        "symbol": "$",
        "denoms": [
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.25",
            "0.10",
            "0.05",
        ],
    },
    "INR": {
        "name": "Indian rupee",
        "symbol": "₹",
        "denoms": [
            "2000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
        ],
    },
    "SEK": {
        "name": "Swedish krona",
        "symbol": "kr",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
        ],
    },
    "NOK": {
        "name": "Norwegian krone",
        "symbol": "kr",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
        ],
    },
    "DKK": {
        "name": "Danish krone",
        "symbol": "kr",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
        ],
    },
    "MXN": {
        "name": "Mexican peso",
        "symbol": "$",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
        ],
    },
    "BRL": {
        "name": "Brazilian real",
        "symbol": "R$",
        "denoms": [
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.25",
            "0.10",
            "0.05",
        ],
    },
    "ZAR": {
        "name": "South African rand",
        "symbol": "R",
        "denoms": [
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
            "0.10",
            "0.05",
        ],
    },
    "HKD": {
        "name": "Hong Kong dollar",
        "symbol": "$",
        "denoms": [
            "1000",
            "500",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
            "0.10",
        ],
    },
    "SGD": {
        "name": "Singapore dollar",
        "symbol": "$",
        "denoms": [
            "1000",
            "100",
            "50",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
            "0.10",
            "0.05",
        ],
    },
    "KRW": {
        "name": "South Korean won",
        "symbol": "₩",
        "denoms": [
            "50000",
            "10000",
            "5000",
            "1000",
            "500",
            "100",
            "50",
            "10",
        ],
    },
    "PLN": {
        "name": "Polish złoty",
        "symbol": "zł",
        "denoms": [
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
            "0.10",
            "0.05",
            "0.02",
            "0.01",
        ],
    },
    "CZK": {
        "name": "Czech koruna",
        "symbol": "Kč",
        "denoms": [
            "5000",
            "2000",
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
        ],
    },
    "HUF": {
        "name": "Hungarian forint",
        "symbol": "Ft",
        "denoms": [
            "20000",
            "10000",
            "5000",
            "2000",
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
        ],
    },
    "TRY": {
        "name": "Turkish lira",
        "symbol": "₺",
        "denoms": [
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
            "0.50",
            "0.25",
            "0.10",
            "0.05",
        ],
    },
    "RUB": {
        "name": "Russian ruble",
        "symbol": "₽",
        "denoms": [
            "5000",
            "2000",
            "1000",
            "500",
            "200",
            "100",
            "50",
            "10",
            "5",
            "2",
            "1",
        ],
    },
    "AED": {
        "name": "UAE dirham",
        "symbol": "د.إ",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
        ],
    },
    "SAR": {
        "name": "Saudi riyal",
        "symbol": "﷼",
        "denoms": [
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
        ],
    },
    "ILS": {
        "name": "Israeli new shekel",
        "symbol": "₪",
        "denoms": [
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.10",
        ],
    },
    "THB": {
        "name": "Thai baht",
        "symbol": "฿",
        "denoms": [
            "1000",
            "500",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.25",
        ],
    },
    "IDR": {
        "name": "Indonesian rupiah",
        "symbol": "Rp",
        "denoms": [
            "100000",
            "50000",
            "20000",
            "10000",
            "5000",
            "2000",
            "1000",
            "500",
            "200",
            "100",
        ],
    },
    "PHP": {
        "name": "Philippine peso",
        "symbol": "₱",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
            "0.25",
            "0.10",
        ],
    },
    "MYR": {
        "name": "Malaysian ringgit",
        "symbol": "RM",
        "denoms": [
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
            "0.50",
            "0.20",
            "0.10",
            "0.05",
        ],
    },
    "COP": {
        "name": "Colombian peso",
        "symbol": "$",
        "denoms": [
            "100000",
            "50000",
            "20000",
            "10000",
            "5000",
            "2000",
            "1000",
            "500",
            "200",
            "100",
            "50",
        ],
    },
    "CLP": {
        "name": "Chilean peso",
        "symbol": "$",
        "denoms": [
            "20000",
            "10000",
            "5000",
            "2000",
            "1000",
            "500",
            "100",
        ],
    },
    "ARS": {
        "name": "Argentine peso",
        "symbol": "$",
        "denoms": [
            "10000",
            "5000",
            "2000",
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
        ],
    },
    "NGN": {
        "name": "Nigerian naira",
        "symbol": "₦",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
        ],
    },
    "KES": {
        "name": "Kenyan shilling",
        "symbol": "KSh",
        "denoms": [
            "1000",
            "500",
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "1",
        ],
    },
    "GHS": {
        "name": "Ghanaian cedi",
        "symbol": "₵",
        "denoms": [
            "200",
            "100",
            "50",
            "20",
            "10",
            "5",
            "2",
            "1",
            "0.50",
            "0.20",
        ],
    },
}
# Set default to USD #
DEFAULT_CURRENCY_CODE = "USD"
# Links the template button to our template #
TEMPLATE_FILENAME = "inventory_template.xlsx"

# Global symbol used for receipts and labels; updated when currency changes
CURRENCY = CURRENCY_INFO[DEFAULT_CURRENCY_CODE]["symbol"]  # type: ignore[index]


# ----- data models -----


@dataclass
class Item:
    name: str
    unit_price: Decimal
    qty: Decimal

    def line_total(self) -> Decimal:
        return money(self.unit_price * self.qty)


@dataclass
class Cart:
    items: List[Item] = field(default_factory=list)
    tax_rate_pct: Decimal = D("0.00")

    @property
    def subtotal(self) -> Decimal:
        total = sum((it.line_total() for it in self.items), D("0.00"))
        return money(total)
    
    @property
    def taxed_subtotal(self) -> Decimal:
        return money(self.subtotal)
    
    @property
    def tax_amount(self) -> Decimal:
        return money(self.taxed_subtotal * (self.tax_rate_pct / D("100")))

    @property
    def total(self) -> Decimal:
        return money(self.taxed_subtotal + self.tax_amount)

    def add_item(self, name: str, unit_price: Decimal, qty: Decimal):
        for it in self.items:
            if it.name == name and it.unit_price == unit_price:
                it.qty = money(it.qty + qty)
                return
        self.items.append(Item(name, unit_price, qty))

    def remove_item(self, index: int):
        if 0 <= index < len(self.items):
            del self.items[index]

    def clear(self):
        self.items.clear()

    def purchased_summary(self) -> Dict[str, Decimal]:
        out: Dict[str, Decimal] = {}
        for it in self.items:
            out[it.name] = out.get(it.name, D("0")) + it.qty
        return out

    def receipt_text(
        self,
        store_name: str,
        payment_method: str,
        cash_given: Optional[Decimal],
        change_due: Optional[Decimal],
    ) -> str:
        lines: List[str] = []
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        lines.append(store_name)
        lines.append(now)
        lines.append("-" * 46)
        for idx, it in enumerate(self.items, start=1):
            price = f"{CURRENCY}{money(it.unit_price):.2f}"
            total = f"{CURRENCY}{it.line_total():.2f}"
            qty_str = (
                f"{it.qty.normalize():f}".rstrip("0").rstrip(".")
                if "." in f"{it.qty}"
                else f"{it.qty}"
            )
            lines.append(f"{idx:>2}. {it.name}")
            lines.append(f"    {qty_str} x {price:<10} = {total:>10}")
        lines.append("-" * 46)
        lines.append(f"Subtotal:                 {CURRENCY}{self.subtotal:.2f}")
        lines.append(f"Taxable Subtotal:         {CURRENCY}{self.taxed_subtotal:.2f}")
        lines.append(
            f"Tax @ {self.tax_rate_pct}%:         {CURRENCY}{self.tax_amount:.2f}"
        )
        lines.append(f"TOTAL:                    {CURRENCY}{self.total:.2f}")
        lines.append("-" * 46)
        if payment_method:
            lines.append(f"Payment: {payment_method}")
        if cash_given is not None:
            lines.append(f"Cash Given:               {CURRENCY}{cash_given:.2f}")
        if change_due is not None:
            lines.append(f"Change:                   {CURRENCY}{change_due:.2f}")
        lines.append("-" * 46)
        lines.append("Thank you for your business!")
        return "\n".join(lines)


class Inventory:
    def __init__(self):
        self.path: Optional[str] = None
        self.rows: List[Dict[str, object]] = []
        self.index_by_name: Dict[str, int] = {}
        self.headers = ("Name", "Remaining products left", "Price")

    def is_loaded(self) -> bool:
        return self.path is not None and len(self.rows) > 0

    def load(self, path: str) -> None:
        if openpyxl is None:
            raise RuntimeError("openpyxl is required. Install with: pip install openpyxl")
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        hdrs = [ws.cell(row=1, column=c).value for c in range(1, 4)]
        if tuple(hdrs) != self.headers:
            raise ValueError(f"Header mismatch. Expected {self.headers}, got {tuple(hdrs)}")
        self.rows.clear()
        self.index_by_name.clear()
        for r in range(2, ws.max_row + 1):
            name = ws.cell(row=r, column=1).value
            remaining = ws.cell(row=r, column=2).value
            price = ws.cell(row=r, column=3).value
            if name is None:
                continue
            try:
                rem = int(remaining)
            except Exception:
                rem = 0
            try:
                pr = money(D(str(price)))
            except Exception:
                pr = D("0.00")
            self.rows.append(
                {
                    "name": str(name),
                    "remaining": rem,
                    "price": pr,
                    "excel_row": r,
                }
            )
        for idx, row in enumerate(self.rows):
            self.index_by_name[row["name"]] = idx
        self.path = path

    def available(self, name: str, reserved_in_cart: Decimal) -> int:
        idx = self.index_by_name.get(name)
        if idx is None:
            return 0
        base = self.rows[idx]["remaining"]
        reserved_int = int(Decimal(reserved_in_cart))
        return max(0, int(base) - reserved_int)

    def get_price(self, name: str) -> Optional[Decimal]:
        idx = self.index_by_name.get(name)
        if idx is None:
            return None
        return self.rows[idx]["price"]

    def write_back_after_checkout(self, purchased: Dict[str, Decimal]) -> None:
        if not self.is_loaded() or openpyxl is None:
            return
        wb = openpyxl.load_workbook(self.path)
        ws = wb.active
        for name, qty in purchased.items():
            idx = self.index_by_name.get(name)
            if idx is None:
                continue
            row = self.rows[idx]
            new_remaining = max(0, int(row["remaining"]) - int(qty))
            ws.cell(row=row["excel_row"], column=2).value = new_remaining
            row["remaining"] = new_remaining
        wb.save(self.path)


class RetailGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Retail Calculator (Excel Inventory)")
        self.geometry("1080x720")
        self.minsize(980, 620)

        # State
        self.store_name = tk.StringVar(value="My Store")
        self.cart = Cart()
        self.inventory = Inventory()
        self.tax_cfg = "tax_rate.cfg"

        # Payment mode state: 'card' (default) or 'cash'
        self.payment_mode = tk.StringVar(value="card")

        # Currency state
        self.currency_code = DEFAULT_CURRENCY_CODE
        self.cash_denoms: List[Decimal] = [
            D(d) for d in CURRENCY_INFO[self.currency_code]["denoms"]  # type: ignore[index]
        ]
        global CURRENCY
        CURRENCY = CURRENCY_INFO[self.currency_code]["symbol"]  # type: ignore[index]

        # Styles for big buttons
        self.style = ttk.Style(self)
        self.style.configure(
            "BigCheckout.TButton",
            font=("TkDefaultFont", 12, "bold"),
            padding=(14, 10),
        )

        self._load_tax_rate()

        # UI
        self._build_header()
        self._build_inventory_panel()
        self._build_cart_table()
        self._build_totals_panel()
        self._build_controls()

        self._refresh_totals()

    # ---------- persistence ----------
    def _load_tax_rate(self):
        try:
            if os.path.exists(self.tax_cfg):
                with open(self.tax_cfg, "r", encoding="utf-8") as f:
                    val = f.read().strip()
                    if val:
                        self.cart.tax_rate_pct = D(val)
        except Exception:
            pass
# Functionally of the tax rate button #

    def _save_tax_rate(self):
        try:
            with open(self.tax_cfg, "w", encoding="utf-8") as f:
                f.write(str(self.cart.tax_rate_pct))
        except Exception:
            pass
# saves the tax rate and thrwows it in the "tax>rate.cfg" file #

    # ---------- UI sections ----------
    def _build_header(self):
        frm = ttk.Frame(self, padding=8)
        frm.pack(fill="x")

        ttk.Label(frm, text="Tax Rate (%)").pack(side="left")
        self.tax_var = tk.StringVar(value=str(self.cart.tax_rate_pct))
        ttk.Entry(frm, textvariable=self.tax_var, width=8).pack(side="left", padx=(6, 0))
        ttk.Button(frm, text="Set Tax", command=self._set_tax).pack(side="left", padx=8)

        # Change currency button + label
        ttk.Button(frm, text="Change Currency", command=self._change_currency).pack(
            side="left", padx=8
        )
        self.currency_lbl = ttk.Label(
            frm,
            text=f"Currency: {self.currency_code} ({CURRENCY})",
        )
        self.currency_lbl.pack(side="left", padx=(8, 0))

        # Right side: load inventory + template + path label stacked vertically
        right = ttk.Frame(frm)
        right.pack(side="right")
        ttk.Button(right, text="Load Inventory (.xlsx)", command=self._load_inventory).pack(
            fill="x"
        )
        ttk.Button(right, text="Template", command=self._open_template).pack(
            fill="x", pady=(4, 0)
        )
        self.inv_path_lbl = ttk.Label(right, text="No inventory loaded")
        self.inv_path_lbl.pack(fill="x", pady=(4, 0))

    def _build_inventory_panel(self):
        outer = ttk.Frame(self, padding=(8, 0, 8, 8))
        outer.pack(fill="x")

        top = ttk.LabelFrame(outer, text="Inventory (Excel)", padding=8)
        top.pack(fill="x")

        self.search_var = tk.StringVar()
        ttk.Label(top, text="Search").pack(side="left")
        ent = ttk.Entry(top, textvariable=self.search_var, width=34)
        ent.pack(side="left", padx=6)
        ent.bind("<KeyRelease>", lambda e: self._refresh_inventory_table())

        ttk.Label(top, text="Qty").pack(side="left", padx=(12, 4))
        self.qty_var = tk.StringVar(value="1")
        ttk.Entry(top, textvariable=self.qty_var, width=8).pack(side="left")

        ttk.Button(top, text="Add Selected to Cart", command=self._add_from_inventory).pack(
            side="left", padx=6
        )
# Build the entire panel above the inventory table # 

        # Inventory table
        table_frame = ttk.Frame(self, padding=(8, 0, 8, 8))
        table_frame.pack(fill="both", expand=False)

        cols = ("name", "remaining", "price")
        self.inv_tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=8)
        self.inv_tree.heading("name", text="Name")
        self.inv_tree.heading("remaining", text="Remaining")
        self.inv_tree.heading("price", text=f"Price ({CURRENCY})")
        self.inv_tree.column("name", width=520, anchor="w")
        self.inv_tree.column("remaining", width=120, anchor="e")
        self.inv_tree.column("price", width=140, anchor="e")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.inv_tree.yview)
        self.inv_tree.configure(yscroll=vsb.set)
        self.inv_tree.pack(side="left", fill="x", expand=True)
        vsb.pack(side="left", fill="y")
# Builds the inventory table #

        # Double-click to add 1 unit quickly
        self.inv_tree.bind("<Double-1>", lambda e: self._quick_add_one())

    def _build_cart_table(self):
        frm = ttk.LabelFrame(self, text="Cart", padding=8)
        frm.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        cols = ("name", "qty", "unit", "total")
        self.tree = ttk.Treeview(frm, columns=cols, show="headings", height=10)
        self.tree.heading("name", text="Item")
        self.tree.heading("qty", text="Qty")
        self.tree.heading("unit", text=f"Unit ({CURRENCY})")
        self.tree.heading("total", text=f"Line Total ({CURRENCY})")

        self.tree.column("name", width=450, anchor="w")
        self.tree.column("qty", width=80, anchor="e")
        self.tree.column("unit", width=120, anchor="e")
        self.tree.column("total", width=140, anchor="e")

        vsb = ttk.Scrollbar(frm, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscroll=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="left", fill="y")
# Builds the cart table #

        # Control column on the right
        ctrl = ttk.Frame(frm)
        ctrl.pack(side="left", fill="y", padx=8)

        ttk.Button(ctrl, text="Clear Cart", command=self._clear_cart).pack(
            fill="x", pady=(0, 6)
        )
        ttk.Button(ctrl, text="Remove Selected", command=self._remove_selected).pack(
            fill="x"
        )

        # Small Calculator button above payment / checkout
        ttk.Button(ctrl, text="Calculator", command=self._open_calculator).pack(
            fill="x", pady=(10, 6)
        )

        # Payment mode buttons
        pm = ttk.Frame(ctrl)
        pm.pack(fill="x", pady=(10, 6))
        ttk.Label(pm, text="Payment:").pack(anchor="w")
        self.btn_cash = ttk.Radiobutton(
            pm, text="Cash", value="cash", variable=self.payment_mode
        )
        self.btn_card = ttk.Radiobutton(
            pm, text="Card", value="card", variable=self.payment_mode
        )
        self.btn_cash.pack(side="left", padx=(0, 8))
        self.btn_card.pack(side="left")

        # Big Checkout button at bottom
        ttk.Button(
            ctrl,
            text="CHECKOUT",
            style="BigCheckout.TButton",
            command=self._checkout,
        ).pack(fill="x", pady=(6, 6))

    def _build_totals_panel(self):
        frm = ttk.LabelFrame(self, text="Totals", padding=8)
        frm.pack(fill="x", padx=8, pady=8)

        self.subtotal_lbl = ttk.Label(frm, text="Subtotal: $0.00")
        self.taxable_lbl = ttk.Label(frm, text="Taxable Subtotal: $0.00")
        self.tax_lbl = ttk.Label(frm, text="Tax: $0.00")
        self.total_lbl = ttk.Label(
            frm, text="TOTAL: $0.00", font=("TkDefaultFont", 11, "bold")
        )
        self.subtotal_lbl.grid(row=0, column=0, sticky="w")
        self.taxable_lbl.grid(row=0, column=2, sticky="w", padx=(20, 0))
        self.tax_lbl.grid(row=0, column=3, sticky="w", padx=(20, 0))
        self.total_lbl.grid(row=0, column=4, sticky="e")
        frm.columnconfigure(4, weight=1)

# Builds the totals panel at the bottom of the screen #

    def _build_controls(self):
        frm = ttk.Frame(self, padding=(8, 0, 8, 8))
        frm.pack(fill="x")

    # ---------- cash keypad ----------
    def _open_cash_keypad(self):
        total = self.cart.total
        win = tk.Toplevel(self)
        win.title("Cash Received")
        win.geometry("420x380")
        win.grab_set()  # modal

        state: Dict[str, List[Decimal]] = {"entries": []}

        def calc_received() -> Decimal:
            return money(sum(state["entries"], D("0.00")))

        def update_labels():
            received = calc_received()
            remaining = money(total - received)
            change = money(received - total) if received >= total else D("0.00")
            lbl_total.config(text=f"Total: {CURRENCY}{total:.2f}")
            lbl_received.config(text=f"Received: {CURRENCY}{received:.2f}")
            if received < total:
                lbl_remaining.config(text=f"Remaining: {CURRENCY}{remaining:.2f}")
                lbl_change.config(text=f"Change: {CURRENCY}0.00")
            else:
                lbl_remaining.config(text=f"Remaining: {CURRENCY}0.00")
                lbl_change.config(text=f"Change: {CURRENCY}{change:.2f}")

# Builds the live-updating labels visible in the checkout screen #

        def add_amount(val: Decimal):
            state["entries"].append(money(val))
            update_labels()

        def delete_last():
            if state["entries"]:
                state["entries"].pop()
                update_labels()

        def clear_all():
            state["entries"].clear()
            update_labels()

        def finalize_sale():
            received = calc_received()
            if received < total:
                messagebox.showwarning(
                    "Insufficient",
                    f"Need at least {CURRENCY}{(total - received):.2f} more.",
                )
                return
            change_due = money(received - total)
            win.destroy()
            self._complete_sale(
                payment_method="Cash", cash_given=received, change_due=change_due
            )

# Builds static labels in checkout screen #

        # Labels
        lbl_total = ttk.Label(win, font=("TkDefaultFont", 11, "bold"))
        lbl_received = ttk.Label(win)
        lbl_remaining = ttk.Label(win)
        lbl_change = ttk.Label(win)
        lbl_total.pack(anchor="w", padx=10, pady=(10, 2))
        lbl_received.pack(anchor="w", padx=10)
        lbl_remaining.pack(anchor="w", padx=10)
        lbl_change.pack(anchor="w", padx=10, pady=(0, 10))

        # Denomination buttons (per-currency)
        grid = ttk.Frame(win)
        grid.pack(padx=10, pady=4, fill="x")

        denoms = self.cash_denoms
        r = c = 0
        for val in denoms:
            b = ttk.Button(
                grid,
                text=f"+{CURRENCY}{val:.2f}",
                command=lambda v=val: add_amount(v),
            )
            b.grid(row=r, column=c, padx=4, pady=4, sticky="nsew")
            c += 1
            if c == 5:
                r += 1
                c = 0
        for i in range(5):
            grid.columnconfigure(i, weight=1)

        # Custom amount button
        def add_custom():
            s = simpledialog.askstring(
                "Custom Amount",
                f"Enter custom amount in {self.currency_code}:",
                parent=win,
            )
            if not s:
                return
            val = self._parse_decimal(s, allow_zero=False)
            if val is None:
                messagebox.showerror("Invalid", "Enter a valid positive amount.")
                return
            add_amount(val)

        custom_frame = ttk.Frame(win)
        custom_frame.pack(fill="x", padx=10, pady=(0, 4))
        ttk.Button(custom_frame, text="Custom", command=add_custom).pack(side="left")

        # Action buttons
        actions = ttk.Frame(win)
        actions.pack(fill="x", padx=10, pady=8)
        ttk.Button(actions, text="Delete", command=delete_last).pack(side="left")
        ttk.Button(actions, text="Clear", command=clear_all).pack(side="left", padx=6)
        ttk.Button(actions, text="Sale", command=finalize_sale).pack(side="right")

        update_labels()

    # ---------- currency change ----------
    def _change_currency(self):
        """Open a popup to choose a currency and update symbol + cash denominations."""
        win = tk.Toplevel(self)
        win.title("Change Currency")
        win.geometry("320x200")
        win.grab_set()

        ttk.Label(win, text="Select currency code:").pack(
            anchor="w", padx=10, pady=(10, 4)
        )

        codes = sorted(CURRENCY_INFO.keys())
        var = tk.StringVar(value=self.currency_code)
        combo = ttk.Combobox(win, textvariable=var, values=codes, state="readonly")
        combo.pack(fill="x", padx=10)

        btn_frame = ttk.Frame(win)
        btn_frame.pack(fill="x", padx=10, pady=10)
        ttk.Button(btn_frame, text="Cancel", command=win.destroy).pack(
            side="right", padx=(6, 0)
        )
    
# Defines the currency conversion functions #

        def apply_choice():
            code = combo.get().strip()
            if code not in CURRENCY_INFO:
                win.destroy()
                return
            info = CURRENCY_INFO[code]
            self.currency_code = code
            global CURRENCY
            CURRENCY = info["symbol"]  # type: ignore[index]
            self.cash_denoms = [
                D(d) for d in info["denoms"]  # type: ignore[index]
            ]
            self.currency_lbl.config(
                text=f"Currency: {self.currency_code} ({CURRENCY})"
            )
            self._refresh_currency_labels()
            win.destroy()

        ttk.Button(btn_frame, text="OK", command=apply_choice).pack(side="right")

# Apply the currency conversion universally #

    def _refresh_currency_labels(self):
        # Update column headers that include currency symbol
        self.inv_tree.heading("price", text=f"Price ({CURRENCY})")
        self.tree.heading("unit", text=f"Unit ({CURRENCY})")
        self.tree.heading("total", text=f"Line Total ({CURRENCY})")
        # Update totals labels
        self._refresh_totals()

    # ---------- actions ----------
    def _clear_cart(self):
        if self.cart.items and not messagebox.askyesno(
            "Clear Cart", "Clear the entire cart?"
        ):
            return
        self.cart.clear()
        self._refresh_table()
        self._refresh_inventory_table()

    def _open_calculator(self):
        win = tk.Toplevel(self)
        win.title("Calculator")
        win.geometry("260x280")
        win.resizable(False, False)

        expr_var = tk.StringVar()

        entry = ttk.Entry(win, textvariable=expr_var, justify="right")
        entry.pack(fill="x", padx=10, pady=10)
        entry.focus_set()

        def append(ch: str):
            expr_var.set(expr_var.get() + ch)

        def clear():
            expr_var.set("")

        def backspace():
            expr_var.set(expr_var.get()[:-1])

        def evaluate():
            txt = expr_var.get()
            try:
                result = eval(txt, {"__builtins__": None}, {})
                expr_var.set(str(result))
            except Exception:
                messagebox.showerror("Calculator", "Invalid expression")

        btn_frame = ttk.Frame(win)
        btn_frame.pack(expand=True, fill="both", padx=10, pady=(0, 10))

        layout = [
            ["7", "8", "9", "/"],
            ["4", "5", "6", "*"],
            ["1", "2", "3", "-"],
            ["0", ".", "C", "+"],
            ["<-", "=", "", ""],
        ]

        for r, row in enumerate(layout):
            for c, label in enumerate(row):
                if not label:
                    continue
                if label == "C":
                    cmd = clear
                elif label == "=":
                    cmd = evaluate
                elif label == "<-":
                    cmd = backspace
                else:
                    cmd = lambda ch=label: append(ch)
                b = ttk.Button(btn_frame, text=label, command=cmd)
                b.grid(row=r, column=c, padx=3, pady=3, sticky="nsew")

        for i in range(4):
            btn_frame.columnconfigure(i, weight=1)
        for i in range(5):
            btn_frame.rowconfigure(i, weight=1)

# Builds and defines functions of the calculator #

    def _parse_decimal(self, s: str, allow_zero=True) -> Optional[Decimal]:
        try:
            val = Decimal(s.replace(",", "").strip())
            if not allow_zero and val <= 0:
                raise ValueError
            if val < 0:
                raise ValueError
            return money(val)
        except Exception:
            return None

    def _load_inventory(self):
        path = filedialog.askopenfilename(
            title="Open Inventory Excel", filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if not path:
            return
        try:
            self.inventory.load(path)
        except Exception as e:
            messagebox.showerror("Inventory", f"Failed to load: {e}")
            return
        self.inv_path_lbl.config(text=os.path.basename(path))
        self._refresh_inventory_table()

# Defines the load inventory button and its functionallity #

    def _refresh_inventory_table(self):
        query = getattr(self, "search_var", tk.StringVar()).get().strip().lower()
        for row in self.inv_tree.get_children():
            self.inv_tree.delete(row)
        if not self.inventory.is_loaded():
            return
        reserved = self.cart.purchased_summary()
        for row in self.inventory.rows:
            name = row["name"]
            if query and query not in name.lower():
                continue
            base_remaining = int(row["remaining"])
            reserved_qty = reserved.get(name, D("0"))
            available = max(0, base_remaining - int(reserved_qty))
            price = row["price"]
            self.inv_tree.insert(
                "",
                "end",
                values=(name, str(available), f"{price:.2f}"),
            )
 
# Makes the excel sheet live updating #

    def _selected_inventory_name(self) -> Optional[str]:
        sel = self.inv_tree.selection()
        if not sel:
            return None
        return self.inv_tree.set(sel[0], "name")

    def _add_from_inventory(self):
        if not self.inventory.is_loaded():
            messagebox.showinfo("Inventory", "Load an Excel inventory first.")
            return
        name = self._selected_inventory_name()
        if not name:
            messagebox.showinfo(
                "Add to Cart", "Select an item in the inventory table first."
            )
            return
        qty_str = self.qty_var.get().strip() or "1"
        qty = self._parse_decimal(qty_str, allow_zero=False)
        if qty is None:
            messagebox.showerror("Invalid", "Enter a valid positive quantity.")
            return
        try:
            qty_int = int(qty)
        except Exception:
            messagebox.showerror(
                "Invalid", "Inventory quantities must be whole numbers."
            )
            return

        price = self.inventory.get_price(name)
        if price is None:
            messagebox.showerror("Inventory", f"Price not found for '{name}'.")
            return
        reserved = self.cart.purchased_summary().get(name, D("0"))
        available = self.inventory.available(name, reserved)
        if qty_int > available:
            messagebox.showwarning(
                "Insufficient Stock", f"Only {available} left for '{name}'."
            )
            return

        self.cart.add_item(name, price, D(qty_int))
        self._refresh_table()
        self._refresh_inventory_table()
        self.qty_var.set("1")

    def _quick_add_one(self):
        if not self.inventory.is_loaded():
            return
        name = self._selected_inventory_name()
        if not name:
            return
        price = self.inventory.get_price(name)
        if price is None:
            return
        reserved = self.cart.purchased_summary().get(name, D("0"))
        available = self.inventory.available(name, reserved)
        if available <= 0:
            messagebox.showwarning("Out of Stock", f"No more '{name}' available.")
            return
        self.cart.add_item(name, price, D(1))
        self._refresh_table()
        self._refresh_inventory_table()

    def _remove_selected(self):
        idx = self._selected_cart_index()
        if idx is None:
            messagebox.showinfo("Remove Item", "Select an item first.")
            return
        self.cart.remove_item(idx)
        self._refresh_table()
        self._refresh_inventory_table()

    def _selected_cart_index(self) -> Optional[int]:
        sel = self.tree.selection()
        if not sel:
            return None
        item_id = sel[0]
        return int(self.tree.index(item_id))

    def _set_tax(self):
        d = self._parse_decimal(self.tax_var.get())
        if d is None:
            messagebox.showerror(
                "Invalid", "Enter a valid non-negative tax rate (e.g., 8.25)."
            )
            return
        self.cart.tax_rate_pct = d
        self._save_tax_rate()
        self._refresh_totals()

    def _checkout(self):
        if not self.cart.items:
            messagebox.showinfo("Checkout", "Cart is empty.")
            return
        mode = self.payment_mode.get()
        if mode == "card":
            self._complete_sale(
                payment_method="Card", cash_given=None, change_due=None
            )
        else:
            self._open_cash_keypad()

    def _complete_sale(
        self,
        payment_method: str,
        cash_given: Optional[Decimal],
        change_due: Optional[Decimal],
    ):
        receipt = self.cart.receipt_text(
            self.store_name.get(), payment_method, cash_given, change_due
        )
        os.makedirs("receipts", exist_ok=True)
        fname = datetime.now().strftime("receipts/receipt-%Y%m%d-%H%M%S.txt")
        with open(fname, "w", encoding="utf-8") as f:
            f.write(receipt)
        self._show_receipt_window(receipt, fname)

        try:
            if self.inventory.is_loaded():
                self.inventory.write_back_after_checkout(
                    self.cart.purchased_summary()
                )
        except Exception as e:
            messagebox.showwarning(
                "Inventory Write-Back", f"Could not update Excel: {e}"
            )

        self.cart.clear()
        self._refresh_table()
        self._refresh_inventory_table()

    def _show_receipt_window(self, text: str, path: str):
        win = tk.Toplevel(self)
        win.title("Receipt")
        win.geometry("600x480")
        txt = tk.Text(win, wrap="word")
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", text)
        txt.config(state="disabled")
        bar = ttk.Frame(win)
        bar.pack(fill="x")
        ttk.Label(bar, text=f"Saved to: {os.path.abspath(path)}").pack(
            side="left", padx=8, pady=6
        )
        ttk.Button(
            bar,
            text="Open Folder",
            command=lambda: self._open_folder(os.path.dirname(path)),
        ).pack(side="right", padx=8)
        ttk.Button(bar, text="Close", command=win.destroy).pack(side="right")

    def _open_folder(self, folder: str):
        try:
            if os.name == "nt":
                os.startfile(os.path.abspath(folder))  # type: ignore[attr-defined]
            elif os.name == "posix":
                import subprocess
                import sys

                opener = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.Popen([opener, os.path.abspath(folder)])
        except Exception:
            pass

    def _ensure_template_exists(self) -> bool:
        """Create the inventory template Excel file if it does not exist."""
        if openpyxl is None:
            messagebox.showerror(
                "Template",
                "openpyxl is required to create the template. Install it with: pip install openpyxl",
            )
            return False
        if os.path.exists(TEMPLATE_FILENAME):
            return True
        try:
            wb = openpyxl.Workbook()
            inv = wb.active
            inv.title = "Inventory"
            # Required headers
            inv["A1"] = "Name"
            inv["B1"] = "Remaining products left"
            inv["C1"] = "Price"
            # Example rows
            inv["A2"] = "Example Item 1"
            inv["B2"] = 10
            inv["C2"] = 4.99
            inv["A3"] = "Example Item 2"
            inv["B3"] = 5
            inv["C3"] = 1.50

            # Instructions sheet
            inst = wb.create_sheet("Instructions")
            lines = [
                "How to use this inventory template",
                "",
                "1. Use the 'Inventory' sheet to list all products.",
                "2. Row 1 MUST stay exactly as:",
                "   Name | Remaining products left | Price",
                "3. Each row below is one product:",
                "   - Name: product name as text.",
                "   - Remaining products left: whole number inventory count.",
                "   - Price: price per unit as a number (no currency symbol).",
                "4. Do not insert completely blank rows inside the product list.",
                "5. Save the file as .xlsx and load it from the app using 'Load Inventory (.xlsx)'.",
                "",
                "You may add extra sheets (e.g., categories, vendors),",
                "but the app only reads the 'Inventory' sheet with the 3 required columns.",
            ]
            for i, line in enumerate(lines, start=1):
                inst[f"A{i}"] = line

            wb.save(TEMPLATE_FILENAME)
            return True
        except Exception as e:
            messagebox.showerror("Template", f"Could not create template: {e}")
            return False

    def _open_template(self):
        """Open the inventory template Excel file, creating it if needed."""
        if not self._ensure_template_exists():
            return
        try:
            path = os.path.abspath(TEMPLATE_FILENAME)
            if os.name == "nt":
                os.startfile(path)  # type: ignore[attr-defined]
            elif os.name == "posix":
                import subprocess
                import sys

                opener = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.Popen([opener, path])
        except Exception as e:
            messagebox.showerror("Template", f"Could not open template: {e}")

    def _refresh_table(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        for it in self.cart.items:
            self.tree.insert(
                "",
                "end",
                values=(
                    it.name,
                    str(it.qty),
                    f"{it.unit_price:.2f}",
                    f"{it.line_total():.2f}",
                ),
            )
        self._refresh_totals()

    def _refresh_totals(self):
        self.subtotal_lbl.config(text=f"Subtotal: {CURRENCY}{self.cart.subtotal:.2f}")
        self.taxable_lbl.config(
            text=f"Taxable Subtotal: {CURRENCY}{self.cart.taxed_subtotal:.2f}"
        )
        self.tax_lbl.config(text=f"Tax: {CURRENCY}{self.cart.tax_amount:.2f}")
        self.total_lbl.config(text=f"TOTAL: {CURRENCY}{self.cart.total:.2f}")


def main():
    app = RetailGUI()
    app.mainloop()


if __name__ == "__main__":
    main()