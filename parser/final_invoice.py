from __future__ import annotations

import re
from html.parser import HTMLParser
from typing import Any, List, Optional, Sequence, Tuple

from models import InvoiceItem, InvoiceSummary
from money import parse_money
from pdf_utils import extract_tables, extract_text

from ._text_parse import find_label_value, find_money_after_label, merge_wrapped_product_block


def _norm_cell(x: Any) -> str:
    if x is None:
        return ""
    return re.sub(r"\s+", " ", str(x).strip())


class _HtmlTableAndTextParser(HTMLParser):
    """Estrae tutte le tabelle HTML (gestendo tabelle annidate) e il testo leggibile."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._table_stack: List[List[List[str]]] = []
        self._row_stack: List[Optional[List[str]]] = []
        self._cell_stack: List[Optional[List[str]]] = []
        self.tables: List[List[List[str]]] = []
        self._text_parts: List[str] = []
        self._skip_depth = 0

    def handle_starttag(self, tag: str, attrs) -> None:
        t = tag.lower()
        if t in ("style", "script", "head"):
            self._skip_depth += 1
            return
        if self._skip_depth:
            return
        if t == "table":
            self._table_stack.append([])
            self._row_stack.append(None)
            self._cell_stack.append(None)
        elif t == "tr" and self._table_stack:
            row: List[str] = []
            self._table_stack[-1].append(row)
            self._row_stack[-1] = row
        elif t in ("td", "th") and self._table_stack and self._row_stack[-1] is not None:
            self._cell_stack[-1] = []
        elif t in ("br", "p", "div", "tr"):
            self._text_parts.append("\n")
            if self._cell_stack and self._cell_stack[-1] is not None and t == "br":
                self._cell_stack[-1].append(" ")

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("style", "script", "head"):
            if self._skip_depth > 0:
                self._skip_depth -= 1
            return
        if self._skip_depth:
            return
        if t in ("td", "th") and self._cell_stack and self._cell_stack[-1] is not None:
            cell_txt = _norm_cell("".join(self._cell_stack[-1]))
            if self._row_stack[-1] is not None:
                self._row_stack[-1].append(cell_txt)
            self._cell_stack[-1] = None
            self._text_parts.append(" ")
        elif t == "tr" and self._row_stack:
            self._row_stack[-1] = None
            self._text_parts.append("\n")
        elif t == "table" and self._table_stack:
            tbl = self._table_stack.pop()
            self._row_stack.pop()
            self._cell_stack.pop()
            if tbl:
                self.tables.append(tbl)
            self._text_parts.append("\n")
        elif t in ("p", "div"):
            self._text_parts.append("\n")

    def handle_data(self, data: str) -> None:
        if self._skip_depth or not data:
            return
        if self._cell_stack and self._cell_stack[-1] is not None:
            self._cell_stack[-1].append(data)
        self._text_parts.append(data)

    def get_text(self) -> str:
        lines = [_norm_cell(ln) for ln in "".join(self._text_parts).splitlines()]
        return "\n".join(ln for ln in lines if ln)


def extract_html_text_and_tables(html_str: str) -> Tuple[str, List[List[List[str]]]]:
    p = _HtmlTableAndTextParser()
    p.feed(html_str or "")
    p.close()
    return p.get_text(), p.tables


def _final_header_map(header: Sequence[Any]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for idx, raw in enumerate(header):
        key = _norm_cell(raw).upper()
        if not key:
            continue
        if "PLCB" in key and "ITEM" in key:
            mapping["PLCB"] = idx
        if "DESCRIPTION" in key:
            mapping["DESC"] = idx
        if "UNIT" in key and ("SIZE" in key or "VOL" in key):
            mapping["VOL"] = idx
        if "UNIT" in key and "PRICE" in key:
            mapping["UPRICE"] = idx
        if key == "QTY" or ("INVOICE" in key and "QTY" in key) or ("UNIT" in key and "QTY" in key):
            mapping["QTY"] = idx
        if key == "UOM":
            mapping["UOM"] = idx
        if "LINE" in key and "AMOUNT" in key:
            mapping["LAMOUNT"] = idx
        if re.fullmatch(r"LINE(\s*#|\s*NO\.?)?", key):
            mapping.setdefault("LINE", idx)
    return mapping


def _cell(row: Sequence[Any], idx: int) -> str:
    if idx < 0 or idx >= len(row):
        return ""
    return _norm_cell(row[idx])


def _row_to_item_final(row: Sequence[Any], col: dict[str, int]) -> Optional[InvoiceItem]:
    line_s = _cell(row, col.get("LINE", 0))
    code_raw = _cell(row, col.get("PLCB", 1))
    # Nei PDF "FINAL INVOICE" il codice a 9 cifre può andare a capo (es. "00000 8435").
    code = re.sub(r"\s+", "", code_raw)
    try:
        line_no = int(re.match(r"^(\d+)$", line_s).group(1))  # type: ignore[union-attr]
    except (AttributeError, ValueError):
        return None
    if not re.fullmatch(r"\d{4,12}", code):
        return None

    desc = _cell(row, col["DESC"]) if "DESC" in col else ""
    vol = _cell(row, col["VOL"]) if "VOL" in col else ""
    unit_price = parse_money(_cell(row, col["UPRICE"])) if "UPRICE" in col else 0.0
    qty_f = parse_money(_cell(row, col["QTY"])) if "QTY" in col else 0.0
    uom = _cell(row, col["UOM"]) if "UOM" in col else "Each"
    line_amt = parse_money(_cell(row, col["LAMOUNT"])) if "LAMOUNT" in col else 0.0
    unit_qty = int(round(qty_f))

    if not desc:
        parts = [_norm_cell(c) for c in row if _norm_cell(c)]
        desc = " ".join(parts[2:])

    if line_amt == 0 and unit_price and unit_qty:
        line_amt = unit_price * unit_qty

    return InvoiceItem(
        line=line_no,
        plcb_code=code,
        description=desc,
        unit_volume=vol,
        uom=uom or "Each",
        base_price=unit_price,
        base_freight=0.0,
        ltmf=0.0,
        total_unit_price=unit_price,
        unit_qty=unit_qty,
        line_amount=line_amt,
        case_pack=None,
    )


def _parse_items_from_tables(tables: Sequence[Sequence[Sequence[Any]]]) -> List[InvoiceItem]:
    items: List[InvoiceItem] = []
    for tbl in tables:
        if not tbl:
            continue
        header_idx = None
        col: dict[str, int] = {}
        for i, row in enumerate(tbl):
            joined = " ".join(_norm_cell(c) for c in row).upper()
            if "LINE" in joined and "PLCB" in joined and "UNIT PRICE" in joined and "QTY" in joined:
                header_idx = i
                col = _final_header_map(row)
                break
        if header_idx is None or not col:
            continue
        for row in tbl[header_idx + 1 :]:
            if not any(_norm_cell(c) for c in row):
                continue
            joined_row = " ".join(_norm_cell(c) for c in row).upper()
            if "TOTAL UNITS" in joined_row:
                break
            it = _row_to_item_final(row, col)
            if it:
                items.append(it)
    dedup: dict[int, InvoiceItem] = {}
    for it in items:
        dedup[it.line] = it
    return [dedup[k] for k in sorted(dedup)]


def _parse_items_from_text(text: str) -> List[InvoiceItem]:
    lines = text.splitlines()
    start = None
    for i, ln in enumerate(lines):
        u = ln.upper()
        if "LINE" in u and "PLCB" in u and "UNIT PRICE" in u and "QTY" in u:
            start = i + 1
            break
    if start is None:
        return []
    block, _ = merge_wrapped_product_block(lines, start)
    out: List[InvoiceItem] = []
    for raw in block:
        cells = raw.split()
        if len(cells) < 6:
            continue
        try:
            line_no = int(cells[0])
        except ValueError:
            continue
        code = cells[1]
        desc_start = 2
        if re.fullmatch(r"\d{3,6}", code) and len(cells) > 2 and re.fullmatch(r"\d{3,6}", cells[2]):
            code = code + cells[2]
            desc_start = 3
        if not re.fullmatch(r"\d{4,12}", code):
            continue

        # Formato atteso in coda: <Unit Size> <Unit Price> <Qty> <UOM> <Line Amount>
        # Esempio: 750ML $33.29 1 Each $33.29
        m = re.search(
            r"(\d+\s*(?:ML|L|OZ))\s+(\$?[\d,]+\.\d{2})\s+(\d+)\s+([A-Za-z]+)\s+(\$?[\d,]+\.\d{2})\s*$",
            " ".join(cells[desc_start:]),
            flags=re.IGNORECASE,
        )
        if not m:
            continue
        vol = _norm_cell(m.group(1))
        unit_price = parse_money(m.group(2))
        unit_qty = int(m.group(3))
        uom = m.group(4)
        line_amt = parse_money(m.group(5))
        desc = _norm_cell(" ".join(cells[desc_start:])[: m.start()])
        out.append(
            InvoiceItem(
                line=line_no,
                plcb_code=code,
                description=desc,
                unit_volume=vol,
                uom=uom,
                base_price=unit_price,
                base_freight=0.0,
                ltmf=0.0,
                total_unit_price=unit_price,
                unit_qty=unit_qty,
                line_amount=line_amt or (unit_price * unit_qty),
                case_pack=None,
            )
        )
    dedup: dict[int, InvoiceItem] = {}
    for it in out:
        dedup[it.line] = it
    return [dedup[k] for k in sorted(dedup)]


def _extract_kv_from_tables(tables: Sequence[Sequence[Sequence[Any]]]) -> dict[str, str]:
    kv: dict[str, str] = {}
    for tbl in tables:
        for row in tbl:
            cells = [_norm_cell(c) for c in row]
            non_empty = [c for c in cells if c]
            if not non_empty:
                continue
            # Riga intestazione: [..., "FINAL INVOICE", "12/16/2026"]
            for i, c in enumerate(cells):
                if c.upper() == "FINAL INVOICE":
                    for nxt in cells[i + 1 :]:
                        if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{2,4}", nxt):
                            kv.setdefault("invoice_date", nxt)
                            break
            # Coppie 3-colonne: [label, ":", value]
            if len(cells) >= 3 and cells[1] == ":":
                label = cells[0].rstrip(":").strip().lower()
                val = cells[2].strip()
                if label and val and label not in kv:
                    kv[label] = val
            # Coppie 2-colonne: ["Total Gross Amount:", "$431.93"]
            elif len(cells) == 2 and cells[0]:
                label = cells[0].rstrip(":").strip().lower()
                val = cells[1].strip()
                if label and val and label not in kv:
                    kv[label] = val
    return kv


def parse_final_invoice_from_tables_and_text(
    text: str,
    tables: Sequence[Sequence[Sequence[Any]]],
) -> InvoiceSummary:
    kv = _extract_kv_from_tables(tables)
    items = _parse_items_from_tables(tables)
    if not items:
        items = _parse_items_from_text(text)

    def _hdr(kv_key: str, text_label: str) -> str:
        val = kv.get(kv_key, "").strip()
        if val:
            return val
        return find_label_value(text, text_label)

    order_number = _hdr("order number", "Order Number")
    invoice_number = _hdr("invoice number", "Invoice Number") or order_number
    delivery_date = (
        kv.get("delivery/pickup date", "").strip()
        or kv.get("delivery/ pickup date", "").strip()
        or find_label_value(text, "Delivery/Pickup Date")
        or find_label_value(text, "Delivery Date")
    )
    invoice_date = kv.get("invoice_date", "").strip()
    if not invoice_date:
        m_date = re.search(r"FINAL\s+INVOICE\s+(\d{1,2}/\d{1,2}/\d{2,4})", text, flags=re.IGNORECASE)
        if m_date:
            invoice_date = m_date.group(1)
    if not invoice_date:
        invoice_date = delivery_date or _hdr("order date", "Order Date")

    def _money_field(kv_key: str, *text_labels: str) -> float:
        if kv_key in kv and kv[kv_key]:
            return parse_money(kv[kv_key])
        for lbl in text_labels:
            val = find_money_after_label(text, lbl)
            if val != 0.0:
                return val
        return 0.0

    summary = InvoiceSummary(
        invoice_type="FINAL_INVOICE",
        invoice_number=invoice_number,
        invoice_date=invoice_date,
        order_number=order_number,
        customer_name=_hdr("customer name", "Customer Name"),
        customer_number=_hdr("customer number", "Customer Number"),
        pickup_store=_hdr("pickup store", "Pickup Store"),
        order_date=_hdr("order date", "Order Date"),
        delivery_date=delivery_date,
        items=items,
    )

    summary.total_gross = _money_field("total gross amount", "Total Gross Amount")
    summary.licensee_discount = _money_field("licensee discount", "Licensee Discount")
    summary.taxable_amount = _money_field("taxable amount", "Taxable Amount")
    summary.sales_tax_6 = _money_field("sales tax (6%)", "Sales Tax (6%)")
    if summary.sales_tax_6 == 0.0:
        summary.sales_tax_6 = _money_field("sales tax", "Sales Tax")
    summary.local_tax_2 = _money_field("local tax (2%)", "Local Tax (2%)", "Local Tax")
    summary.total_net_price = _money_field("total net price", "Total Net Price")
    summary.total_units = sum(i.unit_qty for i in items)
    return summary


def parse_final_invoice_html(html_str: str) -> Tuple[InvoiceSummary, str]:
    text, tables = extract_html_text_and_tables(html_str)
    summary = parse_final_invoice_from_tables_and_text(text, tables)
    return summary, text


def parse_final_invoice_pdf(
    pdf_path: str,
    *,
    text: Optional[str] = None,
    tables: Optional[List[List[Any]]] = None,
) -> InvoiceSummary:
    if text is None:
        text = extract_text(pdf_path)
    if tables is None:
        tables = extract_tables(pdf_path)
    return parse_final_invoice_from_tables_and_text(text, tables)
