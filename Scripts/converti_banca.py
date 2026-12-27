"""Converte l'export Trade Republic nell'Excel di QuantPAC. I dati restano in privato/.

    python Scripts/converti_banca.py               # al primo avvio chiede le impostazioni
    python Scripts/converti_banca.py --configura   # per cambiarle

Copia il CSV della banca in privato/ (la cartella viene creata al primo avvio).
Gli strumenti si ricavano dal CSV; le impostazioni personali vengono salvate
in privato/Idea.xlsx, foglio Config.
"""
import csv, json, re, shutil, sys, unicodedata
from collections import Counter, defaultdict
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

# ── Configurazione ──────────────────────────────────────────────────────────
KNOWN = {
    "IE00B5BMR087": ("SP500", "CSSPX.MI"), "IE00BKM4GZ66": ("EM", "EIMI.MI"),
    "LU0908500753": ("EU600", "MEUD.MI"), "IE00B4ND3602": ("Gold", "EGLN.L"),
    "BTC": ("BTC", "BTC-EUR"),
}
# (cella di Config, domanda, valore proposto, e' una percentuale)
QUESTIONS = [
    ("B16", "Investimento settimanale in EUR", 18, False),
    ("B17", "Minimo per strumento in EUR", 2, False),
    ("B18", "Massimo per strumento in EUR", 11, False),
    ("B19", "Calo in % che attiva l'extra (es. 7)", 7, False),
    ("B20", "Extra in EUR quando c'e' un ribasso (dip)", 5, False),
    ("B21", "Giorni osservati per rilevare il ribasso", 30, False),
    ("B27", "Tasso lordo annuo sulla liquidita', in %", 2, True),
    ("B28", "Aliquota fiscale sugli interessi, in %", 26, True),
]
ALIASES = {
    "date": ("date", "data", "datum", "booking_date", "data_operazione"),
    "datetime": ("datetime", "timestamp", "data_ora"),
    "type": ("type", "tipo", "transaction_type", "typ"),
    "symbol": ("symbol", "isin", "ticker", "simbolo"),
    "asset_class": ("asset_class",),
    "name": ("name", "nome", "instrument", "strumento"),
    "shares": ("shares", "quantity", "quantita", "units", "quote"),
    "price": ("price", "prezzo", "unit_price"),
    "amount": ("amount", "importo", "betrag"),
    "fee": ("fee", "commissione", "commissioni"),
    "tax": ("tax", "tassa", "tasse", "imposta"),
    "currency": ("currency", "valuta"),
    "description": ("description", "descrizione"),
    "transaction_id": ("transaction_id", "id_transazione"),
}
KIND = {
    "BUY": "buy", "SELL": "sell",
    "CUSTOMER_INBOUND": "deposit", "CUSTOMER_INPAYMENT": "deposit",
    "TRANSFER_INBOUND": "deposit", "TRANSFER_INSTANT_INBOUND": "deposit",
    "CUSTOMER_OUTBOUND_REQUEST": "withdrawal", "TRANSFER_OUTBOUND": "withdrawal",
    "TRANSFER_INSTANT_OUTBOUND": "withdrawal", "CARD_TRANSACTION": "withdrawal",
    "INTEREST_PAYMENT": "income", "DIVIDEND": "income", "STOCKPERK": "income",
    "TAX_OPTIMIZATION": "tax",
}
ISIN_RE = re.compile(r"\b[A-Z]{2}[A-Z0-9]{9}\d\b")
CRYPTO_RE = re.compile(r"\bXF000([A-Z]{3,4})\d+\b")
QTY_RE = re.compile(r"quantity:\s*([\d.,]+)", re.I)


class InputError(Exception):
    pass


class Report:
    def __init__(self):
        self.errors, self.warnings, self.info = [], [], []
        self.filled = Counter()

    def show(self):
        for title, items in (("INFO", self.info), ("AVVISI", self.warnings), ("ERRORI", self.errors)):
            if items:
                print(f"\n{title} ({len(items)})")
                for m in items[:30]:
                    print(f"  - {m}")
                if len(items) > 30:
                    print(f"  ... altri {len(items) - 30}")
        if self.filled:
            print("\nVALORI RICOSTRUITI")
            for k, v in self.filled.items():
                print(f"  - {k}: {v} righe")


# ── Lettura ─────────────────────────────────────────────────────────────────
def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", s.lower()).strip("_")


def read_table(path):
    if not path.exists():
        raise InputError(f"File non trovato: {path}")
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        wb = load_workbook(path, read_only=True, data_only=True)
        rows = [list(r) for r in wb.active.iter_rows(values_only=True)]
        wb.close()
        return rows
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "utf-16" if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeError:
            continue
    head = "\n".join(text.splitlines()[:20])
    delim = max(",;\t|", key=head.count)
    return list(csv.reader(text.splitlines(keepends=True), delimiter=delim))


def load_records(path, rep):
    rows = read_table(path)
    lookup = {a: k for k, al in ALIASES.items() for a in al}
    for i, row in enumerate(rows[:20]):                  # salta eventuali righe di preambolo
        cols = {}
        for j, h in enumerate(row):
            key = lookup.get(norm(h))
            if key and key not in cols:
                cols[key] = j
        if len(cols) >= 3:
            break
    else:
        raise InputError("Intestazione non riconosciuta: servono almeno data, importo/quote e tipo.")

    if "date" not in cols and "datetime" not in cols:
        raise InputError("Manca la colonna della data.")
    if "amount" not in cols and not {"shares", "price"} <= cols.keys():
        raise InputError("Mancano l'importo e la coppia quote+prezzo: i valori non sono ricostruibili.")

    records = []
    for n, row in enumerate(rows[i + 1:], start=i + 2):
        if not any(str(v or "").strip() for v in row):
            continue
        r = {k: (row[j] if j < len(row) else None) for k, j in cols.items()}
        r = {k: (None if v is None or str(v).strip() == "" else v) for k, v in r.items()}
        r["_row"] = n
        records.append(r)
    if not records:
        raise InputError("Il file non contiene movimenti.")

    for k in ALIASES:
        if k not in cols:
            rep.warnings.append(f"Colonna '{k}' assente.")
        elif k not in ("fee", "tax") and all(r.get(k) is None for r in records):
            rep.warnings.append(f"Colonna '{k}' presente ma completamente vuota.")
    return records


def number(v):
    """Accetta 1234.5, '1.234,50', '1,234.50', '-14,46 EUR'. None se vuoto."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^\d,.\-+eE]", "", str(v).replace("−", "-"))
    if "," in s and "." in s:
        thousands = "." if s.rfind(",") > s.rfind(".") else ","
        s = s.replace(thousands, "")
    s = s.replace(",", ".")
    if s.count(".") > 1:
        s = s.replace(".", "")
    return float(s)          # ValueError gestito dal chiamante


def parse_date(v):
    if isinstance(v, datetime):
        return v.replace(tzinfo=None)
    s = str(v).strip()
    for fmt, size in (("%Y-%m-%d", 10), ("%d/%m/%Y", 10), ("%d.%m.%Y", 10), ("%d-%m-%Y", 10)):
        try:
            return datetime.strptime(s[:size], fmt)
        except ValueError:
            pass
    raise ValueError(f"data non valida '{s}'")


# ── Normalizzazione ─────────────────────────────────────────────────────────
def infer_kind(r, amount, rep):
    desc = str(r.get("description") or "").lower()
    if "stamp duty" in desc or "bollo" in desc:
        return "tax"
    if "interest" in desc or "stockperk" in desc or "dividend" in desc:
        return "income"
    if r.get("shares") is not None or r.get("symbol") is not None or "quantity:" in desc:
        if amount is None:
            return None
        return "buy" if amount < 0 else "sell"
    if amount:
        return "deposit" if amount > 0 else "withdrawal"
    return None


def normalize(r, rep):
    where = f"riga {r['_row']}"
    day = parse_date(r.get("date") or r.get("datetime"))
    where += f" ({day:%Y-%m-%d})"
    amount, shares, price, fee, tax = (number(r.get(k)) for k in ("amount", "shares", "price", "fee", "tax"))
    fee, tax = fee or 0.0, tax or 0.0

    currency = str(r.get("currency") or "EUR").strip().upper()
    if currency != "EUR":
        raise ValueError(f"valuta {currency} non gestita: serve l'importo in EUR")

    raw = str(r.get("type") or "").strip().upper().replace(" ", "_")
    if raw:
        kind = KIND.get(raw)
        if kind is None:
            raise ValueError(f"tipo sconosciuto '{raw}' (importo {amount}): aggiungilo al dizionario KIND")
    else:
        kind = infer_kind(r, amount, rep)
        if kind is None:
            raise ValueError("tipo mancante e non deducibile")
        rep.filled[f"tipo dedotto come '{kind}' (controllare)"] += 1

    t = {"date": day, "kind": kind, "raw": raw, "fee": fee, "tax": tax, "row": r["_row"],
         "when": str(r.get("datetime") or ""), "desc": str(r.get("description") or ""),
         "name": str(r.get("name") or "").strip(),
         "asset": str(r.get("asset_class") or "").strip().upper()}

    if kind in ("buy", "sell"):
        desc = t["desc"]
        symbol = str(r.get("symbol") or "").strip().upper()
        if not symbol:
            m = CRYPTO_RE.search(desc) or ISIN_RE.search(desc)
            if not m:
                raise ValueError("strumento non identificabile (manca ISIN/simbolo)")
            symbol = m.group(1) if m.re is CRYPTO_RE else m.group(0)
            rep.filled["simbolo dalla descrizione"] += 1
        if shares is None:
            m = QTY_RE.search(desc)
            if m:
                shares = number(m.group(1).rstrip(".,"))
                rep.filled["quote dalla descrizione"] += 1
            elif price and amount:
                shares = abs(amount) / price
                rep.filled["quote = importo / prezzo"] += 1
            else:
                raise ValueError("quote mancanti e non ricostruibili")
        shares = abs(shares)
        if price is None:
            if not amount or not shares:
                raise ValueError("prezzo mancante e non ricostruibile")
            price = abs(amount) / shares
            rep.filled["prezzo = importo / quote"] += 1
        if amount is None:
            amount = shares * price
            rep.filled["importo = quote x prezzo"] += 1
        amount, price = abs(amount), abs(price)
        if shares <= 0 or price <= 0:
            raise ValueError("quote o prezzo nulli")
        if abs(shares * price - amount) > max(0.05, 0.01 * amount):
            rep.warnings.append(f"{where}: quote x prezzo = {shares * price:.2f} ma importo = {amount:.2f}")
        t.update(symbol=symbol, shares=shares, price=price, amount=amount)
    else:
        if amount is None:
            if not (fee or tax):
                raise ValueError("importo mancante")
            amount = 0.0
        if (kind == "deposit" and amount < 0) or (kind == "withdrawal" and amount > 0):
            raise ValueError(f"segno dell'importo ({amount}) incoerente con il tipo '{kind}'")
        t["amount"] = amount
    return t


def parse_all(records, rep):
    seen, out = {}, []
    for r in records:
        content = tuple((k, str(v)) for k, v in sorted(r.items()) if k != "_row")
        tid = r.get("transaction_id")
        # senza ID deduplico solo righe identiche con orario preciso
        key = ("id", str(tid)) if tid else ("row", content) if r.get("datetime") else None
        if key in seen:
            if seen[key] == content:
                rep.warnings.append(f"riga {r['_row']}: duplicato rimosso")
            else:
                rep.errors.append(f"riga {r['_row']}: stesso transaction_id con dati diversi")
            continue
        if key:
            seen[key] = content
        try:
            out.append(normalize(r, rep))
        except (ValueError, TypeError) as e:
            rep.errors.append(f"riga {r['_row']}: {e}")
    return sorted(out, key=lambda t: (t["date"], t["when"]))


# ── Contabilita' ────────────────────────────────────────────────────────────
def build(tx, instruments, mapping, rep):
    qty, cost = defaultdict(float), defaultdict(float)
    data, liquid, taxes = [], [], defaultdict(float)
    cash = 0.0

    def liq(date, typ, amount, note):
        if round(amount, 6):
            liquid.append((date, typ, round(amount, 6), note))

    def gain_loss(date, value, gain_note, loss_note):
        liq(date, "Interest" if value > 0 else "Fee", value, gain_note if value > 0 else loss_note)

    for t in tx:
        d, k = t["date"], t["kind"]
        costs = t["fee"] + t["tax"]                       # negativi = addebiti
        if k in ("buy", "sell"):
            s, u, amt = t["symbol"], t["shares"], t["amount"]
            cash += (-amt if k == "buy" else amt) + costs
            if k == "buy":
                qty[s] += u
                cost[s] += amt
                data.append((s, d, t["price"], u, amt))
            else:
                if u > qty[s] + 1e-8:
                    rep.errors.append(f"riga {t['row']}: vendi {u} di {s} ma ne risultano {qty[s]:.6f} "
                                      "(export parziale?)")
                    continue
                sold = cost[s] * u / qty[s]
                qty[s] -= u
                cost[s] -= sold
                data.append((s, d, t["price"], -u, -sold))
                gain_loss(d, amt - sold, f"Plusvalenza realizzata {s}", f"Minusvalenza realizzata {s}")
            gain_loss(d, costs, f"Rimborso costi {s}", f"Costi operazione {s}")
        elif k in ("deposit", "withdrawal"):
            cash += t["amount"] + costs
            liq(d, k.capitalize(), t["amount"], "Bonifico" )
            gain_loss(d, costs, "Rimborso costi", "Costi bonifico")
        elif k == "income":
            cash += t["amount"] + costs
            note = {"STOCKPERK": "Bonus Stockperk", "DIVIDEND": "Dividendo netto"}.get(t["raw"], "Interessi netti")
            gain_loss(d, t["amount"] + costs, note, "Storno " + note.lower())
        else:                                             # bollo e storni, compensati nel mese
            cash += t["amount"] + costs
            taxes[(d.year, d.month)] += t["amount"] + costs
            taxes[(d.year, d.month, "date")] = d

    for key in [k for k in taxes if len(k) == 2]:
        gain_loss(taxes[key + ("date",)], taxes[key], "Storno imposta di bollo", "Imposta di bollo")

    # Strumenti fuori da Config: ammessi solo se la posizione e' chiusa
    rows = []
    for s, d, price, units, invested in data:
        label = mapping.get(s)
        if label in instruments:
            rows.append((label, d, price, units, invested))
    for s in sorted({x[0] for x in data}):
        if mapping.get(s) not in instruments:
            if qty[s] > 1e-8:
                rep.errors.append(f"{s}: posizione aperta ma non presente in Config. Aggiungi lo strumento "
                                  "e il suo ISIN nelle Note (colonna F)")
            else:
                rep.info.append(f"{s}: posizione chiusa, fuori da Data (risultato registrato in Liquid)")
    liquid.sort(key=lambda x: x[0])
    return rows, liquid, round(cash, 2)


# ── Domande e strumenti ─────────────────────────────────────────────────────
def ask(question, default=None):
    hint = "" if default is None else f" [{default}]"
    try:
        answer = input(f"  {question}{hint}: ").strip()
    except EOFError:
        raise InputError("Servono delle risposte: lancia lo script da un terminale.")
    return answer or (None if default is None else str(default))


def ask_settings(current):
    print("\nIMPOSTAZIONI (Invio per confermare il valore tra parentesi)")
    while True:
        values = {}
        for cell, question, default, percent in QUESTIONS:
            old = current.get(cell)
            if cell == "B19" and isinstance(old, (int, float)):   # in Config e' negativo
                old = abs(old) * (100 if abs(old) < 1 else 1)
            if isinstance(old, (int, float)):
                default = round(old * 100, 4) if percent else old
            while True:
                try:
                    v = number(ask(question, default))
                except ValueError:
                    v = None
                if v is not None and v >= 0 and (not percent or v <= 100) and (percent or v == int(v)):
                    break
                print("    Valore non valido" + ("" if percent else ": serve un numero intero"))
            values[cell] = v / 100 if percent else -int(v) if cell == "B19" else int(v)
        if 0 < values["B17"] <= values["B18"] and values["B17"] <= values["B16"] and values["B21"] > 1:
            return values
        print("  Incoerente: serve 0 < minimo <= massimo, minimo <= investimento, giorni > 1. Riprova.")


def new_instruments(tx, instruments, mapping):
    """Righe di Config per le posizioni aperte che non ci sono ancora."""
    qty, last = defaultdict(float), {}
    for t in tx:
        if t["kind"] in ("buy", "sell"):
            qty[t["symbol"]] += t["shares"] if t["kind"] == "buy" else -t["shares"]
            last[t["symbol"]] = t
    added, used = [], set(instruments)
    for symbol, t in last.items():
        if qty[symbol] <= 1e-8 or mapping.get(symbol) in instruments:
            continue
        crypto = t["asset"] == "CRYPTO" or not ISIN_RE.fullmatch(symbol)
        name = t["name"] or symbol
        label, ticker = KNOWN.get(symbol, (None, None))
        if not ticker:
            print(f"\nNuovo strumento: {name} ({symbol})")
            ticker = None
            while not ticker:
                ticker = ask("Ticker Yahoo Finance, quotato in EUR", f"{symbol}-EUR" if crypto else None)
            ticker = ticker.upper()
            label = symbol if crypto else ticker.split(".")[0]
        base, i = label, 2
        while label in used:
            label, i = f"{base}{i}", i + 1
        used.add(label)
        mapping[symbol] = label
        kind = "Crypto" if crypto else "ETC - Commodity" if "gold" in name.lower() else "ETF"
        added.append((label, name, ticker, "EUR", kind, symbol))
    return added


# ── Excel ───────────────────────────────────────────────────────────────────
def read_config(wb, mapping):
    instruments, settings = [], {}
    for row in wb["Config"].iter_rows(values_only=True):
        a = str(row[0] or "").strip()
        if a in ("PAC Budget Settings", "Liquidity Settings"):
            settings["_started"] = True
        elif settings.get("_started"):
            settings[a] = row[1]
        elif a and len(row) > 2 and row[2] and row[2] != "Yahoo Ticker":
            instruments.append(a)
            isin = ISIN_RE.search(str(row[5] if len(row) > 5 else ""))
            mapping.setdefault(isin.group(0) if isin else a, a)
    return instruments, settings


def rewrite(ws, first_row, ncols, rows):
    styles = [copy(ws.cell(first_row, c)._style) for c in range(1, ncols + 1)]
    last = max(ws.max_row, first_row + len(rows))
    for r in range(first_row, last + 1):
        for c in range(1, ncols + 1):
            ws.cell(r, c).value = None
    for i, values in enumerate(rows):
        for c, v in enumerate(values, 1):
            cell = ws.cell(first_row + i, c, v)
            cell._style = copy(styles[c - 1])


def write_config(ws, fresh, added, settings):
    end = next(r for r in range(4, ws.max_row + 1) if ws.cell(r, 1).value == "PAC Budget Settings")
    styles = [copy(ws.cell(4, c)._style) for c in range(1, 7)]
    if fresh:                                            # via gli strumenti di esempio
        for r in range(4, end):
            for c in range(1, 7):
                ws.cell(r, c).value = None
    free = [r for r in range(4, end) if not ws.cell(r, 1).value]
    if len(added) > len(free):
        raise InputError(f"In Config c'e' posto per altri {len(free)} strumenti, ne servono {len(added)}")
    for r, values in zip(free, added):
        for c, v in enumerate(values, 1):
            ws.cell(r, c, v)._style = copy(styles[c - 1])
    for cell, v in settings.items():
        ws[cell] = v


def write_excel(base, out, rows, liquid, fresh, added, settings):
    wb = load_workbook(base)
    write_config(wb["Config"], fresh, added, settings)
    ws = wb["Data"]
    rows = sorted(rows, key=lambda x: (x[0], x[1]))
    rewrite(ws, 3, 5, rows)
    for r in range(3, 3 + len(rows)):
        ws.cell(r, 2).number_format = "yyyy-mm-dd"
        ws.cell(r, 4).number_format = "0.000000"
    for table in ws.tables.values():
        table.ref = f"A2:E{max(3, 2 + len(rows))}"

    wl = wb["Liquid"]
    rewrite(wl, 4, 5, [(d, t, a, n, "=C4" if i == 0 else f"=E{i + 3}+C{i + 4}")
                       for i, (d, t, a, n) in enumerate(liquid)])
    for r in range(4, 4 + len(liquid)):
        wl.cell(r, 1).number_format = "yyyy-mm-dd"
        wl.cell(r, 3).number_format = wl.cell(r, 5).number_format = "#,##0.00"
    # ripara le formule del riepilogo (link esterno, riga fissa, range troppo corti)
    wl["H4"] = '=SUMIF(Results!A:A,"TOTALE",Results!D:D)'
    wl["H6"] = "=Config!B27"
    for cell, typ in (("H10", "Interest"), ("H11", "Deposit"), ("H12", "Withdrawal")):
        wl[cell] = f'=SUMIF(B4:B10000,"{typ}",C4:C10000)'
    wb._external_links = []
    if "Results" in wb.sheetnames:                       # via i numeri di esempio del template
        for row in wb["Results"].iter_rows():
            for cell in row:
                cell.value = None

    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        shutil.copy2(out, out.with_suffix(".bak.xlsx"))
    wb.save(out)


# ── Area privata ────────────────────────────────────────────────────────────
def copy_notebooks(root, here):
    """Copie private dei notebook, senza output e gia' puntate a Idea.xlsx.
    Se esistono non le tocca, cosi' le tue simulazioni non vengono sovrascritte."""
    for src in (root / "Scripts").glob("*.ipynb"):
        dst = here / src.name
        if dst.exists():
            continue
        nb = json.loads(src.read_text(encoding="utf-8"))
        for cell in nb["cells"]:
            if cell["cell_type"] == "code":
                cell["outputs"], cell["execution_count"] = [], None
                code = "".join(cell["source"]).replace('r"Idea_template.xlsx"', 'r"Idea.xlsx"')
                cell["source"] = code.splitlines(keepends=True)
        dst.write_text(json.dumps(nb, indent=1, ensure_ascii=False), encoding="utf-8")


# ── Main ────────────────────────────────────────────────────────────────────
def main():
    root = Path(__file__).resolve().parent.parent
    here = root / "privato"
    here.mkdir(exist_ok=True)
    (here / ".gitignore").write_text("*\n")              # Git ignora tutta la cartella

    out, template = here / "Idea.xlsx", root / "data" / "Idea_template.xlsx"
    rep = Report()
    try:
        exports = sorted(here.glob("*.csv"), key=lambda f: f.stat().st_mtime)
        if not exports:
            raise InputError("Nessun CSV in privato/: copia qui l'export della banca.")
        source = exports[-1]                              # il piu' recente
        base = out if out.exists() else template          # conserva le tue modifiche a Config
        if not base.exists():
            raise InputError(f"Template non trovato: {base}")
        mapping = {symbol: label for symbol, (label, _) in KNOWN.items()}
        fresh = base == template
        wb = load_workbook(base, data_only=True)
        missing = {"Config", "Data", "Liquid"} - set(wb.sheetnames)
        if missing:
            raise InputError(f"Fogli mancanti in {base.name}: {', '.join(missing)}")
        instruments, _ = read_config(wb, mapping)
        if fresh:                                        # gli strumenti vengono dal CSV
            instruments, mapping = [], {}
        old_rows = sum(1 for r in wb["Data"].iter_rows(min_row=3, values_only=True) if r[0])

        records = load_records(source, rep)
        for col in ("fee", "tax"):
            if f"Colonna '{col}' assente." in rep.warnings:
                rep.errors.append(f"Manca la colonna '{col}': il saldo sarebbe sbagliato")
        tx = parse_all(records, rep)
        if not tx:
            rep.errors.append("Nessun movimento valido.")
        added = new_instruments(tx, instruments, mapping)
        instruments += [x[0] for x in added]
        rows, liquid, cash = build(tx, instruments, mapping, rep)

        if base == out and len(rows) < old_rows:
            rep.errors.append(f"Il CSV ha meno ordini ({len(rows)}) di Idea.xlsx ({old_rows}). "
                              "Se e' voluto, cancella Idea.xlsx")
        seen = sum(x[2] for x in liquid) - sum(x[4] for x in rows)
        if abs(seen - cash) > 0.02:
            rep.errors.append(f"I conti non tornano: banca {cash:.2f}, fogli {seen:.2f} EUR")
        if cash < -0.02:
            rep.errors.append(f"Liquidita' negativa ({cash:.2f} EUR): mancano dei versamenti")

        rep.show()
        if rep.errors:
            print("\nExcel NON scritto.")
            return 2
        settings = {}
        if fresh or "--configura" in sys.argv:
            current = {c: None if fresh else wb["Config"][c].value for c, *_ in QUESTIONS}
            settings = ask_settings(current)
        write_excel(base, out, rows, liquid, fresh, added, settings)
        copy_notebooks(root, here)
    except PermissionError:
        print("ERRORE: chiudi Idea.xlsx in Excel/LibreOffice e riprova.")
        return 1
    except (InputError, OSError, json.JSONDecodeError, csv.Error) as e:
        print(f"ERRORE: {e}")
        return 1

    print(f"\nFatto ({source.name}): {len(rows)} ordini, liquidita' {cash:.2f} EUR -> privato/Idea.xlsx")
    return 0


if __name__ == "__main__":
    sys.exit(main())