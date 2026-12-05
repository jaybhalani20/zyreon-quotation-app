"""
Residential solar quotation generator - Zyreon Industries.

Keep the ORIGINAL template (the SUMAN ... .docx file) in the same folder as this
script and never overwrite it. Run:  python make_residential_quotation.py
Needs:  python -m pip install python-docx
"""
import re
from datetime import date
from pathlib import Path
from docx import Document

HERE = Path(__file__).parent
_found = sorted(HERE.glob("SUMAN*.docx"))
TEMPLATE = _found[0] if _found else HERE / "SUMAN AWAS (50.84)KW.docx"
OUT_DIR = HERE / "output"

DEFAULT_WP = 720
UNITS_PER_KW_DAY = 4
LIFE_YEARS = 30
INVERTER_SIZES = [2, 3, 4, 5, 6, 8, 10, 12, 15, 20, 25, 30, 40, 50]  # kW

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


# ---------------------------------------------------------------- formatting
def num(x, dec):
    """Plain number, trailing zeros trimmed: 40.320 -> 40.32, 14716.80 -> 14716.8"""
    s = f"{x:.{dec}f}"
    return s.rstrip("0").rstrip(".") if "." in s else s


def inr(x, dec=0):
    """Indian digit grouping: 584640 -> 5,84,640 ; 125092.8 -> 1,25,092.8"""
    whole, _, frac = f"{abs(x):.{dec}f}".partition(".")
    if len(whole) > 3:
        head = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", whole[:-3])
        whole = head + "," + whole[-3:]
    frac = frac.rstrip("0")
    return ("-" if x < 0 else "") + whole + ("." + frac if frac else "")


ONES = ("Zero One Two Three Four Five Six Seven Eight Nine Ten Eleven Twelve Thirteen "
        "Fourteen Fifteen Sixteen Seventeen Eighteen Nineteen").split()
TENS = "_ _ Twenty Thirty Forty Fifty Sixty Seventy Eighty Ninety".split()


def _below100(n):
    return ONES[n] if n < 20 else TENS[n // 10] + ("-" + ONES[n % 10] if n % 10 else "")


def words(n):
    parts = []
    for div, name in ((10**7, "Crore"), (10**5, "Lakh"), (1000, "Thousand")):
        q, n = divmod(n, div)
        if q:
            parts.append(f"{_below100(q)} {name}")
    h, r = divmod(n, 100)
    if h:
        parts.append(f"{ONES[h]} Hundred")
    if r:
        parts.append(("and " if parts else "") + _below100(r))
    return " ".join(parts)


# ------------------------------------------------------------ docx rewriting
def rewrite(p, edits):
    """edits = [(start, end, new_text)] on the paragraph's joined text.
    New text goes into the first run touched, so the original formatting is kept."""
    for start, end, new in sorted(edits, reverse=True):
        pos, first = 0, True
        for t in p.iter(W + "t"):
            s = t.text or ""
            a, b = pos, pos + len(s)
            pos = b
            if b <= start or a >= end:
                continue
            ls, le = max(start, a) - a, min(end, b) - a
            t.text = s[:ls] + (new if first else "") + s[le:]
            t.set(XML_SPACE, "preserve")
            first = False


def para_text(p):
    return "".join(t.text or "" for t in p.iter(W + "t"))


# ------------------------------------------------------------------ the maths
def inverter_for(kw):
    """Smallest standard inverter that is at least 90% of the DC size."""
    return next((s for s in INVERTER_SIZES if s >= 0.9 * kw), INVERTER_SIZES[-1])


def subsidy_for(kw, mode, category=None):
    if mode == "individual":
        base = round(min(
            30000 * min(kw, 2) +
            18000 * max(0, min(kw, 3) - 2),
            78000
        ))
    else:
        base = round(18000 * kw)

    # Additional Gujarat state subsidy for systems <= 2.18 kW
    if kw <= 2.18:
        if category == "general":
            base += 33600
        elif category == "scst":
            base += 38960

    return base


def build(client, address, date_str, panels, panel_wp=720, make="AVAADA", rate=58.0,
          tariff=8.5, mode="common", inverter=None, tech=None, category=None,
          total_price=None, cable_make="HAVELLS Or POLYCAB"):
    tech = tech or ("MONO" if panel_wp < 600 else "TOPCON")
    kw = panels * panel_wp / 1000
    inv = inverter or inverter_for(kw)

    # Calculate per-Wp rate from final price if provided
    if total_price is not None:
        total = round(total_price)
        rate = total / (panels * panel_wp)
    else:
        total = round(rate * panels * panel_wp)

    subsidy = subsidy_for(kw, mode, category)
    net = total - subsidy
    daily = kw * UNITS_PER_KW_DAY
    yearly = round(daily * 365, 1)
    saving = round(yearly * tariff, 1)
    life = round(saving * LIFE_YEARS)
    payback = net / saving
    roi = (life - net) / net * 100

    kw_s = num(kw, 2)
    exact = {
        "58.00": f"{rate:.2f}",
        "14": str(panels),
        "40.32": num(daily, 2),
        "14716.8": num(yearly, 1),
        "8.5/-": f"{num(tariff, 2)}/-",
        "1,25,092.8/-": f"{inr(saving, 1)}/-",
        "3.22": f"{payback:.2f}",
        "37,52,784/-": f"{inr(life)}/-",
        "830.75 %": f"{roi:.2f} %",
    }
    subs = [
        ("SUMAN ANAND H TOWER", client),
        ("10/10/26", date_str),
        ("10.08", kw_s),
        ("10 KW", f"{inv} KW"),
        ("720 WP", f"{panel_wp} WP"),
        ("AVAADA", make.upper()),
        ("TOPCON", tech),
        ("5,84,640", inr(total)),
        ("1,81,440", inr(subsidy)),
        ("4,03,200", inr(net)),
    ]
    if mode == "individual":
        subs.append(("(18,000/-) PER KW", "(PM SURYA GHAR, MAX 78,000/-)"))
    if kw < 3:
        subs.append(("QBITS", "VSOLE"))

    if not TEMPLATE.exists():
        raise SystemExit(f"Template not found. Put the original SUMAN ... .docx in {HERE}")
    doc = Document(TEMPLATE)
    for p in doc.element.body.iter(W + "p"):
        text = para_text(p)
        t = text.strip()
        edits = []
        if t in exact:
            i = text.find(t)
            edits.append((i, i + len(t), exact[t]))
        else:
            for old, new in subs:
                edits += [(m.start(), m.end(), new) for m in re.finditer(re.escape(old), text)]
            if cable_make != "HAVELLS Or POLYCAB":
                edits += [(m.start(), m.end(), cable_make) for m in re.finditer(r"HAVELLS\s+Or\s+POLYCAB", text, re.IGNORECASE)]
            if text.startswith("Address"):
                edits.append((text.rfind("Surat"), text.rfind("Surat") + 5, address))
            if text.startswith("In Words:"):
                old = text[len("In Words:"):].strip()
                edits.append((text.find(old), text.find(old) + len(old), f"{words(total)} Rupees Only."))
        if edits:
            rewrite(p, edits)

    safe = re.sub(r'[\\/:*?"<>|]', "", client).strip()
    out = OUT_DIR / f"{safe} ({kw_s} KW) - Solar Quotation.docx"
    OUT_DIR.mkdir(exist_ok=True)
    doc.save(out)

    left = [o for o, n in subs if o != n and o in "\n".join(para_text(p) for p in Document(out).element.body.iter(W + "p"))]
    summary = (f"{kw_s} kWp | {panels} x {panel_wp} Wp {make.upper()} {tech} Bi-Facial | inverter {inv} kW | "
               f"rate Rs {rate:.2f}/Wp | total Rs {inr(total)} | subsidy Rs {inr(subsidy)} | net Rs {inr(net)} | "
               f"payback {payback:.2f} yrs | ROI {roi:.2f} %")
    return out, summary, left


# ------------------------------------------------------------------------ CLI
def ask(prompt, default=None, cast=str):
    while True:
        raw = input(f"{prompt}" + (f" [{default}]" if default is not None else "") + ": ").strip()
        if not raw and default is not None:
            return default
        try:
            return cast(raw)
        except ValueError:
            print("  Please enter a valid value.")


def main():
    client = ask("Client name")
    address = ask("Address", "Surat")
    date_str = ask("Date (dd/mm/yy)", date.today().strftime("%d/%m/%y"))
    make = ask("Panel company (e.g. Avaada, Adani, Waaree)", "Avaada")
    panel_wp = ask("Panel rating in Wp (e.g. 550, 620, 720)", DEFAULT_WP, int)
    panels = ask("Number of panels", cast=int)
    kw = panels * panel_wp / 1000
    print(f"  -> system size {num(kw, 2)} kWp")
    auto = 1 if panel_wp < 600 else 2
    tech = "MONO" if ask("Panel type: 1 = MONO Bi-Facial (below 600 Wp), 2 = TOPCON Bi-Facial (600 Wp and above)", auto, int) == 1 else "TOPCON"
    inv = ask("Inverter size in kW", inverter_for(kw), int)
    total_price = ask("Final Project Price (Rs, incl. GST)", round(58.0 * panels * panel_wp), float)
    tariff = ask("Electricity cost (Rs/unit)", 8.5, float)
    c_opt = ask("AC/DC Cable Brand: 1 = Havells, 2 = Polycab, 3 = Both", 3, int)
    cable_make = {1: "HAVELLS", 2: "POLYCAB", 3: "HAVELLS Or POLYCAB"}.get(c_opt, "HAVELLS Or POLYCAB")
    while True:
        m = ask("Meter type - common meter or individual meter? (c/i)", cast=lambda x: x.lower()[0])
        if m in "ci":
            break
    mode = "individual" if m == "i" else "common"

    category = None
    if kw <= 2.18:
        while True:
            c = ask("Client category - General/OBC (G) or SC/ST (S)", cast=lambda x: x.strip().lower())
            if c in ("g", "general", "obc"):
                category = "general"
                break
            elif c in ("s", "sc", "st", "sc/st", "scst"):
                category = "scst"
                break
            else:
                print("Please enter G for General/OBC or S for SC/ST.")

    out, summary, left = build(
        client, address, date_str, panels, panel_wp,
        make, tariff=tariff, mode=mode, inverter=inv, tech=tech,
        category=category, total_price=total_price, cable_make=cable_make
    )
    print("\n" + summary)
    print("Word:", out)
    if left:
        print("WARNING - old template values still present:", left)
    try:
        from docx2pdf import convert
        convert(str(out), str(out.with_suffix(".pdf")))
        print("PDF :", out.with_suffix(".pdf"))
    except Exception:
        print("(PDF skipped - open the Word file and Save As PDF)")


if __name__ == "__main__":
    main()