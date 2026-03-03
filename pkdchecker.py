# encoding: utf-8
"""
CSL PKD Checker – wersja finalna
BIR1.1 | Nowoczesny UI | Treeview | Excel export | Progress bar
"""

import os, re, csv, sys, threading, tkinter as tk
from tkinter import ttk, messagebox, filedialog
from typing import Optional, List, Dict, Set, Any
from datetime import datetime
import xml.etree.ElementTree as ET
import requests
from zeep import Client
from zeep.transports import Transport
from zeep.settings import Settings

# ── Opcjonalny Excel export ───────────────────────────────────────────────────
try:
    import openpyxl
    from openpyxl.styles import (PatternFill, Font, Alignment, Border, Side,
                                  GradientFill)
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# =============================================================================
# KONFIGURACJA
# =============================================================================
APP_TITLE   = "CSL PKD Checker – BIR 1.1"
APP_VERSION = "2.0"
FLAG_PREFIX = "52.29"

WSDL_PROD         = "https://wyszukiwarkaregon.stat.gov.pl/wsBIR/wsdl/UslugaBIRzewnPubl-ver11-prod.wsdl"
SERVICE_ADDR_PROD = "https://wyszukiwarkaregon.stat.gov.pl/wsBIR/UslugaBIRzewnPubl.svc"
DEFAULT_API_KEY   = os.getenv("GUS_API_KEY", "").strip()
AUTO_REPORT       = "raport_pkd.xlsx"

# Kolory UI
CLR_BG        = "#1e2130"   # tło aplikacji
CLR_PANEL     = "#252a3d"   # panele
CLR_ACCENT    = "#4f8ef7"   # akcent niebieski
CLR_ACCENT2   = "#2ecc71"   # zielony OK
CLR_DANGER    = "#e74c3c"   # czerwony błąd
CLR_WARN      = "#f39c12"   # pomarańczowy
CLR_TEXT      = "#e8eaf6"   # tekst główny
CLR_TEXT_DIM  = "#7986cb"   # tekst drugoplanowy
CLR_HEADER    = "#303550"   # nagłówek tabeli
CLR_ROW_ODD   = "#252a3d"
CLR_ROW_EVEN  = "#2a3050"
CLR_ROW_FLAG  = "#3d1f1f"   # wiersz z 52.29

# =============================================================================
# NARZĘDZIA
# =============================================================================
def app_dir():
    if getattr(sys, "frozen", False): return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

def normalize_digits(text): return re.sub(r"\D", "", text or "")

def detect_input_type(text):
    raw = (text or "").strip()
    if not raw: return "EMPTY"
    t = normalize_digits(raw)
    if t.isdigit() and t:
        if len(t) == 10: return "KRS" if t.startswith("0000") else "NIP"
        if len(t) in (9, 14): return "REGON"
    return "NAME"

def pkd_to_dotted(code):
    if not code: return None
    s = code.strip().upper()
    if re.fullmatch(r"\d{2}\.\d{2}\.[A-Z]", s): return s
    m = re.fullmatch(r"(\d{2})(\d{2})([A-Z])", s)
    if m: return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
    m = re.fullmatch(r"(\d{2})\D{0,3}(\d{2})\D{0,3}([A-Z])", s)
    if m: return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
    return None

def extract_pkd_from_any_text(text):
    s = (text or "").upper(); out = set()
    for m in re.findall(r"\b\d{2}\.\d{2}\.[A-Z]\b", s):
        d = pkd_to_dotted(m)
        if d: out.add(d)
    for m in re.findall(r"\b\d{4}[A-Z]\b", s):
        d = pkd_to_dotted(m)
        if d: out.add(d)
    for a,b,c in re.findall(r"\b(\d{2})\D{0,3}(\d{2})\D{0,3}([A-Z])\b", s):
        d = pkd_to_dotted(f"{a}.{b}.{c}")
        if d: out.add(d)
    return out

def has_5229(pkd_list): return any((c or "").startswith(FLAG_PREFIX) for c in pkd_list)

def parse_records_from_xml(xml_str):
    try: root = ET.fromstring(xml_str)
    except ET.ParseError: root = ET.fromstring(f"<root>{xml_str}</root>")
    out = []
    for dn in root.findall(".//dane"):
        d = {}
        for ch in list(dn):
            d[ch.tag.split("}")[-1]] = (ch.text or "").strip()
        if d: out.append(d)
    return out

def extract_pkd_from_report_xml(report_xml):
    pkd = set(); raw = report_xml or ""
    pkd |= extract_pkd_from_any_text(raw)
    try: root = ET.fromstring(raw)
    except ET.ParseError: return pkd
    for el in root.iter():
        tag = (el.tag.split("}")[-1] if el.tag else "").lower()
        if "pkd" in tag:
            if el.text: pkd |= extract_pkd_from_any_text(el.text)
            for v in el.attrib.values(): pkd |= extract_pkd_from_any_text(str(v))
        if el.text: pkd |= extract_pkd_from_any_text(el.text)
    return pkd

def normalize_name_variants(name):
    raw = (name or "").strip()
    if not raw: return []
    def ns(s): return " ".join(s.split())
    v1=ns(raw); v2=ns(raw.upper())
    v3=ns(re.sub(r"[^\w\sĄĆĘŁŃÓŚŹŻąćęłńóśźż]"," ",raw)); v4=ns(v3.upper())
    out=[]
    for v in (v1,v2,v3,v4):
        if v and v not in out: out.append(v)
    return out

# =============================================================================
# KLIENT BIR
# =============================================================================
class BirWsdlClient:
    def __init__(self, api_key, timeout=30):
        self.api_key = (api_key or "").strip()
        if not self.api_key: raise ValueError("Brak klucza API GUS.")
        session = requests.Session()
        transport = Transport(session=session, timeout=timeout)
        settings  = Settings(strict=False, xml_huge_tree=True)
        self.client = Client(wsdl=WSDL_PROD, transport=transport, settings=settings)
        try: self.client.service._binding_options["address"] = SERVICE_ADDR_PROD
        except: pass
        self.sid = None
        self.op_login  = self._pick(["Zaloguj"])
        self.op_logout = self._pick(["Wyloguj"])
        self.op_search = self._pick(["DaneSzukaj","DaneSzukajPodmioty","Szukaj"])
        self.op_report = self._pick(["DanePobierzPelnyRaport","PobierzPelnyRaport","PelnyRaport"])
        if not self.op_login or not self.op_report:
            raise RuntimeError("WSDL: brak wymaganych operacji.")

    def _list_ops(self):
        ops = set()
        for svc in self.client.wsdl.services.values():
            for port in svc.ports.values():
                for n in port.binding._operations.keys(): ops.add(str(n))
        return sorted(ops)

    def _pick(self, candidates):
        ops=self._list_ops(); low={o.lower():o for o in ops}
        for c in candidates:
            if c.lower() in low: return low[c.lower()]
        for c in candidates:
            for o in ops:
                if c.lower() in o.lower(): return o
        return None

    def login(self):
        fn=getattr(self.client.service,self.op_login)
        sid=fn(self.api_key)
        if not sid: raise RuntimeError("Login nie zwrócił SID.")
        self.sid=sid; self.client.transport.session.headers.update({"sid":self.sid})
        return sid

    def logout(self):
        if not self.sid or not self.op_logout: self.sid=None; return
        try: getattr(self.client.service,self.op_logout)()
        finally:
            self.sid=None
            try: self.client.transport.session.headers.pop("sid",None)
            except: pass

    def _ensure_sid(self):
        if not self.sid: self.login()
        self.client.transport.session.headers.update({"sid":self.sid})

    def dane_szukaj(self, itype, value):
        if not self.op_search: return []
        self._ensure_sid()
        fn=getattr(self.client.service,self.op_search)
        raw=(value or "").strip()
        if not raw: return []
        if itype=="NIP":   pl=[{"Nip":normalize_digits(raw)}]
        elif itype=="REGON": pl=[{"Regon":normalize_digits(raw)}]
        elif itype=="KRS":   pl=[{"Krs":normalize_digits(raw).zfill(10)}]
        else:
            pl=[]
            for nv in normalize_name_variants(raw):
                pl+=[{"Nazwa":nv},{"NazwaPodmiotu":nv},{"NazwaSkrocona":nv}]
        last_err=None
        for params in pl:
            for args,kwargs in [((params,),{}),(({"pParametryWyszukiwania":params},),{}),((),{"pParametryWyszukiwania":params}),((),params)]:
                try:
                    xml_str=fn(*args,**kwargs)
                    if not xml_str: continue
                    recs=parse_records_from_xml(xml_str)
                    if recs: return recs
                except Exception as e: last_err=e; continue
        if itype!="NAME" and last_err:
            raise RuntimeError(f"Błąd wyszukiwania: {last_err}")
        return []

    def pobierz_pkd(self, regon):
        self._ensure_sid()
        fn=getattr(self.client.service,self.op_report)
        regon=normalize_digits(regon)
        reports=["BIR11OsFizycznaDaneOgolne","BIR11OsFizycznaDzialalnoscCeidg",
                 "BIR11OsFizycznaDzialalnoscPozostala","BIR11OsFizycznaPozostala",
                 "BIR11OsFizycznaDzialalnoscRolnicza",
                 "BIR11OsFizycznaDzialalnoscSkreslonaDo20141108",
                 "BIR11OsPrawna","BIR11OsPrawnaDaneOgolne",
                 "BIR11JednLokalnaOsPrawnej","BIR11JednLokalnaOsFizycznej",
                 "BIR11OsFizycznaDzialalnosc","BIR11OsPrawnaPkd","BIR11OsFizycznaPkd"]
        all_pkd=set()
        for rpt in reports:
            xml=None
            for args,kwargs in [((regon,rpt),{}),(({"pRegon":regon,"pNazwaRaportu":rpt},),{}),((),{"pRegon":regon,"pNazwaRaportu":rpt})]:
                try: xml=fn(*args,**kwargs); break
                except: continue
            if xml: all_pkd|=extract_pkd_from_report_xml(xml)
        return sorted(all_pkd)

# =============================================================================
# EXCEL EXPORT
# =============================================================================
def export_to_excel(rows: List[Dict[str,Any]], path: str):
    if not HAS_OPENPYXL:
        raise RuntimeError("Brak biblioteki openpyxl.\nZainstaluj: pip install openpyxl")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Raport PKD"

    # Kolory
    HDR_FILL  = PatternFill("solid", fgColor="1e3a5f")
    FLAG_FILL = PatternFill("solid", fgColor="4a1515")
    OK_FILL   = PatternFill("solid", fgColor="0d2b1a")
    ALT_FILL  = PatternFill("solid", fgColor="1a2035")
    BASE_FILL = PatternFill("solid", fgColor="151b2e")

    HDR_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    BASE_FONT = Font(name="Calibri", color="E8EAF6", size=10)
    FLAG_FONT = Font(name="Calibri", color="FF6B6B", size=10, bold=True)
    OK_FONT   = Font(name="Calibri", color="2ECC71", size=10, bold=True)
    DIM_FONT  = Font(name="Calibri", color="9FA8DA", size=10)

    thin = Side(style="thin", color="2d3561")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left   = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    headers = ["Lp.", "Wejście", "Typ", "Nazwa", "REGON", "NIP", "KRS",
               "MA 52.29", "Liczba PKD", "Kody PKD"]
    col_widths = [5, 18, 8, 38, 16, 14, 14, 10, 10, 80]

    # Nagłówki
    for col_idx, (hdr, width) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col_idx, value=hdr)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = center
        cell.border = border
        ws.column_dimensions[cell.column_letter].width = width
    ws.row_dimensions[1].height = 22

    # Dane
    for row_idx, r in enumerate(rows, 2):
        is_flag = r.get("ma_52_29","") == "TAK"
        fill    = FLAG_FILL if is_flag else (ALT_FILL if row_idx % 2 == 0 else BASE_FILL)

        values = [
            row_idx - 1,
            r.get("wejscie",""),
            r.get("typ",""),
            r.get("nazwa",""),
            r.get("regon",""),
            r.get("nip",""),
            r.get("krs",""),
            r.get("ma_52_29",""),
            r.get("pkd_count", 0),
            r.get("pkd_list",""),
        ]

        for col_idx, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.fill   = fill
            cell.border = border

            # Kolorowanie kolumny MA 52.29
            if col_idx == 8:
                if val == "TAK":
                    cell.font      = FLAG_FONT
                    cell.alignment = center
                else:
                    cell.font      = OK_FONT
                    cell.alignment = center
            elif col_idx == 10:
                cell.font      = DIM_FONT
                cell.alignment = left
            elif col_idx == 1:
                cell.font      = DIM_FONT
                cell.alignment = center
            else:
                cell.font      = BASE_FONT
                cell.alignment = left

        ws.row_dimensions[row_idx].height = 18

    # Zamrożenie nagłówka
    ws.freeze_panes = "A2"

    # Autofiltr
    ws.auto_filter.ref = f"A1:J{len(rows)+1}"

    # Arkusz podsumowania
    ws2 = wb.create_sheet("Podsumowanie")
    ws2.sheet_view.showGridLines = False

    total     = len(rows)
    flagged   = sum(1 for r in rows if r.get("ma_52_29","")=="TAK")
    no_data   = sum(1 for r in rows if not r.get("nazwa",""))
    ok_count  = total - flagged - no_data

    summary_data = [
        ("Wygenerowano",     datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("", ""),
        ("Łącznie pozycji",  total),
        ("✔ Brak 52.29",    ok_count),
        ("⚠ MA 52.29",      flagged),
        ("❌ Brak danych",   no_data),
    ]

    for i, (label, val) in enumerate(summary_data, 2):
        lc = ws2.cell(row=i, column=2, value=label)
        vc = ws2.cell(row=i, column=3, value=val)
        lc.font = Font(name="Calibri", color="9FA8DA", size=11)
        vc.font = Font(name="Calibri", color="E8EAF6", size=11, bold=True)
        if label == "⚠ MA 52.29" and flagged > 0:
            vc.font = Font(name="Calibri", color="FF6B6B", size=11, bold=True)
        elif label == "✔ Brak 52.29":
            vc.font = Font(name="Calibri", color="2ECC71", size=11, bold=True)

    ws2.column_dimensions["B"].width = 22
    ws2.column_dimensions["C"].width = 20

    wb.save(path)

# =============================================================================
# STYL APLIKACJI (ttk)
# =============================================================================
def apply_dark_theme(root):
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except Exception:
        pass

    root.configure(bg=CLR_BG)

    # Ramki i labele
    style.configure("TFrame",       background=CLR_BG)
    style.configure("TLabel",       background=CLR_BG,    foreground=CLR_TEXT,
                    font=("Segoe UI", 9))
    style.configure("Dim.TLabel",   background=CLR_BG,    foreground=CLR_TEXT_DIM,
                    font=("Segoe UI", 8))
    style.configure("Title.TLabel", background=CLR_BG,    foreground=CLR_TEXT,
                    font=("Segoe UI", 16, "bold"))
    style.configure("Sub.TLabel",   background=CLR_BG,    foreground=CLR_TEXT_DIM,
                    font=("Segoe UI", 9))

    # LabelFrame
    style.configure("TLabelframe",
                    background=CLR_PANEL, foreground=CLR_TEXT_DIM,
                    font=("Segoe UI", 9, "bold"),
                    relief="flat", borderwidth=1)
    style.configure("TLabelframe.Label",
                    background=CLR_PANEL, foreground=CLR_ACCENT,
                    font=("Segoe UI", 9, "bold"))

    # Przyciski
    style.configure("TButton",
                    background=CLR_ACCENT, foreground="#ffffff",
                    font=("Segoe UI", 9, "bold"),
                    relief="flat", borderwidth=0, padding=(12, 6))
    style.map("TButton",
              background=[("active", "#6fa8ff"), ("pressed", "#3d7ae8")],
              foreground=[("disabled", "#666")])

    style.configure("Danger.TButton",
                    background=CLR_DANGER, foreground="#ffffff",
                    font=("Segoe UI", 9, "bold"),
                    relief="flat", borderwidth=0, padding=(12, 6))
    style.map("Danger.TButton",
              background=[("active", "#ff6b6b"), ("pressed", "#c0392b")])

    style.configure("Success.TButton",
                    background=CLR_ACCENT2, foreground="#ffffff",
                    font=("Segoe UI", 9, "bold"),
                    relief="flat", borderwidth=0, padding=(12, 6))
    style.map("Success.TButton",
              background=[("active", "#58d68d"), ("pressed", "#27ae60")])

    # Entry
    style.configure("TEntry",
                    fieldbackground="#2d3561", foreground=CLR_TEXT,
                    insertcolor=CLR_TEXT,
                    font=("Segoe UI", 10),
                    relief="flat", borderwidth=1)

    # Notebook
    style.configure("TNotebook",         background=CLR_BG,    tabmargins=[0,0,0,0])
    style.configure("TNotebook.Tab",
                    background=CLR_PANEL, foreground=CLR_TEXT_DIM,
                    font=("Segoe UI", 9), padding=[16, 8])
    style.map("TNotebook.Tab",
              background=[("selected", CLR_ACCENT)],
              foreground=[("selected", "#ffffff")])

    # Progressbar
    style.configure("TProgressbar",
                    troughcolor=CLR_PANEL, background=CLR_ACCENT,
                    thickness=6)

    # Treeview
    style.configure("Treeview",
                    background=CLR_ROW_ODD, foreground=CLR_TEXT,
                    fieldbackground=CLR_ROW_ODD,
                    font=("Segoe UI", 9),
                    rowheight=24)
    style.configure("Treeview.Heading",
                    background=CLR_HEADER, foreground=CLR_TEXT,
                    font=("Segoe UI", 9, "bold"),
                    relief="flat")
    style.map("Treeview",
              background=[("selected", CLR_ACCENT)],
              foreground=[("selected", "#ffffff")])
    style.map("Treeview.Heading",
              background=[("active", CLR_ACCENT)])

    # Scrollbar
    style.configure("Vertical.TScrollbar",
                    background=CLR_PANEL, troughcolor=CLR_BG,
                    arrowcolor=CLR_TEXT_DIM, relief="flat", borderwidth=0)
    style.configure("Horizontal.TScrollbar",
                    background=CLR_PANEL, troughcolor=CLR_BG,
                    arrowcolor=CLR_TEXT_DIM, relief="flat", borderwidth=0)

    # Separator
    style.configure("TSeparator", background=CLR_HEADER)

    # Checkbutton
    style.configure("TCheckbutton",
                    background=CLR_BG, foreground=CLR_TEXT,
                    font=("Segoe UI", 9))

# =============================================================================
# APLIKACJA
# =============================================================================
class PkdCheckerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE}  v{APP_VERSION}")
        self.geometry("1280x820")
        self.minsize(900, 600)

        apply_dark_theme(self)

        self.api_key_var   = tk.StringVar(value=DEFAULT_API_KEY)
        self.query_var     = tk.StringVar()
        self.status_var    = tk.StringVar(value="Gotowe.")
        self.progress_var  = tk.DoubleVar(value=0)
        self.progress_lbl  = tk.StringVar(value="")
        self._cancel_flag  = False
        self._last_bulk_rows: List[Dict[str,Any]] = []
        self.last_result_text = ""

        self._build_ui()

    # =========================================================================
    # BUDOWA UI
    # =========================================================================
    def _build_ui(self):
        # ── Nagłówek ──────────────────────────────────────────────────────────
        hdr = tk.Frame(self, bg="#151b2e", height=64)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        tk.Label(hdr, text="CSL PKD Checker", bg="#151b2e",
                 fg=CLR_TEXT, font=("Segoe UI", 18, "bold")).pack(side="left", padx=20, pady=12)
        tk.Label(hdr, text=f"BIR 1.1  ·  v{APP_VERSION}", bg="#151b2e",
                 fg=CLR_TEXT_DIM, font=("Segoe UI", 9)).pack(side="left", pady=18)

        # ── Pasek klucza API ──────────────────────────────────────────────────
        key_bar = tk.Frame(self, bg=CLR_PANEL, height=48)
        key_bar.pack(fill="x")
        key_bar.pack_propagate(False)

        tk.Label(key_bar, text="Klucz GUS:", bg=CLR_PANEL, fg=CLR_TEXT_DIM,
                 font=("Segoe UI", 9)).pack(side="left", padx=(20,6), pady=12)
        key_entry = tk.Entry(key_bar, textvariable=self.api_key_var, show="•",
                             bg="#2d3561", fg=CLR_TEXT, insertbackground=CLR_TEXT,
                             relief="flat", font=("Segoe UI", 10), width=50,
                             highlightthickness=1, highlightbackground="#3d4580",
                             highlightcolor=CLR_ACCENT)
        key_entry.pack(side="left", padx=4, pady=10, ipady=4)
        tk.Label(key_bar, text="(lub ustaw zmienną środowiskową GUS_API_KEY)",
                 bg=CLR_PANEL, fg=CLR_TEXT_DIM, font=("Segoe UI", 8)).pack(side="left", padx=8)

        # ── Separator ─────────────────────────────────────────────────────────
        tk.Frame(self, bg=CLR_HEADER, height=1).pack(fill="x")

        # ── Notebook ──────────────────────────────────────────────────────────
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=0, pady=0)

        self._tab_single(nb)
        self._tab_bulk(nb)

        # ── Pasek statusu ──────────────────────────────────────────────────────
        status_bar = tk.Frame(self, bg="#0f1320", height=32)
        status_bar.pack(fill="x", side="bottom")
        status_bar.pack_propagate(False)

        tk.Label(status_bar, textvariable=self.status_var,
                 bg="#0f1320", fg=CLR_TEXT_DIM,
                 font=("Segoe UI", 8)).pack(side="left", padx=16, pady=6)
        tk.Label(status_bar,
                 text=f"GUS BIR API 1.1  |  {datetime.now().year} CSL",
                 bg="#0f1320", fg="#3d4580",
                 font=("Segoe UI", 8)).pack(side="right", padx=16, pady=6)

    # ── TAB: Wyszukiwanie pojedyncze ──────────────────────────────────────────
    def _tab_single(self, nb):
        outer = tk.Frame(nb, bg=CLR_BG)
        nb.add(outer, text="  🔍  Wyszukiwanie  ")

        # Pasek wyszukiwania
        search_bar = tk.Frame(outer, bg=CLR_PANEL, height=60)
        search_bar.pack(fill="x", padx=16, pady=(16,0))
        search_bar.pack_propagate(False)

        tk.Label(search_bar, text="NIP / REGON / KRS / Nazwa:",
                 bg=CLR_PANEL, fg=CLR_TEXT_DIM,
                 font=("Segoe UI", 9)).pack(side="left", padx=(16,8), pady=16)

        self.query_entry = tk.Entry(
            search_bar, textvariable=self.query_var,
            bg="#2d3561", fg=CLR_TEXT, insertbackground=CLR_TEXT,
            relief="flat", font=("Segoe UI", 11), width=52,
            highlightthickness=1, highlightbackground="#3d4580",
            highlightcolor=CLR_ACCENT
        )
        self.query_entry.pack(side="left", padx=4, pady=12, ipady=5)
        self.query_entry.bind("<Return>", lambda e: self.start_search())

        ttk.Button(search_bar, text="Szukaj", command=self.start_search,
                   style="TButton").pack(side="left", padx=(10,4), pady=12)
        ttk.Button(search_bar, text="Wyczyść", command=self.clear_single,
                   style="Danger.TButton").pack(side="left", padx=4, pady=12)
        ttk.Button(search_bar, text="Kopiuj", command=self.copy_result,
                   style="Success.TButton").pack(side="right", padx=16, pady=12)

        # Tabela wyników
        tbl_frame = tk.Frame(outer, bg=CLR_BG)
        tbl_frame.pack(fill="both", expand=True, padx=16, pady=(12,0))

        cols = ("pole", "wartosc")
        self.single_tree = ttk.Treeview(tbl_frame, columns=cols,
                                         show="headings", height=22)
        self.single_tree.heading("pole",    text="Pole",    anchor="w")
        self.single_tree.heading("wartosc", text="Wartość", anchor="w")
        self.single_tree.column("pole",    width=220, anchor="w", stretch=False)
        self.single_tree.column("wartosc", width=900, anchor="w")

        sc = ttk.Scrollbar(tbl_frame, orient="vertical",
                           command=self.single_tree.yview)
        self.single_tree.configure(yscrollcommand=sc.set)
        sc.pack(side="right", fill="y")
        self.single_tree.pack(fill="both", expand=True)

        self.single_tree.tag_configure("danger",  foreground=CLR_DANGER,
                                        background="#2d1515")
        self.single_tree.tag_configure("success", foreground=CLR_ACCENT2,
                                        background="#0d2515")
        self.single_tree.tag_configure("accent",  foreground=CLR_ACCENT)
        self.single_tree.tag_configure("dim",     foreground=CLR_TEXT_DIM)
        self.single_tree.tag_configure("warn",    foreground=CLR_WARN)

        # Pad dolny
        tk.Frame(outer, bg=CLR_BG, height=12).pack(fill="x")

    # ── TAB: Hurtowe ──────────────────────────────────────────────────────────
    def _tab_bulk(self, nb):
        outer = tk.Frame(nb, bg=CLR_BG)
        nb.add(outer, text="  📋  Hurtowe sprawdzanie  ")

        # Górna część: input
        top = tk.Frame(outer, bg=CLR_BG)
        top.pack(fill="x", padx=16, pady=(16,0))

        # Pole tekstowe
        input_lf = ttk.LabelFrame(top, text="Lista do sprawdzenia (1 wpis / linia)")
        input_lf.pack(fill="x")

        text_frame = tk.Frame(input_lf, bg=CLR_PANEL)
        text_frame.pack(fill="x", padx=8, pady=8)

        self.bulk_text = tk.Text(
            text_frame, height=6, wrap="none",
            bg="#2d3561", fg=CLR_TEXT, insertbackground=CLR_TEXT,
            font=("Consolas", 10), relief="flat",
            highlightthickness=1, highlightbackground="#3d4580",
            selectbackground=CLR_ACCENT, selectforeground="#fff"
        )
        bsc = ttk.Scrollbar(text_frame, orient="vertical",
                            command=self.bulk_text.yview)
        self.bulk_text.configure(yscrollcommand=bsc.set)
        bsc.pack(side="right", fill="y")
        self.bulk_text.pack(fill="x", padx=0, pady=0, ipady=4)

        # Przyciski
        btn_row = tk.Frame(input_lf, bg=CLR_PANEL)
        btn_row.pack(fill="x", padx=8, pady=(0,8))

        ttk.Button(btn_row, text="▶  Sprawdź hurtowo",
                   command=self.start_bulk).pack(side="left", padx=(0,8))
        ttk.Button(btn_row, text="⏹  Anuluj",
                   command=self.cancel_bulk,
                   style="Danger.TButton").pack(side="left", padx=(0,8))
        ttk.Button(btn_row, text="🗑  Wyczyść listę",
                   command=lambda: self.bulk_text.delete("1.0","end"),
                   style="Danger.TButton").pack(side="left", padx=(0,8))
        ttk.Button(btn_row, text="💾  Zapisz Excel",
                   command=self.save_bulk_excel,
                   style="Success.TButton").pack(side="right", padx=(8,0))
        ttk.Button(btn_row, text="📄  Zapisz CSV",
                   command=self.save_bulk_csv_dialog).pack(side="right", padx=(0,4))

        # Progress
        prog_frame = tk.Frame(outer, bg=CLR_BG)
        prog_frame.pack(fill="x", padx=16, pady=(10,0))

        self.progress_bar = ttk.Progressbar(
            prog_frame, variable=self.progress_var,
            maximum=100, mode="determinate"
        )
        self.progress_bar.pack(fill="x", side="left", expand=True)

        tk.Label(prog_frame, textvariable=self.progress_lbl,
                 bg=CLR_BG, fg=CLR_TEXT_DIM,
                 font=("Segoe UI", 8), width=24, anchor="e").pack(side="right", padx=(8,0))

        # Treeview wyników hurtowych
        results_lf = ttk.LabelFrame(outer, text="Wyniki")
        results_lf.pack(fill="both", expand=True, padx=16, pady=(10,16))

        tree_frame = tk.Frame(results_lf, bg=CLR_PANEL)
        tree_frame.pack(fill="both", expand=True, padx=8, pady=8)

        bulk_cols = ("lp","wejscie","typ","nazwa","nip","regon",
                     "ma_52_29","pkd_count","pkd_list")
        bulk_hdrs = ("Lp.","Wejście","Typ","Nazwa","NIP","REGON",
                     "MA 52.29","PKD #","Kody PKD")
        bulk_widths = (40, 130, 60, 280, 110, 110, 80, 60, 400)

        self.bulk_tree = ttk.Treeview(
            tree_frame, columns=bulk_cols,
            show="headings", height=14
        )
        for col, hdr, w in zip(bulk_cols, bulk_hdrs, bulk_widths):
            self.bulk_tree.heading(col, text=hdr, anchor="w")
            self.bulk_tree.column(col, width=w, anchor="w",
                                  stretch=(col=="pkd_list"))

        bsc_v = ttk.Scrollbar(tree_frame, orient="vertical",
                               command=self.bulk_tree.yview)
        bsc_h = ttk.Scrollbar(tree_frame, orient="horizontal",
                               command=self.bulk_tree.xview)
        self.bulk_tree.configure(yscrollcommand=bsc_v.set,
                                  xscrollcommand=bsc_h.set)
        bsc_v.pack(side="right", fill="y")
        bsc_h.pack(side="bottom", fill="x")
        self.bulk_tree.pack(fill="both", expand=True)

        self.bulk_tree.tag_configure("flag",    foreground=CLR_DANGER,
                                      background=CLR_ROW_FLAG)
        self.bulk_tree.tag_configure("ok",      foreground=CLR_ACCENT2)
        self.bulk_tree.tag_configure("nodata",  foreground=CLR_TEXT_DIM)
        self.bulk_tree.tag_configure("even",    background=CLR_ROW_EVEN)
        self.bulk_tree.tag_configure("odd",     background=CLR_ROW_ODD)

    # =========================================================================
    # LOGIKA – wyszukiwanie pojedyncze
    # =========================================================================
    def clear_single(self):
        for item in self.single_tree.get_children():
            self.single_tree.delete(item)
        self.status_var.set("Gotowe.")
        self.last_result_text = ""

    def copy_result(self):
        if not self.last_result_text.strip(): return
        self.clipboard_clear(); self.clipboard_append(self.last_result_text)
        messagebox.showinfo("OK", "Skopiowano do schowka.")

    def _tree_row(self, tree, pole, wartosc, tag=None):
        kw = {"tags": (tag,)} if tag else {}
        tree.insert("", "end", values=(pole, wartosc), **kw)

    def start_search(self):
        q = self.query_var.get().strip()
        if not q:
            messagebox.showinfo("Brak danych", "Wpisz NIP / REGON / KRS lub nazwę."); return
        self.clear_single()
        self.status_var.set("Szukam…")
        threading.Thread(target=self._worker_single, args=(q,), daemon=True).start()

    def _worker_single(self, q):
        ak = self.api_key_var.get().strip()
        itype = detect_input_type(q)
        cli = None
        try:
            self._ui(lambda: self._tree_row(self.single_tree, "Zapytanie", q, "accent"))
            self._ui(lambda: self._tree_row(self.single_tree, "Typ", itype, "dim"))

            cli = BirWsdlClient(api_key=ak)
            hits = cli.dane_szukaj(itype, q)

            if not hits:
                cli.logout()
                self._ui(lambda: self._tree_row(self.single_tree, "Status", "Brak wyników w BIR1", "danger"))
                self._ui(lambda: self.status_var.set("Brak wyników.")); return

            h = hits[0]
            regon = h.get("Regon") or h.get("REGON") or ""
            nip   = h.get("Nip") or ""
            krs   = h.get("Krs") or ""
            name  = h.get("Nazwa") or h.get("NazwaPodmiotu") or ""

            self._ui(lambda: self._tree_row(self.single_tree, "─── Dane podstawowe", "", "dim"))
            self._ui(lambda: self._tree_row(self.single_tree, "Nazwa", name))
            self._ui(lambda: self._tree_row(self.single_tree, "REGON", regon))
            self._ui(lambda: self._tree_row(self.single_tree, "NIP",   nip))
            self._ui(lambda: self._tree_row(self.single_tree, "KRS",   krs))

            if not regon:
                cli.logout()
                self._ui(lambda: self._tree_row(self.single_tree, "Status", "Brak REGON – nie można pobrać PKD", "danger"))
                self._ui(lambda: self.status_var.set("Błąd.")); return

            pkd = cli.pobierz_pkd(regon)
            cli.logout()

            flag = has_5229(pkd)
            self._ui(lambda: self._tree_row(self.single_tree, "─── Wynik", "", "dim"))
            if flag:
                self._ui(lambda: self._tree_row(self.single_tree, "⚠  KOD 52.29", "WYSTĘPUJE", "danger"))
            else:
                self._ui(lambda: self._tree_row(self.single_tree, "✔  KOD 52.29", "BRAK", "success"))

            self._ui(lambda: self._tree_row(self.single_tree, "Liczba kodów PKD", str(len(pkd))))
            self._ui(lambda: self._tree_row(self.single_tree, "─── Kody PKD", "", "dim"))

            for code in pkd:
                tag = "danger" if code.startswith(FLAG_PREFIX) else None
                self._ui(lambda c=code, t=tag:
                         self._tree_row(self.single_tree, "", c, t))

            self.last_result_text = "\n".join([
                f"Nazwa: {name}", f"REGON: {regon}", f"NIP: {nip}", f"KRS: {krs}",
                f"MA 52.29: {'TAK' if flag else 'NIE'}",
                f"PKD ({len(pkd)}):",
            ] + [f"  - {c}" for c in pkd] or ["  - (brak)"])

            self._ui(lambda: self.status_var.set(
                f"Gotowe  ·  {name}  ·  PKD: {len(pkd)}  ·  52.29: {'⚠ TAK' if flag else '✔ NIE'}"
            ))

        except Exception as e:
            try:
                if cli: cli.logout()
            except: pass
            self._ui(lambda: messagebox.showerror("Błąd", str(e)))
            self._ui(lambda: self.status_var.set("Błąd."))

    # =========================================================================
    # LOGIKA – hurtowe
    # =========================================================================
    def cancel_bulk(self):
        self._cancel_flag = True
        self.status_var.set("Anulowanie…")

    def start_bulk(self):
        raw = self.bulk_text.get("1.0", "end").strip()
        if not raw:
            messagebox.showinfo("Brak danych", "Wklej listę NIP/REGON/KRS/Nazwa."); return
        items = [ln.strip() for ln in raw.splitlines() if ln.strip()]
        if not items: return

        for item in self.bulk_tree.get_children():
            self.bulk_tree.delete(item)
        self._last_bulk_rows = []
        self._cancel_flag = False
        self.progress_var.set(0)
        self.progress_lbl.set("")
        self.status_var.set(f"Hurtowo: {len(items)} pozycji…")
        threading.Thread(target=self._worker_bulk,
                         args=(items,), daemon=True).start()

    def _worker_bulk(self, items):
        ak  = self.api_key_var.get().strip()
        cli = None
        rows = []

        try:
            cli = BirWsdlClient(api_key=ak)

            for idx, item in enumerate(items, 1):
                if self._cancel_flag:
                    self._ui(lambda: self.status_var.set(
                        f"Anulowano po {idx-1}/{len(items)} pozycjach.")); break

                pct = (idx - 1) / len(items) * 100
                self._ui(lambda p=pct: self.progress_var.set(p))
                self._ui(lambda i=idx, n=len(items), it=item:
                         self.progress_lbl.set(f"{i}/{n}  {it[:22]}"))
                self._ui(lambda i=idx, it=item:
                         self.status_var.set(f"Sprawdzam [{i}/{len(items)}]: {it}"))

                itype = detect_input_type(item)
                row   = {"wejscie": item, "typ": itype, "nazwa": "",
                         "regon": "", "nip": "", "krs": "",
                         "ma_52_29": "NIE", "pkd_count": 0, "pkd_list": ""}

                hits = cli.dane_szukaj(itype, item)

                if not hits:
                    row_tag = "nodata"
                else:
                    h     = hits[0]
                    regon = h.get("Regon") or h.get("REGON") or ""
                    nip   = h.get("Nip") or ""
                    krs   = h.get("Krs") or ""
                    name  = h.get("Nazwa") or h.get("NazwaPodmiotu") or ""
                    row.update({"nazwa": name, "regon": regon,
                                "nip": nip, "krs": krs})

                    pkd = cli.pobierz_pkd(regon) if regon else []
                    flag = "TAK" if has_5229(pkd) else "NIE"
                    row.update({"ma_52_29": flag, "pkd_count": len(pkd),
                                "pkd_list": ", ".join(pkd)})
                    row_tag = "flag" if flag == "TAK" else (
                        "even" if idx % 2 == 0 else "ok"
                    )

                rows.append(row)
                r = row; tag = row_tag; n = idx
                self._ui(lambda r=r, t=tag, n=n: self.bulk_tree.insert(
                    "", "end",
                    values=(n, r["wejscie"], r["typ"], r["nazwa"],
                            r["nip"], r["regon"], r["ma_52_29"],
                            r["pkd_count"], r["pkd_list"]),
                    tags=(t,)
                ))

            cli.logout()
            self._last_bulk_rows = rows

            # Auto-zapis Excel (jeśli dostępny) lub CSV
            auto_base = os.path.join(app_dir(), "raport_pkd")
            if HAS_OPENPYXL:
                auto_path = auto_base + ".xlsx"
                try:
                    export_to_excel(rows, auto_path)
                    self._ui(lambda p=auto_path:
                             self.status_var.set(f"Gotowe – {len(rows)} rekordów  ·  Zapisano: {p}"))
                except Exception as e:
                    self._ui(lambda: self.status_var.set(f"Gotowe – błąd zapisu Excel: {e}"))
            else:
                auto_path = auto_base + ".csv"
                self._write_csv(auto_path, rows)
                self._ui(lambda p=auto_path:
                         self.status_var.set(f"Gotowe – {len(rows)} rekordów  ·  Zapisano: {p}"))

            self._ui(lambda: self.progress_var.set(100))
            self._ui(lambda: self.progress_lbl.set(f"{len(rows)}/{len(rows)}  ✔"))

        except Exception as e:
            try:
                if cli: cli.logout()
            except: pass
            self._ui(lambda: messagebox.showerror("Błąd", str(e)))
            self._ui(lambda: self.status_var.set("Błąd."))

    # =========================================================================
    # ZAPIS
    # =========================================================================
    def save_bulk_excel(self):
        if not self._last_bulk_rows:
            messagebox.showinfo("Brak danych", "Najpierw uruchom hurtowe sprawdzanie."); return
        if not HAS_OPENPYXL:
            messagebox.showerror("Brak biblioteki",
                "Zainstaluj openpyxl:\n  pip install openpyxl"); return
        p = filedialog.asksaveasfilename(
            title="Zapisz raport Excel",
            initialdir=app_dir(),
            initialfile=f"raport_pkd_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("Wszystkie", "*.*")]
        )
        if not p: return
        try:
            export_to_excel(self._last_bulk_rows, p)
            messagebox.showinfo("OK", f"Zapisano:\n{p}")
        except Exception as e:
            messagebox.showerror("Błąd", str(e))

    def save_bulk_csv_dialog(self):
        if not self._last_bulk_rows:
            messagebox.showinfo("Brak danych", "Najpierw uruchom hurtowe sprawdzanie."); return
        p = filedialog.asksaveasfilename(
            title="Zapisz raport CSV",
            initialdir=app_dir(),
            initialfile=f"raport_pkd_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv"), ("Wszystkie", "*.*")]
        )
        if not p: return
        try:
            self._write_csv(p, self._last_bulk_rows)
            messagebox.showinfo("OK", f"Zapisano:\n{p}")
        except Exception as e:
            messagebox.showerror("Błąd", str(e))

    def _write_csv(self, path, rows):
        fields = ["wejscie","typ","nazwa","regon","nip","krs",
                  "ma_52_29","pkd_count","pkd_list"]
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=fields, delimiter=";",
                               extrasaction="ignore")
            w.writeheader()
            for r in rows: w.writerow(r)

    def _ui(self, fn): self.after(0, fn)


# =============================================================================
if __name__ == "__main__":
    app = PkdCheckerApp()
    app.mainloop()
