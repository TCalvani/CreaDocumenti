import os, sys, json, sqlite3, webbrowser
from datetime import datetime, date
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.lib.enums import TA_CENTER
import math
from reportlab.platypus import Image

import platform
import subprocess

import io
import tempfile

APP_NAME = "CreaDocumenti"
#CONFIG_FILE = "config.json"

def get_app_dir():
    """Restituisce la cartella reale in cui si trova l'eseguibile o lo script Python.

    - Su Ubuntu (sorgente .py): punta alla directory del file sorgente.
    - Su Windows (PyInstaller .exe): punta alla directory dove si trova l'eseguibile,
      anche se viene lanciato da un collegamento o da un'altra working directory.
    """
    if getattr(sys, 'frozen', False):  # se eseguito come .exe PyInstaller
        return os.path.dirname(os.path.abspath(sys.argv[0]))
    else:
        return os.path.dirname(os.path.abspath(__file__))

APP_DIR = get_app_dir()
CONFIG_FILE = os.path.join(APP_DIR, "config.json")

def sync_globals(self):
    global DB_FILE, OUTPUT_FOLDER
    DB_FILE = os.path.normpath(self.config_data["db_path"])
    OUTPUT_FOLDER = os.path.normpath(self.config_data["output_folder"])
    init_db(DB_FILE)
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)



# ----------------- Config helpers -----------------
def default_config():
    """Config di default: tutto dentro la cartella dell'app."""
    base = APP_DIR
    return {
        "db_path": os.path.join(base, "documents.db"),
        "output_folder": os.path.join(base, "Fatture e DDT"),
        "iban": "INSERIRE_CODICE_IBAN",
        "config_path": CONFIG_FILE
    }

def load_config():
    """Carica il config.json, o crea uno nuovo se non esiste."""
    if not os.path.exists(CONFIG_FILE):
        cfg = default_config()
        save_config(cfg)
        return cfg

    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    base = default_config()
    # Riempie chiavi mancanti
    for k, v in base.items():
        data.setdefault(k, v)

    # Normalizza i percorsi
    for k in ("db_path", "output_folder", "config_path"):
        data[k] = os.path.normpath(data[k])

    return data

def save_config(cfg):
    """Salva la configurazione nel file fisso dell'app."""
    os.makedirs(os.path.dirname(CONFIG_FILE), exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)


# ----------------- Caricamento config -----------------
config_data = load_config()
iban_negozio = config_data["iban"]
DB_FILE = os.path.normpath(config_data["db_path"])
OUTPUT_FOLDER = os.path.normpath(config_data["output_folder"])

# ----------------- DB Init / Helpers -----------------
def init_db(db_file):
    """Crea il database se non esiste."""
    os.makedirs(os.path.dirname(db_file), exist_ok=True)
    conn = sqlite3.connect(db_file)
    c = conn.cursor()
    c.execute("""
    CREATE TABLE IF NOT EXISTS documents (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        serial INTEGER,
        doc_type TEXT,
        doc_date TEXT,
        ces_nome TEXT,
        ces_cognome TEXT,
        ces_indirizzo TEXT,
        ces_comune TEXT,
        ces_cap TEXT,
        ces_cf TEXT,
        dest_nome TEXT,
        dest_cognome TEXT,
        dest_indirizzo TEXT,
        dest_comune TEXT,
        dest_cap TEXT,
        mezzo TEXT,
        causale TEXT,
        items TEXT,
        imballaggio TEXT,
        num_colli INTEGER,
        cons_date TEXT,
        cons_time TEXT,
        vettore TEXT,
        totale REAL,
        iva_percent INTEGER,
        metodo_pagamento TEXT,
        iban TEXT,
        note TEXT,
        filename TEXT
    )
    """)
    c.execute(""" CREATE TABLE IF NOT EXISTS carriers ( id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE ) """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS settings (
        key TEXT PRIMARY KEY,
        options TEXT
    )
    """)

    conn.commit()
    conn.close()

def ensure_default_settings():
    # Default minimi: personalizza le voci secondo necessità
    defaults = {
        "causali": ["", "Vendita", "Sostituzione", "Reso", "Altro"],
        "imballaggi": ["", "Cartone", "A vista", "Altro"],
        "iva_rates": ["22%", "4%"],
        "metodi_pagamento": ["", "Contanti", "Bonifico", "Assegno", "POS"]
    }
    for k, v in defaults.items():
        existing = get_setting(k, None)
        if existing is None or existing == []:
            save_setting(k, v)

def get_setting(key, default=None):
    """Restituisce una lista (o default) per la chiave settings."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT options FROM settings WHERE key=?", (key,))
    row = c.fetchone()
    conn.close()
    if not row:
        return default if default is not None else []
    try:
        return json.loads(row[0])
    except Exception:
        return default if default is not None else []

def save_setting(key, values_list):
    """Salva (sovrascrive) la lista per la chiave settings."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("INSERT OR REPLACE INTO settings(key, options) VALUES(?,?)", (key, json.dumps(values_list, ensure_ascii=False)))
    conn.commit()
    conn.close()

def add_setting_value(key, value):
    vals = get_setting(key, [])
    if value not in vals:
        vals.append(value)
        save_setting(key, vals)

def remove_setting_value(key, value):
    vals = get_setting(key, [])
    if value in vals:
        vals.remove(value)
        save_setting(key, vals)

# ----------------- Setup iniziale -----------------
init_db(DB_FILE)
ensure_default_settings()
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

def next_serial(doc_type):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT COALESCE(MAX(serial), 0) FROM documents WHERE doc_type=?", (doc_type,))
    max_serial = c.fetchone()[0] or 0
    conn.close()
    return max_serial + 1

def bind_enter_as_tab(entries):
    # Permette Enter per passare al widget successivo (come Tab)
    for w in entries:
        if hasattr(w, "bind"):
            w.bind("<Return>", lambda e: e.widget.tk_focusNext().focus())

def generate_ddt_pdf(data, output_folder, buffer_mode=False, buffer=None):

    # --- Path e setup base ---
    output_folder = os.path.join(output_folder, "DDT")
    os.makedirs(output_folder, exist_ok=True)
    lastname = (data.get("ces_cognome") or "SenzaCognome").strip().replace(" ", "_")
    filename = f"DDT_{data['serial']}_{lastname}.pdf"
    out_path = os.path.join(output_folder, filename)

    if buffer_mode:
        doc = SimpleDocTemplate(buffer, pagesize=A4,
                            topMargin=18*mm, bottomMargin=18*mm,
                            leftMargin=18*mm, rightMargin=18*mm)
    else:
        doc = SimpleDocTemplate(out_path, pagesize=A4,
                            topMargin=18*mm, bottomMargin=18*mm,
                            leftMargin=18*mm, rightMargin=18*mm)


    styles = getSampleStyleSheet()
    H1 = ParagraphStyle("H1", parent=styles["Title"], fontSize=18, alignment=TA_CENTER, spaceAfter=6)
    LABEL = ParagraphStyle("LABEL", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10)
    VAL = ParagraphStyle("VAL", parent=styles["Normal"], fontSize=10)
    NOTE = ParagraphStyle("NOTE", parent=styles["Normal"], fontSize=10, leading=14)

    story_main = []

    # --- HEADER ---
    base_dir = os.path.dirname(os.path.abspath(__file__))
    logo_path = os.path.join(base_dir, "LOGO2.jpg")

    logo = Image(logo_path, width=70*mm, height=25*mm)
    info_lines = [
        Paragraph("<b>Nome Azienda SRL</b>", styles["Normal"]),
        Paragraph("Via Garibaldi 10 - 12345 Roma (RM)", styles["Normal"]),
        Paragraph("P.IVA/C.F.: 01234567890", styles["Normal"]),
        Paragraph("REA: Roma 12345", styles["Normal"]),
        Paragraph("esempio@mail.it", styles["Normal"]),
        Paragraph("06-123456789", styles["Normal"])
    ]
    info_tbl = Table([[line] for line in info_lines], colWidths=[80*mm])
    info_tbl.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    header_tbl = Table([[logo, info_tbl]], colWidths=[100*mm, 80*mm])
    header_tbl.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
    story_main.append(header_tbl)
    story_main.append(Spacer(1, 8*mm))

    # --- Titolo con seriale ---
    story_main.append(Paragraph(f"Documento di Trasporto n. {data['serial']}", H1))
    story_main.append(Spacer(1, 4*mm))

    # --- Data, mezzo, vettore ---
    head_data = [[
        Paragraph("Data", LABEL), Paragraph(f"{data['doc_date_fmt']} {data.get('cons_time','')}", VAL),
        Paragraph("Mezzo", LABEL), Paragraph(data.get("mezzo",""), VAL),
        Paragraph("Vettore", LABEL), Paragraph(data.get("vettore",""), VAL)
    ]]
    head_tbl = Table(head_data, colWidths=[20*mm, 40*mm, 20*mm, 40*mm, 20*mm, 40*mm])
    head_tbl.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("INNERGRID", (0,0), (-1,-1), 0.3, colors.black),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ]))
    story_main.append(head_tbl)
    story_main.append(Spacer(1, 4*mm))

    # --- CESSIONARIO / DESTINAZIONE ---
    ces_lines = []
    if data.get("ces_nome") or data.get("ces_cognome"):
        ces_lines.append(f"{data.get('ces_nome','')} {data.get('ces_cognome','')}".strip())
    if data.get("ces_indirizzo"):
        ces_lines.append(data["ces_indirizzo"])
    if data.get("ces_comune") or data.get("ces_cap"):
        ces_lines.append(f"{data.get('ces_cap','')} {data.get('ces_comune','')}".strip())
    ces_text = "<br/>".join(ces_lines)

    dest_lines = []
    if data.get("dest_nome") or data.get("dest_cognome"):
        dest_lines.append(f"{data.get('dest_nome','')} {data.get('dest_cognome','')}".strip())
    if data.get("dest_indirizzo"):
        dest_lines.append(data["dest_indirizzo"])
    if data.get("dest_comune") or data.get("dest_cap"):
        dest_lines.append(f"{data.get('dest_cap','')} {data.get('dest_comune','')}".strip())
    dest_text = "<br/>".join(dest_lines)

    ces_dest_tbl = Table([
        [Paragraph("<b>Cessionario</b>", LABEL), Paragraph("<b>Destinazione</b>", LABEL)],
        [Paragraph(ces_text, VAL), Paragraph(dest_text, VAL)]
    ], colWidths=[90*mm, 90*mm])
    ces_dest_tbl.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("INNERGRID", (0,0), (-1,-1), 0.3, colors.black),
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#D9D9D9")),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("LEFTPADDING", (0,0), (-1,-1), 6),
        ("RIGHTPADDING", (0,0), (-1,-1), 6),
    ]))
    story_main.append(ces_dest_tbl)
    story_main.append(Spacer(1, 3*mm))

    # --- ARTICOLI ---
    items_title = Table([[Paragraph("ARTICOLI", LABEL)]], colWidths=[180*mm])
    items_title.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EFEFEF")),
        ("BOX", (0, 0), (-1, -1), 0.6, colors.black),
    ]))
    story_main.append(items_title)
    story_main.append(Spacer(1, 2*mm))

    table_data = [[Paragraph("<b>Quantità</b>", LABEL), Paragraph("<b>Descrizione</b>", LABEL)]]
    for it in data.get("items", []):
        table_data.append([
            Paragraph(str(it.get("qty","")).strip(), VAL),
            Paragraph(it.get("desc","").strip(), VAL)
        ])
    items_tbl = Table(table_data, colWidths=[25*mm, 155*mm])
    items_tbl.setStyle(TableStyle([
        ("ALIGN", (0, 0), (0, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
        ("TOPPADDING", (0, 0), (-1, -1), 1),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]))
    story_main.append(items_tbl)

    # --- FOOTER: imballaggio + note + firme ---
    story_footer = []

    story_footer.append(Spacer(1, 6*mm))
    totals_data = [[
        Paragraph("Imballaggio", LABEL), Paragraph(data.get("imballaggio",""), VAL),
        Paragraph("Numero colli", LABEL), Paragraph(str(data.get("num_colli","")), VAL)
    ]]
    totals_tbl = Table(totals_data, colWidths=[40*mm, 50*mm, 40*mm, 50*mm])
    totals_tbl.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("INNERGRID", (0,0), (-1,-1), 0.3, colors.black),
        ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#F2F2F2")),
    ]))
    story_footer.append(totals_tbl)

    if data.get("note","").strip():
        story_footer.append(Spacer(1, 3*mm))
        note_title = Table([[Paragraph("NOTE", LABEL)]], colWidths=[180*mm])
        note_title.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,-1), colors.HexColor("#F0F7FF")),
            ("BOX",(0,0),(-1,-1), 0.6, colors.black)
        ]))
        story_footer.append(note_title)
        story_footer.append(Table([[Paragraph(data["note"], NOTE)]], colWidths=[180*mm]))

    story_footer.append(Spacer(1, 5*mm))
    firma_tbl = Table([
        [Paragraph("Firma vettore", LABEL),
         Paragraph("Firma conducente", LABEL),
         Paragraph("Firma destinatario", LABEL)],
        ["__________________", "__________________", "__________________"]
    ], colWidths=[50*mm, 50*mm, 50*mm])
    firma_tbl.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("INNERGRID", (0,0), (-1,-1), 0.3, colors.black),
    ]))
    story_footer.append(firma_tbl)

    # --- Spazio dinamico ---
    num_articoli = len(data.get("items", []))
    altezza_header = 110
    altezza_articoli = num_articoli * 6
    altezza_footer = 60  # stimato: imballaggio + note + firme
    altezza_totale = altezza_header + altezza_articoli + altezza_footer

    spazio_libero = max(0, min(250 - altezza_totale, 130)) * mm

    # --- Build finale ---
    story = story_main + [Spacer(1, spazio_libero)] + story_footer
    doc.build(story)

    if buffer_mode:
        buffer.seek(0)
        return buffer
    else:
        return out_path, filename

def generate_fattura_pdf(data, output_folder, buffer_mode=False, buffer=None):
    output_folder = os.path.join(output_folder, "Fatture")
    os.makedirs(output_folder, exist_ok=True)
    lastname = (data.get("ces_cognome") or "SenzaCognome").strip().replace(" ", "_")
    filename = f"Fattura_{data['serial']}_{lastname}.pdf"
    out_path = os.path.join(output_folder, filename)

    if buffer_mode:
        doc = SimpleDocTemplate(buffer, pagesize=A4,
                            topMargin=18*mm, bottomMargin=18*mm,
                            leftMargin=18*mm, rightMargin=18*mm)
    else:
        doc = SimpleDocTemplate(out_path, pagesize=A4,
                            topMargin=18*mm, bottomMargin=18*mm,
                            leftMargin=18*mm, rightMargin=18*mm)


    styles = getSampleStyleSheet()
    H1 = ParagraphStyle("H1", parent=styles["Title"], fontSize=18, alignment=TA_CENTER, spaceAfter=6)
    LABEL = ParagraphStyle("LABEL", parent=styles["Normal"], fontName="Helvetica-Bold", fontSize=10)
    VAL = ParagraphStyle("VAL", parent=styles["Normal"], fontSize=10)
    NOTE = ParagraphStyle("NOTE", parent=styles["Normal"], fontSize=10, leading=14)

    
    story = []

    # --- HEADER (logo + info lines) ---
    base_dir = os.path.dirname(os.path.abspath(__file__))
    logo_path = os.path.join(base_dir, "LOGO2.jpg")

    logo = Image(logo_path, width=70*mm, height=25*mm)
    info_lines = [
        Paragraph("<b>Nome Azienda SRL</b>", styles["Normal"]),
        Paragraph("Via Garibaldi 10 - 12345 Roma (RM)", styles["Normal"]),
        Paragraph("P.IVA/C.F.: 01234567890", styles["Normal"]),
        Paragraph("REA: Roma 12345", styles["Normal"]),
        Paragraph("esempio@mail.it", styles["Normal"]),
        Paragraph("06-123456789", styles["Normal"])
    ]
    info_tbl = Table([[line] for line in info_lines], colWidths=[80*mm])
    info_tbl.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    header_tbl = Table([[logo, info_tbl]], colWidths=[100*mm, 80*mm])
    header_tbl.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
    story.append(header_tbl)
    story.append(Spacer(1, 8*mm))

    # Titolo con numero seriale
    story.append(Paragraph(f"Fattura n. {data['serial']}", H1))
    story.append(Spacer(1, 4*mm))    

    # --- Header Documento: Data, Metodo pagamento, IBAN ---
    doc_width = 180*mm  # puoi usare anche doc.width se vuoi dinamico
    head_data = [[
        Paragraph("Data", LABEL), Paragraph(data["date"], VAL),
        Paragraph("Metodo pagamento", LABEL), Paragraph(data.get("metodo_pagamento",""), VAL),
        Paragraph("IBAN", LABEL), Paragraph(iban_negozio, VAL)
    ]]
    head_tbl = Table(head_data, colWidths=[20*mm, 25*mm, 25*mm, 28*mm, 20*mm, 60*mm])
    head_tbl.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("INNERGRID", (0,0), (-1,-1), 0.3, colors.black),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ]))
    story.append(head_tbl)
    story.append(Spacer(1, 3*mm))
    
    # --- CESSIONARIO compatto con titolo ---
    ces_title = Table([[Paragraph("CESSIONARIO", LABEL)]], colWidths=[doc_width])
    ces_title.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#E6EEF7")),
        ("BOX",(0,0),(-1,-1),0.6,colors.black),
        ("VALIGN",(0,0),(-1,-1),"MIDDLE")
    ]))
    story.append(ces_title)
    story.append(Spacer(1, 1*mm))
    
    # Contenuto compatto cessionario
    ces_lines = []
    if data.get("ces_nome") or data.get("ces_cognome"):
        ces_lines.append(f"{data.get('ces_nome','')} {data.get('ces_cognome','')}".strip())
    if data.get("ces_indirizzo"):
        ces_lines.append(data["ces_indirizzo"])
    if data.get("ces_comune") or data.get("ces_cap"):
        ces_lines.append(f"{data.get('ces_cap','')} {data.get('ces_comune','')}".strip())
    ces_text = "<br/>".join(ces_lines)
    
    ces_tbl = Table([[Paragraph(ces_text, VAL)]], colWidths=[doc_width])
    ces_tbl.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("LEFTPADDING", (0,0), (-1,-1), 6),
        ("RIGHTPADDING", (0,0), (-1,-1), 6),
        ("TOPPADDING", (0,0), (-1,-1), 4),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
    ]))
    story.append(ces_tbl)
    story.append(Spacer(1, 3*mm))
    

    # --- ARTICOLI compatta ---
    items_title = Table([[Paragraph("ARTICOLI", LABEL)]], colWidths=[180*mm])
    items_title.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,-1), colors.HexColor("#EFEFEF")),
                                     ("BOX",(0,0),(-1,-1), 0.6, colors.black)]))
    story.append(items_title)
    story.append(Spacer(1, 2*mm))

    table_data = [[Paragraph("<b>Quantità</b>", LABEL), Paragraph("<b>Descrizione</b>", LABEL)]]
    for it in data.get("items", []):
        table_data.append([Paragraph(str(it.get("quantity","")).strip(), VAL),
                           Paragraph(it.get("name","").strip(), VAL)])
    items_tbl = Table(table_data, colWidths=[25*mm, 155*mm])
    items_tbl.setStyle(TableStyle([
        ("ALIGN", (0,0), (0,-1), "RIGHT"),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("BOTTOMPADDING", (0,0), (-1,-1), 1),
        ("TOPPADDING", (0,0), (-1,-1), 1),
        ("LEFTPADDING", (0,0), (-1,-1), 2),
        ("RIGHTPADDING", (0,0), (-1,-1), 2),
    ]))
    story.append(items_tbl)
    story.append(Spacer(1, 3*mm))

    # --- Totali in una sola riga ---
    totale = data.get("totale", 0.0)
    iva_percent = int(data.get("iva_percent",22))
    imponibile = round(totale / (1 + iva_percent/100), 2)
    iva_importo = totale - imponibile

    totals_data = [[
        Paragraph("Imponibile", LABEL), Paragraph(f"{imponibile:.2f} €", VAL),
        Paragraph(f"IVA {iva_percent}%", LABEL), Paragraph(f"{iva_importo:.2f} €", VAL),
        Paragraph("Totale", LABEL), Paragraph(f"{totale:.2f} €", VAL)
    ]]
    totals_tbl = Table(totals_data, colWidths=[30*mm, 25*mm, 30*mm, 25*mm, 30*mm, 40*mm])
    totals_tbl.setStyle(TableStyle([
        ("BOX", (0,0), (-1,-1), 0.6, colors.black),
        ("INNERGRID", (0,0), (-1,-1), 0.3, colors.black),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#F2F2F2")),
    ]))
    story.append(totals_tbl)
    story.append(Spacer(1, 6*mm))

    # Note opzionali
    if data.get("note","").strip():
        note_title = Table([[Paragraph("NOTE", LABEL)]], colWidths=[180*mm])
        note_title.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,-1), colors.HexColor("#F0F7FF")),
                                        ("BOX",(0,0),(-1,-1), 0.6, colors.black)]))
        story.append(note_title)
        story.append(Table([[Paragraph(data["note"], NOTE)]], colWidths=[180*mm]))
        story.append(Spacer(1, 3*mm))

    doc.build(story)

    if buffer_mode:
        buffer.seek(0)
        return buffer

    else:
        return out_path, filename

# ----------------- Scrollable Frame -----------------
class ScrollableFrame(tk.Frame):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.canvas = tk.Canvas(self, highlightthickness=0)
        self.vsb = tk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas)

        # Store window ID
        self.window_id = self.canvas.create_window((0,0), window=self.inner, anchor="nw")

        self.canvas.configure(yscrollcommand=self.vsb.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.vsb.pack(side="right", fill="y")

        # Mouse wheel
        self.inner.bind("<Enter>", self._bind_mousewheel)
        self.inner.bind("<Leave>", self._unbind_mousewheel)

        # Defer initial layout so widgets appear immediately
        self.after(0, self._update_layout)

        # Bind configure
        self.inner.bind("<Configure>", lambda e: self._update_layout())
        self.canvas.bind("<Configure>", lambda e: self._update_layout())

    def _update_layout(self):
        self.canvas.itemconfig(self.window_id, width=self.canvas.winfo_width())
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _bind_mousewheel(self, event):
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)  # Windows/Mac
        self.canvas.bind_all("<Button-4>", lambda e: self.canvas.yview_scroll(-1, "units"))  # Linux
        self.canvas.bind_all("<Button-5>", lambda e: self.canvas.yview_scroll(1, "units"))

    def _unbind_mousewheel(self, event):
        self.canvas.unbind_all("<MouseWheel>")
        self.canvas.unbind_all("<Button-4>")
        self.canvas.unbind_all("<Button-5>")

    def _on_mousewheel(self, event):
        delta = -1 * (event.delta // 120 if event.delta else 0)
        self.canvas.yview_scroll(delta, "units")

# ----------------- App e Schermate -----------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.geometry("980x720")
        self.minsize(900, 600)

        # Carica config (in memoria) e sincronizza globali
        self.config_data = load_config()
        self.sync_globals()

        # Container
        self.container = tk.Frame(self)
        self.container.pack(fill="both", expand=True)
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)

        # Frames
        self.frames = {}
        for F in (HomeScreen, DdtForm, FatturaForm, UltimiDocumentiScreen, RicercaSpecificScreen, OptionsScreen):
            frame = F(self.container, self)
            self.frames[F] = frame
            frame.grid(row=0, column=0, sticky="nsew")

        self.show_frame(HomeScreen)

    def sync_globals(self):
        global DB_FILE, OUTPUT_FOLDER
        DB_FILE = self.config_data["db_path"]
        OUTPUT_FOLDER = self.config_data["output_folder"]
        init_db(DB_FILE)
        os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    def show_frame(self, cls):
        frame = self.frames[cls]
        frame.tkraise()
        if hasattr(frame, "refresh"):
            frame.refresh()
        if hasattr(frame, "on_show"):
            frame.on_show()

class Header(tk.Frame):
    def __init__(self, parent, text, bg="#1E3A8A", fg="white"):
        super().__init__(parent, bg=bg)
        tk.Label(
            self, text=text,
            font=("Helvetica", 16, "bold"),
            bg=bg, fg=fg,
            pady=10
        ).pack(fill="x")


# ----------------- Home -----------------
class HomeScreen(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg="#F9FAFB")

        Header(self, APP_NAME, bg="#1E3A8A", fg="white").pack(fill="x")

        wrapper = tk.Frame(self, bg="#F9FAFB")
        wrapper.pack(fill="both", expand=True)
        
        btns = tk.Frame(wrapper, bg="#F9FAFB")
        btns.pack(expand=True)  # centrato verticalmente
        

        def bigbtn(txt, cmd, color="#2563EB"):
            b = tk.Button(
                btns, text=txt, width=24, height=2,
                command=cmd,
                bg=color, fg="white",
                activebackground="#1D4ED8",
                activeforeground="white",
                relief="raised", bd=0, font=("Helvetica", 11, "bold")
            )
            b.pack(pady=10)
            return b

        bigbtn("Nuovo DDT", lambda: controller.show_frame(DdtForm), color="#2563EB")
        bigbtn("Nuova Fattura", lambda: controller.show_frame(FatturaForm), color="#1D4ED8")
        bigbtn("Ultimi documenti", lambda: controller.show_frame(UltimiDocumentiScreen), color="#4B5563")
        bigbtn("Opzioni", lambda: controller.show_frame(OptionsScreen), color="#6B7280")

class DdtForm(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg="#F9FAFB")
        self.controller = controller
        self.item_rows = []

        # Header
        Header(self, "Nuovo DDT", bg="#1E3A8A", fg="white").pack(fill="x")

        # Scrollable frame (contenuto principale)
        self.scroll = ScrollableFrame(self)
        self.scroll.pack(fill="both", expand=True, padx=20, pady=10)
        self.body = self.scroll.inner
        self.body.configure(bg="#F9FAFB")

        # Separatore (funzione di utilità)
        def sep(parent, text, row):
            lbl = tk.Label(parent, text=text, font=("Helvetica", 12, "bold"), bg="#E5E7EB", anchor="w")
            lbl.grid(row=row, column=0, columnspan=6, sticky="ew", pady=(10, 4))
            parent.grid_rowconfigure(row, minsize=30)

        style = ttk.Style()
        style.theme_use('clam')  # necessario per colorare correttamente
        style.configure("White.TCombobox",
                        fieldbackground="#FFFFFF",  # sfondo del campo testo
                        background="#FFFFFF",       # sfondo della tendina
                        foreground="#111827")       # testo
        style.map("White.TCombobox",
                  fieldbackground=[('readonly', '#FFFFFF')],
                  background=[('readonly', '#FFFFFF')])
        
        row = 0
        tk.Label(
            self.body,
            text="Documento di Trasporto",
            font=("Helvetica", 18, "bold"),
            bg="#F9FAFB",
            fg="#111827"
        ).grid(row=row, column=0, columnspan=6, pady=(8, 12), sticky="w")
        row += 1

        # Numero e Data documento
        self.serial_var = tk.IntVar(value=next_serial("DDT"))
        tk.Label(self.body, text="Numero seriale:", bg="#F9FAFB").grid(row=row, column=0, sticky="e")
        tk.Entry(self.body, textvariable=self.serial_var, width=10).grid(row=row, column=1, sticky="w")
        row += 1

        tk.Label(self.body, text="Data:", bg="#F9FAFB").grid(row=row, column=2, sticky="e", padx=4)
        today = date.today()
        self.doc_day = tk.StringVar(value=str(today.day).zfill(2))
        self.doc_month = tk.StringVar(value=str(today.month).zfill(2))
        self.doc_year = tk.StringVar(value=str(today.year))
        ttk.Combobox(self.body, textvariable=self.doc_day, values=[str(i).zfill(2) for i in range(1,32)], width=4, state="readonly",
        style="White.TCombobox").grid(row=row, column=3, sticky="w")
        ttk.Combobox(self.body, textvariable=self.doc_month, values=[str(i).zfill(2) for i in range(1,13)], width=4, state="readonly",
        style="White.TCombobox").grid(row=row, column=4, sticky="w")
        ttk.Combobox(self.body, textvariable=self.doc_year, values=[str(i) for i in range(2020, 2036)], width=6, state="readonly",
        style="White.TCombobox").grid(row=row, column=5, sticky="w")
        row += 1


        tk.Label(self.body, text="Ora:",bg="#F9FAFB").grid(row=row, column=4, sticky="e", padx=4)
        now = datetime.now()
        self.cons_h = tk.StringVar(value=str(now.hour).zfill(2))  # ora attuale
        self.cons_m = tk.StringVar(value="00")                    # minuti sempre 00
        ttk.Combobox(self.body, textvariable=self.cons_h,
                     values=[str(i).zfill(2) for i in range(0, 24)],
                     width=4, state="readonly",style="White.TCombobox").grid(row=row, column=5, sticky="w")
        ttk.Combobox(self.body, textvariable=self.cons_m,
                     values=["00", "30"],
                     width=4, state="readonly",style="White.TCombobox").grid(row=row, column=6, sticky="w")
        row += 1


        # Mezzo di trasporto
        tk.Label(self.body, text="Consegna a mezzo:", bg="#F9FAFB").grid(row=row, column=0, sticky="e", padx=4, pady=3)
        self.consegna_var = tk.StringVar(value="")
        consegna_cb = ttk.Combobox(
            self.body,
            textvariable=self.consegna_var,
            values=["", "Cedente", "Cessionario", "Vettore"],
            state="readonly",
            style="White.TCombobox",
            width=14
        )
        consegna_cb.grid(row=row, column=1, sticky="w")
        row += 1
        
        # Quando cambia il valore, aggiorna la visibilità del frame vettore
        self.consegna_var.trace_add("write", self._toggle_vettore_section)
        
        # Frame che conterrà tutta la sezione “Vettore”
        self.vettore_frame = tk.Frame(self.body, bg="#F9FAFB")
        
        # Separatore e contenuto
        sep(self.vettore_frame, "Vettore", 0)
        
        tk.Label(
            self.vettore_frame,
            text="Seleziona vettore:",
            bg="#F9FAFB", fg="#111827", font=("Helvetica", 10)
        ).grid(row=1, column=0, sticky="e", padx=4, pady=3)
        
        # --- Combobox con opzione "Altro" ---
        vettori = self.get_carriers()
        if "Nuovo vettore" not in vettori:
            vettori.append("Nuovo vettore")
        
        self.vettore_var = tk.StringVar(value="")
        self.vettore_cb = ttk.Combobox(
            self.vettore_frame,
            textvariable=self.vettore_var,
            values=vettori,
            width=30,
            state="readonly",
            style="White.TCombobox"
        )
        self.vettore_cb.grid(row=1, column=1, columnspan=2, sticky="w")
        
        # --- Entry per "Altro" ---
        tk.Label(
            self.vettore_frame,
            text="Nuovo vettore:",
            bg="#F9FAFB", fg="#111827", font=("Helvetica", 10)
        ).grid(row=1, column=3, sticky="e", padx=4)
        
        self.vettore_new = tk.Entry(
            self.vettore_frame,
            bg="#FFFFFF", fg="#111827",
            relief="solid", bd=1,
            highlightthickness=0,
            insertbackground="#111827",
            width=34
        )
        self.vettore_new.grid(row=1, column=4, columnspan=2, sticky="w")
        
        # Inizialmente disabilitato (ma bianco)
        self.vettore_new.configure(state="disabled", disabledbackground="#FFFFFF", disabledforeground="#111827")
        
        # Evento combobox → abilita/disabilita campo “nuovo”
        self.vettore_cb.bind("<<ComboboxSelected>>", self._on_vettore_changed)
        
        # Posiziona ma nascondi inizialmente
        self.vettore_frame.grid(row=row, column=0, columnspan=6, sticky="ew")
        self.vettore_frame.grid_remove()
        row += 1
        
        

        # --- Sezioni ---
        # Cessionario
        sep(self.body, "Cessionario", row); row += 1
        # Cognome rimane in colonna 0
        self.ces_cognome = entry_labeled(self.body, "Cognome/Azienda:", row, 0)
        self.ces_nome = entry_labeled(self.body, "Nome:", row, 3)
        # Sposta l'indirizzo accanto al Cognome sulla stessa riga
        row += 1
        self.ces_indirizzo = entry_labeled(self.body, "Indirizzo:", row, 0, span=2)
        # Comune su riga propria
        self.ces_comune = entry_labeled(self.body, "Comune:", row, 3)
        row += 1
        # CAP su riga propria
        self.ces_cap = entry_labeled(self.body, "CAP:", row, 3, width=8)
        row += 1
        
        # Destinazione
        sep(self.body, "Luogo di destinazione", row); row+=1
        self.dest_same = tk.BooleanVar(value=False)
        self.dest_same_cb = tk.Checkbutton(
            self.body,
            text="Uguale al Cessionario",
            variable=self.dest_same,
            command=self.copy_destination,
            bg="#F9FAFB",          # stesso colore di sfondo della form
            fg="#111827",          # testo scuro, leggibile
            font=("Helvetica", 10, "bold"),
            activebackground="#F9FAFB",
            activeforeground="#111827",
            selectcolor="#F9FAFB"  # colore della spunta coerente con lo sfondo
        )
        self.dest_same_cb.grid(row=row, column=0, columnspan=2, sticky="w", pady=(0,4))
        row += 1
        # --- Destinazione ---
        self.dest_cognome = entry_labeled(self.body, "Cognome/Azienda:", row, 0)
        self.dest_nome = entry_labeled(self.body, "Nome:", row, 3)
        # Indirizzo accanto al Cognome sulla stessa riga
        row += 1
        self.dest_indirizzo = entry_labeled(self.body, "Indirizzo:", row, 0, span=2)
        self.dest_comune = entry_labeled(self.body, "Comune:", row, 3)
        row += 1
        
        # CAP su riga propria
        self.dest_cap = entry_labeled(self.body, "CAP:", row, 3, width=8)
        row += 1
        
        # Causale trasporto
        sep(self.body, "Causale trasporto", row); row += 1
        
        # Label
        tk.Label(self.body, text="Causale:", bg="#F9FAFB", fg="#111827", font=("Helvetica", 10)).grid(row=row, column=0, sticky="e", padx=4, pady=3)
        # Combobox

        self.causale_var = tk.StringVar(value="")
        self.causale_cb = ttk.Combobox(
        self.body, textvariable=self.causale_var,
        values=get_setting("causali", []),
        state="readonly", width=18,
        style="White.TCombobox"
        )

        self.causale_cb.grid(row=row, column=1, sticky="w")
        # Entry per "altro"
        self.causale_altro = tk.Entry(
            self.body,
            state="normal",       # temporaneamente normale
            bg="#FFFFFF",
            fg="#111827",
            relief="solid",
            bd=1,
            highlightthickness=0,
            insertbackground="#111827",
            width=28
        )
        self.causale_altro.grid(row=row, column=2, columnspan=2, sticky="w")
        self.causale_cb.bind("<<ComboboxSelected>>", self._on_causale_changed)
        row += 1
        
        # Imballaggio / Colli
        sep(self.body, "Imballaggio e colli", row); row += 1
        
        tk.Label(self.body, text="Imballaggio:", bg="#F9FAFB", fg="#111827", font=("Helvetica", 10))\
            .grid(row=row, column=0, sticky="e", padx=4, pady=3)
        
        self.imballo_var = tk.StringVar(value="")
        self.imballo_cb = ttk.Combobox(
            self.body,
            textvariable=self.imballo_var,
            values=get_setting("imballaggi", []),
            state="readonly",
            width=18,
            style="White.TCombobox"
        )
        self.imballo_cb.grid(row=row, column=1, sticky="w")
        
        # Entry per "Altro"
        self.imballo_altro = tk.Entry(
            self.body,
            state="normal",  # come la causale
            bg="#FFFFFF",
            fg="#111827",
            relief="solid",
            bd=1,
            highlightthickness=0,
            insertbackground="#111827",
            width=28
        )
        self.imballo_altro.grid(row=row, column=2, columnspan=2, sticky="w")
        
        # Disabilita visivamente ma resta bianco
        #self.imballo_altro.configure(state="disabled", disabledbackground="#FFFFFF", disabledforeground="#111827")
        
        # Evento di selezione identico alla causale
        self.imballo_cb.bind("<<ComboboxSelected>>", self._on_imballo_changed)
        
        row += 1
        
        tk.Label(self.body, text="Numero colli:", bg="#F9FAFB", fg="#111827", font=("Helvetica", 10)).grid(row=row, column=4, sticky="e", padx=4)
        self.num_colli = tk.Spinbox(self.body, from_=0, to=100000, width=10, bg="#FFFFFF", fg="#111827", relief="solid", bd=1, highlightthickness=0, insertbackground="#111827")
        self.num_colli.grid(row=row, column=5, sticky="w")
        row += 1
        

        sep(self.body, "Articoli", row); row += 1
        self.items_frame = tk.Frame(self.body, bg="#F3F4F6")
        self.items_frame.grid(row=row, column=0, columnspan=6, sticky="ew", padx=4, pady=4)
        
        tk.Label(self.items_frame, text="Quantità", bg="#E5E7EB").grid(row=0, column=0, padx=2, pady=2, sticky="ew")
        tk.Label(self.items_frame, text="Descrizione", bg="#E5E7EB").grid(row=0, column=1, padx=2, pady=2, sticky="ew")
        self.add_item_row()
        tk.Button(
            self.body, text="Aggiungi articolo",
            command=self.add_item_row,
            bg="#2563EB", fg="white",
            activebackground="#1D4ED8", activeforeground="white",
            relief="flat", bd=0, padx=10, pady=4
        ).grid(row=row+1, column=0, pady=6, sticky="w")
        row += 2

        # Note
        sep(self.body, "Note aggiuntive", row); row += 1
        self.note_box = tk.Text(self.body, height=4, width=90, bg="#FFFFFF", relief="solid", bd=1)
        self.note_box.grid(row=row, column=0, columnspan=6, sticky="ew", padx=4)
        row += 1

        self.only_pdf_var = tk.BooleanVar(value=True)
        tk.Checkbutton(self.body, text="Crea solo PDF", variable=self.only_pdf_var, bg="#F9FAFB").grid(row=row, column=0, sticky="w", pady=4)
        row += 1

        # Footer fisso
        self.fixed_buttons = tk.Frame(self, bg="#E5E7EB")
        self.fixed_buttons.pack(side="bottom", fill="x", pady=(4, 0))

        # Pulsanti con spacing coerente
        def flat_btn(parent, text, cmd, bg, active_bg):
            return tk.Button(
                parent, text=text, command=cmd,
                bg=bg, fg="white", activebackground=active_bg,
                activeforeground="white", relief="flat", bd=0,
                font=("Helvetica", 10, "bold"), padx=14, pady=6
            )

        flat_btn(self.fixed_buttons, "💾 Salva DDT", self.save_document, "#16A34A", "#15803D").pack(side="left", padx=10, pady=8)
        flat_btn(self.fixed_buttons, "👁 Anteprima", self.preview_pdf,"#2563EB", "#1D4ED8").pack(side="left", padx=10, pady=8)#, self.preview_pdf
        flat_btn(self.fixed_buttons, "⬅️ Indietro", lambda: controller.show_frame(HomeScreen), "#6B7280", "#4B5563").pack(side="left", padx=10, pady=8)
        flat_btn(self.fixed_buttons, "Azzera campi", self.reset_form, "#6B7280", "#4B5563").pack(side="right", padx=10, pady=8)

        # Colonne responsive
        for c in range(7):
            self.body.grid_columnconfigure(c, weight=1)

    # --- Gestione eventi ---
    def _on_causale_changed(self, *_):
        if self.causale_var.get() == "Altro":
            self.causale_altro.config(state="normal")
        else:
            self.causale_altro.delete(0, "end")
            self.causale_altro.config(state="disabled")

    def _on_imballo_changed(self, *_):
        if self.imballo_var.get() == "Altro":
            self.imballo_altro.config(state="normal")
        else:
            self.imballo_altro.delete(0, "end")
            self.imballo_altro.config(state="disabled")
    
    def _on_vettore_changed(self, *_):
        """Abilita/disabilita il campo 'Nuovo vettore' in base alla selezione."""
        if self.vettore_var.get() == "Nuovo vettore":
            self.vettore_new.config(state="normal")
        else:
            self.vettore_new.delete(0, "end")
            self.vettore_new.config(state="disabled", disabledbackground="#FFFFFF", disabledforeground="#111827")
    
    def refresh_dropdowns(self):
        # Ricarica valori dinamici dal DB
        self.causale_cb["options"] = get_setting("causali", [])
        self.imballo_cb["options"] = get_setting("imballaggi", [])
    
    def add_item_row(self):
        r = len(self.item_rows) + 1
    
        # Campo quantità: piccolo, giusto per 2 cifre
        qty = tk.Entry(self.items_frame, width=5)
    
        # Campo descrizione: largo per nomi lunghi
        desc = tk.Entry(self.items_frame, width=60)
    
        # Bottone per rimuovere la riga
        rm = tk.Button(
            self.items_frame,
            text="✕",
            command=lambda: self._remove_item_row(qty, desc, rm)
        )
    
        # Disposizione nella griglia
        qty.grid(row=r, column=0, padx=4, pady=2)
        desc.grid(row=r, column=1, padx=4, pady=2)
        rm.grid(row=r, column=2, padx=4, pady=2)
    
        self.item_rows.append((qty, desc, rm))
    
    def _remove_item_row(self, qty, desc, rm):
        for w in (qty, desc, rm):
            w.grid_forget(); w.destroy()
        self.item_rows = [(q,d,b) for q,d,b in self.item_rows if q is not qty]

    def save_document(self):
        # Validazioni minime

        if getattr(self, "is_edit", False):
            self.replace_existing_document()
            return
        

        if not self.ces_cognome.get().strip():
            messagebox.showerror("Errore", "Inserire il cognome del cessionario.")
            return
    
        items_data = self._collect_items()
        if not items_data:
            messagebox.showerror("Errore", "Aggiungere almeno un articolo.")
            return

        if not self.consegna_var.get().strip():
            messagebox.showerror("Errore", "Selezionare un valore per il campo 'Mezzo'.")
            return

        if not self.causale_var.get().strip():
            messagebox.showerror("Errore", "Selezionare un valore per il campo 'Causale'.")
            return

        # Formatta date e ora
        doc_date_fmt = f"{self.doc_day.get()}/{self.doc_month.get()}/{self.doc_year.get()}"
        #cons_date_fmt = f"{self.cons_day.get()}/{self.cons_month.get()}/{self.cons_year.get()}"
        cons_time = f"{self.cons_h.get()}:{self.cons_m.get()}"
    
        # Gestione causale e imballaggio "Altro"
        causale = self.causale_altro.get().strip() if self.causale_var.get() == "Altro" else self.causale_var.get()
        imballaggio = self.imballo_altro.get().strip() if self.imballo_var.get() == "Altro" else self.imballo_var.get()
        vettore = self.vettore_new.get().strip() or self.vettore_var.get().strip()
    
        data = {
            "doc_type": "DDT",
            "serial": self.serial_var.get(),
            "doc_date_fmt": doc_date_fmt,
            "mezzo": self.consegna_var.get(),
            "ces_nome": self.ces_nome.get().strip(),
            "ces_cognome": self.ces_cognome.get().strip(),
            "ces_indirizzo": self.ces_indirizzo.get().strip(),
            "ces_comune": self.ces_comune.get().strip(),
            "ces_cap": self.ces_cap.get().strip(),
            "dest_nome": self.dest_nome.get().strip(),
            "dest_cognome": self.dest_cognome.get().strip(),
            "dest_indirizzo": self.dest_indirizzo.get().strip(),
            "dest_comune": self.dest_comune.get().strip(),
            "dest_cap": self.dest_cap.get().strip(),
            "causale": causale,
            "items": items_data,
            "imballaggio": imballaggio,
            "num_colli": int(self.num_colli.get() or 0),
            #"cons_date_fmt": cons_date_fmt,
            "cons_time": cons_time,
            "vettore": vettore,
            "note": self.note_box.get("1.0", "end").strip()
        }
    
        # Genera PDF
        pdf_path, pdf_name = generate_ddt_pdf(data, OUTPUT_FOLDER, False, None)

        # Salva nel DB
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("""
            INSERT INTO documents
            (serial, doc_type, doc_date, mezzo,
             ces_nome, ces_cognome, ces_indirizzo, ces_comune, ces_cap,
             dest_nome, dest_cognome, dest_indirizzo, dest_comune, dest_cap,
             causale, items, imballaggio, num_colli, cons_time,
             vettore, note, filename)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """, (
            data["serial"], "DDT", data["doc_date_fmt"], data["mezzo"],
            data["ces_nome"], data["ces_cognome"], data["ces_indirizzo"], data["ces_comune"], data["ces_cap"],
            data["dest_nome"], data["dest_cognome"], data["dest_indirizzo"], data["dest_comune"], data["dest_cap"],
            data["causale"], json.dumps(data["items"], ensure_ascii=False),
            data["imballaggio"], data["num_colli"],
            data["cons_time"],
            data["vettore"], data["note"],
            pdf_path
        ))
        conn.commit()
    
        # Salva nuovo vettore se presente
        if self.vettore_new.get().strip():
            try:
                c.execute("INSERT OR IGNORE INTO carriers(name) VALUES(?)", (self.vettore_new.get().strip(),))
                conn.commit()
            except:
                pass
        conn.close()

        if not self.only_pdf_var.get():
            # Se la checkbox NON è spuntata, stampa
            self.stampa_pdf(pdf_path)

        # Mostra conferma con bottone Apri
        confirm = tk.Toplevel(self)
        confirm.title("Documento salvato")
        
        tk.Label(confirm, text=f"Documento generato:\n{pdf_name}").pack(padx=10, pady=10)
        
        def apri_pdf():
            sistema = platform.system()
            try:
                if sistema == "Windows":
                    os.startfile(pdf_path)
                elif sistema == "Darwin":  # macOS
                    subprocess.run(["open", pdf_path])
                else:  # Linux
                    subprocess.run(["xdg-open", pdf_path])
            except Exception as e:
                messagebox.showerror("Errore apertura", f"Impossibile aprire il documento:\n{e}")
            finally:
                confirm.destroy()
        
        tk.Button(confirm, text="Apri", command=apri_pdf).pack(side="left", padx=10, pady=10)
        tk.Button(confirm, text="Chiudi", command=confirm.destroy).pack(side="right", padx=10, pady=10)

    
        #messagebox.showinfo("Salvato", f"DDT generato:\n{pdf_name}")
    
        # Aggiorna serial per prossimo documento e reset form
        self.serial_var.set(next_serial("DDT"))
        self.vettore_cb["values"] = self.get_carriers()
        self.reset_form()
    
        # Aggiorna lista ultimi documenti se aperta
        if UltimiDocumentiScreen in self.controller.frames:
            self.controller.frames[UltimiDocumentiScreen].refresh()
    
    def preview_pdf(self):

        items_data = self._collect_items()
        doc_date_fmt = f"{self.doc_day.get()}/{self.doc_month.get()}/{self.doc_year.get()}"
        #cons_date_fmt = f"{self.cons_day.get()}/{self.cons_month.get()}/{self.cons_year.get()}"
        cons_time = f"{self.cons_h.get()}:{self.cons_m.get()}"
    
        # Gestione causale e imballaggio "Altro"
        causale = self.causale_altro.get().strip() if self.causale_var.get() == "Altro" else self.causale_var.get()
        imballaggio = self.imballo_altro.get().strip() if self.imballo_var.get() == "Altro" else self.imballo_var.get()
        vettore = self.vettore_new.get().strip() or self.vettore_var.get().strip()

        data = {
            "doc_type": "DDT",
            "serial": self.serial_var.get(),
            "doc_date_fmt": doc_date_fmt,
            "mezzo": self.consegna_var.get(),
            "ces_nome": self.ces_nome.get().strip(),
            "ces_cognome": self.ces_cognome.get().strip(),
            "ces_indirizzo": self.ces_indirizzo.get().strip(),
            "ces_comune": self.ces_comune.get().strip(),
            "ces_cap": self.ces_cap.get().strip(),
            "dest_nome": self.dest_nome.get().strip(),
            "dest_cognome": self.dest_cognome.get().strip(),
            "dest_indirizzo": self.dest_indirizzo.get().strip(),
            "dest_comune": self.dest_comune.get().strip(),
            "dest_cap": self.dest_cap.get().strip(),
            "causale": causale,
            "items": items_data,
            "imballaggio": imballaggio,
            "num_colli": int(self.num_colli.get() or 0),
            #"cons_date_fmt": cons_date_fmt,
            "cons_time": cons_time,
            "vettore": vettore,
            "note": self.note_box.get("1.0", "end").strip()
        }

        buffer = io.BytesIO()
        generate_ddt_pdf(data, OUTPUT_FOLDER, buffer_mode=True, buffer=buffer)  # aggiungeremo buffer_mode nella funzione
        buffer.seek(0)

        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(buffer.read())
            tmp.flush()
            tmp_path = tmp.name

        # apertura file con viewer predefinito
        try:
            if sys.platform.startswith("linux"):
                subprocess.Popen(["xdg-open", tmp_path])
            elif sys.platform == "darwin":
                subprocess.Popen(["open", tmp_path])
            else:  # Windows
                os.startfile(tmp_path)
        except Exception as e:
            messagebox.showerror("Errore", f"Impossibile aprire il PDF: {e}")

    def copy_destination(self):
        if self.dest_same.get():
            self.dest_nome.delete(0,"end"); self.dest_nome.insert(0,self.ces_nome.get())
            self.dest_cognome.delete(0,"end"); self.dest_cognome.insert(0,self.ces_cognome.get())
            self.dest_indirizzo.delete(0,"end"); self.dest_indirizzo.insert(0,self.ces_indirizzo.get())
            self.dest_comune.delete(0,"end"); self.dest_comune.insert(0,self.ces_comune.get())
            self.dest_cap.delete(0,"end"); self.dest_cap.insert(0,self.ces_cap.get())

    def get_carriers(self):
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("SELECT name FROM carriers ORDER BY name ASC")
        vals = [r[0] for r in c.fetchall()]
        conn.close()
        return vals

    def _collect_items(self):
        items = []
        for qty, desc, _ in self.item_rows:
            q = qty.get().strip()
            d = desc.get().strip()
            if q or d:
                items.append({"qty": q or "-", "desc": d or "-"})
        return items
           
    def stampa_pdf(self, pdf_path, printer=None):     
         sistema = platform.system()
     
         try:
             if sistema == "Windows":
                 try:
                     # Import dinamico di win32api e win32print (solo se presenti)
                     import importlib
                     win32api = importlib.import_module("win32api")
                     win32print = importlib.import_module("win32print")
                     if printer is None:
                         printer = win32print.GetDefaultPrinter()
                     win32api.ShellExecute(0, "print", pdf_path, f'/d:"{printer}"', ".", 0)
                 except ModuleNotFoundError:
                     # fallback: usa os.startfile se pywin32 non è installato
                     os.startfile(pdf_path, "print")
     
             elif sistema in ("Linux", "Darwin"):  # Linux o macOS
                 cmd = ["lp"] if sistema == "Linux" else ["lpr"]
                 if printer:
                     cmd.extend(["-d", printer])
                 cmd.append(pdf_path)
                 subprocess.run(cmd, check=True)
     
             else:
                 messagebox.showinfo("Stampa non supportata",
                                     f"La stampa automatica non è implementata per {sistema}.")
     
         except Exception as e:
             messagebox.showerror("Errore stampa",
                                  f"Impossibile stampare il documento:\n{e}")
 
    def precompila2(self, data):
        """Precompila il form DDT con i dati letti dal DB o da un documento collegato."""
    
        # --- Numero seriale e data ---
        try:
            self.serial_var.set(int(data.get("serial", 0)))
        except Exception:
            self.serial_var.set(0)
    
        # Data (spacchiamo 'YYYY-MM-DD' o 'DD/MM/YYYY')
        raw_date = str(data.get("doc_date", "")).strip()
        if "/" in raw_date:
            parts = raw_date.split("/")
            if len(parts) == 3:
                self.doc_day.set(parts[0].zfill(2))
                self.doc_month.set(parts[1].zfill(2))
                self.doc_year.set(parts[2])
        elif "-" in raw_date:
            parts = raw_date.split("-")
            if len(parts) == 3:
                self.doc_year.set(parts[0])
                self.doc_month.set(parts[1].zfill(2))
                self.doc_day.set(parts[2].zfill(2))
    
        # Ora di consegna
        cons_time = str(data.get("cons_time", "00:00"))
        if ":" in cons_time:
            h, m = cons_time.split(":")
            self.cons_h.set(h.zfill(2))
            self.cons_m.set(m.zfill(2))
        else:
            self.cons_h.set("00")
            self.cons_m.set("00")
    
        # --- Mezzo di trasporto ---
        self.consegna_var.set(data.get("mezzo", ""))
    
        # --- Cessionario ---
        self.ces_cognome.delete(0, "end")
        self.ces_cognome.insert(0, data.get("ces_cognome", ""))
    
        self.ces_nome.delete(0, "end")
        self.ces_nome.insert(0, data.get("ces_nome", ""))
    
        self.ces_indirizzo.delete(0, "end")
        self.ces_indirizzo.insert(0, data.get("ces_indirizzo", ""))
    
        self.ces_comune.delete(0, "end")
        self.ces_comune.insert(0, data.get("ces_comune", ""))
    
        self.ces_cap.delete(0, "end")
        self.ces_cap.insert(0, data.get("ces_cap", ""))
    
        # --- Destinazione ---
        self.dest_cognome.delete(0, "end")
        self.dest_cognome.insert(0, data.get("dest_cognome", ""))
    
        self.dest_nome.delete(0, "end")
        self.dest_nome.insert(0, data.get("dest_nome", ""))
    
        self.dest_indirizzo.delete(0, "end")
        self.dest_indirizzo.insert(0, data.get("dest_indirizzo", ""))
    
        self.dest_comune.delete(0, "end")
        self.dest_comune.insert(0, data.get("dest_comune", ""))
    
        self.dest_cap.delete(0, "end")
        self.dest_cap.insert(0, data.get("dest_cap", ""))
    
        # --- Causale trasporto ---
        causale = data.get("causale", "")
        if causale in get_setting("causali", []):
            self.causale_var.set(causale)
            self.causale_altro.config(state="disabled")
        else:
            self.causale_var.set("Altro")
            self.causale_altro.config(state="normal")
            self.causale_altro.delete(0, "end")
            self.causale_altro.insert(0, causale)
    
        # --- Articoli ---
        for (qty, desc, rm) in getattr(self, "item_rows", []):
            try:
                qty.destroy(); desc.destroy(); rm.destroy()
            except Exception:
                pass
        self.item_rows = []
        
        try:
            articoli = json.loads(data.get("items", "[]"))
        except Exception:
            articoli = []
        
        for it in articoli:
            self.add_item_row()
            # recupera l’ultima tupla (qty_entry, desc_entry, rm_button)
            qty_entry, desc_entry, _ = self.item_rows[-1]
            qty_entry.delete(0, "end")
            qty_entry.insert(0, str(it.get("qty", "")))
            desc_entry.delete(0, "end")
            desc_entry.insert(0, it.get("desc", ""))


        # --- Imballaggio / Numero colli ---
        imballaggio = data.get("imballaggio", "")
        if imballaggio in get_setting("imballaggi", []):
            self.imballo_var.set(imballaggio)
            self.imballo_altro.config(state="disabled")
        else:
            self.imballo_var.set("Altro")
            self.imballo_altro.config(state="normal")
            self.imballo_altro.delete(0, "end")
            self.imballo_altro.insert(0, imballaggio)
    
        try:
            self.num_colli.delete(0, "end")
            self.num_colli.insert(0, str(data.get("num_colli", "0")))
        except Exception:
            pass
    
        # --- Vettore ---
        vettore = data.get("vettore", "")
        vettori = self.get_carriers()
        if vettore in vettori:
            self.vettore_var.set(vettore)
            self.vettore_new.delete(0, "end")
        else:
            self.vettore_var.set("")
            self.vettore_new.delete(0, "end")
            self.vettore_new.insert(0, vettore)
    
        # --- Note ---
        self.note_box.delete("1.0", "end")
        self.note_box.insert("1.0", data.get("note", ""))

    def replace_existing_document(self):
        """
        Sostituisce un documento esistente nel DB e nel filesystem
        con la nuova versione aggiornata dai dati correnti del form.
        """
        if not getattr(self, "is_edit", False) or not getattr(self, "edit_id", None):
            messagebox.showerror("Errore", "Nessun documento da sostituire.")
            return
    
        doc_id = self.edit_id
    
        # --- 1️⃣ Carica percorso file originale dal DB ---
        try:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("SELECT filename FROM documents WHERE id=?", (doc_id,))
            row = c.fetchone()
            conn.close()
        except Exception as e:
            messagebox.showerror("Errore DB", f"Errore durante la lettura del DB:\n{e}")
            return
    
        if not row:
            messagebox.showerror("Errore", "Documento originale non trovato nel DB.")
            return
    
        old_file = row[0]
    
        # --- 2️⃣ Elimina il PDF vecchio, se esiste ---
        try:
            if os.path.exists(old_file):
                os.remove(old_file)
        except Exception as e:
            messagebox.showwarning("Attenzione", f"Impossibile eliminare il vecchio file:\n{e}")
    
        # --- 3️⃣ Elimina il record DB precedente ---
        try:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM documents WHERE id=?", (doc_id,))
            conn.commit()
            conn.close()
        except Exception as e:
            messagebox.showerror("Errore DB", f"Errore durante l'eliminazione del record:\n{e}")
            return
    
        # --- 4️⃣ Rigenera il documento aggiornato ---
        try:
            # raccoglie i dati correnti dal form
            if not self.ces_cognome.get().strip():
                messagebox.showerror("Errore", "Inserire il cognome del cessionario.")
                return
        
            items_data = self._collect_items()
            if not items_data:
                messagebox.showerror("Errore", "Aggiungere almeno un articolo.")
                return
    
            if not self.consegna_var.get().strip():
                messagebox.showerror("Errore", "Selezionare un valore per il campo 'Mezzo'.")
                return
    
            if not self.causale_var.get().strip():
                messagebox.showerror("Errore", "Selezionare un valore per il campo 'Causale'.")
                return
    
            # Formatta date e ora
            doc_date_fmt = f"{self.doc_day.get()}/{self.doc_month.get()}/{self.doc_year.get()}"
            #cons_date_fmt = f"{self.cons_day.get()}/{self.cons_month.get()}/{self.cons_year.get()}"
            cons_time = f"{self.cons_h.get()}:{self.cons_m.get()}"
        
            # Gestione causale e imballaggio "Altro"
            causale = self.causale_altro.get().strip() if self.causale_var.get() == "Altro" else self.causale_var.get()
            imballaggio = self.imballo_altro.get().strip() if self.imballo_var.get() == "Altro" else self.imballo_var.get()
            vettore = self.vettore_new.get().strip() or self.vettore_var.get().strip()
        
            data = {
                "doc_type": "DDT",
                "serial": self.serial_var.get(),
                "doc_date_fmt": doc_date_fmt,
                "mezzo": self.consegna_var.get(),
                "ces_nome": self.ces_nome.get().strip(),
                "ces_cognome": self.ces_cognome.get().strip(),
                "ces_indirizzo": self.ces_indirizzo.get().strip(),
                "ces_comune": self.ces_comune.get().strip(),
                "ces_cap": self.ces_cap.get().strip(),
                "dest_nome": self.dest_nome.get().strip(),
                "dest_cognome": self.dest_cognome.get().strip(),
                "dest_indirizzo": self.dest_indirizzo.get().strip(),
                "dest_comune": self.dest_comune.get().strip(),
                "dest_cap": self.dest_cap.get().strip(),
                "causale": causale,
                "items": items_data,
                "imballaggio": imballaggio,
                "num_colli": int(self.num_colli.get() or 0),
                #"cons_date_fmt": cons_date_fmt,
                "cons_time": cons_time,
                "vettore": vettore,
                "note": self.note_box.get("1.0", "end").strip()
            }
    
            # genera nuovo PDF (funzione già usata per "Salva DDT" o "Salva Fattura")
            pdf_path, pdf_name = generate_ddt_pdf(data, OUTPUT_FOLDER)
    
            # --- 5️⃣ Salva nel DB il nuovo documento ---
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("""
                INSERT INTO documents (
                    serial, doc_type, doc_date,
                    ces_nome, ces_cognome, ces_indirizzo, ces_comune, ces_cap, ces_cf,
                    dest_nome, dest_cognome, dest_indirizzo, dest_comune, dest_cap,
                    mezzo, causale, items, imballaggio, num_colli, cons_date, cons_time,
                    vettore, totale, iva_percent, metodo_pagamento, iban, note, filename
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                data.get("serial"),
                data.get("doc_type"),
                data.get("doc_date_fmt"),
                data.get("ces_nome"), data.get("ces_cognome"), data.get("ces_indirizzo"),
                data.get("ces_comune"), data.get("ces_cap"), data.get("ces_cf"),
                data.get("dest_nome"), data.get("dest_cognome"), data.get("dest_indirizzo"),
                data.get("dest_comune"), data.get("dest_cap"),
                data.get("mezzo"), data.get("causale"), json.dumps(data.get("items", [])),
                data.get("imballaggio"), data.get("num_colli"),
                data.get("cons_date"), data.get("cons_time"),
                data.get("vettore"), data.get("totale"), data.get("iva_percent"),
                data.get("metodo_pagamento"), data.get("iban"), data.get("note"),
                pdf_path
            ))
            conn.commit()
            conn.close()
    
            # Mostra conferma con bottone Apri
            confirm = tk.Toplevel(self)
            confirm.title("Documento modificato con successo")
            
            tk.Label(confirm, text=f"Documento modificato:\n{pdf_name}").pack(padx=10, pady=10)
            
            def apri_pdf():
                sistema = platform.system()
                try:
                    if sistema == "Windows":
                        os.startfile(pdf_path)
                    elif sistema == "Darwin":  # macOS
                        subprocess.run(["open", pdf_path])
                    else:  # Linux
                        subprocess.run(["xdg-open", pdf_path])
                except Exception as e:
                    messagebox.showerror("Errore apertura", f"Impossibile aprire il documento:\n{e}")
                finally:
                    confirm.destroy()
            
            tk.Button(confirm, text="Apri", command=apri_pdf).pack(side="left", padx=10, pady=10)
            tk.Button(confirm, text="Chiudi", command=confirm.destroy).pack(side="right", padx=10, pady=10)
    
    
            #messagebox.showinfo("Documento aggiornato", "Il documento è stato sostituito con successo.")
            self.is_edit = False
            self.edit_id = None

            self.serial_var.set(next_serial("DDT"))
    
        except Exception as e:
            messagebox.showerror("Errore", f"Errore durante la rigenerazione del documento:\n{e}")
    
    def reset_form(self):
        self.serial_var.set(next_serial("DDT"))
    
        today = date.today()
        self.doc_day.set(str(today.day).zfill(2))
        self.doc_month.set(str(today.month).zfill(2))
        self.doc_year.set(str(today.year))
    
        # Cessionario
        self.ces_nome.delete(0, "end")
        self.ces_cognome.delete(0, "end")
        self.ces_indirizzo.delete(0, "end")
        self.ces_comune.delete(0, "end")
        self.ces_cap.delete(0, "end")
    
        # Destinazione
        self.dest_nome.delete(0, "end")
        self.dest_cognome.delete(0, "end")
        self.dest_indirizzo.delete(0, "end")
        self.dest_comune.delete(0, "end")
        self.dest_cap.delete(0, "end")
    
        # Causale
        self.causale_var.set("")
        self.causale_altro.delete(0, "end")
        self.causale_altro.config(state="disabled")
    
        # Imballaggio
        self.imballo_var.set("")
        self.imballo_altro.delete(0, "end")
        self.imballo_altro.config(state="disabled")
        self.num_colli.delete(0, "end")
        self.num_colli.insert(0, "0")
    
        # Mezzo
        self.consegna_var.set("")
    
        # Vettore
        self.vettore_var.set("")
        self.vettore_new.delete(0, "end")
    
        # Note
        self.note_box.delete("1.0", "end")
    
        # Articoli
        for qty, desc, rm in self.item_rows:
            for w in (qty, desc, rm):
                w.destroy()
        self.item_rows = []
        self.add_item_row()

    def _toggle_vettore_section(self, *args):
        """Mostra o nasconde la sezione 'Vettore' in base alla scelta."""
        if self.consegna_var.get() == "Vettore":
            self.vettore_frame.grid()
        else:
            self.vettore_frame.grid_remove()

class FatturaForm(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller
        self.items = []
        self.build_form()

    def build_form(self):
        self.scroll = ScrollableFrame(self)
        self.scroll.pack(fill="both", expand=True, padx=20, pady=10)
        f = self.scroll.inner
        f.configure(bg="#F9FAFB")
    
        row = 0
    
        # Titolo
        tk.Label(
            f,
            text="Nuova Fattura",
            font=("Helvetica", 18, "bold"),
            bg="#F9FAFB",
            fg="#111827"
        ).grid(row=row, column=0, columnspan=4, pady=(8, 12), sticky="w")
        row += 1
    
        # Pulsante collega DDT
        tk.Button(
            f,
            text="🔗 Collega DDT",
            command=self.aggancia_ddt,
            bg="#2563EB",
            fg="white",
            activebackground="#1D4ED8",
            activeforeground="white",
            relief="flat",
            bd=0,
            font=("Helvetica", 10, "bold"),
            padx=12, pady=6
        ).grid(row=row, column=0, pady=(0, 10), sticky="w")
        row += 1
    
        # Numero seriale
        self.serial_var = tk.IntVar(value=next_serial("Fattura"))
        tk.Label(f, text="Numero seriale:", bg="#F9FAFB", fg="#111827").grid(row=row, column=0, sticky="e", padx=4, pady=3)
        tk.Entry(f, textvariable=self.serial_var, width=12, bg="white", relief="solid", bd=1).grid(row=row, column=1, sticky="w")
        row += 1
    
        # Data
        tk.Label(f, text="Data:", bg="#F9FAFB", fg="#111827").grid(row=row, column=0, sticky="e", padx=4, pady=3)
        self.date_var = tk.StringVar(value=datetime.today().strftime("%d/%m/%Y"))
        tk.Entry(f, textvariable=self.date_var, width=12, bg="white", relief="solid", bd=1).grid(row=row, column=1, sticky="w")
        row += 1
    
        # --- Destinatario ---
        def sep(parent, text, row):
            lbl = tk.Label(parent, text=text, font=("Helvetica", 12, "bold"), bg="#E5E7EB", anchor="w")
            lbl.grid(row=row, column=0, columnspan=4, sticky="ew", pady=(10, 4))
            parent.grid_rowconfigure(row, minsize=30)
    
        sep(f, "Destinatario", row)
        row += 1
    
        self.dest_vars = {}
    
        def labeled_entry(label, varname, col, row, width=30):
            tk.Label(f, text=varname + ":", bg="#F9FAFB", fg="#111827").grid(row=row, column=col, sticky="e", padx=4, pady=3)
            var = tk.StringVar()
            e = tk.Entry(f, textvariable=var, width=width, bg="white", fg="#111827", relief="solid", bd=1, highlightthickness=0)
            e.grid(row=row, column=col + 1, sticky="w")
            self.dest_vars[varname] = var
            return e
    
        # Layout coerente e compatto (come DDT)
        labeled_entry("Nome", "Nome", 2, row)
        labeled_entry("Cognome", "Cognome", 0, row)
        row += 1
        labeled_entry("Indirizzo", "Indirizzo", 0, row)
        labeled_entry("Comune", "Comune", 2, row)
        row += 1
        labeled_entry("CAP", "CAP", 0, row, width=10)
        labeled_entry("Codice fiscale / P.IVA", "Codice fiscale / P.IVA", 2, row)#, width=25)
        row += 1
    
        # --- Articoli ---
        sep(f, "Articoli", row)
        row += 1
    
        self.items_frame = tk.Frame(f, bg="#F3F4F6")
        self.items_frame.grid(row=row, column=0, columnspan=4, sticky="ew", padx=4, pady=4)
        tk.Label(self.items_frame, text="Quantità", bg="#E5E7EB").grid(row=0, column=0, padx=2, pady=2, sticky="ew")
        tk.Label(self.items_frame, text="Descrizione", bg="#E5E7EB").grid(row=0, column=1, padx=2, pady=2, sticky="ew")
        self.add_item_row()
    
        tk.Button(
            f, text="Aggiungi articolo",
            command=self.add_item_row,
            bg="#2563EB", fg="white",
            activebackground="#1D4ED8", activeforeground="white",
            relief="flat", bd=0, padx=10, pady=4,
            font=("Helvetica", 10, "bold")
        ).grid(row=row+1, column=0, pady=6, sticky="w")
        row += 2
    
        # --- Totale e IVA ---
        sep(f, "Totale e IVA", row)
        row += 1
    
        tk.Label(f, text="Totale da pagare:", bg="#F9FAFB", fg="#111827").grid(row=row, column=0, sticky="e", padx=4, pady=3)
        self.totale_var = tk.StringVar(value="0.00")
        tk.Entry(f, textvariable=self.totale_var, width=12, bg="white", relief="solid", bd=1).grid(row=row, column=1, sticky="w")
        row += 1
    
        tk.Label(f, text="IVA:", bg="#F9FAFB", fg="#111827").grid(row=row, column=0, sticky="e", padx=4, pady=3)
        self.iva_var = tk.StringVar(value=(get_setting("iva_rates", ["22%"])[0] if get_setting("iva_rates") else "22%"))
        ttk.Combobox(f, textvariable=self.iva_var, values=get_setting("iva_rates", []), width=8, state="readonly").grid(row=row, column=1, sticky="w")
        row += 1
    
        tk.Label(f, text="Metodo pagamento:", bg="#F9FAFB", fg="#111827").grid(row=row, column=0, sticky="e", padx=4, pady=3)
        self.metodo_var = tk.StringVar(value="")
        ttk.Combobox(f, textvariable=self.metodo_var, values=get_setting("metodi_pagamento", []), width=20, state="readonly").grid(row=row, column=1, sticky="w")
        row += 1
    
        # Checkbutton
        self.only_pdf_var = tk.BooleanVar(value=True)
        tk.Checkbutton(f, text="Crea solo PDF", variable=self.only_pdf_var, bg="#F9FAFB", activebackground="#F9FAFB").grid(row=row, column=0, sticky="w", pady=4)
        row += 1
    
        # --- Footer ---
        self.fixed_buttons = tk.Frame(self, bg="#E5E7EB")
        self.fixed_buttons.pack(side="bottom", fill="x", pady=(4, 0))
    
        def flat_btn(parent, text, cmd, bg, active_bg):
            return tk.Button(
                parent, text=text, command=cmd,
                bg=bg, fg="white", activebackground=active_bg,
                activeforeground="white", relief="flat", bd=0,
                font=("Helvetica", 10, "bold"), padx=14, pady=6
            )
    
        flat_btn(self.fixed_buttons, "💾 Salva", self.save_document, "#16A34A", "#15803D").pack(side="left", padx=10, pady=8)
        flat_btn(self.fixed_buttons, "👁 Anteprima", self.preview_pdf, "#2563EB", "#1D4ED8").pack(side="left", padx=10, pady=8)
        flat_btn(self.fixed_buttons, "⬅️ Indietro", lambda: self.controller.show_frame(HomeScreen), "#6B7280", "#4B5563").pack(side="left", padx=10, pady=8)
        flat_btn(self.fixed_buttons, "Azzera campi", self.reset_form, "#6B7280", "#4B5563").pack(side="right", padx=10, pady=8)

        # Colonne responsive
        for c in range(4):
            f.grid_columnconfigure(c, weight=1)


    def add_item_row(self):
        row = len(self.items)  # ogni nuovo articolo su una nuova riga
    
        frame = tk.Frame(self.items_frame, bg="#F3F4F6")
        frame.grid(row=row, column=0, columnspan=3, sticky="ew", padx=4, pady=2)
    
        qty_var = tk.StringVar()
        name_var = tk.StringVar()
    
        # Quantità
        tk.Entry(
            frame,
            textvariable=qty_var,
            width=6,
            bg="#FFFFFF",
            fg="#111827",
            relief="solid",
            bd=1,
            highlightthickness=0,
            insertbackground="#111827"
        ).grid(row=0, column=0, padx=(0,4), pady=2, sticky="w")
    
        # Descrizione articolo
        tk.Entry(
            frame,
            textvariable=name_var,
            width=40,
            bg="#FFFFFF",
            fg="#111827",
            relief="solid",
            bd=1,
            highlightthickness=0,
            insertbackground="#111827"
        ).grid(row=0, column=1, padx=(0,4), pady=2, sticky="w")
    
        # Bottone di rimozione
        tk.Button(
            frame,
            text="✖",
            command=lambda f=frame: self.remove_item(f),
            bg="#DC2626",
            fg="white",
            activebackground="#B91C1C",
            activeforeground="white",
            relief="flat",
            bd=0,
            font=("Helvetica", 10, "bold"),
            padx=6,
            pady=2
        ).grid(row=0, column=2, sticky="w")

        self.items.append({"frame": frame, "name": name_var, "qty": qty_var})

    def remove_item(self, frame):
        for item in self.items:
            if item["frame"] == frame:
                item["frame"].destroy()
                self.items.remove(item)
                break


    def refresh_dropdowns(self):
        # Ricarica valori dinamici
        # aggiorna iva
        iva_vals = get_setting("iva_rates", [])
        self.iva_var.set(iva_vals[0] if iva_vals else self.iva_var.get())
        # trova il widget combobox e aggiorna .values
        for child in self.winfo_children():
            # troviamo il frame interno scroll.inner
            pass
        # Se tieni i riferimenti ai combobox, aggiornali direttamente:
        try:
            self.iva_cb["values"] = iva_vals
        except Exception:
            pass
        try:
            self.metodo_cb["values"] = get_setting("metodi_pagamento", [])
        except Exception:
            pass
    
    # --- Aggancia DDT ---
    def aggancia_ddt(self):
        popup = tk.Toplevel(self)
        popup.title("Seleziona DDT da agganciare")
        tk.Label(popup, text="Cognome:").grid(row=0, column=0)
        cognome_var = tk.StringVar()
        tk.Entry(popup, textvariable=cognome_var).grid(row=0, column=1)
        tk.Label(popup, text="Data (dd/mm/yyyy):").grid(row=1, column=0)
        data_var = tk.StringVar()
        tk.Entry(popup, textvariable=data_var).grid(row=1, column=1)
        result_frame = tk.Frame(popup)
        result_frame.grid(row=2, column=0, columnspan=2)

        def cerca():
            for widget in result_frame.winfo_children():
                widget.destroy()
            res = self.search_documents(cognome=cognome_var.get(), date=data_var.get(), doc_type="DDT")
            for idx, doc in enumerate(res):
                tk.Label(result_frame, text=f"{doc['serial']} - {doc['cognome']} - {doc['date']}").grid(row=idx, column=0)
                tk.Button(result_frame, text="Seleziona", command=lambda d=doc: self.precompila(d, popup)).grid(row=idx, column=1)

        tk.Button(popup, text="Cerca", command=cerca).grid(row=0, column=2)

    def search_documents(self, cognome="", date="", doc_type="DDT"):
        """
        Cerca documenti nel DB in base a cognome, data e tipo documento.
        Ritorna una lista di dict con i campi principali.
        """
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
    
        query = "SELECT id, serial, ces_nome, ces_cognome, ces_indirizzo, ces_comune, ces_cap, items, doc_date FROM documents WHERE doc_type=?"
        params = [doc_type]
    
        if cognome:
            query += " AND ces_cognome LIKE ?"
            params.append(f"%{cognome}%")
        if date:
            query += " AND doc_date=?"
            params.append(date)
    
        query += " ORDER BY doc_date DESC"
    
        c.execute(query, params)
        rows = c.fetchall()
        conn.close()
    
        results = []
        for r in rows:
            results.append({
                "id": r[0],
                "serial": r[1],
                "nome": r[2],
                "cognome": r[3],
                "indirizzo": r[4],
                "comune": r[5],
                "cap": r[6],
                "articoli": r[7],
                "date": r[8]
            })
        return results

    # --- Precompilazione dati da DDT ---
    def precompila(self, doc_info, popup):
        # Usa direttamente i dati già estratti da search_documents
        self.dest_vars["Nome"].set(doc_info.get("nome", ""))
        self.dest_vars["Cognome"].set(doc_info.get("cognome", ""))
        self.dest_vars["Indirizzo"].set(doc_info.get("indirizzo", ""))
        self.dest_vars["Comune"].set(doc_info.get("comune", ""))
        self.dest_vars["CAP"].set(doc_info.get("cap", ""))
    
        # Reset articoli esistenti
        for item in self.items:
            item["frame"].destroy()
        self.items = []
    
        # Carica articoli dal campo JSON
        try:
            articoli = json.loads(doc_info.get("articoli") or "[]")
        except Exception:
            articoli = []
    
        for it in articoli:
            self.add_item_row()
            self.items[-1]["name"].set(it.get("desc", ""))
            self.items[-1]["qty"].set(it.get("qty", ""))
    
        popup.destroy()

    def precompila2(self, data):
        """Precompila il form Fattura con i dati letti dal DB."""
        self.serial_var.set(data.get("serial", ""))
        self.date_var.set(data.get("doc_date", ""))

        self.dest_vars["Nome"].set(data.get("ces_nome", ""))
        self.dest_vars["Cognome"].set(data.get("ces_cognome", ""))
        self.dest_vars["Indirizzo"].set(data.get("ces_indirizzo", ""))
        self.dest_vars["Comune"].set(data.get("ces_comune", ""))
        self.dest_vars["CAP"].set(data.get("ces_cap", ""))
        self.dest_vars["Codice fiscale / P.IVA"].set(data.get("ces_cf", ""))

        # --- Totale e IVA ---
        totale = data.get("totale", "")
        self.totale_var.set(str(totale).replace(".", ","))  # accetta virgola o punto
    
        iva_percent = data.get("iva_percent", 22)
        if isinstance(iva_percent, (int, float)):
            iva_str = f"{iva_percent}%"
        else:
            iva_str = iva_percent or "22%"
        self.iva_var.set(iva_str)
        self.metodo_var.set(data.get("metodo_pagamento", ""))


        #self.metodo_pagamento_var.set(data.get("metodo_pagamento", ""))
        #self.iva_var.set(f"{data.get('iva_percent', 22)}%")
        #self.totale_var.set(str(data.get("totale", "")))


        # --- Note ---
        if hasattr(self, "note_text"):
            self.note_text.delete("1.0", "end")
            self.note_text.insert("1.0", data.get("note", ""))

        # --- Articoli ---
        # 1️⃣ Rimuove eventuali righe precedenti
        for item in getattr(self, "items", []):
            try:
                item["frame"].destroy()
            except Exception:
                pass
        self.items = []
    
        # 2️⃣ Carica gli articoli dal JSON salvato
        try:
            articoli = json.loads(data.get("items", "[]"))
        except Exception:
            articoli = []
    
        # 3️⃣ Ricrea e popola le righe
        for it in articoli:
            self.add_item_row()
            self.items[-1]["qty"].set(it.get("quantity", ""))
            self.items[-1]["name"].set(it.get("desc", "") or it.get("name", ""))

    
        if hasattr(self, "popup"):
            try:
                self.popup.destroy()
            except:
                pass

    def replace_existing_document(self):
        """
        Sostituisce un documento esistente nel DB e nel filesystem
        con la nuova versione aggiornata dai dati correnti del form.
        """
        if not getattr(self, "is_edit", False) or not getattr(self, "edit_id", None):
            messagebox.showerror("Errore", "Nessun documento da sostituire.")
            return
    
        doc_id = self.edit_id
    
        # --- 1️⃣ Carica percorso file originale dal DB ---
        try:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("SELECT filename FROM documents WHERE id=?", (doc_id,))
            row = c.fetchone()
            conn.close()
        except Exception as e:
            messagebox.showerror("Errore DB", f"Errore durante la lettura del DB:\n{e}")
            return
    
        if not row:
            messagebox.showerror("Errore", "Documento originale non trovato nel DB.")
            return
    
        old_file = row[0]
    
        # --- 2️⃣ Elimina il PDF vecchio, se esiste ---
        try:
            if os.path.exists(old_file):
                os.remove(old_file)
        except Exception as e:
            messagebox.showwarning("Attenzione", f"Impossibile eliminare il vecchio file:\n{e}")
    
        # --- 3️⃣ Elimina il record DB precedente ---
        try:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM documents WHERE id=?", (doc_id,))
            conn.commit()
            conn.close()
        except Exception as e:
            messagebox.showerror("Errore DB", f"Errore durante l'eliminazione del record:\n{e}")
            return
    
        # --- 4️⃣ Rigenera il documento aggiornato ---
        try:
            serial = self.serial_var.get()
            # Parsing del totale accettando sia ',' che '.'
            raw = self.totale_var.get().strip()
            # Normalizza: rimuovi spazi e sostituisci la virgola con il punto
            raw = raw.replace(" ", "").replace(",", ".")
    
    
            if raw == "":
                messagebox.showerror("Errore", "Inserire l'importo totale.")
                return
            try:
                totale = float(raw)
            except ValueError:
                messagebox.showerror("Errore", "Importo totale non valido. Usa solo cifre, eventuale separatore decimale ',' o '.'.")
                return
            
            try:
                iva_percent = int(self.iva_var.get().replace("%",""))
                imponibile = round(totale/(1+iva_percent/100),2)
                iva_importo = round(totale-imponibile,2)
            except Exception:
                messagebox.showerror("Errore", "Controlla i valori numerici (IVA).")
                return
    
            if not self.metodo_var.get().strip():
                messagebox.showerror("Errore", "Selezionare un valore per il campo 'Metodo pagamento'.")
                return
    
    
            if not self.dest_vars["Codice fiscale / P.IVA"].get().strip():
                messagebox.showerror("Errore", "Selezionare un valore per il campo 'Codice fiscale / P.IVA'.")
                return
    
            items_data = [{"name": i["name"].get(), "quantity": i["qty"].get()} for i in self.items if i["name"].get() or i["qty"].get()]
    
            data = {
                "doc_type": "Fattura",
                "serial": serial,
                "date": self.date_var.get(),
                "ces_nome": self.dest_vars["Nome"].get(),
                "ces_cognome": self.dest_vars["Cognome"].get(),
                "ces_indirizzo": self.dest_vars["Indirizzo"].get(),
                "ces_comune": self.dest_vars["Comune"].get(),
                "ces_cap": self.dest_vars["CAP"].get(),
                "ces_cf": self.dest_vars["Codice fiscale / P.IVA"].get(),
                "totale": totale,
                "iva_percent": iva_percent,
                "metodo_pagamento": self.metodo_var.get(),
                "items": items_data
            }
    
            pdf_path, pdf_name = generate_fattura_pdf(data, OUTPUT_FOLDER, False, None)

            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("""
                INSERT INTO documents
                (serial, doc_type, doc_date,
                 ces_nome, ces_cognome, ces_indirizzo, ces_comune, ces_cap, ces_cf,
                 items, note, totale, iva_percent, metodo_pagamento, filename)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                serial, "Fattura", data["date"],
                data["ces_nome"], data["ces_cognome"], data["ces_indirizzo"], data["ces_comune"], data["ces_cap"], data["ces_cf"],
                json.dumps(data["items"], ensure_ascii=False),
                data.get("note",""), data["totale"], data["iva_percent"], data["metodo_pagamento"],
                pdf_path
            ))
            conn.commit()
            conn.close()

            # Mostra conferma con bottone Apri
            confirm = tk.Toplevel(self)
            confirm.title("Documento modificato con successo")
            
            tk.Label(confirm, text=f"Documento modificatoo:\n{pdf_name}").pack(padx=10, pady=10)
            
            def apri_pdf():
                sistema = platform.system()
                try:
                    if sistema == "Windows":
                        os.startfile(pdf_path)
                    elif sistema == "Darwin":  # macOS
                        subprocess.run(["open", pdf_path])
                    else:  # Linux
                        subprocess.run(["xdg-open", pdf_path])
                except Exception as e:
                    messagebox.showerror("Errore apertura", f"Impossibile aprire il documento:\n{e}")
                finally:
                    confirm.destroy()
            
            tk.Button(confirm, text="Apri", command=apri_pdf).pack(side="left", padx=10, pady=10)
            tk.Button(confirm, text="Chiudi", command=confirm.destroy).pack(side="right", padx=10, pady=10)
    
    
            #messagebox.showinfo("Documento aggiornato", "Il documento è stato sostituito con successo.")
            self.is_edit = False
            self.edit_id = None

            self.serial_var.set(next_serial("Fattura"))
    
        except Exception as e:
            messagebox.showerror("Errore", f"Errore durante la rigenerazione del documento:\n{e}")

    # --- Salvataggio ---
    def save_document(self):

        if getattr(self, "is_edit", False):
            self.replace_existing_document()
            return
        
        serial = self.serial_var.get()
        # Parsing del totale accettando sia ',' che '.'
        raw = self.totale_var.get().strip()
        # Normalizza: rimuovi spazi e sostituisci la virgola con il punto
        raw = raw.replace(" ", "").replace(",", ".")


        if raw == "":
            messagebox.showerror("Errore", "Inserire l'importo totale.")
            return
        try:
            totale = float(raw)
        except ValueError:
            messagebox.showerror("Errore", "Importo totale non valido. Usa solo cifre, eventuale separatore decimale ',' o '.'.")
            return
        
        try:
            iva_percent = int(self.iva_var.get().replace("%",""))
            imponibile = round(totale/(1+iva_percent/100),2)
            iva_importo = round(totale-imponibile,2)
        except Exception:
            messagebox.showerror("Errore", "Controlla i valori numerici (IVA).")
            return

        if not self.metodo_var.get().strip():
            messagebox.showerror("Errore", "Selezionare un valore per il campo 'Metodo pagamento'.")
            return


        if not self.dest_vars["Codice fiscale / P.IVA"].get().strip():
            messagebox.showerror("Errore", "Selezionare un valore per il campo 'Codice fiscale / P.IVA'.")
            return

        items_data = [{"name": i["name"].get(), "quantity": i["qty"].get()} for i in self.items if i["name"].get() or i["qty"].get()]

        data = {
            "doc_type": "Fattura",
            "serial": serial,
            "date": self.date_var.get(),
            "ces_nome": self.dest_vars["Nome"].get(),
            "ces_cognome": self.dest_vars["Cognome"].get(),
            "ces_indirizzo": self.dest_vars["Indirizzo"].get(),
            "ces_comune": self.dest_vars["Comune"].get(),
            "ces_cap": self.dest_vars["CAP"].get(),
            "ces_cf": self.dest_vars["Codice fiscale / P.IVA"].get(),
            "totale": totale,
            "iva_percent": iva_percent,
            "metodo_pagamento": self.metodo_var.get(),
            "items": items_data
        }

        pdf_path, pdf_name = generate_fattura_pdf(data, OUTPUT_FOLDER, False, None)

        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("""
            INSERT INTO documents
            (serial, doc_type, doc_date,
             ces_nome, ces_cognome, ces_indirizzo, ces_comune, ces_cap, ces_cf,
             items, note, totale, iva_percent, metodo_pagamento, filename)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """, (
            serial, "Fattura", data["date"],
            data["ces_nome"], data["ces_cognome"], data["ces_indirizzo"], data["ces_comune"], data["ces_cap"], data["ces_cf"],
            json.dumps(data["items"], ensure_ascii=False),
            data.get("note",""), data["totale"], data["iva_percent"], data["metodo_pagamento"],
            pdf_path
        ))
        conn.commit()
        conn.close()

        if not self.only_pdf_var.get():
            # Se la checkbox NON è spuntata, stampa
            self.stampa_pdf(pdf_path)

        # Mostra conferma con bottone Apri
        confirm = tk.Toplevel(self)
        confirm.title("Documento salvato")
        
        tk.Label(confirm, text=f"Documento generato:\n{pdf_name}").pack(padx=10, pady=10)
        
        def apri_pdf():
            sistema = platform.system()
            try:
                if sistema == "Windows":
                    os.startfile(pdf_path)
                elif sistema == "Darwin":  # macOS
                    subprocess.run(["open", pdf_path])
                else:  # Linux
                    subprocess.run(["xdg-open", pdf_path])
            except Exception as e:
                messagebox.showerror("Errore apertura", f"Impossibile aprire il documento:\n{e}")
            finally:
                confirm.destroy()
        
        tk.Button(confirm, text="Apri", command=apri_pdf).pack(side="left", padx=10, pady=10)
        tk.Button(confirm, text="Chiudi", command=confirm.destroy).pack(side="right", padx=10, pady=10)

        self.serial_var.set(next_serial("Fattura"))
        #self.reset_form()
        if UltimiDocumentiScreen in self.controller.frames:
            self.controller.frames[UltimiDocumentiScreen].refresh()
    
    def preview_pdf(self):
        """Genera una fattura in anteprima (PDF temporaneo, non salvato nel DB o nella cartella)."""
        
        serial = self.serial_var.get()
        # Parsing del totale accettando sia ',' che '.'
        raw = self.totale_var.get().strip()
        # Normalizza: rimuovi spazi e sostituisci la virgola con il punto
        raw = raw.replace(" ", "").replace(",", ".")
        totale = float(raw)
        iva_percent = int(self.iva_var.get().replace("%",""))
        imponibile = round(totale/(1+iva_percent/100),2)
        iva_importo = round(totale-imponibile,2)


        items_data = [{"name": i["name"].get(), "quantity": i["qty"].get()} for i in self.items if i["name"].get() or i["qty"].get()]

        data = {
            "doc_type": "Fattura",
            "serial": serial,
            "date": self.date_var.get(),
            "ces_nome": self.dest_vars["Nome"].get(),
            "ces_cognome": self.dest_vars["Cognome"].get(),
            "ces_indirizzo": self.dest_vars["Indirizzo"].get(),
            "ces_comune": self.dest_vars["Comune"].get(),
            "ces_cap": self.dest_vars["CAP"].get(),
            "ces_cf": self.dest_vars["Codice fiscale / P.IVA"].get(),
            "totale": totale,
            "iva_percent": iva_percent,
            "metodo_pagamento": self.metodo_var.get(),
            "items": items_data
        }


        # genera PDF in memoria
        buffer = io.BytesIO()
        generate_fattura_pdf(data, OUTPUT_FOLDER, buffer_mode=True, buffer=buffer)
        buffer.seek(0)
    
        # scrivi PDF in un file temporaneo
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(buffer.read())
            tmp.flush()
            tmp_path = tmp.name
    
        # apri il file nel visualizzatore predefinito
        try:
            if sys.platform.startswith("linux"):
                subprocess.Popen(["xdg-open", tmp_path])
            elif sys.platform == "darwin":
                subprocess.Popen(["open", tmp_path])
            else:  # Windows
                os.startfile(tmp_path)
        except Exception as e:
            messagebox.showerror("Errore", f"Impossibile aprire il PDF: {e}")


    def stampa_pdf(self, pdf_path, printer=None):
        sistema = platform.system()
    
        try:
            if sistema == "Windows":
                try:
                    # Import dinamico di win32api e win32print (solo se presenti)
                    import importlib
                    win32api = importlib.import_module("win32api")
                    win32print = importlib.import_module("win32print")
                    if printer is None:
                        printer = win32print.GetDefaultPrinter()
                    win32api.ShellExecute(0, "print", pdf_path, f'/d:"{printer}"', ".", 0)
                except ModuleNotFoundError:
                    # fallback: usa os.startfile se pywin32 non è installato
                    os.startfile(pdf_path, "print")
    
            elif sistema in ("Linux", "Darwin"):  # Linux o macOS
                cmd = ["lp"] if sistema == "Linux" else ["lpr"]
                if printer:
                    cmd.extend(["-d", printer])
                cmd.append(pdf_path)
                subprocess.run(cmd, check=True)
    
            else:
                messagebox.showinfo("Stampa non supportata",
                                    f"La stampa automatica non è implementata per {sistema}.")
    
        except Exception as e:
            messagebox.showerror("Errore stampa",
                                 f"Impossibile stampare il documento:\n{e}")

    # --- Reset form ---
    def reset_form(self):
        #self.serial_var.set(next_serial("Fattura"))
        self.date_var.set(datetime.today().strftime("%d/%m/%Y"))
        for v in self.dest_vars.values():
            v.set("")
        for item in self.items:
            item["frame"].destroy()
        self.items = []
        self.add_item_row()

# ----------------- Ultimi Documenti -----------------
class UltimiDocumentiScreen(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg="#F9FAFB")
        self.controller = controller

        # Header coerente
        Header(self, "Ultimi Documenti", bg="#1E3A8A", fg="white").pack(fill="x")

        # Corpo scrollabile
        self.scroll = ScrollableFrame(self)
        self.scroll.pack(fill="both", expand=True, padx=16, pady=10)
        self.list_frame = self.scroll.inner
        self.list_frame.configure(bg="#F9FAFB")

        # Footer (pulsanti navigazione)
        bottom = tk.Frame(self, bg="#E5E7EB")
        bottom.pack(fill="x", padx=16, pady=(0,10))

        def flat_btn(parent, text, cmd, bg, active_bg):
            return tk.Button(
                parent, text=text, command=cmd,
                bg=bg, fg="white", activebackground=active_bg,
                activeforeground="white",
                relief="flat", bd=0, padx=14, pady=6,
                font=("Helvetica", 10, "bold")
            )

        flat_btn(bottom, "⬅️ Indietro",
                 lambda: controller.show_frame(HomeScreen),
                 "#6B7280", "#4B5563").pack(side="left", padx=4)

        flat_btn(bottom, "🔍 Ricerca specifica",
                 lambda: controller.show_frame(RicercaSpecificScreen),
                 "#2563EB", "#1D4ED8").pack(side="right", padx=4)

    def refresh(self):
        for w in self.list_frame.winfo_children():
            w.destroy()
    
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        # Mostra gli ultimi 15 documenti invece di 10
        c.execute("""
            SELECT id, serial, doc_type, ces_cognome, filename 
            FROM documents 
            ORDER BY id DESC 
            LIMIT 15
        """)
        rows = c.fetchall()
        conn.close()
    
        if not rows:
            tk.Label(
                self.list_frame,
                text="Nessun documento trovato.",
                bg="#F9FAFB", fg="#6B7280",
                font=("Helvetica", 11, "italic")
            ).pack(anchor="w", pady=6)
            return
    
        for doc_id, serial, dt, last, fn in rows:
            row = tk.Frame(self.list_frame, bg="#FFFFFF")
            row.pack(fill="x", pady=3, padx=4)
    
            tk.Label(
                row,
                text=f"{dt}  #{serial} — {last}",
                bg="#FFFFFF", fg="#111827",
                font=("Helvetica", 10, "bold")
            ).pack(side="left", padx=8, pady=4)
    
            btn_frame = tk.Frame(row, bg="#FFFFFF")
            btn_frame.pack(side="right", padx=6)
    
            def small_btn(parent, text, cmd, bg="#F9FAFB", fg="#111827",
                          hover_bg="#E5E7EB", hover_fg="#111827"):
                btn = tk.Button(
                    parent, text=text, command=cmd,
                    bg=bg, fg=fg,
                    activebackground=hover_bg,
                    activeforeground=hover_fg,
                    relief="flat", bd=0, padx=8, pady=3,
                    font=("Helvetica", 9)
                )
                btn.pack(side="left", padx=3)
                return btn

            # “Visualizza” e “Modifica” in toni neutri
            small_btn(btn_frame, "Visualizza", lambda f=fn: self.open_file(f))
            small_btn(btn_frame, "Modifica", lambda i=doc_id: self.on_edit_document(i))
    
            # “Elimina” rosso, ma elegante
            small_btn(
                btn_frame, "Elimina", lambda i=doc_id: self.delete_doc(i),
                bg="#FEE2E2", fg="#991B1B",  # rosso tenue
                hover_bg="#FCA5A5", hover_fg="white"
            )

            
    def open_file(self, filepath):
        """Apre il PDF nel viewer predefinito (cross-platform)."""
        if not filepath or not os.path.exists(filepath):
            messagebox.showerror("Errore", "File non trovato.")
            return

        try:
            if sys.platform.startswith("linux"):
                subprocess.Popen(["xdg-open", filepath])
            elif sys.platform == "darwin":
                subprocess.Popen(["open", filepath])
            else:
                os.startfile(filepath)
        except Exception as e:
            messagebox.showerror("Errore", f"Impossibile aprire il file:\n{e}")

    def delete_doc(self, doc_id, filepath):
        """Elimina record e PDF fisico."""
        if not messagebox.askyesno("Conferma", "Eliminare questo documento dal database e dal disco?"):
            return

        # Rimuovi file PDF se esiste
        try:
            if filepath and os.path.exists(filepath):
                os.remove(filepath)
        except Exception as e:
            messagebox.showwarning("Avviso", f"Non è stato possibile eliminare il file PDF:\n{e}")

        # Rimuovi record dal DB
        try:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM documents WHERE id=?", (doc_id,))
            conn.commit()
            conn.close()
        except Exception as e:
            messagebox.showerror("Errore DB", f"Errore durante l'eliminazione:\n{e}")

        self.refresh()

    def on_edit_document(self, doc_id):
        """Apre il form corretto (DDT o Fattura) con i dati salvati dal DB per modificarli."""
        try:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("SELECT * FROM documents WHERE id=?", (doc_id,))
            row = c.fetchone()
            columns = [desc[0] for desc in c.description]
            conn.close()
        except Exception as e:
            messagebox.showerror("Errore DB", f"Errore durante la lettura del database:\n{e}")
            return
    
        if not row:
            messagebox.showerror("Errore", "Documento non trovato nel database.")
            return
    
        # Ricostruisce i dati come dizionario {colonna: valore}
        data = dict(zip(columns, row))
    
        # Seleziona il form corretto
        doc_type = data.get("doc_type", "").upper()
        if doc_type == "DDT":
            form = self.controller.frames[DdtForm]
        elif doc_type == "FATTURA":
            form = self.controller.frames[FatturaForm]
        else:
            messagebox.showerror("Errore", f"Tipo documento sconosciuto: {doc_type}")
            return
    
        # Precompila il form
        form.precompila2(data)
    
        # Imposta modalità modifica
        form.is_edit = True
        form.edit_id = doc_id
    
        messagebox.showinfo("Modifica", f"Modifica del documento {doc_type} n. {data.get('serial')}")
        self.controller.show_frame(type(form))

# ----------------- Ricerca Specifica -----------------
class RicercaSpecificScreen(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent)
        self.controller = controller

        # Header coerente con lo stile generale
        Header(self, "Ricerca documenti").pack(fill="x")

        # Corpo principale del form
        form = tk.Frame(self, bg="#F9FAFB")
        form.pack(fill="x", padx=12, pady=12)

        # Label e input
        tk.Label(
            form, text="Cognome:",
            bg="#F9FAFB", fg="#111827",
            font=("Helvetica", 10, "bold")
        ).grid(row=0, column=0, sticky="e", padx=6, pady=4)

        self.last_entry = tk.Entry(
            form, width=20,
            bg="#FFFFFF", fg="#111827",
            relief="solid", bd=1, highlightthickness=0,
            insertbackground="#111827"
        )
        self.last_entry.grid(row=0, column=1, sticky="w", pady=4)

        tk.Label(
            form, text="Data documento (gg/mm/aaaa):",
            bg="#F9FAFB", fg="#111827",
            font=("Helvetica", 10, "bold")
        ).grid(row=0, column=2, sticky="e", padx=6, pady=4)

        self.date_entry = tk.Entry(
            form, width=14,
            bg="#FFFFFF", fg="#111827",
            relief="solid", bd=1, highlightthickness=0,
            insertbackground="#111827"
        )
        self.date_entry.grid(row=0, column=3, sticky="w", pady=4)

        # Pulsante “Cerca” – primario ma non invadente
        tk.Button(
            form,
            text="Cerca",
            command=self.search,
            bg="#2563EB", fg="white",            # blu primario coerente
            activebackground="#1E40AF",
            activeforeground="white",
            relief="flat", padx=10, pady=4,
            font=("Helvetica", 10, "bold")
        ).grid(row=0, column=4, padx=10, pady=4)

        # Area risultati
        self.results = tk.Frame(self, bg="#FFFFFF", relief="flat")
        self.results.pack(fill="both", expand=True, padx=12, pady=10)

        # Bottom navigation
        bottom = tk.Frame(self, bg="#F9FAFB")
        bottom.pack(fill="x", padx=12, pady=(0, 12))

        tk.Button(
            bottom, text="Indietro",
            command=lambda: controller.show_frame(HomeScreen),
            bg="#E5E7EB", fg="#111827",
            activebackground="#D1D5DB",
            activeforeground="#111827",
            relief="flat", padx=12, pady=4,
            font=("Helvetica", 10)
        ).pack(side="left")


    def search(self):
        # Pulisce i risultati precedenti
        for w in self.results.winfo_children():
            w.destroy()
    
        ln = self.last_entry.get().strip()
        dd = self.date_entry.get().strip()
    
        q = """
            SELECT id, serial, doc_type, ces_cognome, filename 
            FROM documents 
            WHERE 1=1
        """
        params = []
        if ln:
            q += " AND ces_cognome LIKE ?"
            params.append(f"%{ln}%")
        if dd:
            q += " AND doc_date = ?"
            params.append(dd)
        q += " ORDER BY id DESC"
    
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute(q, params)
        rows = c.fetchall()
        conn.close()
    
        if not rows:
            tk.Label(
                self.results,
                text="Nessun documento trovato.",
                bg="#FFFFFF", fg="#6B7280",
                font=("Helvetica", 11, "italic")
            ).pack(anchor="w", pady=6)
            return
    
        for doc_id, serial, dt, last, fn in rows:
            row = tk.Frame(self.results, bg="#FFFFFF")
            row.pack(fill="x", pady=3, padx=4)
    
            tk.Label(
                row,
                text=f"{dt}  #{serial} — {last}",
                bg="#FFFFFF", fg="#111827",
                font=("Helvetica", 10, "bold")
            ).pack(side="left", padx=8, pady=4)
    
            btn_frame = tk.Frame(row, bg="#FFFFFF")
            btn_frame.pack(side="right", padx=6)
    
            def small_btn(parent, text, cmd, bg="#F9FAFB", fg="#111827",
                          hover_bg="#E5E7EB", hover_fg="#111827"):
                btn = tk.Button(
                    parent, text=text, command=cmd,
                    bg=bg, fg=fg,
                    activebackground=hover_bg,
                    activeforeground=hover_fg,
                    relief="flat", bd=0, padx=8, pady=3,
                    font=("Helvetica", 9)
                )
                btn.pack(side="left", padx=3)
                return btn
    
            # “Visualizza” e “Modifica” neutri
            small_btn(btn_frame, "Visualizza", lambda f=fn: self.open_file(f))
            small_btn(btn_frame, "Modifica", lambda i=doc_id: self.on_edit_document(i))
    
            # “Elimina” rosso ma discreto
            small_btn(
                btn_frame, "Elimina", lambda i=doc_id: self.delete_doc(i),
                bg="#FEE2E2", fg="#991B1B",
                hover_bg="#FCA5A5", hover_fg="white"
            )
    
            # Linea divisoria leggera sotto ogni riga
            tk.Frame(self.results, height=1, bg="#E5E7EB").pack(fill="x", padx=8, pady=(0, 2))
    

    def open_file(self, filepath):
        if os.path.exists(filepath):
            webbrowser.open(filepath)
        else:
            messagebox.showerror("Errore", "File non trovato.")

    def delete_doc(self, doc_id):
        if messagebox.askyesno("Conferma", "Eliminare questo documento dal database?"):
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("DELETE FROM documents WHERE id=?", (doc_id,))
            conn.commit(); conn.close()
            self.search()

    def on_edit_document(self, doc_id):
        """Apre il form corretto (DDT o Fattura) con i dati salvati dal DB per modificarli."""
        try:
            conn = sqlite3.connect(DB_FILE)
            c = conn.cursor()
            c.execute("SELECT * FROM documents WHERE id=?", (doc_id,))
            row = c.fetchone()
            columns = [desc[0] for desc in c.description]
            conn.close()
        except Exception as e:
            messagebox.showerror("Errore DB", f"Errore durante la lettura del database:\n{e}")
            return
    
        if not row:
            messagebox.showerror("Errore", "Documento non trovato nel database.")
            return
    
        # Ricostruisce i dati come dizionario {colonna: valore}
        data = dict(zip(columns, row))
    
        # Seleziona il form corretto
        doc_type = data.get("doc_type", "").upper()
        if doc_type == "DDT":
            form = self.controller.frames[DdtForm]
        elif doc_type == "FATTURA":
            form = self.controller.frames[FatturaForm]
        else:
            messagebox.showerror("Errore", f"Tipo documento sconosciuto: {doc_type}")
            return
    
        # Precompila il form
        form.precompila2(data)
    
        # Imposta modalità modifica
        form.is_edit = True
        form.edit_id = doc_id
    
        messagebox.showinfo("Modifica", f"Modifica del documento {doc_type} n. {data.get('serial')}")
        self.controller.show_frame(type(form))

# ----------------- Opzioni -----------------
class OptionsScreen(tk.Frame):
    def __init__(self, parent, controller):
        super().__init__(parent, bg="#F9FAFB")
        self.controller = controller
        Header(self, "Opzioni", bg="#1E3A8A", fg="white").pack(fill="x")

        # --- Scrollable body usando ScrollableFrame ---
        scrollable = ScrollableFrame(self)
        scrollable.pack(fill="both", expand=True)
        body = scrollable.inner  # tutte le widget vanno qui dentro
        body.configure(bg="#F9FAFB")
        
        row = 0

        # Utility: label section separator
        def section(parent, text, row):
            lbl = tk.Label(parent, text=text.upper(),
                           font=("Helvetica", 11, "bold"),
                           bg="#E5E7EB", fg="#1F2937", anchor="w", padx=6, pady=4)
            lbl.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(10, 4))
            parent.grid_rowconfigure(row, minsize=30)

        # --- Percorso DB ---
        section(body, "Database", row); row += 1
        tk.Label(body, text="Percorso DB:", bg="#F9FAFB", fg="#111827").grid(row=row, column=0, sticky="e", padx=4, pady=4)
        self.db_var = tk.StringVar(value=controller.config_data["db_path"])
        tk.Entry(body, textvariable=self.db_var, width=70, state="readonly", bg="#FFFFFF", relief="solid", bd=1).grid(row=row, column=1, sticky="w")
        tk.Button(body, text="Cambia cartella…", command=self.change_db_folder,
                  bg="#2563EB", fg="white", activebackground="#1D4ED8", relief="flat", padx=8, pady=4).grid(row=row, column=2, padx=6)
        row += 1

        # --- Cartella output PDF ---
        tk.Label(body, text="Cartella PDF:", bg="#F9FAFB", fg="#111827").grid(row=row, column=0, sticky="e", padx=4, pady=4)
        self.out_var = tk.StringVar(value=controller.config_data["output_folder"])
        tk.Entry(body, textvariable=self.out_var, width=70, state="readonly", bg="#FFFFFF", relief="solid", bd=1).grid(row=row, column=1, sticky="w")
        tk.Button(body, text="Cambia cartella…", command=self.change_output_folder,
                  bg="#2563EB", fg="white", activebackground="#1D4ED8", relief="flat", padx=8, pady=4).grid(row=row, column=2, padx=6)
        row += 1

        # --- Gestione vettori ---
        section(body, "Gestione vettori", row); row += 1
        sep = tk.Frame(body, bg="#FFFFFF", relief="solid", bd=1)
        sep.grid(row=row, column=0, columnspan=3, sticky="ew", pady=6, padx=4)
        row += 1

        self.carrier_var = tk.StringVar()
        tk.Entry(sep, textvariable=self.carrier_var, width=40, bg="#FFFFFF", relief="solid", bd=1).grid(row=0, column=0, padx=6, pady=6, sticky="w")
        tk.Button(sep, text="Aggiungi", command=self.add_carrier,
                  bg="#2563EB", fg="white", relief="flat", padx=8, pady=3).grid(row=0, column=1, padx=6, pady=6)
        self.carrier_list = tk.Listbox(sep, height=5, width=60, bg="#F3F4F6", relief="flat", highlightthickness=0)
        self.carrier_list.grid(row=1, column=0, columnspan=2, padx=6, pady=4, sticky="ew")
        tk.Button(sep, text="Elimina selezionato", command=self.delete_carrier,
                  bg="#FEE2E2", fg="#991B1B", activebackground="#FCA5A5", activeforeground="white",
                  relief="flat", padx=8, pady=3).grid(row=2, column=0, columnspan=2, pady=(0,6))
        self.refresh_carriers()

        # --- Pulizia documenti ---
        section(body, "Pulizia documenti", row); row += 1
        tk.Button(body, text="Pulisci database", command=self.clear_old_docs,
                  bg="#B91C1C", fg="white", activebackground="#991B1B",
                  relief="flat", padx=10, pady=5).grid(row=row, column=0, columnspan=3, pady=6)
        row += 1

        # --- Gestione menu a tendina ---
        section(body, "Gestisci menu a tendina", row); row += 1
        lm_frame = tk.Frame(body, bg="#FFFFFF", relief="solid", bd=1)
        lm_frame.grid(row=row, column=0, columnspan=3, sticky="ew", padx=4, pady=6)
        row += 1

        tk.Label(lm_frame, text="Categoria:", bg="#FFFFFF", fg="#111827").grid(row=0, column=0, sticky="e", padx=4, pady=4)
        self.lm_category = tk.StringVar(value="causali")
        cats = [("Causali", "causali"), ("Imballaggi", "imballaggi"), ("IVA", "iva_rates"), ("Metodi pagamento", "metodi_pagamento")]
        self.cat_map = {name: key for name, key in cats}
        self.cat_combo = ttk.Combobox(lm_frame, values=[n for n, _ in cats], state="readonly", width=20)
        self.cat_combo.current(0)
        self.cat_combo.grid(row=0, column=1, sticky="w", padx=4, pady=4)

        self.lm_listbox = tk.Listbox(lm_frame, height=6, width=50, bg="#F9FAFB", relief="flat", highlightthickness=0)
        self.lm_listbox.grid(row=1, column=0, columnspan=2, pady=6)

        self.lm_entry = tk.Entry(lm_frame, width=30, bg="#FFFFFF", relief="solid", bd=1)
        self.lm_entry.grid(row=2, column=0, pady=4, padx=4, sticky="w")
        tk.Button(lm_frame, text="Aggiungi", command=self.lm_add,
                  bg="#2563EB", fg="white", relief="flat", padx=8, pady=3).grid(row=2, column=1, sticky="w", pady=4)
        tk.Button(lm_frame, text="Rimuovi selezionato", command=self.lm_remove,
                  bg="#FEE2E2", fg="#991B1B", activebackground="#FCA5A5", activeforeground="white", relief="flat", padx=8, pady=3).grid(row=3, column=0, sticky="w", pady=4, padx=4)
        tk.Button(lm_frame, text="Salva", command=self.lm_save,
                  bg="#16A34A", fg="white", relief="flat", padx=8, pady=3).grid(row=3, column=1, sticky="e", pady=4)
        self.update_lm_listbox()
        self.cat_combo.bind("<<ComboboxSelected>>", lambda e: self.update_lm_listbox())        

        # --- IBAN ---
        section(body, "Gestione IBAN", row); row += 1
        sep3 = tk.Frame(body, bg="#FFFFFF", relief="solid", bd=1)
        sep3.grid(row=row, column=0, columnspan=3, sticky="ew", pady=6, padx=4)
        row += 1

        self.iban_var = tk.StringVar(value=controller.config_data.get("iban", ""))
        tk.Entry(sep3, textvariable=self.iban_var, width=50, bg="#FFFFFF", relief="solid", bd=1).grid(row=0, column=0, padx=6, pady=6, sticky="w")
        tk.Button(sep3, text="Salva IBAN", command=self.save_iban,
                  bg="#2563EB", fg="white", relief="flat", padx=8, pady=3).grid(row=0, column=1, padx=6, pady=6, sticky="w")

        # --- Indietro ---
        tk.Frame(self, height=1, bg="#E5E7EB").pack(fill="x", pady=6)
        tk.Button(self, text="⬅️ Indietro", command=lambda: controller.show_frame(HomeScreen),
                  bg="#6B7280", fg="white", activebackground="#4B5563",
                  relief="flat", padx=14, pady=6, font=("Helvetica", 10, "bold")).pack(side="left", padx=10, pady=8)

    
    def update_labels(self):
        self.db_var.set(self.controller.config_data["db_path"])
        self.out_var.set(self.controller.config_data["output_folder"])

    def refresh(self):
        self.update_labels()
        self.refresh_carriers()

    def change_db_folder(self):
        folder = filedialog.askdirectory(title="Scegli cartella per il DB")
        if not folder:
            return
    
        db_file = os.path.normpath(os.path.join(folder, "documents.db"))
    
        # Aggiorna config in memoria
        self.controller.config_data["db_path"] = db_file
    
        # Salva sempre nel CONFIG_FILE dell’app (quello in APP_DIR)
        #from config import save_config, CONFIG_FILE
        save_config(self.controller.config_data)
    
        # Sincronizza i global e le label
        self.controller.sync_globals()
        self.update_labels()
    
        messagebox.showinfo("Aggiornato", f"Percorso DB impostato a:\n{db_file}")

    def clear_old_docs(self):
        if not messagebox.askyesno("Conferma", "Vuoi eliminare i documenti più vecchi di un anno?"):
            return
    
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
    
        # Calcola la data limite in formato ISO
        one_year_ago = date.today().replace(year=date.today().year - 1).strftime("%Y-%m-%d")
    
        # Elimina usando conversione da DD/MM/YYYY a YYYY-MM-DD
        c.execute("""
            DELETE FROM documents
            WHERE strftime('%Y-%m-%d',
                substr(doc_date, 7,4) || '-' || substr(doc_date,4,2) || '-' || substr(doc_date,1,2)
            ) < ?
        """, (one_year_ago,))
    
        deleted_count = c.rowcount
        conn.commit()
        conn.close()
    
        messagebox.showinfo(
            "Completato",
            f"Documenti più vecchi di un anno rimossi.\nTotale eliminati: {deleted_count}"
        )
    
    def change_output_folder(self):
        folder = filedialog.askdirectory(title="Scegli cartella per i PDF")
        if not folder:
            return
    
        folder = os.path.normpath(folder)
        self.controller.config_data["output_folder"] = folder
    
        #from config import save_config, CONFIG_FILE
        save_config(self.controller.config_data)
    
        self.controller.sync_globals()
        self.update_labels()
    
        messagebox.showinfo("Aggiornato", f"Cartella PDF impostata a:\n{folder}")

    # --- Carrier ---
    def refresh_carriers(self):
        self.carrier_list.delete(0, tk.END)
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("CREATE TABLE IF NOT EXISTS carriers (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE)")
        for row in c.execute("SELECT name FROM carriers ORDER BY name"):
            self.carrier_list.insert(tk.END, row[0])
        conn.close()

    def add_carrier(self):
        name = self.carrier_var.get().strip()
        if not name:
            messagebox.showerror("Errore", "Inserisci un nome per il vettore")
            return
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("CREATE TABLE IF NOT EXISTS carriers (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE)")
        try:
            c.execute("INSERT INTO carriers (name) VALUES (?)", (name,))
            conn.commit()
            messagebox.showinfo("Successo", f"Vettore '{name}' aggiunto.")
        except sqlite3.IntegrityError:
            messagebox.showwarning("Attenzione", f"Il vettore '{name}' esiste già.")
        conn.close()
        self.carrier_var.set("")
        self.refresh_carriers()

    def delete_carrier(self):
        selection = self.carrier_list.curselection()
        if not selection:
            messagebox.showwarning("Attenzione", "Seleziona un vettore da eliminare.")
            return
    
        carrier_name = self.carrier_list.get(selection[0])
    
        confirm = messagebox.askyesno("Conferma eliminazione", f"Vuoi davvero eliminare il vettore '{carrier_name}'?")
        if not confirm:
            return
    
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("CREATE TABLE IF NOT EXISTS carriers (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE)")
        c.execute("DELETE FROM carriers WHERE name = ?", (carrier_name,))
        conn.commit()
        conn.close()
    
        messagebox.showinfo("Eliminato", f"Vettore '{carrier_name}' rimosso con successo.")
        self.refresh_carriers()
    
    def update_lm_listbox(self):
        cat_name = self.cat_combo.get()
        # map readable name to key
        mapping = {"Causali":"causali", "Imballaggi":"imballaggi", "IVA":"iva_rates", "Metodi pagamento":"metodi_pagamento"}
        key = mapping.get(cat_name, "causali")
        vals = get_setting(key, [])
        self.lm_listbox.delete(0, "end")
        for v in vals:
            self.lm_listbox.insert("end", v)

    def lm_add(self):
        val = self.lm_entry.get().strip()
        if not val:
            return
        cat_name = self.cat_combo.get()
        mapping = {"Causali":"causali", "Imballaggi":"imballaggi", "IVA":"iva_rates", "Metodi pagamento":"metodi_pagamento"}
        key = mapping.get(cat_name, "causali")
        vals = get_setting(key, [])
        if val in vals:
            messagebox.showinfo("Info", "Voce già presente.")
            return
        vals.append(val)
        save_setting(key, vals)
        self.lm_entry.delete(0, "end")
        self.update_lm_listbox()

    def lm_remove(self):
        sel = self.lm_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        val = self.lm_listbox.get(idx)
        cat_name = self.cat_combo.get()
        mapping = {"Causali":"causali", "Imballaggi":"imballaggi", "IVA":"iva_rates", "Metodi pagamento":"metodi_pagamento"}
        key = mapping.get(cat_name, "causali")
        vals = get_setting(key, [])
        if val in vals:
            vals.remove(val)
            save_setting(key, vals)
            self.update_lm_listbox()

    def lm_save(self):
        # opzionale: mostra conferma e aggiorna forms aperte
        messagebox.showinfo("Salvato", "Voci salvate.")
        # Aggiorna altri frame (se esistono)
        for frame_cls in (DdtForm, FatturaForm):
            frame = self.controller.frames.get(frame_cls)
            if frame and hasattr(frame, "refresh_dropdowns"):
                try:
                    frame.refresh_dropdowns()
                except Exception:
                    pass

    def save_iban(self):
        new_iban = self.iban_var.get().strip()
        if not new_iban:
            messagebox.showerror("Errore", "Inserisci un codice IBAN valido.")
            return
        config_data["iban"] = new_iban
        save_config(config_data)
        global iban_negozio
        iban_negozio = new_iban
        messagebox.showinfo("Successo", f"IBAN aggiornato:\n{new_iban}")

    def clean_old_documents(self):
        #cutoff = (date.today().replace(year=date.today().year - 1)).isoformat()
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        c.execute("DELETE FROM documents WHERE 1=1")
        deleted = c.rowcount
        conn.commit()
        conn.close()
        messagebox.showinfo("Pulizia completata", f"Eliminati {deleted} documenti")

# ----------------- Helpers UI -----------------
def sep(parent, title, row):
    # Sottotitolo/separatore sezione
    lbl = tk.Label(parent, text=title, font=("Helvetica", 12, "bold"), fg="#111827")
    lbl.grid(row=row, column=0, columnspan=6, sticky="w", pady=(12,4))

def entry_labeled(parent, label_text, row, col, span=1, width=20):
    """Label + Entry in stile pulito e coerente."""
    label = tk.Label(
        parent,
        text=label_text,
        font=("Helvetica", 10),
        bg="#F9FAFB",   # Sfondo coerente con la form
        fg="#111827",   # Testo scuro per leggibilità
        anchor="w"
    )
    label.grid(row=row, column=col, sticky="w", padx=(4, 2), pady=3)

    entry = tk.Entry(
        parent,
        width=width,
        bg="#FFFFFF",     # Bianco pulito
        fg="#111827",     # Testo scuro
        relief="solid",
        bd=1,
        highlightthickness=0,
        insertbackground="#111827"
    )
    entry.grid(row=row, column=col + 1, columnspan=span, sticky="we", padx=(0, 4), pady=3)
    return entry

# ----------------- Main -----------------
if __name__ == "__main__":
    app = App()
    app.mainloop()
