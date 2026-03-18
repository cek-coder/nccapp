from flask import Flask, render_template, request, send_file, redirect, session
import pdfkit
from datetime import datetime
import os
import sqlite3
from openpyxl import Workbook, load_workbook
import shutil
from dotenv import load_dotenv

# ===== CARICA .ENV =====
load_dotenv()

# DEBUG (puoi cancellarlo dopo)
print("USER:", os.environ.get("APP_USER"))
print("PASS:", os.environ.get("APP_PASS"))

app = Flask(__name__)
app.secret_key = "supersegreto123"

# ===== LOGIN =====
USERNAME = os.environ.get("APP_USER", "admin")
PASSWORD = os.environ.get("APP_PASS", "1234")

# ===== WKHTMLTOPDF =====
WKHTMLTOPDF_PATH = shutil.which("wkhtmltopdf")

if not WKHTMLTOPDF_PATH:
    WKHTMLTOPDF_PATH = r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe"

config = pdfkit.configuration(wkhtmltopdf=WKHTMLTOPDF_PATH)

# ===== CARTELLE =====
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
CARTELLA = os.path.join(BASE_DIR, "prenotazioni")
os.makedirs(CARTELLA, exist_ok=True)

DB_PATH = os.path.join(BASE_DIR, "database.db")

# ===== DATABASE =====
def init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    c.execute("""
    CREATE TABLE IF NOT EXISTS prenotazioni (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        cliente TEXT,
        nome TEXT,
        partenza TEXT,
        destinazione TEXT,
        pickup TEXT,
        volo TEXT,
        passeggeri TEXT,
        prezzo TEXT,
        data TEXT,
        note TEXT,
        pagamento TEXT
    )
    """)

    conn.commit()
    conn.close()

init_db()

def salva_prenotazione(dati):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    c.execute("""
    INSERT INTO prenotazioni 
    (cliente, nome, partenza, destinazione, pickup, volo, passeggeri, prezzo, data, note, pagamento)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, dati)

    conn.commit()
    prenotazione_id = c.lastrowid
    conn.close()

    return prenotazione_id

# ===== EXCEL =====
def aggiorna_excel(dati):
    file_excel = os.path.join(BASE_DIR, "archivio_prenotazioni.xlsx")

    if not os.path.exists(file_excel):
        wb = Workbook()
        ws = wb.active
        ws.title = "Prenotazioni"

        headers = [
            "Cliente",
            "Nome",
            "Partenza",
            "Destinazione",
            "Data",
            "Orario",
            "Volo",
            "Passeggeri",
            "Imponibile",
            "IVA",
            "Totale",
            "Pagamento",
            "Note"
        ]
        ws.append(headers)
        wb.save(file_excel)

    wb = load_workbook(file_excel)
    ws = wb.active
    ws.append(dati)
    wb.save(file_excel)

# ===== LOGIN ROUTE =====
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user = request.form.get("username")
        pw = request.form.get("password")

        if user == USERNAME and pw == PASSWORD:
            session["logged_in"] = True
            return redirect("/")
    
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect("/login")

# ===== HOME =====
@app.route("/", methods=["GET", "POST"])
def index():

    if not session.get("logged_in"):
        return redirect("/login")

    if request.method == "POST":

        cliente = request.form.get("cliente")
        nome = request.form.get("nome")
        partenza = request.form.get("partenza")
        destinazione = request.form.get("destinazione")
        pickup = request.form.get("pickup")
        volo = request.form.get("volo")
        passeggeri = request.form.get("passeggeri")
        prezzo = request.form.get("prezzo")
        note = request.form.get("note")
        pagamento = request.form.get("pagamento")

        data_input = request.form.get("data_prenotazione")
        data_prenotazione = datetime.strptime(data_input, "%Y-%m-%d").strftime("%d/%m/%Y")
        data = datetime.now().strftime("%d/%m/%Y")

        try:
            imponibile = float(prezzo)
        except:
            imponibile = 0.0

        iva = imponibile * 0.10
        totale = imponibile + iva

        prenotazione_id = salva_prenotazione((
            cliente, nome, partenza, destinazione, pickup,
            volo, passeggeri, prezzo, data_prenotazione,
            note, pagamento
        ))

        aggiorna_excel((
            cliente, nome, partenza, destinazione,
            data_prenotazione, pickup, volo, passeggeri,
            f"{imponibile:.2f}", f"{iva:.2f}", f"{totale:.2f}",
            pagamento, note
        ))

        numero = f"{datetime.now().year}-{str(prenotazione_id).zfill(4)}"
        nome_file = f"{numero}.pdf"
        percorso_file = os.path.join(CARTELLA, nome_file)

        logo_path = "file:///" + os.path.join(BASE_DIR, "static/logo.png")

        html = render_template(
            "pdf.html",
            cliente=cliente,
            nome=nome,
            partenza=partenza,
            destinazione=destinazione,
            pickup=pickup,
            volo=volo,
            passeggeri=passeggeri,
            prezzo=prezzo,
            data=data,
            numero=numero,
            data_prenotazione=data_prenotazione,
            note=note,
            pagamento=pagamento,
            logo=logo_path,
            imponibile=f"{imponibile:.2f}",
            iva=f"{iva:.2f}",
            totale=f"{totale:.2f}"
        )

        options = {
            "enable-local-file-access": "",
            "encoding": "UTF-8"
        }

        pdfkit.from_string(html, percorso_file, configuration=config, options=options)

        return send_file(percorso_file, as_attachment=True)

    return render_template("index.html")

# ===== START =====
if __name__ == "__main__":
    app.run(debug=True)