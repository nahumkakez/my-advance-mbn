from flask import Flask, render_template, request, redirect, url_for, flash, session, make_response
import sqlite3
from db_compat import get_db
import psycopg2
import psycopg2.extras



from werkzeug.security import generate_password_hash, check_password_hash
import random
import string
import csv
import os
from io import StringIO, BytesIO
from datetime import datetime
from dotenv import load_dotenv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

app = Flask(__name__)

app.secret_key = os.getenv("SECRET_KEY", "fallback_secret_key_change_me")
from flask_limiter import Limiter
from flask_limiter.util import get_remote_address

limiter = Limiter(
    get_remote_address,
    app=app,
    default_limits=["1000 per day", "200 per hour"],
    storage_uri="memory://",
)
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"

@app.after_request
def set_security_headers(response):
    response.headers["X-Frame-Options"] = "SAMEORIGIN"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    response.headers["Permissions-Policy"] = "geolocation=(), microphone=()"
    return response


ADMIN_USERNAME = "admin"
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD") 
DB_NAME = "my_advance_mbn.db"

def normaliser_nom(nom):
    if not nom: return ""
    mots = nom.lower().strip().split()
    mots.sort()
    return " ".join(mots)

def init_db():
    conn = get_db()
    c = conn.cursor()
    is_pg = bool(os.getenv("DATABASE_URL"))
    
    if is_pg:
        pk = "SERIAL PRIMARY KEY"
        num = "DOUBLE PRECISION"
    else:
        pk = "INTEGER PRIMARY KEY AUTOINCREMENT"
        num = "REAL"
    
    c.execute(f"""CREATE TABLE IF NOT EXISTS demandes (
        id {pk},
        code_suivi TEXT UNIQUE NOT NULL,
        date TEXT NOT NULL,
        nom_complet TEXT NOT NULL,
        emplacement TEXT NOT NULL,
        zone_travail TEXT NOT NULL,
        societe TEXT NOT NULL,
        montant {num} NOT NULL,
        devise TEXT NOT NULL DEFAULT 'USD',
        statut TEXT DEFAULT 'En cours de traitement',
        montant_accorde {num},
        message_admin TEXT,
        date_soumission TEXT NOT NULL,
        vu_par_utilisateur INTEGER DEFAULT 0,
        est_sourdine INTEGER DEFAULT 0
    )""")
    c.execute(f"""CREATE TABLE IF NOT EXISTS societes (
        id {pk},
        nom TEXT UNIQUE NOT NULL
    )""")
    c.execute(f"""CREATE TABLE IF NOT EXISTS emplacements (
        id {pk},
        nom TEXT UNIQUE NOT NULL
    )""")
    c.execute(f"""CREATE TABLE IF NOT EXISTS zones (
        id {pk},
        nom TEXT NOT NULL,
        societe_id INTEGER NOT NULL
    )""")
    c.execute(f"""CREATE TABLE IF NOT EXISTS clients (
        id {pk},
        telephone TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        nom TEXT
    )""")
    # ---- Donnees initiales (uniquement si tables vides) ----
    c.execute("SELECT COUNT(*) FROM societes")
    if list(c.fetchone().values())[0] == 0:
        c.execute("INSERT INTO societes (nom) VALUES ('ELS SARL')")
        c.execute("INSERT INTO societes (nom) VALUES ('MBN Group')")

    c.execute("SELECT COUNT(*) FROM emplacements")
    if list(c.fetchone().values())[0] == 0:
        for ville in ['Lubumbashi', 'Kolwezi', 'Likasi', 'Fungurume', 'Kasumbalesa']:
            c.execute("INSERT INTO emplacements (nom) VALUES (?)", (ville,))

    c.execute("SELECT COUNT(*) FROM zones")
    if list(c.fetchone().values())[0] == 0:
        # Recuperer les ids des societes
        c.execute("SELECT id, nom FROM societes")
        rows = c.fetchall()
        map_soc = {}
        for r in rows:
            d = dict(r)
            map_soc[d['nom']] = d['id']
        if 'ELS SARL' in map_soc:
            c.execute("INSERT INTO zones (nom, societe_id) VALUES (?, ?)", ('Shop 1', map_soc['ELS SARL']))
            c.execute("INSERT INTO zones (nom, societe_id) VALUES (?, ?)", ('Shop 2', map_soc['ELS SARL']))
        if 'MBN Group' in map_soc:
            c.execute("INSERT INTO zones (nom, societe_id) VALUES (?, ?)", ('Entrepot MBN', map_soc['MBN Group']))
    conn.commit()
    conn.close()
def generer_code():
    return "MBN-" + ''.join(random.choices(string.ascii_uppercase + string.digits, k=5))

@app.route("/", methods=["GET", "POST"])
def index():
    if not session.get('client_logged_in'):
        return redirect(url_for('auth'))
    conn = get_db()
    societes = conn.execute("SELECT * FROM societes ORDER BY nom").fetchall()
    emplacements = conn.execute("SELECT * FROM emplacements ORDER BY nom").fetchall()
    zones = conn.execute("SELECT zones.id, zones.nom, societes.nom as societe_nom FROM zones JOIN societes ON zones.societe_id = societes.id ORDER BY societes.nom, zones.nom").fetchall()

    if request.method == "POST":
        nom_complet = request.form.get("nom_complet")
        emplacement = request.form.get("emplacement")
        zone_travail = request.form.get("zone_travail")
        societe = request.form.get("societe")
        montant = float(request.form.get("montant", 0))
        devise = request.form.get("devise")
        date_demande = request.form.get("date")
        
        nom_normalise = normaliser_nom(nom_complet)
        date_soumission_dt = datetime.now()
        jour_actuel = date_soumission_dt.day
        mois_actuel = date_soumission_dt.strftime("%Y-%m")

        demandes_mois = conn.execute("SELECT nom_complet, montant, emplacement, societe, zone_travail FROM demandes WHERE date_soumission LIKE ?", (f"{mois_actuel}%",)).fetchall()
        for d in demandes_mois:
            if (normaliser_nom(d['nom_complet']) == nom_normalise and d['montant'] == montant and d['emplacement'] == emplacement and d['zone_travail'] == zone_travail and d['societe'] == societe):
                flash("Doublon détecté.", "error")
                conn.close()
                return redirect(url_for("index"))

        est_sourdine = 0
        if jour_actuel > 14:
            flash("Délai expiré.", "error")
            conn.close()
            return redirect(url_for("index"))
        elif jour_actuel < 10:
            est_sourdine = 1

        code = generer_code()
        conn.execute("INSERT INTO demandes (code_suivi, date, nom_complet, emplacement, zone_travail, societe, montant, devise, date_soumission, est_sourdine) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", (code, date_demande, nom_complet, emplacement, zone_travail, societe, montant, devise, date_soumission_dt.strftime("%Y-%m-%d %H:%M:%S"), est_sourdine))
        conn.commit()
        conn.close()

        if est_sourdine == 1:
            flash(f"Enregistrée ! Code : {code}.", "success")
        else:
            flash(f"Soumise ! Code : {code}.", "success")
        return redirect(url_for("index"))

    conn.close()
    return render_template("index.html", societes=societes, emplacements=emplacements, zones=zones)

@app.route("/suivi", methods=["GET", "POST"])
def suivi():
    demande = None
    if request.method == "POST":
        code = request.form.get("code_suivi", "").strip().upper()
        conn = get_db()
        demande = conn.execute("SELECT * FROM demandes WHERE code_suivi = ?", (code,)).fetchone()
        if demande:
            if demande['est_sourdine'] == 1 and datetime.now().day >= 10:
                conn.execute("UPDATE demandes SET est_sourdine = 0 WHERE id = ?", (demande['id'],))
                conn.commit()
                demande = conn.execute("SELECT * FROM demandes WHERE code_suivi = ?", (code,)).fetchone()
            if demande['statut'] != 'En cours de traitement':
                conn.execute("UPDATE demandes SET vu_par_utilisateur = 1 WHERE id = ?", (demande['id'],))
                conn.commit()
                demande = conn.execute("SELECT * FROM demandes WHERE code_suivi = ?", (code,)).fetchone()
        else:
            flash("Code introuvable.", "error")
        conn.close()
    return render_template("suivi.html", demande=demande)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("index"))

@app.route("/admin/ajouter_societe", methods=["POST"])
def ajouter_societe():
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    nom = request.form.get("nom_societe", "").strip()
    if nom:
        try:
            conn = get_db(); conn.execute("INSERT INTO societes (nom) VALUES (?)", (nom,)); conn.commit(); conn.close()
            flash(f"Société '{nom}' ajoutée.", "success")
        except sqlite3.IntegrityError: flash("Cette société existe déjà.", "error")
    return redirect(url_for("admin_demandes"))

@app.route("/admin/ajouter_emplacement", methods=["POST"])
def ajouter_emplacement():
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    nom = request.form.get("nom_emplacement", "").strip()
    if nom:
        try:
            conn = get_db(); conn.execute("INSERT INTO emplacements (nom) VALUES (?)", (nom,)); conn.commit(); conn.close()
            flash(f"Affectation '{nom}' ajoutée.", "success")
        except sqlite3.IntegrityError: flash("Cette affectation existe déjà.", "error")
    return redirect(url_for("admin_demandes"))

@app.route("/admin/ajouter_zone", methods=["POST"])
def ajouter_zone():
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    nom = request.form.get("nom_zone", "").strip()
    societe_id = request.form.get("societe_id")
    if nom and societe_id:
        conn = get_db(); conn.execute("INSERT INTO zones (nom, societe_id) VALUES (?, ?)", (nom, societe_id)); conn.commit(); conn.close()
        flash(f"Zone '{nom}' ajoutée.", "success")
    return redirect(url_for("admin_demandes"))

@app.route("/admin/supprimer_societe/<int:id>")
def supprimer_societe(id):
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    conn = get_db()
    societe = conn.execute("SELECT nom FROM societes WHERE id=?", (id,)).fetchone()
    if societe:
        if conn.execute("SELECT COUNT(*) FROM demandes WHERE societe=?", (societe['nom'],)).fetchone()[0] > 0:
            flash("Impossible de supprimer : des demandes existent.", "error")
        else:
            conn.execute("DELETE FROM zones WHERE societe_id=?", (id,))
            conn.execute("DELETE FROM societes WHERE id=?", (id,))
            conn.commit()
            flash("Société supprimée.", "success")
    conn.close()
    return redirect(url_for("admin_demandes"))

@app.route("/admin/supprimer_zone/<int:id>")
def supprimer_zone(id):
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    conn = get_db()
    zone = conn.execute("SELECT nom FROM zones WHERE id=?", (id,)).fetchone()
    if zone:
        if conn.execute("SELECT COUNT(*) FROM demandes WHERE zone_travail=?", (zone['nom'],)).fetchone()[0] > 0:
            flash("Impossible de supprimer : des demandes existent.", "error")
        else:
            conn.execute("DELETE FROM zones WHERE id=?", (id,))
            conn.commit()
            flash("Zone supprimée.", "success")
    conn.close()
    return redirect(url_for("admin_demandes"))

@app.route("/admin/traiter/<int:id>", methods=["POST"])
def traiter_demande(id):
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    statut = request.form.get("statut")
    montant_input = request.form.get("montant_accorde", "").strip()
    
    conn = get_db()
    demande = conn.execute("SELECT montant, devise, vu_par_utilisateur FROM demandes WHERE id=?", (id,)).fetchone()
    if demande['vu_par_utilisateur'] == 1:
        flash("Action impossible : déjà consulté.", "error")
        conn.close()
        return redirect(url_for("admin_demandes"))

    if statut == "Validée":
        montant_accorde = demande['montant'] if montant_input == "" else float(montant_input)
        message = f"Votre demande a été validée pour {montant_accorde:,.2f} {demande['devise']}."
        conn.execute("UPDATE demandes SET statut='Validée', montant_accorde=?, message_admin=? WHERE id=?", (montant_accorde, message, id))
        flash("Demande validée.", "success")
    else:
        conn.execute("UPDATE demandes SET statut='Rejetée', message_admin=? WHERE id=?", ("Votre demande a été rejetée.", id))
        flash("Demande rejetée.", "error")
    conn.commit()
    conn.close()
    return redirect(url_for("admin_demandes"))


@app.route("/admin")
def admin():
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    mois_filtre = request.args.get('mois') or datetime.now().strftime("%Y-%m")
    conn = get_db()
    demandes = conn.execute("SELECT * FROM demandes WHERE est_sourdine = 0 AND date_soumission LIKE ?", (f"{mois_filtre}%",)).fetchall()
    societes = conn.execute("SELECT * FROM societes ORDER BY nom").fetchall()
    totaux_accordes = {}
    for s in societes:
        usd = conn.execute("SELECT SUM(montant_accorde) FROM demandes WHERE societe=? AND statut='Validée' AND devise='USD' AND date_soumission LIKE ?", (s['nom'], f"{mois_filtre}%")).fetchone()[0] or 0
        cdf = conn.execute("SELECT SUM(montant_accorde) FROM demandes WHERE societe=? AND statut='Validée' AND devise='CDF' AND date_soumission LIKE ?", (s['nom'], f"{mois_filtre}%")).fetchone()[0] or 0
        totaux_accordes[s['nom']] = {'USD': usd, 'CDF': cdf}
    stats = {
        'total': len(demandes),
        'validees': len([d for d in demandes if d['statut']=='Validée']),
        'rejetees': len([d for d in demandes if d['statut']=='Rejetée']),
        'en_cours': len([d for d in demandes if d['statut']=='En cours de traitement'])
    }
    conn.close()
    return render_template("admin_dashboard.html", stats=stats, totaux_accordes=totaux_accordes, mois_filtre=mois_filtre)

@app.route("/admin/demandes")
def admin_demandes():
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    mois_filtre = request.args.get('mois') or datetime.now().strftime("%Y-%m")
    conn = get_db()
    demandes = conn.execute("SELECT * FROM demandes WHERE est_sourdine=0 AND date_soumission LIKE ? ORDER BY societe ASC, nom_complet ASC", (f"{mois_filtre}%",)).fetchall()
    mois_dispos = conn.execute("SELECT DISTINCT substr(date_soumission,1,7) as mois FROM demandes ORDER BY mois DESC").fetchall()
    conn.close()
    return render_template("admin_demandes.html", demandes=demandes, mois_filtre=mois_filtre, mois_dispos=mois_dispos)

@app.route("/admin/parametres")
def admin_parametres():
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    conn = get_db()
    societes = conn.execute("SELECT * FROM societes ORDER BY nom").fetchall()
    emplacements = conn.execute("SELECT * FROM emplacements ORDER BY nom").fetchall()
    zones = conn.execute("SELECT zones.id, zones.nom, societes.nom as societe_nom FROM zones JOIN societes ON zones.societe_id=societes.id ORDER BY societes.nom, zones.nom").fetchall()
    conn.close()
    return render_template("admin_parametres.html", societes=societes, emplacements=emplacements, zones=zones, mois_filtre=datetime.now().strftime("%Y-%m"))

@app.route("/admin/export_excel/<int:societe_id>")
def export_excel(societe_id):
    if not session.get("admin_logged_in"): return redirect(url_for("auth"))
    
    mois_filtre = request.args.get('mois')
    if not mois_filtre:
        mois_filtre = datetime.now().strftime("%Y-%m")
    
    conn = get_db()
    societe = conn.execute("SELECT nom FROM societes WHERE id=?", (societe_id,)).fetchone()
    if not societe:
        flash("Société introuvable.", "error")
        return redirect(url_for("admin_demandes"))
    nom_societe = societe['nom']
    
    demandes = conn.execute("SELECT * FROM demandes WHERE est_sourdine = 0 AND societe = ? AND date_soumission LIKE ? ORDER BY nom_complet ASC", (nom_societe, f"{mois_filtre}%")).fetchall()
    
    total_general_usd = sum(d['montant_accorde'] for d in demandes if d['statut'] == 'Validée' and d['montant_accorde'] and d['devise'] == 'USD')
    total_general_cdf = sum(d['montant_accorde'] for d in demandes if d['statut'] == 'Validée' and d['montant_accorde'] and d['devise'] == 'CDF')
    conn.close()
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Demandes {nom_societe}"
    
    bg_violet = PatternFill(start_color="663399", end_color="663399", fill_type="solid")
    bg_light_blue = PatternFill(start_color="00B0F0", end_color="00B0F0", fill_type="solid")
    bg_cornflower = PatternFill(start_color="6495ED", end_color="6495ED", fill_type="solid")
    
    font_titre = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
    font_entete = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_normal = Font(name="Calibri", size=11, color="000000")
    font_total_titre = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
    font_total_montant = Font(name="Calibri", size=14, bold=True, color="FF0000")
    
    center_align = Alignment(horizontal="center", vertical="center")
    right_align = Alignment(horizontal="right", vertical="center")
    border_thin = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    date_obj = datetime.strptime(mois_filtre, "%Y-%m")
    mois_annee = date_obj.strftime("%B %Y").upper()
    titre = f"LISTE DE DEMANDE DE QUINZAINE MBN/{nom_societe} {mois_annee}"
    
    ws.merge_cells('A1:K1')
    cell = ws['A1']
    cell.value = titre
    cell.font = font_titre
    cell.fill = bg_violet
    cell.alignment = center_align
    for col in range(1, 12): ws.cell(row=1, column=col).border = border_thin
    ws.row_dimensions[1].height = 40

    ws.merge_cells('A2:K2')
    for col in range(1, 12): ws.cell(row=2, column=col).border = border_thin
    ws.row_dimensions[2].height = 15

    entetes = ['Code Suivi', 'Date', 'Nom', 'Affectation', 'Zone', 'Société', 'Montant Demandé', 'Devise', 'Statut', 'Montant Accordé', 'Vu par utilisateur']
    for col_num, header in enumerate(entetes, 1):
        cell = ws.cell(row=3, column=col_num)
        cell.value = header
        cell.font = font_entete
        cell.fill = bg_light_blue
        cell.alignment = center_align
        cell.border = border_thin

    current_row = 4
    for d in demandes:
        vu = "Oui" if d['vu_par_utilisateur'] == 1 else "Non"
        ligne = [d['code_suivi'], d['date'], d['nom_complet'], d['emplacement'], d['zone_travail'], d['societe'], d['montant'], d['devise'], d['statut'], d['montant_accorde'], vu]
        for col_num, val in enumerate(ligne, 1):
            cell = ws.cell(row=current_row, column=col_num)
            cell.value = val
            cell.font = font_normal
            cell.border = border_thin
            if col_num in [2, 8, 9, 11]: cell.alignment = center_align
            elif col_num in [7, 10]: cell.alignment = right_align
        current_row += 1

    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=11)
    for col in range(1, 12): ws.cell(row=current_row, column=col).border = border_thin
    ws.row_dimensions[current_row].height = 15
    current_row += 1

    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=6)
    for col in range(1, 7):
        cell = ws.cell(row=current_row, column=col)
        cell.fill = bg_violet
        cell.border = border_thin
    cell_titre_total = ws.cell(row=current_row, column=1)
    cell_titre_total.value = "TOTAL GENERAL"
    cell_titre_total.font = font_total_titre
    cell_titre_total.alignment = center_align
    
    cell_usd = ws.cell(row=current_row, column=7)
    cell_usd.value = f"{total_general_usd:,.2f} $"
    cell_usd.font = font_total_montant
    cell_usd.alignment = right_align
    cell_usd.border = border_thin
    
    ws.merge_cells(start_row=current_row, start_column=8, end_row=current_row, end_column=9)
    for col in [8, 9]: ws.cell(row=current_row, column=col).border = border_thin
    cell_cdf = ws.cell(row=current_row, column=8)
    cell_cdf.value = f"{total_general_cdf:,.2f} FC"
    cell_cdf.font = font_total_montant
    cell_cdf.alignment = center_align

    ws.merge_cells(start_row=current_row, start_column=10, end_row=current_row, end_column=11)
    for col in [10, 11]:
        cell = ws.cell(row=current_row, column=col)
        cell.fill = bg_cornflower
        cell.border = border_thin

    for col in ws.columns:
        max_length = 0
        column_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.row in [1, 2] or cell.row >= current_row: continue
            try:
                if len(str(cell.value)) > max_length: max_length = len(str(cell.value))
            except: pass
        ws.column_dimensions[column_letter].width = max_length + 4

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    
    response = make_response(output.read())
    filename = f"demandes_{nom_societe}_{mois_filtre}.xlsx"
    response.headers["Content-Disposition"] = f"attachment; filename={filename}"
    response.headers["Content-type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    
    return response



@app.route("/register_client", methods=["GET", "POST"])
def register_client():
    if request.method == "POST":
        telephone = request.form.get("telephone")
        password = request.form.get("password")
        nom = request.form.get("nom")
        conn = get_db()
        try:
            conn.execute("INSERT INTO clients (telephone, password, nom) VALUES (?, ?, ?)", (telephone, generate_password_hash(password), nom))
            conn.commit()
            conn.close()
            flash("Inscription reussie ! Connectez-vous maintenant.", "success")
            return redirect(url_for("auth"))
        except sqlite3.IntegrityError:
            conn.close()
            flash("Ce numero est deja inscrit.", "error")
    return render_template("register_client.html")

@app.route("/logout_client")
def logout_client():
    session.pop("client_logged_in", None)
    session.pop("client_telephone", None)
    return redirect(url_for("auth"))

@app.route("/auth", methods=["GET", "POST"])
@limiter.limit("20 per minute", methods=["POST"])
def auth():
    if request.method == "POST":
        identifiant = request.form.get("identifiant")
        password = request.form.get("password")

        # 1) Verification admin
        if identifiant == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["admin_logged_in"] = True
            return redirect(url_for("admin_demandes"))

        # 2) Verification client (par telephone ou nom)
        conn = get_db()
        client = conn.execute("SELECT * FROM clients WHERE telephone = ? OR nom = ?", (identifiant, identifiant)).fetchone()
        if client and not check_password_hash(client["password"], password):
            client = None
        conn.close()
        if client:
            session["client_logged_in"] = True
            session["client_telephone"] = client["telephone"]
            session["client_nom"] = client["nom"]
            return redirect(url_for("index"))

        flash("Identifiants incorrects.", "error")
    return render_template("auth.html")
init_db()


@app.route("/sw.js")
def service_worker():
    return app.send_static_file("sw.js")
if __name__ == "__main__":
    app.run(host='0.0.0.0', port=int(os.getenv('PORT', 5000)))































