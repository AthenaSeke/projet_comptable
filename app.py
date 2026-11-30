# app.py : site Flask (comptes utilisateurs, envoi des balances, lancement des analyses, téléchargement des résultats)
from flask import Flask, render_template, request, redirect, session, url_for, send_file, jsonify, flash
from flask_mail import Mail, Message
import mysql.connector
import bcrypt
import secrets
import datetime
import smtplib
from email.mime.text import MIMEText
import os
import json
import subprocess
from jinja2 import Environment, FileSystemLoader
from werkzeug.utils import secure_filename
import threading
import queue

# Identifiants MySQL, clé secrète et mot de passe mail : lus dans l'environnement ou dans le fichier .env (hors du code, jamais publié)
try:
    from dotenv import load_dotenv
    load_dotenv("/home/AthenaBidias/.env")
except ImportError:
    pass


app = Flask(__name__)
app.secret_key = os.environ["SECRET_KEY"]


app.config.update(
    MAIL_SERVER="smtp.gmail.com",
    MAIL_PORT=587,
    MAIL_USE_TLS=True,
    MAIL_USERNAME=os.environ["MAIL_USERNAME"],
    MAIL_PASSWORD=os.environ["MAIL_PASSWORD"],
)

# === CONFIG ===
BASE_DIR = "/home/AthenaBidias"
UPLOAD_DIR = os.path.join(BASE_DIR, "balances")
PYTHON_SCRIPT = os.path.join(BASE_DIR, "syscohada.py")
JSON_PATH = os.path.join(BASE_DIR, "result.json")
os.makedirs(UPLOAD_DIR, exist_ok=True)


# --- Connexion MySQL (identifiants lus dans le .env, voir plus haut) ---
def get_db():
    return mysql.connector.connect(
        host=os.environ["DB_HOST"],
        user=os.environ["DB_USER"],
        password=os.environ["DB_PASSWORD"],
        database=os.environ["DB_NAME"],
        charset="utf8mb4",
        autocommit=True
    )

# ===================== UTILISATEURS =====================
@app.route("/")
def index():
    if "user" in session:
        return render_template("home.html", user=session["user"])
    return redirect(url_for("login"))

@app.route("/home")
def home():
    if "user" in session:
        return render_template("home.html", user=session["user"])
    return redirect(url_for("login"))

@app.route("/register", methods=["GET","POST"])
def register():
    if request.method == "POST":
        nom = request.form["nom"]
        prenom = request.form["prenom"]
        email = request.form["email"]
        password = request.form["password"].encode("utf-8")
        hashed = bcrypt.hashpw(password, bcrypt.gensalt()).decode("utf-8")
        conn = get_db()
        cursor = conn.cursor()
        try:
            cursor.execute(
                "INSERT INTO utilisateurs (nom, prenom, email, mot_de_passe) VALUES (%s,%s,%s,%s)",
                (nom, prenom, email, hashed)
            )
            conn.commit()
            return redirect(url_for("login"))
        except mysql.connector.IntegrityError:
            return redirect(url_for("register", error="email"))
        finally:
            conn.close()
    return render_template("register.html")

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        email = request.form["email"]
        password = request.form["password"].encode("utf-8")
        conn = get_db()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT * FROM utilisateurs WHERE email=%s", (email,))
        user = cursor.fetchone()
        conn.close()
        if user and bcrypt.checkpw(password, user["mot_de_passe"].encode("utf-8")):
            session["user"] = user["email"]
            return render_template("home.html", user=user["email"])
        return redirect(url_for("login", error="email"))

    return render_template("login.html")


mail = Mail(app)


@app.route("/contact")
def contact():
    return render_template("contact.html")

@app.route("/message", methods=["POST"])
def message():
    # Récupération des données du formulaire
    nom = request.form.get("nom")
    prenom = request.form.get("prenom")
    mail_user = request.form.get("mail")
    objet = request.form.get("objet")
    message_texte = request.form.get("message")
    commentaires = request.form.get("commentaires")

    # --- 1️⃣ Enregistrer dans la base de données ---
    try:
        conn = get_db()
        cursor = conn.cursor()
        sql = """INSERT INTO messages (nom, prenom, mail, objet, message, commentaires)
                 VALUES (%s, %s, %s, %s, %s, %s)"""
        cursor.execute(sql, (nom, prenom, mail_user, objet, message_texte, commentaires))
        conn.commit()
        cursor.close()
        conn.close()
    except Exception as e:
        print("Erreur lors de l’enregistrement :", e)
        flash("Erreur lors de l’enregistrement du message.", "danger")
        return redirect(url_for("contact"))

    # --- 2️⃣ Envoyer un e-mail ---
    try:
        msg = Message(
            subject=f" Nouveau message de {nom} {prenom}",
            recipients=["ton_adresse@gmail.com"],  # adresse de réception
            body=f"""
            Nom : {nom}
            Prénom : {prenom}
            Email : {mail_user}
            Objet : {objet}
            Message :
            {message_texte}

            Commentaires :
            {commentaires}
            """
        )
        mail.send(msg)
        flash("Votre message a été envoyé et enregistré avec succès !", "success")
    except Exception as e:
        print("Erreur d’envoi d’e-mail :", e)
        flash("Message enregistré, mais l’e-mail n’a pas pu être envoyé.", "warning")

    # Redirige vers la page contact
    return redirect(url_for("contact"))


@app.route("/forgot", methods=["GET", "POST"])
def forgot():
    if request.method == "POST":
        email = request.form["email"]

        conn = get_db()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT * FROM utilisateurs WHERE email=%s", (email,))
        user = cursor.fetchone()
        if not user:
            conn.close()
            return "Email non trouvé"

        token = secrets.token_urlsafe(16)
        expiration = datetime.datetime.now() + datetime.timedelta(hours=1)
        cursor.execute("""
            UPDATE utilisateurs
            SET reset_token=%s, reset_token_expiration=%s
            WHERE email=%s
        """, (token, expiration, email))
        conn.commit()
        conn.close()

        reset_link = url_for("reset_password", token=token, _external=True)
        msg = Message(
            subject="Réinitialisation de votre mot de passe",
            sender=app.config["MAIL_USERNAME"],
            recipients=[email],
            body=f"Cliquez ici pour réinitialiser votre mot de passe : {reset_link}"
        )
        mail.send(msg)

        return "Un email de réinitialisation a été envoyé."
    return render_template("forgot.html")


@app.route("/reset_password/<token>", methods=["GET","POST"])
def reset_password(token):
    conn = get_db()
    cursor = conn.cursor(dictionary=True)
    cursor.execute(
        "SELECT * FROM utilisateurs WHERE reset_token=%s AND reset_token_expiration > NOW()",
        (token,)
    )
    user = cursor.fetchone()
    if not user:
        conn.close()
        return "Token invalide ou expiré."
    if request.method == "POST":
        new_password = request.form["password"].encode("utf-8")
        hashed = bcrypt.hashpw(new_password, bcrypt.gensalt()).decode("utf-8")
        cursor.execute(
            "UPDATE utilisateurs SET mot_de_passe=%s, reset_token=NULL, reset_token_expiration=NULL WHERE email=%s",
            (hashed, user["email"])
        )
        conn.commit()
        conn.close()
        return redirect(url_for("login"))
    conn.close()
    return render_template("reset_password.html", token=token)

@app.route("/logout")
def logout():
    session.pop("user", None)
    return redirect(url_for("login"))

# ===================== UPLOAD ET ANALYSE =====================
def enregistrer_fichier(file, filename):
    if file:
        filepath = os.path.join(UPLOAD_DIR, filename)
        file.save(filepath)
        return True
    return False

@app.route("/upload_excel", methods=["POST"])
def upload_excel():
    client_id = request.args.get("client", type=int, default=1)
    if "fichier" not in request.files:
        return "Aucun fichier reçu", 400

    fichier = request.files["fichier"]
    filename = fichier.filename
    # chemin complet pour sauvegarder
    enregistrer_fichier(fichier, filename)

    return f"Fichier {filename} sauvegardé pour le client {client_id}"


@app.route("/upload", methods=["GET","POST"])
def upload():
    if request.method == "POST":
        file1 = request.files.get("file1")
        file2 = request.files.get("file2")
        conn = get_db()
        cursor = conn.cursor()
        cursor.execute("SELECT id FROM files ORDER BY id DESC LIMIT 1")
        last = cursor.fetchone()
        new_id = (last[0] if last else 0) + 1

        fichier_n1 = f"BalanceN-1_{new_id}.xlsx"
        fichier_n = f"BalanceN_{new_id}.xlsx"
        enregistrer_fichier(file1, fichier_n1)
        enregistrer_fichier(file2, fichier_n)
        cursor.execute("INSERT INTO files (id,n_1,n) VALUES (%s, %s, %s)", (new_id, fichier_n1, fichier_n))
        conn.commit()
        conn.close()
        # Exécution script Python
        try:
            subprocess.run(["python3", PYTHON_SCRIPT, str(new_id)], check=True)
        except subprocess.CalledProcessError as e:
            erreur = f"Erreur script Python: {e}"

        if os.path.exists(JSON_PATH):
            with open("/home/AthenaBidias/result.json", "r", encoding="utf-8") as f:
                data = json.load(f)
        else:
            data = {"erreur": erreur, "bloquage": [], "longueur": 0}






        html = f"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<title>Résultat Analyse</title>
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
</head>
<body class="bg-black text-white" style="cursor:auto; font-family: 'Times New Roman'">
<div class="modal fade show" id="resultModal" tabindex="-1" aria-labelledby="resultModalLabel" aria-modal="true" style="display:block;">
    <div class="modal-dialog modal-dialog-scrollable">
        <div class="modal-content bg-dark" style="cursor:auto; font-family: 'Times New Roman'">
            <div class="modal-header">
                <h1 class="modal-title fs-5" id="resultModalLabel">Résultat</h1>
            </div>
            <div class="modal-body">
    """
        if data.get("longueur",0) > 0:
            html += f"<p><strong>A modifier :</strong></p><pre>{chr(10).join(data.get('bloquage',[]))}</pre>"
        if data.get("erreur"):
            html += f"<p><strong>Erreurs facultatives :</strong></p><pre>{data.get('erreur')}</pre>"

        verif_url = f"verification?client={new_id}"
        donnees_url = f"donnees.html?client={new_id}"

        html += f"""</div>
            <div class="modal-footer">
                <a href="/home" class="btn btn-secondary">Retour</a>
                <a href="{verif_url}" class="btn btn-primary">Modifier</a>"""

        if data.get("longueur",0) > 0:
            html += f'<a href="/donnees?client={new_id}" class="btn btn-primary">Continuer</a>'
        else:
            html += f'<a href="/donnees?client={new_id}" class="btn btn-primary">Continuer</a>'

        html += """
            </div>
        </div>
    </div>
</div>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
<script>
var myModal = new bootstrap.Modal(document.getElementById("resultModal"));
myModal.show();
</script>
</body>
</html>"""
        return html


# ===================== LES AUTRES ROUTES RESTENT LES MÊMES =====================
# recupdonnees, verification, run_python, etc.
# Il suffit de remplacer tout usage de cgi.FieldStorage / environ / start_response par request.form ou request.files
# et de renvoyer directement des templates HTML ou jsonify pour le JSON
# ===================== DONNEES SIGNALETIQUES =====================


@app.route("/recupdonnees", methods=["POST"])
def recupdonnees():
    form = request.form
    nom = form.get('nom', '')
    reference = form.get('references', '')
    sigle = form.get('sigle', '')
    identifiant = form.get('num', '')
    adresse = form.get('adresse', '')
    bp = form.get('bp', '')
    date = form.get('date', '')
    duree = form.get('duree', '')
    prep = form.get('preparateur', '')
    aud = form.get('auditeur', '')
    monnaie = form.get('monnaie', '')

    client_id = request.args.get("client", type=int, default=0)
    try:
        conn = get_db()
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO donnees_signaletiques
            (client, nom, `references`, sigle, identifiant, adresse, bp, `date`, duree, preparateur, auditeur, monnaie)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s);
        """, (client_id, nom, reference, sigle, identifiant, adresse, bp, date, duree, prep, aud, monnaie))
        conn.commit()
        import uuid
        task_id = str(uuid.uuid4())

        try:
            scripts = ['compteresultat.py', 'bilan.py', 'lescycles.py']
            cmd = " && ".join([f"/usr/bin/python3 /home/AthenaBidias/{s} {client_id} {task_id}" for s in scripts])

            # Lancer en arrière-plan, détaché de uWSGI
            subprocess.Popen(cmd, shell=True, stdout=open('/home/AthenaBidias/logs/job.log', 'a'),
                             stderr=open('/home/AthenaBidias/logs/job.log', 'a'),
                             preexec_fn=os.setpgrp)  # détache du worker


            # Retourner la page de progression
        except subprocess.CalledProcessError as e:
            print( f"Erreur script: {e}")
        return render_template("progress.html", task_id=task_id, client_id = client_id)

        return render_template('resultats.html.j2',client_id=client_id)

    except Exception as e:
        return f"❌ Erreur d’insertion : {e}"

    finally:
        conn.close()
    # Exécution scripts complémentaires



@app.route("/status/<task_id>")
def task_status(task_id):
    STATUS_DIR = os.path.join("/home/AthenaBidias/siteweb", "status")
    status_file = os.path.join(STATUS_DIR, f"{task_id}.json")

    if not os.path.exists(status_file):
        return jsonify({"status": "running"})

    import json
    with open(status_file) as f:
        return jsonify(json.load(f))

@app.route("/resultat/<client_id>")
def resultat(client_id):
    return render_template("resultats.html.j2", client_id=client_id)


# ===================== VERIFICATION ET ANALYSE =====================
@app.route("/verification", methods=["GET","POST"])
def verification():
    BASE_DIR = "/home/AthenaBidias"
    PYTHON_SCRIPT = os.path.join(BASE_DIR, "syscohada.py")
    JSON_PATH = os.path.join(BASE_DIR, "result.json")
    client_id = request.args.get("client", type=int, default=0)

    BASE_DIR_EXCEL = os.path.join(BASE_DIR, "balances")
    os.makedirs(BASE_DIR_EXCEL, exist_ok=True)

    excelPath1 = os.path.join(BASE_DIR_EXCEL, f"BalanceN_{client_id}.xlsx")
    excelPath2 = os.path.join(BASE_DIR_EXCEL, f"BalanceN-1_{client_id}.xlsx")

     # --- Téléchargement Excel ---
    if "excel" in request.args:
        fileNum = request.args.get("excel", "1")
        path = excelPath1 if fileNum == "1" else excelPath2

        if not os.path.exists(path):
            return f" Aucun fichier trouvé pour client {client_id}", 404

        return send_file(
                path,
                as_attachment=True,
                download_name=os.path.basename(path),
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    # --- Analyse ---
    if request.args.get("action") == "analyser":
        try:
            subprocess.run(["python3", PYTHON_SCRIPT, str(client_id)], check=True)
        except subprocess.CalledProcessError as e:
            data = {"erreur": [f"Erreur script Python: {e}"], "bloquage": [], "longueur": 0}
            return jsonify(data)

        if os.path.exists(JSON_PATH):
            with open("/home/AthenaBidias/result.json", "r", encoding="utf-8") as f:
                data = json.load(f)
        else:
            data = {"erreur": ["⚠️ Pas de fichier JSON généré."], "bloquage": [], "longueur": 0}
        return jsonify(data)


    # --- Page HTML par défaut ---
    html = f"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<title>Éditeur Excel</title>
<link rel="stylesheet" href="style.css">
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
<script src="https://cdn.sheetjs.com/xlsx-latest/package/dist/xlsx.full.min.js"></script>
</head>
<body class="bg-dark text-white" style="cursor:auto; font-family: 'Times New Roman'">
<div class="row mb-3">
        <nav class="navbar bg-body-primary">
          <div class="container-fluid">
            <a class="navbar-brand" href="/contact">
              <img src="{ url_for('static', filename='message.png') }" alt="Contact" width="60" height="50">
            </a>
            <a class="card-link" href="/logout">
              <h5>Deconnexion</h5>
            </a>
          </div>
        </nav>
    </div>
<h2 class="text-center" style="cursor:auto; font-family: 'Times New Roman'">Éditeur Excel</h2>
<div class="text-center mb-3">
    <button class="btn btn-primary" onclick="showFile(1)">Ouvrir Balance N</button>
    <button class="btn btn-secondary" onclick="showFile(2)">Ouvrir Balance N-1</button>
</div>
<div id="table-container" style="cursor:auto; font-family: 'Times New Roman'"></div>
<div class="text-center">
    <button id="save-button" class="btn btn-success" style="display:none;">💾 Sauvegarder</button>
    <button id="continue-button" class="btn btn-primary" style="display:none;">Done</button>
</div>
<p id="status" class="text-center mt-3"></p>

<div class="modal fade" id="resultModal" tabindex="-1" aria-labelledby="resultModalLabel" aria-hidden="true">
    <div class="modal-dialog modal-dialog-scrollable">
        <div class="modal-content bg-dark">
            <div class="modal-header">
                <h1 class="modal-title fs-5" id="resultModalLabel">Résultat</h1>
                <button type="button" class="btn-close" data-bs-dismiss="modal" aria-label="Fermer"></button>
            </div>
            <div class="modal-body" id="modal-body"></div>
            <div class="modal-footer" id="modal-footer">
                <a href="/home" class="btn btn-secondary">Retour</a>
                <a href="/verification" class="btn btn-primary">Modifier</a>
            </div>
        </div>
    </div>
</div>

<script defer>
const clientId = {client_id};
let currentFile = 1;

// --- Déclaré globalement pour que les boutons fonctionnent ---
window.showFile = function(fileNum) {{
    currentFile = fileNum;
    document.getElementById("status").textContent = "Chargement...";
    fetch("?client="+clientId+"&excel="+fileNum)
    .then(res => res.arrayBuffer())
    .then(buffer => {{
        const wb = XLSX.read(buffer, {{type:"array"}});
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(sheet, {{header:1, defval:""}});
        displayEditableTable(data);
        document.getElementById("save-button").style.display="inline-block";
        document.getElementById("continue-button").style.display="inline-block";
        document.getElementById("status").textContent = "✅ Fichier chargé : " + (fileNum===1?"BalanceN":"BalanceN-1");
    }})
    .catch(err => {{ document.getElementById("status").textContent = "Erreur : " + err.message; }});
}}

// --- Affichage tableau éditable ---
function displayEditableTable(data) {{
    const container = document.getElementById("table-container");
    container.innerHTML = "";
    const table = document.createElement("table");
    table.className = "table table-bordered";
    data.forEach(row => {{
        const tr = document.createElement("tr");
        row.forEach(cell => {{
            const td = document.createElement("td");
            td.contentEditable = true;
            td.textContent = cell;
            tr.appendChild(td);
        }});
        table.appendChild(tr);
    }});
    container.appendChild(table);
}}

// --- Sauvegarde ---
document.getElementById("save-button").addEventListener("click", async() => {{
    const table = document.querySelector("#table-container table");
    if(!table) return;
    const data = Array.from(table.rows).map(r => Array.from(r.cells).map(c => c.textContent));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(data), "Feuille1");
    const blob = new Blob([XLSX.write(wb, {{bookType:"xlsx", type:"array"}})], {{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}});
    const formData = new FormData();
    formData.append("fichier", blob, currentFile===1?"BalanceN_"+clientId+".xlsx":"BalanceN-1_"+clientId+".xlsx");
    fetch("/upload_excel?client="+clientId, {{method:"POST", body: formData}})
    .then(res => res.text())
    .then(msg => document.getElementById("status").textContent = msg)
    .catch(err => document.getElementById("status").textContent = "Erreur: " + err.message);
}});

// --- Continuer / analyse ---
document.getElementById("continue-button").addEventListener("click", async () => {{
    document.getElementById("status").textContent = "Sauvegarde en cours...";
    const table = document.querySelector("#table-container table");
    if(table){{
        const data = Array.from(table.rows).map(r => Array.from(r.cells).map(c => c.textContent));
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(data), "Feuille1");
        const blob = new Blob([XLSX.write(wb, {{bookType:"xlsx", type:"array"}})], {{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}});
        const formData = new FormData();
        formData.append("fichier", blob, currentFile===1?"BalanceN_"+clientId+".xlsx":"BalanceN-1_"+clientId+".xlsx");
        await fetch("/upload_excel?client="+clientId, {{method:"POST", body: formData}});
    }}
    document.getElementById("status").textContent = "Analyse en cours...";
    fetch("?client="+clientId+"&action=analyser"+ "&_="+new Date().getTime())
    .then(res => res.json())
    .then(data => {{
        const body = document.getElementById("modal-body");
        const footer = document.getElementById("modal-footer");
        body.innerHTML = "";
        if(data.bloquage && data.bloquage.length>0) body.innerHTML += "<p><strong>A modifier :</strong></p><pre>"+data.bloquage.join("\\n")+"</pre>";
        if(data.erreur && data.erreur.length>0) body.innerHTML += "<p><strong>Erreurs facultatives :</strong></p><pre>"+data.erreur+"</pre>";
        footer.innerHTML = `<a href="/home" class="btn btn-secondary">Retour</a><a href="/verification?client=${{clientId}}" class="btn btn-primary">Modifier</a>`;


        if(data.longueur>0) footer.innerHTML += '<a href="/donnees?client={client_id}" class="btn btn-primary disabled">Continuer</a>';
        else footer.innerHTML += `<a href="/donnees?client={client_id}" class="btn btn-primary">Continuer</a>`;
        new bootstrap.Modal(document.getElementById("resultModal")).show();
        document.getElementById("status").textContent = "✅ Analyse terminée";
    }})
    .catch(err => document.getElementById("status").textContent = "Erreur : " + err.message);
}});
</script>
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.8/dist/js/bootstrap.bundle.min.js"></script>
</body>
</html>"""
    return html




"""   # --- Téléchargement Excel ---
    excel_file = request.args.get("excel")
    if excel_file:
        path = excelPath1 if excel_file=="1" else excelPath2
        if not os.path.exists(path):
            return f"⚠️ Aucun fichier trouvé pour client {client_id}", 404
        return send_file(path, as_attachment=True)

    # --- Analyse ---
    if request.args.get("action") == "analyser":
        try:
            subprocess.run(["python3", PYTHON_SCRIPT, str(client_id)], check=True)
        except subprocess.CalledProcessError as e:
            data = {"erreur": [f"Erreur script Python: {e}"], "bloquage": [], "longueur": 0}
            return jsonify(data)

        if os.path.exists(JSON_PATH):
            with open(JSON_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
        else:
            data = {"erreur": ["⚠️ Pas de fichier JSON généré."], "bloquage": [], "longueur": 0}
        return jsonify(data)

    return render_template("verification.html", client_id=client_id)"""



# ===================== RUN PYTHON SCRIPT =====================
@app.route("/run_python", methods=["GET"])
def run_python():
    client_id = request.args.get("client", type=int, default=1)
    try:
        subprocess.run(["python3", PYTHON_SCRIPT, str(client_id)], check=True)
    except subprocess.CalledProcessError as e:
        return jsonify({"error": f"⚠️ Erreur exécution syscohada.py : {e}"}), 500

    if os.path.exists(JSON_PATH):
        with open(JSON_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return jsonify(data)
    return jsonify({"error": "⚠️ Pas de fichier JSON généré."})


@app.route("/donnees", methods=["GET"])
def donnees():
    client_id = request.args.get("client", type=int, default=1)
    return render_template("donnees.html", client_id=client_id)

if __name__ == "__main__":
    app.run(debug=True)
