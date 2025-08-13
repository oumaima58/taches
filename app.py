

import os
from flask import Flask, render_template, request, redirect, url_for, session
from flask_sqlalchemy import SQLAlchemy
import json
from datetime import datetime
from dateutil.relativedelta import relativedelta  
import pandas as pd
import io
from flask import send_file
from functools import wraps

app = Flask(__name__)
app.secret_key = 'lumis_fibre_optique_mdp'

#app.config['SQLALCHEMY_DATABASE_URI'] = 'postgresql://postgres:1234@localhost:5432/taches'
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get('DATABASE_URL', 'postgresql://postgres:1234@localhost:5432/taches')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
#with app.app_context():
    #db.create_all()


USERNAME = 'lumis.user'
PASSWORD = 'lumis@2025'

class Projet(db.Model):
    __tablename__ = 'projets'

    id = db.Column(db.Integer, primary_key=True)
    client = db.Column(db.String(100))
    tache = db.Column(db.String(100))
    projet = db.Column(db.String(200))
    date_reception = db.Column(db.Date)
    realisateur = db.Column(db.String(100))
    etat = db.Column(db.String(50))
    date_envoi = db.Column(db.String(50))  # adapte si tu veux stocker en date aussi



def charger_projets():
    return Projet.query.all()


# Listes fixes
CLIENTS = ["EURO FIBER", "SUDALYS", "AXIANS-NIMES", "AXIANS-GASQ", "SOGETREL", "PRIME SAS"]
TACHES = ["APS", "APD", "DOE", "CAPFT", "COMAC", "GC", "CA\\DFT", "DT", "NEXLOOP", "FIBRAGE"]
ETATS = ["À faire", "En cours", "Faite", "Bloqué"]
REALISATEURS = ["Yassine", "Omar", "Mohammed", "Rajae", "Oumaima"]

from functools import wraps

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated_function


@app.route("/")
@login_required
def index():
    mois_str = request.args.get("mois")
    if mois_str:
        try:
            mois_courant = datetime.strptime(mois_str, "%Y-%m")
        except ValueError:
            mois_courant = datetime.now().replace(day=1)
    else:
        mois_courant = datetime.now().replace(day=1)

    session['mois_courant'] = mois_courant.strftime("%Y-%m")

    # Filtrer les projets par mois (date_reception)
    projets_mois = Projet.query.filter(
        db.extract('year', Projet.date_reception) == mois_courant.year,
        db.extract('month', Projet.date_reception) == mois_courant.month
    ).all()

    mois_prec = (mois_courant - relativedelta(months=1)).strftime("%Y-%m")
    mois_suiv = (mois_courant + relativedelta(months=1)).strftime("%Y-%m")

    mois_courant_str = mois_courant.strftime("%B %Y").capitalize()
    mois_courant_param = mois_courant.strftime("%Y-%m")

    return render_template(
        "index.html",
        projets=projets_mois,
        mois_courant_str=mois_courant_str,
        mois_courant_param=mois_courant_param,
        mois_prec=mois_prec,
        mois_suiv=mois_suiv
    )



    
@app.route("/export_excel")
@login_required
def export_excel():
    mois_str = request.args.get("mois")
    if mois_str:
        try:
            mois_courant = datetime.strptime(mois_str, "%Y-%m")
        except ValueError:
            mois_courant = datetime.now().replace(day=1)
    else:
        mois_courant = datetime.now().replace(day=1)

    projets_mois = Projet.query.filter(
        db.extract('year', Projet.date_reception) == mois_courant.year,
        db.extract('month', Projet.date_reception) == mois_courant.month
    ).all()

    if not projets_mois:
        return "Aucun projet trouvé pour ce mois.", 404

    # Convertir en liste de dicts
    data = []
    for p in projets_mois:
        data.append({
            "id": p.id,
            "client": p.client,
            "tache": p.tache,
            "projet": p.projet,
            "date_reception": p.date_reception.strftime("%Y-%m-%d"),
            "realisateur": p.realisateur,
            "etat": p.etat,
            "date_envoi": p.date_envoi
        })

    df = pd.DataFrame(data)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Projets")
    output.seek(0)

    nom_fichier = f"projets_{mois_courant.strftime('%Y_%m')}.xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=nom_fichier,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/ajouter", methods=["GET", "POST"])
@login_required
def ajouter():
    if request.method == "POST":
        nouveau_projet = Projet(
            client=request.form["client"],
            tache=request.form["tache"],
            projet=request.form["projet"],
            date_reception=datetime.strptime(request.form["date_reception"], "%Y-%m-%d"),
            realisateur=request.form["realisateur"],
            etat=request.form["etat"],
            date_envoi=request.form["date_envoi"]
        )
        db.session.add(nouveau_projet)
        db.session.commit()

        mois_param = nouveau_projet.date_reception.strftime("%Y-%m")
        return redirect(url_for("index", mois=mois_param))

    return render_template("add_project.html", clients=CLIENTS, taches=TACHES, etats=ETATS, realisateurs=REALISATEURS)



@app.route("/modifier/<int:id>", methods=["GET", "POST"])
@login_required
def modifier(id):
    projet = Projet.query.get_or_404(id)

    if request.method == "POST":
        projet.client = request.form["client"]
        projet.tache = request.form["tache"]
        projet.projet = request.form["projet"]
        projet.date_reception = datetime.strptime(request.form["date_reception"], "%Y-%m-%d")
        projet.realisateur = request.form["realisateur"]
        projet.etat = request.form["etat"]
        projet.date_envoi = request.form["date_envoi"]

        db.session.commit()

        mois_param = session.get('mois_courant', None)
        if mois_param:
            return redirect(url_for("index", mois=mois_param))
        return redirect(url_for("index"))

    return render_template("modifier_project.html",
                           projet=projet,
                           clients=CLIENTS,
                           taches=TACHES,
                           etats=ETATS,
                           realisateurs=REALISATEURS)



@app.route("/supprimer/<int:id>")
@login_required
def supprimer(id):
    projet = Projet.query.get_or_404(id)
    db.session.delete(projet)
    db.session.commit()

    mois_param = session.get('mois_courant', None)
    if mois_param:
        return redirect(url_for("index", mois=mois_param))
    return redirect(url_for("index"))



@app.route("/login", methods=["GET", "POST"])
def login():
    erreur = None
    if request.method == "POST":
        username = request.form.get("username")
        password = request.form.get("password")
        if username == USERNAME and password == PASSWORD:
            session["logged_in"] = True
            return redirect(url_for("index"))
        else:
            erreur = "Nom d'utilisateur ou mot de passe incorrect."
    return render_template("login.html", erreur=erreur)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)

