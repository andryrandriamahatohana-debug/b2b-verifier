"""
Bot Vérification B2B — Serveur Flask
Dashboard web avec upload, vérification en temps réel et export Excel.
"""

from flask import Flask, render_template, request, jsonify, send_file, Response
import pandas as pd
import json
import os
import uuid
import threading
import queue
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from verifier import verifier_ligne

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = "uploads"
app.config["EXPORT_FOLDER"] = "exports"
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024  # 10 MB

# File d'événements SSE par session
sessions: dict[str, queue.Queue] = {}


# ─── ROUTE PRINCIPALE ───────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html")


# ─── UPLOAD & LANCEMENT VÉRIFICATION ────────────────────────────
@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"error": "Aucun fichier reçu"}), 400

    f = request.files["file"]
    if f.filename == "":
        return jsonify({"error": "Fichier vide"}), 400

    session_id = str(uuid.uuid4())[:8]
    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
    chemin = os.path.join(app.config["UPLOAD_FOLDER"], f"{session_id}_{f.filename}")
    f.save(chemin)

    sessions[session_id] = queue.Queue()

    # Lancer la vérification en arrière-plan
    thread = threading.Thread(
        target=_lancer_verification,
        args=(session_id, chemin),
        daemon=True
    )
    thread.start()

    return jsonify({"session_id": session_id})


# ─── SSE — STREAM TEMPS RÉEL ─────────────────────────────────────
@app.route("/stream/<session_id>")
def stream(session_id):
    def event_stream():
        q = sessions.get(session_id)
        if not q:
            yield f"data: {json.dumps({'error': 'Session introuvable'})}\n\n"
            return
        while True:
            try:
                msg = q.get(timeout=60)
                yield f"data: {json.dumps(msg)}\n\n"
                if msg.get("type") == "done":
                    break
            except queue.Empty:
                yield f"data: {json.dumps({'type': 'ping'})}\n\n"
    return Response(event_stream(), mimetype="text/event-stream")


# ─── EXPORT EXCEL ────────────────────────────────────────────────
@app.route("/export/<session_id>")
def export(session_id):
    chemin = os.path.join(app.config["EXPORT_FOLDER"], f"{session_id}_rapport.xlsx")
    if not os.path.exists(chemin):
        return jsonify({"error": "Rapport introuvable"}), 404
    return send_file(chemin, as_attachment=True, download_name="rapport_verification_b2b.xlsx")


# ─── DÉMO — CRÉER FICHIER TEST ───────────────────────────────────
@app.route("/demo")
def demo():
    data = {
        "Nom société":  ["La Patrimoniale", "TechVision SARL", "Agence Dupont", "FinanceExpert", "Startup Innov"],
        "SIRET":        ["12345678900001", "98765432100002", "11122233300003", "44455566600004", "77788899900005"],
        "Adresse":      ["12 rue de la Paix, Paris", "45 av. Victor Hugo, Lyon", "8 bd Haussmann, Paris", "23 rue du Commerce, Bordeaux", "5 allée des Startups, Nantes"],
        "Site web":     ["patrimoniale.fr", "techvision.fr", "agence-dupont.com", "finance-expert.fr", "startup-innov.io"],
        "Email public": ["contact@patrimoniale.fr", "info@techvision.fr", "contact@gmail.com", "expert@finance-expert.fr", "hello@startup-innov.io"]
    }
    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
    chemin = os.path.join(app.config["UPLOAD_FOLDER"], "demo.xlsx")
    pd.DataFrame(data).to_excel(chemin, index=False)
    return send_file(chemin, as_attachment=True, download_name="liste_demo.xlsx")


# ─── MOTEUR DE VÉRIFICATION (thread) ────────────────────────────
def _lancer_verification(session_id: str, chemin_fichier: str):
    q = sessions[session_id]
    resultats = []

    try:
        df = pd.read_excel(chemin_fichier)
        total = len(df)
        q.put({"type": "start", "total": total})

        for idx, row in df.iterrows():
            resultat = verifier_ligne(row.to_dict())
            resultats.append(resultat)
            q.put({
                "type":    "row",
                "index":   idx + 1,
                "total":   total,
                "data":    resultat,
                "pct":     round((idx + 1) / total * 100)
            })

        # Générer rapport Excel
        rapport = _generer_rapport(session_id, df, resultats)
        stats = _calculer_stats(resultats)

        q.put({
            "type":    "done",
            "stats":   stats,
            "rapport": rapport
        })

    except Exception as e:
        q.put({"type": "error", "message": str(e)})


def _generer_rapport(session_id: str, df_original: pd.DataFrame, resultats: list) -> str:
    os.makedirs("exports", exist_ok=True)
    chemin = f"exports/{session_id}_rapport.xlsx"

    df_res = pd.DataFrame(resultats)
    colonnes_export = ["nom", "siret", "adresse", "site", "email",
                       "site_statut", "site_code", "site_titre",
                       "email_statut", "email_detail", "score_label", "score_pct"]
    df_res = df_res[colonnes_export]
    df_res.columns = ["Société", "SIRET", "Adresse", "Site Web", "Email",
                      "Statut Site", "Code HTTP", "Titre Page",
                      "Statut Email", "Détail Email", "Score", "Fiabilité %"]
    df_res.to_excel(chemin, index=False)

    wb = load_workbook(chemin)
    ws = wb.active

    FILL = {
        "OK":         PatternFill("solid", fgColor="C6EFCE"),
        "ATTENTION":  PatternFill("solid", fgColor="FFEB9C"),
        "ERREUR":     PatternFill("solid", fgColor="FFC7CE"),
        "FIABLE":     PatternFill("solid", fgColor="C6EFCE"),
        "NON FIABLE": PatternFill("solid", fgColor="FFC7CE"),
        "À VÉRIFIER": PatternFill("solid", fgColor="FFEB9C"),
        "INCOMPLET":  PatternFill("solid", fgColor="E2EFDA"),
    }

    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="1E293B")
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            val = str(cell.value or "")
            for key, fill in FILL.items():
                if key in val:
                    cell.fill = fill
                    break

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

    ws.row_dimensions[1].height = 30
    wb.save(chemin)
    return chemin


def _calculer_stats(resultats: list) -> dict:
    total   = len(resultats)
    fiables = sum(1 for r in resultats if r["score_label"] == "FIABLE")
    alertes = sum(1 for r in resultats if r["score_label"] == "À VÉRIFIER")
    erreurs = sum(1 for r in resultats if r["score_label"] == "NON FIABLE")
    return {
        "total":   total,
        "fiables": fiables,
        "alertes": alertes,
        "erreurs": erreurs,
        "pct_fiable": round(fiables / total * 100) if total > 0 else 0
    }


if __name__ == "__main__":
    os.makedirs("uploads", exist_ok=True)
    os.makedirs("exports", exist_ok=True)
    print("\n🚀 Bot B2B Pro — Démarrage")
    print("📡 Ouvrir : http://localhost:5000\n")
    app.run(debug=True, threaded=True)
