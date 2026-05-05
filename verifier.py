"""
Moteur de vérification B2B
Vérifie site web, cohérence email/domaine, et génère un score de fiabilité.
"""

import requests
from bs4 import BeautifulSoup
from urllib.parse import urlparse
import pandas as pd
import time

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
    )
}


def extraire_domaine(valeur: str) -> str | None:
    if not valeur or pd.isna(valeur):
        return None
    valeur = str(valeur).strip().lower()
    if "@" in valeur:
        return valeur.split("@")[-1]
    if not valeur.startswith("http"):
        valeur = "https://" + valeur
    try:
        parsed = urlparse(valeur)
        return parsed.netloc.replace("www.", "") or None
    except Exception:
        return None


def verifier_site(url: str, timeout: int = 8) -> dict:
    if not url or pd.isna(url):
        return {"statut": "MANQUANT", "code_http": "-", "titre": "-"}
    url = str(url).strip()
    if not url.startswith("http"):
        url = "https://" + url
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout, allow_redirects=True)
        soup = BeautifulSoup(r.text, "html.parser")
        titre = (soup.title.string.strip()[:60] if soup.title and soup.title.string else "Sans titre")
        statut = "OK" if r.status_code == 200 else "ATTENTION"
        return {"statut": statut, "code_http": r.status_code, "titre": titre}
    except requests.exceptions.ConnectionError:
        return {"statut": "ERREUR", "code_http": "Inaccessible", "titre": "-"}
    except requests.exceptions.Timeout:
        return {"statut": "ERREUR", "code_http": "Timeout", "titre": "-"}
    except Exception as e:
        return {"statut": "ERREUR", "code_http": "Erreur", "titre": "-"}


def verifier_email(email: str, site: str) -> dict:
    d_email = extraire_domaine(email)
    d_site  = extraire_domaine(site)
    if not d_email or not d_site:
        return {"statut": "ATTENTION", "detail": "Données manquantes"}
    if d_email == d_site:
        return {"statut": "OK", "detail": f"{d_email} ✓"}
    return {"statut": "ATTENTION", "detail": f"{d_email} ≠ {d_site}"}


def score_global(s_site: str, s_email: str) -> dict:
    if s_site == "OK" and s_email == "OK":
        return {"label": "FIABLE", "pct": 95, "couleur": "#22c55e"}
    elif s_site == "ERREUR":
        return {"label": "NON FIABLE", "pct": 15, "couleur": "#ef4444"}
    elif s_site == "MANQUANT":
        return {"label": "INCOMPLET", "pct": 30, "couleur": "#94a3b8"}
    else:
        return {"label": "À VÉRIFIER", "pct": 55, "couleur": "#f59e0b"}


def verifier_ligne(row: dict, timeout: int = 8) -> dict:
    nom   = str(row.get("Nom société", row.get("nom", "N/A")))
    siret = str(row.get("SIRET", row.get("siret", "-")))
    site  = str(row.get("Site web", row.get("site", "")))
    email = str(row.get("Email public", row.get("email", "")))
    adresse = str(row.get("Adresse", row.get("adresse", "-")))

    info_site  = verifier_site(site, timeout)
    info_email = verifier_email(email, site)
    score      = score_global(info_site["statut"], info_email["statut"])

    return {
        "nom":           nom,
        "siret":         siret,
        "adresse":       adresse,
        "site":          site,
        "email":         email,
        "site_statut":   info_site["statut"],
        "site_code":     str(info_site["code_http"]),
        "site_titre":    info_site["titre"],
        "email_statut":  info_email["statut"],
        "email_detail":  info_email["detail"],
        "score_label":   score["label"],
        "score_pct":     score["pct"],
        "score_couleur": score["couleur"],
    }
