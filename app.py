import io
import os
import re
import zipfile
from dataclasses import dataclass, asdict
from datetime import datetime, date
from pathlib import Path
from typing import List, Dict, Optional, Tuple

import pandas as pd
import requests
import streamlit as st
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

try:
    import pdfplumber
except Exception:
    pdfplumber = None

APP_NAME = "Compta Mamie Crochet"
DATA_ROOT = Path("data")


@dataclass
class InvoiceData:
    filename: str
    fournisseur: str
    date_facture: str
    montant_ttc: float
    tva: float
    numero_facture: str
    source: str


@dataclass
class MatchData:
    type_transaction: str
    transaction_id: str
    montant_transaction: float
    date_transaction: str
    facture_fichier: str
    fournisseur: str
    montant_facture: float
    date_facture: str
    score_confiance: float
    statut: str


def get_month_folder(month_ref: date) -> Path:
    folder = DATA_ROOT / month_ref.strftime("%Y-%m")
    for sub in ["woocommerce", "paypal", "banque", "factures_fournisseurs", "exports"]:
        (folder / sub).mkdir(parents=True, exist_ok=True)
    return folder


def month_date_range(month_ref: date) -> Tuple[str, str]:
    start = date(month_ref.year, month_ref.month, 1)
    if month_ref.month == 12:
        end = date(month_ref.year + 1, 1, 1)
    else:
        end = date(month_ref.year, month_ref.month + 1, 1)
    return start.isoformat(), end.isoformat()


def woocommerce_orders(base_url: str, key: str, secret: str, month_ref: date) -> List[Dict]:
    start, end = month_date_range(month_ref)
    url = f"{base_url.rstrip('/')}/wp-json/wc/v3/orders"
    params = {
        "after": f"{start}T00:00:00",
        "before": f"{end}T00:00:00",
        "per_page": 100,
    }
    orders, page = [], 1
    while True:
        params["page"] = page
        resp = requests.get(url, params=params, auth=(key, secret), timeout=30)
        resp.raise_for_status()
        batch = resp.json()
        if not batch:
            break
        orders.extend(batch)
        if len(batch) < 100:
            break
        page += 1
    return orders


def download_url_to_file(url: str, target_file: Path, headers: Optional[Dict] = None) -> bool:
    try:
        resp = requests.get(url, headers=headers or {}, timeout=45)
        resp.raise_for_status()
        target_file.write_bytes(resp.content)
        return True
    except Exception:
        return False


def paypal_transactions(client_id: str, secret: str, month_ref: date) -> List[Dict]:
    start, end = month_date_range(month_ref)
    oauth = requests.post(
        "https://api-m.paypal.com/v1/oauth2/token",
        auth=(client_id, secret),
        data={"grant_type": "client_credentials"},
        timeout=30,
    )
    oauth.raise_for_status()
    token = oauth.json().get("access_token")

    headers = {"Authorization": f"Bearer {token}"}
    params = {
        "start_date": f"{start}T00:00:00Z",
        "end_date": f"{end}T00:00:00Z",
        "fields": "all",
        "page_size": 100,
        "page": 1,
    }
    txs = []
    while True:
        resp = requests.get(
            "https://api-m.paypal.com/v1/reporting/transactions",
            headers=headers,
            params=params,
            timeout=30,
        )
        resp.raise_for_status()
        payload = resp.json()
        part = payload.get("transaction_details", [])
        txs.extend(part)
        if len(part) < 100:
            break
        params["page"] += 1
    return txs


def parse_amount(raw: str) -> float:
    if raw is None:
        return 0.0
    raw = str(raw).replace("€", "").replace(" ", "").replace(",", ".")
    try:
        return float(re.findall(r"-?\d+(?:\.\d+)?", raw)[0])
    except Exception:
        return 0.0


def ocr_light_pdf(pdf_path: Path) -> InvoiceData:
    text = ""
    if pdfplumber:
        try:
            with pdfplumber.open(str(pdf_path)) as pdf:
                text = "\n".join((p.extract_text() or "") for p in pdf.pages[:3])
        except Exception:
            text = ""

    fournisseur = "Inconnu"
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if lines:
        fournisseur = lines[0][:100]

    date_match = re.search(r"(\d{2}[/-]\d{2}[/-]\d{4})", text)
    numero_match = re.search(r"(?:facture|invoice)\s*(?:n[°o]\s*)?([A-Z0-9\-_/]+)", text, re.I)
    ttc_match = re.search(r"(?:TTC|Total)\s*[:\-]?\s*([\d\s,\.]+)", text, re.I)
    tva_match = re.search(r"TVA\s*[:\-]?\s*([\d\s,\.]+)", text, re.I)

    return InvoiceData(
        filename=pdf_path.name,
        fournisseur=fournisseur,
        date_facture=date_match.group(1) if date_match else "",
        montant_ttc=parse_amount(ttc_match.group(1) if ttc_match else "0"),
        tva=parse_amount(tva_match.group(1) if tva_match else "0"),
        numero_facture=numero_match.group(1) if numero_match else "",
        source="OCR léger",
    )


def match_transactions_invoices(transactions_df: pd.DataFrame, invoices_df: pd.DataFrame, tx_type: str) -> pd.DataFrame:
    matches: List[MatchData] = []
    used_invoices = set()

    for _, tx in transactions_df.iterrows():
        best, best_score = None, 0.0
        for idx, inv in invoices_df.iterrows():
            if idx in used_invoices:
                continue
            score = 0.0
            if abs(float(tx["montant"]) - float(inv["montant_ttc"])) < 0.01:
                score += 0.6
            elif abs(float(tx["montant"]) - float(inv["montant_ttc"])) <= 2.0:
                score += 0.3
            if tx.get("date") and inv.get("date_facture") and str(tx["date"])[:10] in str(inv["date_facture"]):
                score += 0.3
            if str(inv.get("fournisseur", "")).lower() in str(tx.get("description", "")).lower():
                score += 0.1

            if score > best_score:
                best, best_score = (idx, inv), score

        if best is not None:
            idx, inv = best
            used_invoices.add(idx)
            status = "OK" if best_score >= 0.8 else "À vérifier"
            matches.append(
                MatchData(
                    type_transaction=tx_type,
                    transaction_id=str(tx.get("id", "")),
                    montant_transaction=float(tx["montant"]),
                    date_transaction=str(tx.get("date", "")),
                    facture_fichier=inv["filename"],
                    fournisseur=inv["fournisseur"],
                    montant_facture=float(inv["montant_ttc"]),
                    date_facture=str(inv["date_facture"]),
                    score_confiance=round(best_score, 2),
                    statut=status,
                )
            )
    return pd.DataFrame([asdict(m) for m in matches])


def export_excel_zip(month_folder: Path, sheets: Dict[str, pd.DataFrame], pdf_dirs: List[Path]) -> Path:
    exports_dir = month_folder / "exports"
    excel_path = exports_dir / "compta_mamie_crochet.xlsx"

    wb = Workbook()
    wb.remove(wb.active)
    for name, df in sheets.items():
        ws = wb.create_sheet(title=name[:31])
        if df.empty:
            ws.append(["Aucune donnée"])
            continue
        for row in dataframe_to_rows(df, index=False, header=True):
            ws.append(row)
    wb.save(excel_path)

    zip_path = exports_dir / "archive_comptable.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(excel_path, arcname=excel_path.name)
        for folder in pdf_dirs:
            if folder.exists():
                for file in folder.glob("*.pdf"):
                    arc = f"factures/{folder.name}/{file.name}"
                    zf.write(file, arcname=arc)
    return zip_path


def main():
    st.set_page_config(page_title=APP_NAME, layout="wide")
    st.title(APP_NAME)
    st.caption("Automatisation comptable locale pour WooCommerce, PayPal, banque et factures fournisseurs.")

    selected_month = st.date_input("Mois à traiter", value=date.today().replace(day=1))
    month_folder = get_month_folder(selected_month)
    st.info(f"Dossier mensuel: {month_folder}")

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("1) WooCommerce")
        wc_url = st.text_input("URL boutique", placeholder="https://votreboutique.com")
        wc_key = st.text_input("Consumer Key", type="password")
        wc_secret = st.text_input("Consumer Secret", type="password")

        if st.button("Récupérer commandes WooCommerce"):
            try:
                orders = woocommerce_orders(wc_url, wc_key, wc_secret, selected_month)
                rows = []
                for o in orders:
                    rows.append({
                        "id": o.get("id"),
                        "date": o.get("date_created", "")[:10],
                        "client": f"{o.get('billing', {}).get('first_name', '')} {o.get('billing', {}).get('last_name', '')}".strip(),
                        "montant": parse_amount(o.get("total", 0)),
                        "statut": o.get("status", ""),
                        "invoice_url": o.get("invoice_url", ""),
                    })
                wc_df = pd.DataFrame(rows)
                wc_df.to_csv(month_folder / "woocommerce" / "ventes_woocommerce.csv", index=False)
                st.session_state["wc_df"] = wc_df
                st.success(f"{len(wc_df)} commandes récupérées.")
            except Exception as e:
                st.error(f"Erreur WooCommerce: {e}")

    with col2:
        st.subheader("2) PayPal")
        pp_client = st.text_input("PayPal Client ID", type="password")
        pp_secret = st.text_input("PayPal Secret", type="password")
        if st.button("Récupérer transactions PayPal"):
            try:
                txs = paypal_transactions(pp_client, pp_secret, selected_month)
                rows = []
                for t in txs:
                    info = t.get("transaction_info", {})
                    payer = t.get("payer_info", {})
                    rows.append({
                        "id": info.get("transaction_id", ""),
                        "date": info.get("transaction_initiation_date", "")[:10],
                        "montant": parse_amount(info.get("transaction_amount", {}).get("value", 0)),
                        "devise": info.get("transaction_amount", {}).get("currency_code", ""),
                        "description": payer.get("email_address", ""),
                    })
                pp_df = pd.DataFrame(rows)
                pp_df.to_csv(month_folder / "paypal" / "transactions_paypal.csv", index=False)
                st.session_state["pp_df"] = pp_df
                st.success(f"{len(pp_df)} transactions PayPal récupérées.")
            except Exception as e:
                st.error(f"Erreur PayPal: {e}")

    st.subheader("3) Factures WooCommerce (PDF)")
    if st.button("Télécharger factures WooCommerce"):
        wc_df = st.session_state.get("wc_df", pd.DataFrame())
        count = 0
        for _, row in wc_df.iterrows():
            if row.get("invoice_url"):
                path = month_folder / "woocommerce" / f"facture_wc_{row['id']}.pdf"
                if download_url_to_file(row["invoice_url"], path):
                    count += 1
        st.success(f"{count} PDF téléchargés.")

    st.subheader("4) Banque (import auto ou manuel)")
    uploaded_bank = st.file_uploader("Importer relevé bancaire (CSV/XLSX)", type=["csv", "xlsx"])
    if uploaded_bank:
        bank_path = month_folder / "banque" / uploaded_bank.name
        bank_path.write_bytes(uploaded_bank.read())
        bank_df = pd.read_csv(bank_path) if bank_path.suffix.lower() == ".csv" else pd.read_excel(bank_path)
        st.session_state["bank_df"] = bank_df
        st.dataframe(bank_df.head(20))

    st.subheader("5) Factures fournisseurs (Gmail/IMAP + upload manuel)")
    st.caption("Connexion Gmail/IMAP à implémenter selon votre serveur (OAuth/app password). Upload manuel disponible ci-dessous.")
    supplier_pdfs = st.file_uploader("Ajouter des PDF fournisseurs", type=["pdf"], accept_multiple_files=True)
    if supplier_pdfs:
        for f in supplier_pdfs:
            (month_folder / "factures_fournisseurs" / f.name).write_bytes(f.read())
        st.success(f"{len(supplier_pdfs)} PDF enregistrés.")

    st.subheader("6) OCR léger + rapprochement")
    if st.button("Analyser les factures et rapprocher"):
        invoices = []
        for pdf in (month_folder / "factures_fournisseurs").glob("*.pdf"):
            invoices.append(asdict(ocr_light_pdf(pdf)))
        invoices_df = pd.DataFrame(invoices)
        invoices_df.to_csv(month_folder / "factures_fournisseurs" / "factures_ocr.csv", index=False)

        pp_df = st.session_state.get("pp_df", pd.DataFrame())
        bank_df = st.session_state.get("bank_df", pd.DataFrame())
        if "montant" not in bank_df.columns:
            bank_df["montant"] = 0.0
        if "id" not in bank_df.columns:
            bank_df["id"] = bank_df.index.astype(str)
        if "date" not in bank_df.columns:
            bank_df["date"] = ""
        if "description" not in bank_df.columns:
            bank_df["description"] = ""

        matches_pp = match_transactions_invoices(pp_df, invoices_df, "PayPal") if not pp_df.empty else pd.DataFrame()
        matches_bank = match_transactions_invoices(bank_df, invoices_df, "Banque") if not bank_df.empty else pd.DataFrame()
        matches_df = pd.concat([matches_pp, matches_bank], ignore_index=True) if (not matches_pp.empty or not matches_bank.empty) else pd.DataFrame()

        ok_df = matches_df[matches_df["statut"] == "OK"] if not matches_df.empty else pd.DataFrame()
        check_df = matches_df[matches_df["statut"] != "OK"] if not matches_df.empty else pd.DataFrame()

        wc_df = st.session_state.get("wc_df", pd.DataFrame())
        tva_df = pd.DataFrame({
            "source": ["ventes_woocommerce", "factures_fournisseurs"],
            "montant_tva": [0.0, float(invoices_df["tva"].sum()) if not invoices_df.empty else 0.0],
        })

        zip_path = export_excel_zip(
            month_folder,
            {
                "ventes WooCommerce": wc_df,
                "PayPal": pp_df,
                "banque": bank_df,
                "factures fournisseurs": invoices_df,
                "rapprochements OK": ok_df,
                "à vérifier": check_df,
                "récap TVA": tva_df,
            },
            [month_folder / "woocommerce", month_folder / "factures_fournisseurs"],
        )

        st.success("Traitement terminé.")
        st.dataframe(matches_df)
        with open(zip_path, "rb") as fh:
            st.download_button("Télécharger ZIP comptable", data=fh, file_name=zip_path.name)


if __name__ == "__main__":
    main()
