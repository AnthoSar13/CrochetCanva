# Compta Mamie Crochet

Application locale **Python + Streamlit** pour centraliser :
- ventes WooCommerce,
- transactions PayPal,
- relevés bancaires,
- factures fournisseurs PDF,
- OCR léger,
- rapprochement automatique avec score de confiance,
- export Excel + ZIP.

## Installation

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Lancement

```bash
streamlit run app.py
```

## Dossier mensuel

À chaque traitement, l'application crée un dossier dans `data/YYYY-MM` avec :
- `woocommerce/`
- `paypal/`
- `banque/`
- `factures_fournisseurs/`
- `exports/`

## Notes

- Interface en français.
- Aucun fichier source n'est supprimé automatiquement.
- Les rapprochements avec score insuffisant vont dans l'onglet **à vérifier**.
