"""
Exécutez ce script UNE SEULE FOIS en local pour encoder votre Excel.
Le résultat est à coller dans Streamlit Cloud Secrets.

Usage : python encode_excel.py
"""
import base64, sys

# Encoder le fichier Excel
with open("base_gdiz.xlsx", "rb") as f:
    encoded = base64.b64encode(f.read()).decode()

print("="*60)
print("Copiez ce contenu dans Streamlit Cloud > Settings > Secrets")
print("="*60)
print(f'\nEXCEL_DATA = "{encoded}"\n')
print("="*60)

# Optionnel : encoder le logo
try:
    with open("LOGO_ANPE.png", "rb") as f:
        logo_b64 = base64.b64encode(f.read()).decode()
    print(f'\nLOGO = "{logo_b64}"\n')
except FileNotFoundError:
    pass

print("\nMot de passe (modifiez-le) :")
print('PASSWORD = "gdiz_anpe_2026"\n')
