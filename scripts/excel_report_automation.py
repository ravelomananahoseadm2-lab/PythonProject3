import pandas as pd
import matplotlib.pyplot as plt
import os

print("🚀 Starting Excel automation process...")

# Obtenir le chemin absolu du projet
project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Créer le dossier output s'il n'existe pas
output_dir = os.path.join(project_root, "output")
os.makedirs(output_dir, exist_ok=True)

# Créer le dossier data s'il n'existe pas (à la racine)
data_dir = os.path.join(project_root, "data")

# Liste des fichiers Excel à traiter
excel_files = [
    "sales_january.xlsx",
    "sales_february.xlsx",
    "sales_march.xlsx"
]

# Charger et concaténer les données
data_frames = []
for file_name in excel_files:
    file_path = os.path.join(data_dir, file_name)
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Le fichier Excel n'existe pas: {file_path}")
    df = pd.read_excel(file_path)
    data_frames.append(df)
    print(f"✅ Loaded: {file_name}")

all_data = pd.concat(data_frames, ignore_index=True)

# Calculer les totaux et moyennes par produit
summary = all_data.groupby("Product").agg(
    Total_Sales=pd.NamedAgg(column="Quantity", aggfunc="sum"),
    Average_Sales=pd.NamedAgg(column="Quantity", aggfunc="mean")
).reset_index()

# Définir les chemins de sortie fixes
output_report = os.path.join(output_dir, "final_report.xlsx")
output_chart = os.path.join(output_dir, "sales_chart.png")

# Générer le graphique
plt.figure(figsize=(10,6))
plt.bar(summary["Product"], summary["Total_Sales"], color="skyblue")
plt.title("Total Sales per Product")
plt.xlabel("Product")
plt.ylabel("Total Sales")
plt.tight_layout()
plt.savefig(output_chart)
plt.close()
print(f"📊 Chart saved at: {output_chart}")

# Créer un Excel final avec deux feuilles : Raw Data et Summary
with pd.ExcelWriter(output_report, engine='xlsxwriter') as writer:
    all_data.to_excel(writer, sheet_name="Raw Data", index=False)
    summary.to_excel(writer, sheet_name="Summary", index=False)

print(f"📁 Final Excel report saved at: {output_report}")
print("\n✅ Process completed successfully!")
