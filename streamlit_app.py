import streamlit as st
import pandas as pd
from io import BytesIO

# --------------------------------------------------
# 1. Configuration de la page
# --------------------------------------------------

st.set_page_config(
    page_title="Amazon Sales Data Analysis",
    page_icon="📦",
    layout="wide"
)

st.title("📦 Amazon Sales Data Analysis")
st.write("Tableau de bord pour analyser les ventes Amazon.")

# --------------------------------------------------
# 2. Chargement automatique du fichier Excel depuis GitHub
# --------------------------------------------------

DATA_URL = (
    "https://raw.githubusercontent.com/"
    "AlexAlkhatib/amazon-sales-analysis/main/data/sales_data.xlsx"
)

@st.cache_data
def load_data(url):
    return pd.read_excel(url, engine="openpyxl")

try:
    sales_data = load_data(DATA_URL)
    st.success("Dataset chargé automatiquement depuis GitHub.")

except Exception as e:
    st.error(f"Impossible de charger le dataset : {e}")
    st.info(
        "Vérifie que le fichier sales_data.xlsx est bien présent "
        "dans le dossier data de ton dépôt GitHub."
    )
    st.stop()

# --------------------------------------------------
# 3. Vérification des colonnes nécessaires
# --------------------------------------------------

required_columns = [
    "Amount",
    "Category",
    "Qty",
    "Status",
    "Fulfilment",
    "Courier Status"
]

missing_columns = [
    col for col in required_columns
    if col not in sales_data.columns
]

if missing_columns:
    st.error(
        "Certaines colonnes sont absentes du fichier : "
        + ", ".join(missing_columns)
    )
    st.stop()

# Conversion des colonnes numériques
sales_data["Amount"] = pd.to_numeric(
    sales_data["Amount"], errors="coerce"
)

sales_data["Qty"] = pd.to_numeric(
    sales_data["Qty"], errors="coerce"
)

# --------------------------------------------------
# 4. Présentation générale des données
# --------------------------------------------------

st.header("📋 Aperçu des données")

col1, col2, col3 = st.columns(3)

col1.metric("Nombre de lignes", f"{len(sales_data):,}")
col2.metric("Nombre de colonnes", len(sales_data.columns))
col3.metric(
    "Valeurs manquantes",
    f"{sales_data.isnull().sum().sum():,}"
)

with st.expander("Afficher les premières lignes"):
    st.dataframe(sales_data.head(10), use_container_width=True)

with st.expander("Afficher les valeurs manquantes par colonne"):
    missing_values = sales_data.isnull().sum().reset_index()
    missing_values.columns = ["Colonne", "Valeurs manquantes"]
    st.dataframe(missing_values, use_container_width=True)

# --------------------------------------------------
# 5. Indicateurs principaux
# --------------------------------------------------

st.header("📊 Indicateurs clés")

# Ventes avec un montant supérieur à 1000
high_amount = sales_data[
    sales_data["Amount"] > 1000
]

# Ventes de catégorie Top ou Tops avec une quantité de 3
category_normalized = (
    sales_data["Category"]
    .astype("string")
    .str.strip()
    .str.lower()
)

top_sales = sales_data[
    category_normalized.isin(["top", "tops"])
    & (sales_data["Qty"] == 3)
]

total_sales = sales_data["Amount"].sum()
average_amount = sales_data["Amount"].mean()

col1, col2, col3, col4 = st.columns(4)

col1.metric("Ventes > 1000", f"{len(high_amount):,}")
col2.metric("Ventes Top/Tops, quantité 3", f"{len(top_sales):,}")
col3.metric("Montant total des ventes", f"{total_sales:,.2f}")
col4.metric("Montant moyen", f"{average_amount:,.2f}")

with st.expander("Voir les ventes dont le montant dépasse 1000"):
    st.dataframe(high_amount, use_container_width=True)

with st.expander("Voir les ventes Top/Tops avec une quantité de 3"):
    st.dataframe(top_sales, use_container_width=True)

# --------------------------------------------------
# 6. Total des ventes par catégorie
# --------------------------------------------------

st.header("🛍️ Total Sales by Category")

category_totals = (
    sales_data
    .groupby("Category", as_index=False)["Amount"]
    .sum()
    .sort_values("Amount", ascending=False)
)

st.bar_chart(
    category_totals,
    x="Category",
    y="Amount"
)

st.dataframe(category_totals, use_container_width=True)

# --------------------------------------------------
# 7. Montant moyen par catégorie et statut
# --------------------------------------------------

st.header("📌 Average Amount by Category and Status")

status_averages = (
    sales_data
    .groupby(["Category", "Status"], as_index=False)["Amount"]
    .mean()
    .sort_values("Amount", ascending=False)
)

st.dataframe(status_averages, use_container_width=True)

# --------------------------------------------------
# 8. Montant moyen par catégorie et fulfilment
# --------------------------------------------------

st.header("📦 Average Amount by Category and Fulfilment")

fulfilment_averages = (
    sales_data
    .groupby(["Category", "Fulfilment"], as_index=False)["Amount"]
    .mean()
    .sort_values("Amount", ascending=False)
)

st.dataframe(fulfilment_averages, use_container_width=True)

# --------------------------------------------------
# 9. Total des ventes par statut d'expédition
#    et mode de fulfilment
# --------------------------------------------------

st.header("🚚 Total Sales by Fulfilment and Shipment Type")

total_sales_shipandfulfil = (
    sales_data
    .groupby(
        ["Courier Status", "Fulfilment"],
        as_index=False
    )["Amount"]
    .sum()
    .sort_values("Amount", ascending=False)
)

# Renommer Courier Status en Shipment
total_sales_shipandfulfil = total_sales_shipandfulfil.rename(
    columns={"Courier Status": "Shipment"}
)

st.bar_chart(
    total_sales_shipandfulfil,
    x="Shipment",
    y="Amount",
    color="Fulfilment"
)

st.dataframe(
    total_sales_shipandfulfil,
    use_container_width=True
)

# --------------------------------------------------
# 10. Exportation des résultats dans un fichier Excel
# --------------------------------------------------

st.header("📥 Télécharger les résultats")

output = BytesIO()

with pd.ExcelWriter(output, engine="openpyxl") as writer:

    category_totals.to_excel(
        writer,
        sheet_name="Sales by Category",
        index=False
    )

    status_averages.to_excel(
        writer,
        sheet_name="Average by Status",
        index=False
    )

    fulfilment_averages.to_excel(
        writer,
        sheet_name="Average by Fulfilment",
        index=False
    )

    total_sales_shipandfulfil.to_excel(
        writer,
        sheet_name="Sales by Shipment",
        index=False
    )

    high_amount.to_excel(
        writer,
        sheet_name="Sales over 1000",
        index=False
    )

    top_sales.to_excel(
        writer,
        sheet_name="Top Sales Qty 3",
        index=False
    )

st.download_button(
    label="📥 Télécharger les analyses Excel",
    data=output.getvalue(),
    file_name="amazon_sales_analysis.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.success("Analyse terminée avec succès !")
