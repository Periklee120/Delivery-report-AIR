import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime

st.set_page_config(page_title="AIR Delivery Planning Tool", layout="wide")

st.title("✈️ AIR Delivery Report & Planning Tool")

uploaded_files = st.file_uploader(
    "Ανέβασε ένα ή περισσότερα AIR Excel αρχεία",
    type=["xlsx"],
    accept_multiple_files=True
)

if uploaded_files:

    df_list = []

    for file in uploaded_files:
        temp_df = pd.read_excel(file, header=1)
        df_list.append(temp_df)

    df = pd.concat(df_list, ignore_index=True)

    st.success(f"Φορτώθηκαν {len(uploaded_files)} αρχεία")
    st.info(f"Συνολικές γραμμές: {df.shape[0]}")

    required_columns = [
        "CsnBuilding",
        "CsnName",
        "CsnPostalCode",
        "PkgCount"
    ]

    for col in required_columns:
        if col not in df.columns:
            st.error(f"Η στήλη '{col}' δεν βρέθηκε.")
            st.stop()

    # =====================================
    # Cleaning
    # =====================================

    df = df.dropna(subset=["CsnBuilding"])

    df["CsnBuilding"] = (
        df["CsnBuilding"]
        .astype(str)
        .str.strip()
    )

    df["CsnPostalCode"] = (
        df["CsnPostalCode"]
        .fillna("")
        .astype(str)
        .str.replace(".0", "", regex=False)
        .str.strip()
    )

    df["PkgCount"] = pd.to_numeric(
        df["PkgCount"],
        errors="coerce"
    ).fillna(0)

    df["Postal_Group"] = df["CsnPostalCode"]

    # =====================================
    # Unique Stops
    # =====================================

    unique_stops = df.drop_duplicates(
        subset=["CsnBuilding"]
    ).copy()

    st.header("📊 Σύνοψη")

    col1, col2 = st.columns(2)

    col1.metric(
        "Συνολικές Αποστολές",
        df.shape[0]
    )

    col2.metric(
        "Μοναδικές Στάσεις",
        unique_stops.shape[0]
    )

    # =====================================
    # Shipments per Address
    # =====================================

    st.header("📍 Αποστολές ανά Διεύθυνση")

    address_counts = (
        df.groupby("CsnBuilding")
        .size()
        .reset_index(name="Σύνολο Αποστολών")
        .sort_values(
            by="Σύνολο Αποστολών",
            ascending=False
        )
    )

    st.dataframe(
        address_counts,
        width="stretch"
    )

    # =====================================
    # AIR Group Deliveries
    # =====================================

    st.header(
        "✈️ Ομαδικές ΑΕΡΟΠΟΡΙΚΕΣ Παραδόσεις (>=5 Δέματα)"
    )

    grouped = (
        df.groupby(
            [
                "CsnName",
                "CsnBuilding",
                "Postal_Group"
            ]
        )["PkgCount"]
        .sum()
        .reset_index(
            name="Σύνολο Δεμάτων"
        )
    )

    over5 = grouped[
        grouped["Σύνολο Δεμάτων"] >= 5
    ].sort_values(
        by="Σύνολο Δεμάτων",
        ascending=False
    )

    st.dataframe(
        over5,
        width="stretch"
    )

    st.info(
        f"Σύνολο ομαδικών παραδόσεων: {over5.shape[0]}"
    )

    # =====================================
    # Stops per Postal Code
    # =====================================

    st.header("📮 Στάσεις ανά Ταχυδρομικό Κώδικα")

    postal_summary = (
        unique_stops.groupby("Postal_Group")
        .size()
        .reset_index(name="Στάσεις")
        .sort_values(by="Postal_Group")
        .reset_index(drop=True)
    )

    rows = []

    half = (len(postal_summary) + 1) // 2

    for i in range(half):

        left_postal = postal_summary.iloc[i]["Postal_Group"]
        left_stops = postal_summary.iloc[i]["Στάσεις"]

        if i + half < len(postal_summary):
            right_postal = postal_summary.iloc[i + half]["Postal_Group"]
            right_stops = postal_summary.iloc[i + half]["Στάσεις"]
        else:
            right_postal = ""
            right_stops = ""

        rows.append([
            left_postal,
            left_stops,
            right_postal,
            right_stops
        ])

    print_table = pd.DataFrame(
        rows,
        columns=[
            "Postal Group",
            "Στάσεις",
            "Postal Group ",
            "Στάσεις "
        ]
    )

    st.dataframe(
        print_table,
        width="stretch"
    )

    # =====================================
    # Postal Filter
    # =====================================

    st.subheader(
        "🔎 Επιλογή Ταχυδρομικών Κωδικών"
    )

    postal_options = sorted(
        postal_summary["Postal_Group"]
    )

    selected_codes = st.multiselect(
        "Επίλεξε έναν ή περισσότερους ΤΚ",
        options=postal_options
    )

    if selected_codes:

        filtered = unique_stops[
            unique_stops["Postal_Group"].isin(
                selected_codes
            )
        ]

        tk_summary = (
            filtered.groupby("Postal_Group")
            .size()
            .reset_index(
                name="Σύνολο Στάσεων"
            )
            .sort_values(
                by="Postal_Group"
            )
        )

        st.subheader(
            "📮 Σύνολο Στάσεων ανά ΤΚ"
        )

        st.dataframe(
            tk_summary,
            width="stretch"
        )

        st.info(
            f"Συνολικές στάσεις επιλογής: {filtered.shape[0]}"
        )

        with st.expander(
            "📋 Δες τις διευθύνσεις"
        ):

            st.dataframe(
                filtered[
                    [
                        "Postal_Group",
                        "CsnName",
                        "CsnBuilding"
                    ]
                ],
                width="stretch"
            )

    # =====================================
    # EXPORT EXCEL
    # =====================================

    st.header("📥 Export Excel Report")

    total_shipments = df.shape[0]
    total_stops = unique_stops.shape[0]

    today = datetime.now().strftime(
        "%d-%m-%Y"
    )

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        over5.to_excel(
            writer,
            sheet_name="Group Deliveries",
            index=False,
            startrow=6
        )

        worksheet = writer.sheets[
            "Group Deliveries"
        ]

        worksheet.cell(
            row=1,
            column=1
        ).value = "ΑΕΡΟΠΟΡΙΚΑ"

        worksheet.cell(
            row=2,
            column=1
        ).value = "Ημερομηνία"

        worksheet.cell(
            row=2,
            column=2
        ).value = today

        worksheet.cell(
            row=3,
            column=1
        ).value = "Συνολικές Αποστολές"

        worksheet.cell(
            row=3,
            column=2
        ).value = total_shipments

        worksheet.cell(
            row=4,
            column=1
        ).value = "Μοναδικές Στάσεις"

        worksheet.cell(
            row=4,
            column=2
        ).value = total_stops

        postal_summary.to_excel(
            writer,
            sheet_name="Stops per TK",
            index=False
        )

    excel_data = output.getvalue()

    filename = (
        f"delivery_report_AIR_{today}.xlsx"
    )

    st.download_button(
        label="📥 Κατέβασε Excel Report",
        data=excel_data,
        file_name=filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

else:
    st.info(
        "⬆ Ανέβασε AIR Excel αρχεία για να ξεκινήσει το report."
    )