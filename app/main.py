import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Ordonnanceur Ferroviaire Expert", layout="wide")
st.title("🚉 Ordonnancement Multi-Équipes avec Diagnostic")

# --- FONCTIONS UTILITAIRES ---
def format_td(td):
    """Formatte proprement les Timedelta en HH:MM."""
    if pd.isna(td) or isinstance(td, str): return td
    ts = int(td.total_seconds())
    return f"{(ts // 3600):02d}:{(ts % 3600 // 60):02d}"

def to_td(series):
    """Conversion robuste vers Timedelta."""
    return pd.to_timedelta(series.astype(str).str.strip(), errors='coerce')

def est_dans_roulement(heure_debut, heure_fin, roulements):
    """Vérifie si le créneau de travail est inclus dans l'un des roulements de l'équipe."""
    for r_debut, r_fin in roulements:
        # Cas standard
        if r_debut < r_fin:
            if heure_debut >= r_debut and heure_fin <= r_fin:
                return True
        else: # Cas passage de minuit (ex: 18h à 00h)
            if heure_debut >= r_debut or heure_fin <= r_fin:
                return True
    return False

# --- CONFIGURATION DES ROULEMENTS ---
ROULEMENTS = {
    "Equipe J": [ (pd.Timedelta("06:00:00"), pd.Timedelta("14:00:00")), 
                  (pd.Timedelta("14:00:00"), pd.Timedelta("22:00:00")) ],
    "Equipe L": [ (pd.Timedelta("06:00:00"), pd.Timedelta("10:20:00")), 
                  (pd.Timedelta("18:00:00"), pd.Timedelta("24:00:00")) ],
    "Equipe 3": [ (pd.Timedelta("06:00:00"), pd.Timedelta("09:30:00")), 
                  (pd.Timedelta("16:00:00"), pd.Timedelta("20:00:00")) ]
}

upload_file = st.file_uploader("Charger le fichier Excel", type=["xlsx"])

if upload_file:
    excel_data = pd.read_excel(upload_file, sheet_name=None, engine='openpyxl')
    data_norm = {k.strip().lower(): v for k, v in excel_data.items()}
    
    if "ligne j" in data_norm and "ligne l" in data_norm:
        # 1. Fusion et Préparation
        df_j = data_norm["ligne j"].copy()
        df_j['ligne originel'] = 'J'
        df_l = data_norm["ligne l"].copy()
        df_l['ligne originel'] = 'L'
        all_trains = pd.concat([df_j, df_l], ignore_index=True)

        if 'nb' in all_trains.columns:
            all_trains = all_trains.rename(columns={'nb': 'Nombre de voiture'})
        
        all_trains["arr_eff_td"] = to_td(all_trains["arrivée effective"])
        all_trains["dep_eff_td"] = to_td(all_trains["départ effectif"])
        
        mask_midnight = all_trains["dep_eff_td"] < all_trains["arr_eff_td"]
        all_trains.loc[mask_midnight, "dep_eff_td"] += pd.Timedelta(days=1)
        all_trains = all_trains.dropna(subset=["arr_eff_td", "dep_eff_td"]).sort_values("arr_eff_td")

        # 2. Paramètres
        all_trains['temps requis'] = all_trains['type'].apply(lambda x: 6 if "50000" in str(x) else 7)
        all_trains['écart(départ effectif-arrivée effectif)'] = (all_trains['dep_eff_td'] - all_trains['arr_eff_td']).dt.total_seconds() / 60
        
        all_trains["notre_arrivée"] = pd.Series([pd.NaT] * len(all_trains), dtype='timedelta64[ns]')
        all_trains["notre_départ"] = pd.Series([pd.NaT] * len(all_trains), dtype='timedelta64[ns]')
        all_trains["statut équipe"] = ""
        all_trains["commentaire"] = ""

        dispo = {k: pd.Timedelta(seconds=0) for k in ROULEMENTS.keys()}
        trajet = pd.Timedelta(minutes=1)

        # 3. Logique d'ordonnancement avec Diagnostic Séparé
        for idx, row in all_trains.iterrows():
            duree_td = pd.Timedelta(minutes=row['temps requis'])
            priorite = ["Equipe J", "Equipe L", "Equipe 3"] if row['ligne originel'] == 'J' else ["Equipe L", "Equipe J", "Equipe 3"]
            
            if row['écart(départ effectif-arrivée effectif)'] < row['temps requis']:
                all_trains.at[idx, "statut équipe"] = "À SUPPRIMER"
                all_trains.at[idx, "commentaire"] = f"Escale trop courte ({row['écart(départ effectif-arrivée effectif)']} min)"
                continue

            success = False
            motifs_rejet = []

            for eq in priorite:
                # Vérification Créneau Horaire
                if not est_dans_roulement(row["arr_eff_td"], row["arr_eff_td"] + duree_td, ROULEMENTS[eq]):
                    motifs_rejet.append(f"{eq}: Hors créneau")
                    continue
                
                # Vérification Disponibilité
                debut_possible = max(row["arr_eff_td"], dispo[eq] + trajet)
                fin_possible = debut_possible + duree_td
                
                if fin_possible > row["dep_eff_td"]:
                    motifs_rejet.append(f"{eq}: Occupée (déborderait à {format_td(fin_possible)})")
                    continue
                
                # Si OK
                all_trains.at[idx, "statut équipe"] = eq
                all_trains.at[idx, "notre_arrivée"] = debut_possible
                all_trains.at[idx, "notre_départ"] = fin_possible
                dispo[eq] = fin_possible
                success = True
                break
            
            if not success:
                all_trains.at[idx, "statut équipe"] = "À SUPPRIMER"
                all_trains.at[idx, "commentaire"] = " | ".join(motifs_rejet)

        # 4. Écart travail et Pauses
        all_trains['écart(départ-arrivée)'] = (all_trains['notre_départ'] - all_trains['notre_arrivée']).dt.total_seconds() / 60
        pauses_info = []

        for eq in ["Equipe J", "Equipe L"]:
            df_eq = all_trains[all_trains["statut équipe"] == eq].copy()
            if len(df_eq) > 1:
                df_eq['trou'] = (df_eq['notre_arrivée'].shift(-1) - df_eq['notre_départ']).dt.total_seconds() / 60
                
                # Filtre spécifique J : après 10:20
                if eq == "Equipe J":
                    possible = df_eq[(df_eq['trou'] >= 60) & (df_eq['notre_départ'] >= pd.Timedelta("10:20:00"))]
                else:
                    possible = df_eq[df_eq['trou'] >= 60]
                
                if not possible.empty:
                    idx_p = possible['trou'].idxmax()
                    all_trains.at[idx_p, "commentaire"] += " [PAUSE 1H]"
                    pauses_info.append({"Équipe": eq, "Heure": format_td(all_trains.at[idx_p, 'notre_départ']), "Détail": "Plus grand créneau libre"})

        # 5. Finalisation Affichage
        df_final = all_trains.copy()
        df_final["Arrivée effective"] = df_final["arr_eff_td"].apply(format_td)
        df_final["départ effectif"] = df_final["dep_eff_td"].apply(format_td)
        df_final["arrivée"] = df_final["notre_arrivée"].apply(format_td)
        df_final["départ"] = df_final["notre_départ"].apply(format_td)
        
        cols = ["type", "Nombre de voiture", "opération", "train", "Arrivée effective", "départ effectif", "écart(départ effectif-arrivée effectif)", "arrivée", "départ", "temps requis", "écart(départ-arrivée)", "ligne originel", "statut équipe", "commentaire"]
        df_display = df_final[[c for c in cols if c in df_final.columns]]

        # --- ONGLETS ---
        tabs = st.tabs(["Global", "Équipe 1 (J)", "Équipe 2 (L)", "Équipe 3", "À SUPPRIMER", "Pauses"])
        tabs[0].dataframe(df_display)
        tabs[1].dataframe(df_display[df_display["statut équipe"] == "Equipe J"])
        tabs[2].dataframe(df_display[df_display["statut équipe"] == "Equipe L"])
        tabs[3].dataframe(df_display[df_display["statut équipe"] == "Equipe 3"])
        tabs[4].dataframe(df_display[df_display["statut équipe"] == "À SUPPRIMER"])
        tabs[5].table(pauses_info)

        # --- EXPORTS ---
        # 1. Rapport de gestion (Complet)
        out_full = BytesIO()
        with pd.ExcelWriter(out_full, engine='openpyxl') as w:
            df_display.to_excel(w, sheet_name="Rapport Global", index=False)
        
        # 2. Planning Terrain (Nettoyé)
        out_clean = BytesIO()
        with pd.ExcelWriter(out_clean, engine='openpyxl') as w:
            for eq in ["Equipe J", "Equipe L", "Equipe 3"]:
                subset = df_display[df_display["statut équipe"] == eq]
                subset.to_excel(w, sheet_name=eq, index=False)
            df_display[df_display["statut équipe"] == "À SUPPRIMER"].to_excel(w, sheet_name="Supprimés", index=False)

        c1, c2 = st.columns(2)
        c1.download_button("📥 Télécharger Rapport de Gestion", out_full.getvalue(), "rapport_expert.xlsx")
        c2.download_button("📥 Télécharger Planning Terrain Nettoyé", out_clean.getvalue(), "planning_agents.xlsx")