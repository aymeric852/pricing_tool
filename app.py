import math
import streamlit as st
st.set_page_config(layout="wide")
import pandas as pd
import plotly.express as px
import importlib.metadata
import streamlit
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font

# ==============================
# 0) HEADER AVEC LOGO + TITRE
# ==============================
col_logo, col_title = st.columns([2, 3])
with col_logo:
    st.image("logo.png", use_container_width=False, width=480)  # Mets ton logo dans ton répertoire
with col_title:
    st.title("🧺 Outil de pricing — complet (kits, logistique & finance)")
    st.write("Kits + extras, blanchisserie, amortissements, logistique vélo, finance, marge & export Excel.")

# ==============================
# 0 bis) PARAMÈTRES DE RÉFÉRENCE
# ==============================
SEMAINES_PAR_MOIS = 4
JOURS_PAR_SEMAINE = 7
JOURS_PAR_AN = 365
SEMAINES_PAR_AN = 52

# ==============================
# STRUCTURE GÉNÉRALE : 2 COLONNES
# ==============================
col_inputs, col_outputs = st.columns([1, 1])

# ==============================
# 1 à 9) INPUTS À GAUCHE
# ==============================
with col_inputs:

    # 1) Kits de base
    with st.expander("🛏️ Choix du kit de base", expanded=True):
        kits_base = {
            "Kit King":   {"Taie d'oreiller": 2, "Drap plat King": 1, "Housse de couette King": 1},
            "Kit Double": {"Taie d'oreiller": 2, "Drap plat Double": 1, "Housse de couette Queen": 1},
            "Kit Simple": {"Taie d'oreiller": 1, "Drap plat Simple": 1, "Housse de couette Simple": 1},
        }
        kit_choisi = st.radio("Choisis un kit :", list(kits_base.keys()))
        composition = kits_base[kit_choisi].copy()

    # 2) Tarifs blanchisserie (par défaut à la pièce)
    tarifs = {
        "Taie d'oreiller": 0.5,
        "Drap plat King": 1.5,
        "Drap plat Double": 1.3,
        "Drap plat Simple": 1.0,
        "Housse de couette King": 2.5,
        "Housse de couette Queen": 2.3,
        "Housse de couette Simple": 2.0,
        "Grande serviette (70x140)": 1.5,
        "Petite serviette (50x100)": 1.0,
        "Tapis de bain": 0.8,
        "Torchon": 0.3
    }

    # 3) Poids unitaires
    with st.expander("⚖️ Poids unitaires (éditables)", expanded=False):
        poids_unit = {}
        defaults_poids = {
            "Taie d'oreiller": 0.15,
            "Drap plat King": 0.90,
            "Drap plat Double": 0.75,
            "Drap plat Simple": 0.55,
            "Housse de couette King": 1.10,
            "Housse de couette Queen": 0.95,
            "Housse de couette Simple": 0.75,
            "Grande serviette (70x140)": 0.50,
            "Petite serviette (50x100)": 0.30,
            "Tapis de bain": 0.40,
            "Torchon": 0.15
        }
        cols = st.columns(2)
        for i, art in enumerate(defaults_poids):
            with cols[i % 2]:
                poids_unit[art] = st.number_input(f"{art} (kg)", min_value=0.0, step=0.01, value=float(defaults_poids[art]))

    # 4) Extras
    with st.expander("➕ Ajouter des extras", expanded=False):
        extras = {}
        for article in ["Grande serviette (70x140)", "Petite serviette (50x100)", "Tapis de bain", "Torchon"]:
            qte = st.number_input(f"{article} (quantité)", min_value=0, step=1, value=0)
            if qte > 0:
                extras[article] = qte
        for article, qte in extras.items():
            composition[article] = composition.get(article, 0) + qte

    # 5) Blanchisserie
    with st.expander("🧾 Blanchisserie : mode de facturation", expanded=False):
        mode_facturation = st.radio("Choisir le mode :", ["Au kilo", "À la pièce"])
        poids_kit_calcule = sum(poids_unit.get(a, 0) * qte for a, qte in composition.items())
        cout_blanchisserie = 0.0
        if mode_facturation == "Au kilo":
            prix_kilo = st.number_input("Prix blanchisserie au kilo (€)", min_value=0.0, step=0.1, value=0.0)
            poids_kit = st.number_input(f"Poids total du {kit_choisi} (kg)", min_value=0.0, step=0.1, value=float(round(poids_kit_calcule, 2)))
            cout_blanchisserie = prix_kilo * poids_kit
        else:
            with st.expander("Tarifs à la pièce (éditables)"):
                for art in tarifs:
                    tarifs[art] = st.number_input(f"{art} (€ / pièce)", min_value=0.0, step=0.1, value=float(tarifs[art]))
            cout_blanchisserie = sum(composition.get(a, 0) * tarifs.get(a, 0) for a in composition)

    # 6) Autres coûts généraux
    with st.expander("⚙️ Autres coûts généraux", expanded=False):
        salaire_horaire = st.number_input("Salaire horaire MO interne (€ / h)", min_value=0.0, step=0.5, value=0.0)
        minutes_MO_par_kit = st.number_input("Main d'œuvre directe (minutes / kit)", min_value=0, step=1, value=0)
        autres_couts = {
            "Énergie": st.number_input("Énergie (€ / kit)", min_value=0.0, step=0.1, value=0.0),
            "Consommables": st.number_input("Consommables (€ / kit)", min_value=0.0, step=0.1, value=0.0),
            "Autres frais": st.number_input("Autres frais (€ / kit)", min_value=0.0, step=0.1, value=0.0),
        }

    # 7) Amortissements
    with st.expander("📦 Amortissement kit & emballage", expanded=False):
        prix_kit = st.number_input("Prix d'achat du kit (€)", min_value=0.0, step=0.1, value=0.0)
        nb_uses_kit = st.number_input("Durée d'amortissement du kit (utilisations)", min_value=1, step=1, value=50)
        cout_amorti_kit = prix_kit / nb_uses_kit
        prix_emballage = st.number_input("Prix emballage (€)", min_value=0.0, step=0.1, value=0.0)
        nb_uses_emballage = st.number_input("Durée amortissement emballage (utilisations)", min_value=1, step=1, value=50)
        cout_amorti_emballage = prix_emballage / nb_uses_emballage
        cout_MO_directe_par_kit = salaire_horaire * (minutes_MO_par_kit / 60.0)

    # 8) Logistique
    with st.expander("🚚 Logistique vélo cargo", expanded=False):
        mode_logistique = st.radio("Mode de financement :", ["Location", "Achat"])
        nb_points_relais = st.number_input("Nombre de points relais", min_value=1, step=1, value=10)
        kits_par_semaine = st.number_input("Kits livrés / semaine", min_value=1, step=1, value=700)
        kits_par_jour = kits_par_semaine / JOURS_PAR_SEMAINE
        kits_par_tour = st.number_input("Kits par tour", min_value=1, step=1, value=15)
        temps_tour_h = st.number_input("Temps d'une tournée (h)", min_value=0.1, step=0.1, value=3.0)
        heures_max_coursier = st.number_input("Heures max coursier / jour", min_value=1.0, step=0.5, value=6.0)
        commission_point_relais = st.number_input("Commission relais (€ / kit)", min_value=0.0, step=0.1, value=1.0)
        salaire_coursier = st.number_input("Salaire coursier (€ / h)", min_value=0.0, step=0.5, value=12.0)

        tours_total_jour = kits_par_jour / kits_par_tour if kits_par_tour > 0 else 0
        heures_necessaires_total_jour = tours_total_jour * temps_tour_h

        capacite_par_velo_par_jour = kits_par_tour * (heures_max_coursier / temps_tour_h) if temps_tour_h > 0 else 0
        velos_capacite = kits_par_jour / capacite_par_velo_par_jour if capacite_par_velo_par_jour > 0 else 0
        velos_temps = heures_necessaires_total_jour / heures_max_coursier if heures_max_coursier > 0 else 0
        nb_velos = max(velos_capacite, velos_temps)
        tours_par_velo_par_jour = tours_total_jour / nb_velos if nb_velos > 0 else 0
        kits_moyen_par_point = kits_par_semaine / nb_points_relais if nb_points_relais > 0 else 0
        poids_total_semaine = poids_kit_calcule * kits_par_semaine

        if mode_logistique == "Location":
            loyer_mensuel_velo = st.number_input("Loyer mensuel par vélo (€)", min_value=0.0, step=10.0, value=300.0)
            loyer_jour_par_velo = loyer_mensuel_velo / 30.0
        else:
            prix_velo = st.number_input("Prix d'achat d'un vélo (€)", min_value=0.0, step=50.0, value=8000.0)
            amort_annees = st.number_input("Durée d'amortissement (années)", min_value=1, step=1, value=2)
            entretien_annuel = st.number_input("Entretien annuel par vélo (€)", min_value=0.0, step=10.0, value=500.0)
            loyer_jour_par_velo = (prix_velo / (amort_annees * JOURS_PAR_AN)) + (entretien_annuel / JOURS_PAR_AN)

    # 9) Finance
    with st.expander("💰 Finance, taxes et loyer", expanded=False):
        colF, colG = st.columns(2)
        with colF:
            loyer_mensuel_local = st.number_input("Loyer du local (€ / mois)", min_value=0.0, step=10.0, value=0.0)
            taxe_fonciere_annuelle = st.number_input("Taxe foncière (€ / an)", min_value=0.0, step=10.0, value=0.0)
            charges_variables_mensuelles = st.number_input("Charges variables (€ / mois)", min_value=0.0, step=1.0, value=0.0)
        with colG:
            taux_interet_pct = st.number_input("Taux d'intérêt annuel (%)", min_value=0.0, step=0.1, value=0.0)
            multiple_stock = st.number_input("Multiple de stock (x kits/semaine)", min_value=0.0, step=0.1, value=2.2)

# ==============================
# 10 à 14) OUTPUTS À DROITE
# ==============================
with col_outputs:

    # ==============================
    # 10) CALCUL FINAL & DÉTAILS
    # ==============================
    details = []
    cout_total = 0.0

    # Blanchisserie
    details.append({"Poste": "Blanchisserie", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(cout_blanchisserie, 4)})
    cout_total += cout_blanchisserie

    # Détail des articles (si à la pièce)
    if mode_facturation == "À la pièce":
        for art, qte in composition.items():
            prix_unit = tarifs.get(art, 0.0)
            sous_total = prix_unit * qte
            details.append({"Poste": f"• {art}", "Quantité": qte, "Prix unitaire (€)": prix_unit, "Sous-total (€)": round(sous_total, 4)})

    # Amortissements & MO directe
    details.append({"Poste": "Amortissement kit", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(cout_amorti_kit, 4)})
    details.append({"Poste": "Amortissement emballage", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(cout_amorti_emballage, 4)})
    details.append({"Poste": "MO directe (par kit)", "Quantité": f"{minutes_MO_par_kit} min", "Prix unitaire (€)": salaire_horaire, "Sous-total (€)": round(cout_MO_directe_par_kit, 4)})
    cout_total += (cout_amorti_kit + cout_amorti_emballage + cout_MO_directe_par_kit)

    # Autres coûts généraux (€/kit)
    for poste, montant in autres_couts.items():
        details.append({"Poste": poste, "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(montant, 4)})
        cout_total += montant

    # Logistique
    cout_coursiers_total = salaire_coursier * heures_necessaires_total_jour
    cout_velos_total = loyer_jour_par_velo * nb_velos
    cout_logistique_par_kit = ((cout_coursiers_total + cout_velos_total) / kits_par_jour) + commission_point_relais if kits_par_jour > 0 else 0.0
    details.append({"Poste": "Logistique (par kit)", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(cout_logistique_par_kit, 4)})
    cout_total += cout_logistique_par_kit

    # Finance / Taxes / Loyer
    kits_par_mois = kits_par_semaine * SEMAINES_PAR_MOIS
    capital_stock = prix_kit * kits_par_semaine * multiple_stock
    interets_par_kit = ((taux_interet_pct/100.0) * capital_stock / SEMAINES_PAR_AN) / kits_par_semaine if kits_par_semaine > 0 else 0.0
    charges_variables_par_kit = (charges_variables_mensuelles / kits_par_mois) if kits_par_mois > 0 else 0.0
    loyer_par_kit = (loyer_mensuel_local / kits_par_mois) if kits_par_mois > 0 else 0.0
    taxe_fonciere_par_kit = (taxe_fonciere_annuelle / (kits_par_semaine * SEMAINES_PAR_AN)) if kits_par_semaine > 0 else 0.0

    details.append({"Poste": "Loyer local (par kit)", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(loyer_par_kit, 4)})
    details.append({"Poste": "Taxe foncière (par kit)", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(taxe_fonciere_par_kit, 4)})
    details.append({"Poste": "Charges variables (par kit)", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(charges_variables_par_kit, 4)})
    details.append({"Poste": "Intérêts sur stock (par kit)", "Quantité": "-", "Prix unitaire (€)": "-", "Sous-total (€)": round(interets_par_kit, 4)})
    cout_total += (loyer_par_kit + taxe_fonciere_par_kit + charges_variables_par_kit + interets_par_kit)

    df_details = pd.DataFrame(details)
    df_resume = pd.DataFrame([{
        "Kit": kit_choisi,
        "Poids kit estimé (kg)": round(poids_kit_calcule, 3),
        "Coût total (€)": round(cout_total, 4)
    }])

    # ==============================
    # 11) MARGE & PRIX FINAL
    # ==============================
    st.markdown("## 📈 Marge & prix de vente")
    marge_pct = st.number_input("Marge attendue (%)", min_value=0.0, step=0.5, value=0.0)
    prix_vente_conseille = (cout_total / (1 - marge_pct/100.0)) if marge_pct < 100 else float('inf')
    marge_eur = prix_vente_conseille - cout_total if prix_vente_conseille != float('inf') else float('inf')

    # Bloc visuel
    st.markdown(
        f"""
        <div style="padding:18px;border-radius:16px;background:#0b5; color:white; text-align:center;">
            <div style="font-size:22px; font-weight:700;">💰 PRIX FINAL (avec marge)</div>
            <div style="font-size:40px; font-weight:800; margin-top:6px;">
                {'∞' if prix_vente_conseille==float('inf') else f"{prix_vente_conseille:.2f} €"}
            </div>
            <div style="font-size:16px; opacity:0.9; margin-top:4px;">
                Coût total: {cout_total:.2f} € &nbsp;•&nbsp; Marge: {'∞' if prix_vente_conseille==float('inf') else f'{marge_eur:.2f} €'} ({marge_pct:.1f}%)
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    # ==============================
    # 12) TABLEAUX & METRICS (réorganisé)
    # ==============================
    st.subheader("📊 Synthèse")
    colA, colB = st.columns([2, 1])

    with colA:
        st.markdown("**📋 Détails du kit**")
        st.dataframe(df_details, use_container_width=True)

    with colB:
        st.markdown("**📐 Indicateurs logistiques**")
        st.metric("Kits moyens / point (semaine)", round(kits_moyen_par_point, 2))
        st.metric("Tours total / jour", round(tours_total_jour, 2))
        st.metric("Tours / vélo / jour", round(tours_par_velo_par_jour, 2))
        st.metric("Capacité vélo / jour (kits)", round(capacite_par_velo_par_jour, 2))
        st.metric("Vélos nécessaires", round(nb_velos, 2))

        st.markdown("**💰 Coût total du kit**")
        st.write(f"**{cout_total:.2f} €**")

    # ==============================
    # 13) CAMEMBERT
    # ==============================
    st.subheader("📊 Répartition du coût par kit")
    composition_pie = {
        "Blanchisserie": cout_blanchisserie,
        "Amort. kit": cout_amorti_kit,
        "Amort. emballage": cout_amorti_emballage,
        "MO directe": cout_MO_directe_par_kit,
        "Autres coûts": sum(autres_couts.values()),
        "Logistique": cout_logistique_par_kit,
        "Loyer": loyer_par_kit,
        "Taxe foncière": taxe_fonciere_par_kit,
        "Charges variables": charges_variables_par_kit,
        "Intérêts": interets_par_kit
    }
    df_pie = pd.DataFrame({"Poste": list(composition_pie.keys()), "Montant": list(composition_pie.values())})
    fig = px.pie(df_pie, names="Poste", values="Montant", hole=0.35)
    st.plotly_chart(fig, use_container_width=True)

    # ==============================
    # 14) EXPORT EXCEL — 8 ONGLETs + MISE EN FORME
    # ==============================
    df_params_tarifs = pd.DataFrame(list(tarifs.items()), columns=["Article", "Tarif (€)"])
    df_params_poids = pd.DataFrame(list(poids_unit.items()), columns=["Article", "Poids unitaire (kg)"])
    df_params_log = pd.DataFrame([{
        "Mode logistique": mode_logistique,
        "Points relais": nb_points_relais,
        "Kits/semaine": kits_par_semaine,
        "Kits/jour (auto)": round(kits_par_jour, 2),
        "Kits moyens / point (semaine)": round(kits_moyen_par_point, 2),
        "Kits par tour": kits_par_tour,
        "Temps d'une tournée (h)": temps_tour_h,
        "Tours total / jour": tours_total_jour,
        "Tours / vélo / jour": tours_par_velo_par_jour,
        "Capacité vélo / jour (kits)": capacite_par_velo_par_jour,
        "Heures nécessaires / jour": heures_necessaires_total_jour,
        "Heures max / coursier": heures_max_coursier,
        "Vélos (capacité)": velos_capacite,
        "Vélos (temps)": velos_temps,
        "Vélos nécessaires": nb_velos,
        "Coût vélo / jour / vélo (€)": round(loyer_jour_par_velo, 2),
        "Poids total / semaine (kg)": round(poids_total_semaine, 2),
        "Logistique / kit (€)": round(cout_logistique_par_kit, 4)
    }])
    df_params_finance = pd.DataFrame([{
        "Loyer mensuel local (€)": loyer_mensuel_local,
        "Taxe foncière annuelle (€)": taxe_fonciere_annuelle,
        "Charges variables mensuelles (€)": charges_variables_mensuelles,
        "Charges variables / kit (€)": round(charges_variables_par_kit, 4),
        "Taux intérêt annuel (%)": taux_interet_pct,
        "Multiple de stock (x kits/semaine)": multiple_stock,
        "Capital stock (€)": round(capital_stock, 2),
        "Intérêts / kit (€)": round(interets_par_kit, 4),
        "Loyer / kit (€)": round(loyer_par_kit, 4),
        "Taxe foncière / kit (€)": round(taxe_fonciere_par_kit, 4),
        "Marge attendue (%)": marge_pct,
        "Prix de vente conseillé (€)": "∞" if prix_vente_conseille==float('inf') else round(prix_vente_conseille, 4),
        "Marge €/kit": "∞" if prix_vente_conseille==float('inf') else round(marge_eur, 4)
    }])
    df_params_generaux = pd.DataFrame([{
        "Salaire horaire MO interne (€)": salaire_horaire,
        "MO directe (min/kit)": minutes_MO_par_kit,
        "Prix kit (€)": prix_kit,
        "Uses kit": nb_uses_kit,
        "Amort. kit €/kit": round(cout_amorti_kit, 4),
        "Prix emballage (€)": prix_emballage,
        "Uses emballage": nb_uses_emballage,
        "Amort. emballage €/kit": round(cout_amorti_emballage, 4),
        "Salaire coursier (€ / h)": salaire_coursier
    }])

    # 🔎 NOUVEL ONGLET : LOGISTIQUE DÉTAILLÉE
    df_params_log_detail = pd.DataFrame([{
        "Points relais": nb_points_relais,
        "Kits/semaine": kits_par_semaine,
        "Kits/jour": round(kits_par_jour, 2),
        "Kits par tour (par vélo)": kits_par_tour,
        "Temps d'une tournée (h)": temps_tour_h,
        "Heures max / coursier / jour": heures_max_coursier,
        "Salaire coursier (€/h)": salaire_coursier,
        "Commission relais (€/kit)": commission_point_relais,
        "Mode financement vélo": mode_logistique,
        "Loyer/jour/velo ou Amort+j/velo (€)": round(loyer_jour_par_velo, 2),
        "Tours total / jour (ceil)": tours_total_jour,
        "Heures nécessaires totales / jour": heures_necessaires_total_jour,
        "Tours / vélo / jour (floor)": tours_par_velo_par_jour,
        "Capacité / vélo / jour (kits)": capacite_par_velo_par_jour,
        "Nb vélos (par capacité)": velos_capacite,
        "Nb vélos (par temps)": velos_temps,
        "Nb vélos retenu": nb_velos,
        "Coût coursiers total / jour (€)": round(cout_coursiers_total, 2),
        "Coût vélos total / jour (€)": round(cout_velos_total, 2),
        "Logistique / kit (€)": round(cout_logistique_par_kit, 4),
    }])

    excel_file = "resultat_kit.xlsx"
    if st.button("📥 Exporter vers Excel"):
        with pd.ExcelWriter(excel_file, engine="openpyxl") as writer:
            df_resume.to_excel(writer, index=False, sheet_name="Résumé")
            df_details.to_excel(writer, index=False, sheet_name="Détails kit")
            df_params_tarifs.to_excel(writer, index=False, sheet_name="Paramètres tarifs")
            df_params_poids.to_excel(writer, index=False, sheet_name="Paramètres poids")
            df_params_log.to_excel(writer, index=False, sheet_name="Paramètres logistique")
            df_params_finance.to_excel(writer, index=False, sheet_name="Paramètres finance")
            df_params_generaux.to_excel(writer, index=False, sheet_name="Paramètres généraux")
            df_params_log_detail.to_excel(writer, index=False, sheet_name="Logistique détaillée")

        wb = load_workbook(excel_file)
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            if ws.max_row >= 1:
                for cell in ws[1]:
                    cell.font = Font(bold=True)
            for col in ws.columns:
                max_length = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    try:
                        max_length = max(max_length, len(str(cell.value)))
                    except Exception:
                        pass
                ws.column_dimensions[col_letter].width = max_length + 2
        wb.save(excel_file)
        st.success(f"✅ Fichier exporté avec succès : {excel_file}")
