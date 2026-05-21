"""
app.py — Plateforme SEIRICH UniLaSalle
Un PDF chargé → 3 extractions simultanées : Produit · Composition · Substance
Lance avec : streamlit run app.py
"""

import json
import os
import sys
import time
from pathlib import Path

import streamlit as st

sys.path.insert(0, str(Path(__file__).parent))
from extractor import process_pdf, map_extraction_to_rows, GROQ_MODELS
from extractor_produit import extraire_produit, preparer_ligne_produit
from extractor_substance import extraire_substance
from excel_builder import build_excel_complet

st.set_page_config(
    page_title="Plateforme SEIRICH UniLaSalle",
    layout="wide",
    initial_sidebar_state="expanded",
)

def afficher_logo():
    logo_path = "logo_unilasalle.jpg"
    if os.path.exists(logo_path):
        st.sidebar.image(logo_path, use_container_width=True)
    else:
        st.sidebar.warning("⚠️ Fichier logo_unilasalle.jpg introuvable.")

afficher_logo()

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;600&family=DM+Sans:wght@300;400;500&display=swap');
html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }
.stApp { background: #111318; color: #e0e0e0; }
h1 { font-family: 'JetBrains Mono', monospace; color: #4fc3f7; font-size: 28px; letter-spacing: -0.5px; margin-bottom: 4px; }
h2, h3 { color: #cfd8dc; font-weight: 400; }
[data-testid="stSidebar"] { background: #0d0f14; border-right: 1px solid #1e2129; }
[data-testid="stSidebar"] .stMarkdown p { color: #90a4ae; font-size: 13px; }
.stButton > button { background: linear-gradient(135deg, #0288d1, #0097a7); color: white; border: none; border-radius: 4px; font-family: 'JetBrains Mono', monospace; font-size: 13px; font-weight: 600; letter-spacing: 0.3px; padding: 8px 16px; transition: all 0.2s; }
.stButton > button:hover { background: linear-gradient(135deg, #039be5, #00acc1); transform: translateY(-1px); }
.stButton > button:disabled { background: #1e2129; color: #546e7a; }
.stProgress > div > div { background: linear-gradient(90deg, #0288d1, #00bcd4); }
.kpi { background: #1a1e26; border: 1px solid #263238; border-left: 3px solid #0288d1; padding: 12px 16px; border-radius: 4px; margin: 4px 0; }
.kpi .k-label { font-size: 10px; color: #546e7a; text-transform: uppercase; letter-spacing: 1.5px; font-family: 'JetBrains Mono', monospace; }
.kpi .k-value { font-size: 28px; color: #4fc3f7; font-family: 'JetBrains Mono', monospace; font-weight: 600; line-height: 1.1; }
.badge-danger { background: #2d1515; border: 1px solid #b71c1c; color: #ef5350; padding: 1px 7px; border-radius: 2px; font-size: 10px; font-family: 'JetBrains Mono', monospace; margin: 2px; display: inline-block; }
.badge-warn { background: #2d2100; border: 1px solid #e65100; color: #ff9800; padding: 1px 7px; border-radius: 2px; font-size: 10px; font-family: 'JetBrains Mono', monospace; margin: 2px; display: inline-block; }
.badge-ok { background: #0d2b1a; border: 1px solid #1b5e20; color: #66bb6a; padding: 1px 7px; border-radius: 2px; font-size: 10px; font-family: 'JetBrains Mono', monospace; margin: 2px; display: inline-block; }
.badge-info { background: #0a1929; border: 1px solid #0277bd; color: #29b6f6; padding: 1px 7px; border-radius: 2px; font-size: 10px; font-family: 'JetBrains Mono', monospace; margin: 2px; display: inline-block; }
.badge-sgh { background: #1a0d2b; border: 1px solid #7b1fa2; color: #ce93d8; padding: 1px 7px; border-radius: 2px; font-size: 10px; font-family: 'JetBrains Mono', monospace; margin: 2px; display: inline-block; }
.log-box { background: #080a0e; border: 1px solid #1a1e26; border-radius: 4px; padding: 12px; font-family: 'JetBrains Mono', monospace; font-size: 11px; color: #78909c; max-height: 260px; overflow-y: auto; line-height: 1.6; }
.file-item { background: #1a1e26; border: 1px solid #263238; padding: 6px 12px; border-radius: 3px; margin: 2px 0; font-family: 'JetBrains Mono', monospace; font-size: 11px; color: #b0bec5; }
.sep { border: 0; border-top: 1px solid #1e2129; margin: 16px 0; }
.streamlit-expanderHeader { color: #b0bec5 !important; font-family: 'DM Sans', sans-serif; }
</style>
""", unsafe_allow_html=True)

# SESSION STATE
for key, default in [
    ("res_produit",     []),
    ("res_composition", []),
    ("res_substance",   []),
    ("log_lines",       []),
    ("running",         False),
    ("template_bytes",  None),
]:
    if key not in st.session_state:
        st.session_state[key] = default

# SIDEBAR
with st.sidebar:
    st.markdown("## ⚙️ Configuration")
    api_key = st.text_input("Clé API Groq", type="password", placeholder="gsk_...", help="Gratuit sur console.groq.com → API Keys")
    model_choice = st.selectbox("Modèle Groq", list(GROQ_MODELS.keys()), format_func=lambda x: GROQ_MODELS[x], help="llama-3.3-70b-versatile recommandé.")
    st.markdown("---")
    st.markdown("**⚡ Paramètres batch**")
    delay = st.slider("Délai entre requêtes (s)", 0.5, 10.0, 2.5, 0.5, help="Évite le rate-limiting Groq.")
    max_chars = st.slider("Taille max texte (k)", 20, 120, 80, 5) * 1000
    st.markdown("---")
    st.markdown("**📋 Template SEIRICH Complet**")
    tmpl_upload = st.file_uploader("Tableau_type_SEIRICH_Complet.xlsx", type=["xlsx"])
    if tmpl_upload:
        st.session_state.template_bytes = tmpl_upload.read()
        dest = "/mnt/user-data/uploads/Tableau_type_SEIRICH_Complet.xlsx"
        os.makedirs(os.path.dirname(dest), exist_ok=True)
        with open(dest, "wb") as f:
            f.write(st.session_state.template_bytes)
        st.success("✓ Template chargé")
    st.markdown("---")
    st.markdown("<span style='font-size:11px;color:#37474f'>Projet 8 · UniLaSalle Beauvais<br>QHSE/RSE · 2025<br>Sigma-Aldrich, ThermoFisher, VWR,<br>Merck, Alfa Aesar, BASF, Dow…</span>", unsafe_allow_html=True)

# EN-TÊTE
st.markdown("# ⚗️ Plateforme SEIRICH — Extraction FDS")
st.markdown(f"<span style='color:#546e7a;font-size:13px'>Un PDF → <b style='color:#4fc3f7'>3 extractions simultanées</b> : 📦 Produit · ⚗️ Composition · 🧪 Substance</span>", unsafe_allow_html=True)
st.markdown("<hr class='sep'>", unsafe_allow_html=True)

# UPLOAD UNIQUE
col_up, col_kpi = st.columns([3, 1])
with col_up:
    st.markdown("### 📂 Importer les FDS")
    uploaded = st.file_uploader("Glisser-déposer les PDF (plusieurs simultanément)", type=["pdf"], accept_multiple_files=True, label_visibility="collapsed")
    if uploaded:
        for f in uploaded[:8]:
            sz = len(f.getvalue()) / 1024
            st.markdown(f"<div class='file-item'>📄 {f.name} <span style='color:#37474f'>({sz:.0f} ko)</span></div>", unsafe_allow_html=True)
        if len(uploaded) > 8:
            st.markdown(f"<div class='file-item' style='color:#37474f;font-style:italic'>… et {len(uploaded)-8} autre(s)</div>", unsafe_allow_html=True)

with col_kpi:
    n_p   = len(st.session_state.res_produit)
    n_c   = sum(len(r.get("substances", [])) for r in st.session_state.res_composition)
    n_cmr = sum(1 for r in st.session_state.res_composition for s in r.get("substances", []) if any(s.get(f"cmr_{x}_val1") for x in ("c","m","r")))
    n_err = sum(1 for lst in [st.session_state.res_produit, st.session_state.res_composition, st.session_state.res_substance] for r in lst if "_error" in r and r.get("_source") != "skip")
    st.markdown(f"<div class='kpi'><div class='k-label'>FDS traitées</div><div class='k-value'>{n_p}</div></div><div class='kpi'><div class='k-label'>Substances</div><div class='k-value'>{n_c}</div></div><div class='kpi'><div class='k-label'>CMR détectés</div><div class='k-value' style='color:#ef5350'>{n_cmr}</div></div><div class='kpi'><div class='k-label'>Erreurs</div><div class='k-value' style='color:#ff9800'>{n_err}</div></div>", unsafe_allow_html=True)

# BOUTONS
st.markdown("<hr class='sep'>", unsafe_allow_html=True)
b1, b2, b3, _ = st.columns([2, 2, 2, 4])
with b1:
    run_btn = st.button("▶  Lancer l'extraction", disabled=not uploaded or st.session_state.running, use_container_width=True)
with b2:
    if st.button("🗑  Réinitialiser", use_container_width=True):
        st.session_state.res_produit = []; st.session_state.res_composition = []; st.session_state.res_substance = []; st.session_state.log_lines = []
        st.rerun()
with b3:
    st.markdown(f"<span style='color:#37474f;font-size:11px;font-family:JetBrains Mono'>Fichiers chargés : {len(uploaded) if uploaded else 0}</span>", unsafe_allow_html=True)

# EXTRACTION : UN PDF → 3 EXTRACTIONS
if run_btn and uploaded:
    if not api_key:
        st.warning("⚠️ Pas de clé Groq — Produit ignoré, Composition en mode Regex.")
    st.session_state.res_produit = []; st.session_state.res_composition = []; st.session_state.res_substance = []; st.session_state.log_lines = []
    st.session_state.running = True
    progress = st.progress(0.0)
    status_txt = st.empty()
    log_box = st.empty()
    n_total = len(uploaded)

    for idx, uf in enumerate(uploaded):
        progress.progress(idx / n_total)
        status_txt.markdown(f"<span style='font-family:JetBrains Mono;font-size:12px;color:#4fc3f7'>[{idx+1}/{n_total}] {uf.name}</span>", unsafe_allow_html=True)
        pdf_bytes = uf.getvalue()

        # 1. PRODUIT
        st.session_state.log_lines.append(f"  📦 [{idx+1}] Produit en cours…")
        log_box.markdown(f"<div class='log-box'>{'<br>'.join(st.session_state.log_lines[-20:])}</div>", unsafe_allow_html=True)
        if api_key:
            r_p = extraire_produit(pdf_bytes, api_key=api_key, model=model_choice, filename=uf.name)
            if delay > 0: time.sleep(delay)
        else:
            r_p = {"_filename": uf.name, "_error": "Clé Groq absente", "_source": "skip"}
        st.session_state.res_produit.append(r_p)
        st.session_state.log_lines.append(f"  {'✓' if '_error' not in r_p or r_p.get('_source')=='skip' else '✗'} Produit : {r_p.get('nom') or '(ignoré)'}")

        # 2. COMPOSITION
        st.session_state.log_lines.append(f"  ⚗️ [{idx+1}] Composition en cours…")
        log_box.markdown(f"<div class='log-box'>{'<br>'.join(st.session_state.log_lines[-20:])}</div>", unsafe_allow_html=True)
        r_c = process_pdf(pdf_source=pdf_bytes, provider="groq" if api_key else "regex", api_key=api_key, model=model_choice, max_chars=max_chars, filename=uf.name)
        st.session_state.res_composition.append(r_c)
        nsub = len(r_c.get("substances", []))
        st.session_state.log_lines.append(f"  {'✓' if '_error' not in r_c else '✗'} Composition : {r_c.get('nom_produit','?')} — {nsub} substance(s)")
        if api_key and delay > 0: time.sleep(delay)

        # 3. SUBSTANCE
        st.session_state.log_lines.append(f"  🧪 [{idx+1}] Substance en cours…")
        log_box.markdown(f"<div class='log-box'>{'<br>'.join(st.session_state.log_lines[-20:])}</div>", unsafe_allow_html=True)
        r_s = extraire_substance(pdf_bytes, filename=uf.name)
        st.session_state.res_substance.append(r_s)
        st.session_state.log_lines.append(f"  {'✓' if '_error' not in r_s else '✗'} Substance : {r_s.get('nom','?')} | CAS {r_s.get('numero_cas','-')}")
        st.session_state.log_lines.append(f"  {'─'*40} [{idx+1}/{n_total} terminé]")
        log_box.markdown(f"<div class='log-box'>{'<br>'.join(st.session_state.log_lines[-20:])}</div>", unsafe_allow_html=True)

    progress.progress(1.0)
    status_txt.markdown(f"<span style='font-family:JetBrains Mono;font-size:12px;color:#66bb6a'>✓ Terminé — {n_total} FDS × 3 extractions</span>", unsafe_allow_html=True)
    st.session_state.running = False
    st.rerun()

# RÉSULTATS
has_results = bool(st.session_state.res_produit or st.session_state.res_composition or st.session_state.res_substance)
if has_results:
    st.markdown("<hr class='sep'>", unsafe_allow_html=True)
    st.markdown("### 📋 Résultats d'extraction")

    tab_p, tab_c, tab_s = st.tabs([
        f"📦  Produit ({len(st.session_state.res_produit)})",
        f"⚗️  Composition ({sum(len(r.get('substances',[])) for r in st.session_state.res_composition)} substances)",
        f"🧪  Substance ({len(st.session_state.res_substance)})",
    ])

    # TAB PRODUIT
    with tab_p:
        for res in st.session_state.res_produit:
            fname = res.get("_filename","—"); nom = res.get("nom") or fname
            ico = "⏭️" if res.get("_source")=="skip" else ("❌" if "_error" in res else "✅")
            with st.expander(f"{ico} {fname}  —  {nom}", expanded=False):
                if res.get("_source") == "skip": st.info("Extraction Produit ignorée (clé Groq absente)."); continue
                if "_error" in res: st.error(res["_error"]); continue
                c1, c2, c3 = st.columns([3, 2, 3])
                with c1:
                    st.markdown(f"**Fournisseur :** {res.get('fournisseur_nom') or '—'}")
                    st.caption(f"Date FDS : {res.get('date_revision') or '—'}")
                    st.caption(f"État physique : {res.get('etat_physique') or '—'}")
                    st.caption(f"Avertissement : {res.get('avertissement') or '—'}")
                with c2:
                    pictos = res.get("pictogrammes") or []
                    if pictos:
                        st.markdown(" ".join(f"<span class='badge-sgh'>{p}</span>" for p in pictos), unsafe_allow_html=True)
                    for label, key, unit_key, default_unit in [
                        ("Point éclair", "point_eclair_valeur", "point_eclair_unite", "°C"),
                        ("T° ébullition", "temp_ebullition_valeur", "temp_ebullition_unite", "°C"),
                        ("Tension vapeur", "tension_vapeur_valeur", "tension_vapeur_unite", "hPa"),
                    ]:
                        v = res.get(key)
                        if v: st.caption(f"{label} : {v} {res.get(unit_key, default_unit)}")
                with c3:
                    mhs = res.get("mentions_h") or []
                    codes_h = [m.get("code","") for m in mhs if isinstance(m,dict) and m.get("code")]
                    if codes_h:
                        badges = [f"<span class='{'badge-danger' if c.startswith('H3') else 'badge-warn'}'>{c}</span>" for c in codes_h[:8]]
                        if len(codes_h)>8: badges.append(f"<span class='badge-info'>+{len(codes_h)-8}</span>")
                        st.markdown(" ".join(badges), unsafe_allow_html=True)
                    cps = res.get("conseils_p") or []
                    p_codes = [c.get("code","") for c in cps if isinstance(c,dict)]
                    if p_codes: st.caption("P: "+"  ".join(p_codes[:6])+(f" +{len(p_codes)-6}" if len(p_codes)>6 else ""))
                if res.get("commentaires_supplementaires"):
                    st.caption(f"ℹ️ {res['commentaires_supplementaires'][:150]}")

    # TAB COMPOSITION
    with tab_c:
        for res in st.session_state.res_composition:
            fname = res.get("_filename","—"); nom = res.get("nom_produit") or fname; substs = res.get("substances",[])
            ico = "❌" if "_error" in res else ("⚠️" if "_warning" in res else "✅")
            with st.expander(f"{ico} {fname}  —  {nom}", expanded=False):
                if "_error" in res: st.error(res["_error"]); continue
                if "_warning" in res: st.warning(res["_warning"])
                mc = st.columns(4)
                mc[0].caption(f"Source : {res.get('_source','?')}")
                mc[1].caption(f"Fournisseur : {res.get('fournisseur') or '—'}")
                mc[2].caption(f"Réf : {res.get('reference_produit') or '—'}")
                mc[3].caption(f"Type : {res.get('type_document','?')}")
                st.markdown("<hr class='sep'>", unsafe_allow_html=True)
                for i, s in enumerate(substs):
                    c1, c2, c3 = st.columns([3, 2, 4])
                    with c1:
                        st.markdown(f"**{s.get('nom_substance') or s.get('nom_usage') or '—'}**")
                        st.caption(f"CAS: {s.get('numero_cas') or '—'}  |  CE: {s.get('numero_ce') or '—'}")
                    with c2:
                        conc = f"{s.get('signe_concentration','=')} {s['valeur']} {s.get('unite','%')}" if s.get("valeur") is not None else (f"{s['valeur_min']}–{s['valeur_max']} {s.get('unite','%')}" if s.get("valeur_min") is not None else "—")
                        st.markdown(f"**Conc.** `{conc}`")
                        if s.get("vlep_1_8h_valeur"): st.markdown(f"**VLEP 8h** `{s['vlep_1_8h_valeur']} {s.get('vlep_1_8h_unite','')}{'  ('+s['vlep_1_8h_nature']+')' if s.get('vlep_1_8h_nature') else ''}`")
                        if s.get("vlep_1_ct_valeur"): st.markdown(f"**VLEP CT** `{s['vlep_1_ct_valeur']} {s.get('vlep_1_ct_unite','')}`")
                    with c3:
                        badges = []
                        if s.get("cmr_c_val1"): badges.append(f"<span class='badge-danger'>C{s['cmr_c_val1']}</span>")
                        if s.get("cmr_m_val1"): badges.append(f"<span class='badge-danger'>M{s['cmr_m_val1']}</span>")
                        if s.get("cmr_r_val1"): badges.append(f"<span class='badge-danger'>R{s['cmr_r_val1']}</span>")
                        if s.get("ototoxique")=="Oui": badges.append("<span class='badge-warn'>OTOTOX</span>")
                        if s.get("sensibilisation_cutanee")=="Oui": badges.append("<span class='badge-warn'>SENS.CUT</span>")
                        if s.get("sensibilisation_resp")=="Oui": badges.append("<span class='badge-warn'>SENS.RESP</span>")
                        if s.get("svhc")=="Oui": badges.append("<span class='badge-warn'>SVHC</span>")
                        if s.get("mention_peau")=="Oui": badges.append("<span class='badge-info'>PEAU</span>")
                        h_all = list(s.get("mentions_h",[])) + list(s.get("mentions_euh",[]))
                        for code in h_all[:8]: badges.append(f"<span class='{'badge-danger' if code.startswith('H3') else 'badge-warn'}'>{code}</span>")
                        if len(h_all)>8: badges.append(f"<span class='badge-info'>+{len(h_all)-8}</span>")
                        if not badges: badges = ["<span class='badge-ok'>Non dangereux</span>"]
                        st.markdown(" ".join(badges), unsafe_allow_html=True)
                        p_codes = s.get("conseils_p",[])
                        if p_codes: st.caption("P: "+"  ".join(p_codes[:6])+(f"  +{len(p_codes)-6}" if len(p_codes)>6 else ""))
                    if i < len(substs)-1:
                        st.markdown("<hr style='border:0;border-top:1px solid #1a1e26;margin:10px 0'>", unsafe_allow_html=True)

    # TAB SUBSTANCE
    with tab_s:
        for res in st.session_state.res_substance:
            fname = res.get("_filename","—"); nom = res.get("nom", fname)
            ico = "❌" if "_error" in res else "✅"
            with st.expander(f"{ico} {fname}  —  {nom}", expanded=False):
                if "_error" in res: st.error(res["_error"]); continue
                c1, c2, c3 = st.columns([3, 2, 4])
                with c1:
                    st.markdown(f"**{nom}**")
                    st.caption(f"CAS: {res.get('numero_cas','-')}  |  CE: {res.get('numero_ce','-')}")
                    if res.get("vlep1_8h_val","-")!="-": st.caption(f"VLEP 8h : {res['vlep1_8h_val']} {res.get('vlep1_8h_unit','')} ({res.get('vlep1_8h_nat','-')})")
                    if res.get("vlep1_ct_val","-")!="-": st.caption(f"VLEP CT : {res['vlep1_ct_val']} {res.get('vlep1_ct_unit','')}")
                with c2:
                    badges = []
                    if res.get("cmr_c1","-")!="-": badges.append(f"<span class='badge-danger'>C {res['cmr_c1']}</span>")
                    if res.get("cmr_m1","-")!="-": badges.append(f"<span class='badge-danger'>M {res['cmr_m1']}</span>")
                    if res.get("cmr_r1","-")!="-": badges.append(f"<span class='badge-danger'>R {res['cmr_r1']}</span>")
                    if res.get("ototoxique")=="Oui": badges.append("<span class='badge-warn'>OTOTOX</span>")
                    if res.get("sens_cutanee")=="Oui": badges.append("<span class='badge-warn'>SENS.CUT</span>")
                    if res.get("sens_resp")=="Oui": badges.append("<span class='badge-warn'>SENS.RESP</span>")
                    if res.get("mention_peau")=="Oui": badges.append("<span class='badge-info'>PEAU</span>")
                    if res.get("svhc")=="Oui": badges.append("<span class='badge-warn'>SVHC</span>")
                    if not badges: badges = ["<span class='badge-ok'>Non dangereux</span>"]
                    st.markdown(" ".join(badges), unsafe_allow_html=True)
                with c3:
                    h_codes = [res.get(f"h{i:02d}","-") for i in range(1,21) if res.get(f"h{i:02d}","-")!="-"]
                    p_codes = [res.get(f"p{i:02d}","-") for i in range(1,21) if res.get(f"p{i:02d}","-")!="-"]
                    if h_codes:
                        badges_h = [f"<span class='{'badge-danger' if c.startswith('H3') else 'badge-warn'}'>{c}</span>" for c in h_codes[:8]]
                        if len(h_codes)>8: badges_h.append(f"<span class='badge-info'>+{len(h_codes)-8}</span>")
                        st.markdown(" ".join(badges_h), unsafe_allow_html=True)
                    if p_codes: st.caption("P: "+"  ".join(p_codes[:6])+(f" +{len(p_codes)-6}" if len(p_codes)>6 else ""))
                    reach = [x for x,k in [("SVHC","svhc"),("Restriction XVII","restriction"),("Autorisation XIV","autorisation")] if res.get(k)=="Oui"]
                    if reach: st.caption("REACH : "+" · ".join(reach))

    # EXPORT
    st.markdown("<hr class='sep'>", unsafe_allow_html=True)
    st.markdown("### ⬇️ Exporter")

    produit_rows = [preparer_ligne_produit(r) for r in st.session_state.res_produit if "_error" not in r and r.get("_source")!="skip"]
    composition_rows = []
    for r in st.session_state.res_composition:
        if "_error" not in r: composition_rows.extend(map_extraction_to_rows(r))
    substance_results = [r for r in st.session_state.res_substance if "_error" not in r]

    exp1, exp2, exp3, exp4 = st.columns(4)
    with exp1:
        try:
            xlsx = build_excel_complet(produit_rows, composition_rows, substance_results, st.session_state.template_bytes)
            st.download_button("📥  SEIRICH Complet Intégral (.xlsx)", data=xlsx, file_name="SEIRICH_Complet_Integral.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            st.caption(f"📦 {len(produit_rows)} · ⚗️ {len(composition_rows)} · 🧪 {len(substance_results)}")
        except Exception as e:
            st.error(f"Export impossible : {e}")
            st.info("Charger le template SEIRICH Complet dans la sidebar.")
    with exp2:
        st.download_button("📄  Données brutes (.json)", data=json.dumps({"produit":st.session_state.res_produit,"composition":st.session_state.res_composition,"substance":st.session_state.res_substance},ensure_ascii=False,indent=2).encode("utf-8"), file_name="fds_extraction_complete.json", mime="application/json", use_container_width=True)
    with exp3:
        lines = ["Fichier;Produit;CAS;C;M;R;H_codes;VLEP_8h;Ototox;SVHC"]
        for r in st.session_state.res_composition:
            for s in r.get("substances",[]):
                lines.append(f"{r.get('_filename','')};{r.get('nom_produit','?')};{s.get('numero_cas','')};{s.get('cmr_c_val1','')};{s.get('cmr_m_val1','')};{s.get('cmr_r_val1','')};{'|'.join(s.get('mentions_h',[]))};{s.get('vlep_1_8h_valeur','')};{s.get('ototoxique','')};{s.get('svhc','')}")
        st.download_button("📑  Résumé CMR (.csv)", data="\n".join(lines).encode("utf-8-sig"), file_name="resume_cmr.csv", mime="text/csv", use_container_width=True)
    with exp4:
        errs = [f"{r.get('_filename','?')} [{r.get('_source','?')}]: {r.get('_error',r.get('_warning','?'))}" for lst in [st.session_state.res_produit,st.session_state.res_composition,st.session_state.res_substance] for r in lst if ("_error" in r and r.get("_source")!="skip") or "_warning" in r]
        if errs:
            st.download_button(f"⚠️  Rapport erreurs ({len(errs)})", data="\n".join(errs).encode("utf-8"), file_name="rapport_erreurs.txt", use_container_width=True)
        else:
            st.success("✓ Aucune erreur")

# GUIDE
if not has_results and not uploaded:
    st.markdown("<hr class='sep'>", unsafe_allow_html=True)
    st.markdown("### 📖 Comment ça fonctionne")
    g1, g2, g3, g4 = st.columns(4)
    with g1: st.markdown("**1. Configurer**\nClé Groq dans la sidebar.\nCharger le template SEIRICH Complet.")
    with g2: st.markdown("**2. Importer**\nGlisser les PDF (1 à 1000).\nTous fournisseurs supportés.")
    with g3: st.markdown("**3. Lancer**\nChaque PDF est traité 3 fois :\n📦 Produit → ⚗️ Composition → 🧪 Substance")
    with g4: st.markdown("**4. Exporter**\n`📥 SEIRICH Complet Intégral` — Excel avec les 3 onglets remplis.")
    st.info("💡 **Sans clé Groq** : Composition et Substance fonctionnent en mode Regex (gratuit). Seul l'onglet Produit nécessite Groq (gratuit sur console.groq.com).")
