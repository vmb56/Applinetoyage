import streamlit as st
import pandas as pd
import openpyxl
import io
import re
import warnings


st.set_page_config(page_title="Nettoyage et Traitement Alarmes Source", page_icon="🚀", layout="wide", initial_sidebar_state="collapsed")


def normalize_site_info(df: pd.DataFrame) -> pd.DataFrame:
    """Normalize Site Information by trimming strings and filling missing Site Name values."""
    cols = {k: c for c in df.columns for k in ['site id', 'site name', 'region'] if k in str(c).lower()}
    if 'site id' not in cols or 'site name' not in cols or 'region' not in cols:
        return df

    id_col = cols['site id']
    name_col = cols['site name']
    region_col = cols['region']

    df[id_col] = df[id_col].astype(str).str.strip()
    df[name_col] = df[name_col].astype(str).str.strip()
    df[region_col] = df[region_col].astype(str).str.strip()

    missing_name = df[name_col].isna() | (df[name_col].astype(str).str.strip() == '')
    if missing_name.any():
        df.loc[missing_name, name_col] = df.loc[missing_name, id_col].astype(str).apply(lambda v: v.split('_')[-1] if '_' in v else v)

    return df


def inject_custom_styles() -> None:
    st.markdown(
        """
        <style>
            :root { color-scheme: dark; }
            [data-testid="stAppViewContainer"] {
                background: linear-gradient(135deg, #050816 0%, #111827 45%, #0f172a 100%);
                color: #e5e7eb;
            }
            [data-testid="stHeader"] {
                background: rgba(2, 6, 23, 0.72) !important;
                border-bottom: 1px solid rgba(148, 163, 184, 0.16);
                backdrop-filter: blur(10px);
            }
            [data-testid="stToolbar"] {
                display: none;
            }
            .hero-shell {
                margin-bottom: 1rem;
            }
            .hero-card {
                background: linear-gradient(135deg, rgba(15, 23, 42, 0.96), rgba(17, 24, 39, 0.9));
                border: 1px solid rgba(148, 163, 184, 0.18);
                border-radius: 22px;
                padding: 1.3rem 1.4rem;
                box-shadow: 0 20px 45px rgba(2, 6, 23, 0.26);
            }
            .hero-badge {
                display: inline-block;
                padding: 0.35rem 0.7rem;
                border-radius: 999px;
                background: rgba(99, 102, 241, 0.16);
                color: #c7d2fe;
                font-size: 0.82rem;
                font-weight: 700;
                letter-spacing: 0.03em;
                margin-bottom: 0.7rem;
            }
            .hero-title {
                font-size: clamp(1.7rem, 2.6vw, 2.4rem);
                font-weight: 800;
                line-height: 1.15;
                margin: 0 0 0.4rem;
                color: #f8fafc;
            }
            .hero-subtitle {
                color: #cbd5e1;
                line-height: 1.6;
                font-size: 0.98rem;
                margin: 0;
            }
            .chip-row {
                display: flex;
                flex-wrap: wrap;
                gap: 0.55rem;
                margin-top: 0.9rem;
            }
            .chip {
                display: inline-flex;
                align-items: center;
                padding: 0.4rem 0.75rem;
                border-radius: 999px;
                background: rgba(30, 41, 59, 0.72);
                color: #e2e8f0;
                font-size: 0.86rem;
                border: 1px solid rgba(148, 163, 184, 0.16);
            }
            .panel-card {
                background: rgba(15, 23, 42, 0.78);
                border: 1px solid rgba(148, 163, 184, 0.16);
                border-radius: 18px;
                padding: 1rem 1rem 1.1rem;
                margin-bottom: 0.9rem;
            }
            .panel-title {
                font-size: 0.98rem;
                font-weight: 700;
                color: #f8fafc;
                margin-bottom: 0.35rem;
            }
            .panel-text {
                color: #cbd5e1;
                font-size: 0.95rem;
                line-height: 1.6;
            }
            div[data-testid="stFileUploader"] {
                background: rgba(15, 23, 42, 0.58);
                border: 1px dashed rgba(129, 140, 248, 0.45);
                border-radius: 14px;
                padding: 0.4rem;
            }
            .stButton > button {
                border-radius: 999px;
                padding: 0.55rem 1rem;
                background: linear-gradient(135deg, #6366f1 0%, #8b5cf6 100%);
                color: white;
                border: none;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )


inject_custom_styles()

st.markdown(
    """
    <div class="hero-shell">
      <div class="hero-card">
        <div class="hero-badge">⚡ Traitement rapide</div>
        <h1 class="hero-title">Nettoyage et transformation des alarmes sources</h1>
        <p class="hero-subtitle">Importez vos fichiers, détectez automatiquement l’EMS et générez un rapport Excel clair, prêt à l’emploi.</p>
        <div class="chip-row">
          <span class="chip">U2020 / ZTE</span>
          <span class="chip">Tri NCE par domaine</span>
          <span class="chip">Export Excel</span>
        </div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="panel-card">
      <div class="panel-title">Comment ça marche</div>
      <div class="panel-text">1. Chargez le fichier source avec les colonnes EMS Name, Alarm Source et Domain.<br>2. Ajoutez le fichier cible et la base site si nécessaire.<br>3. Lancez le traitement pour obtenir un fichier Excel organisé.</div>
    </div>
    """,
    unsafe_allow_html=True,
)


def find_column(df: pd.DataFrame, keywords: list[str]) -> str | None:
    for col in df.columns:
        lower_col = str(col).lower()
        if all(keyword.lower() in lower_col for keyword in keywords):
            return col
    return None


def detect_ems_type(df_source: pd.DataFrame, ems_col: str) -> str | None:
    values = df_source[ems_col].astype(str).str.strip()
    if values.str.contains('NCE', case=False, na=False).any():
        return 'NCE'
    if values.str.contains('ZTE', case=False, na=False).any():
        return 'ZTE'
    if values.str.contains('U2020', case=False, na=False).any():
        return 'U2020'
    return None


def extract_gsm_alarms(df_source: pd.DataFrame, alarm_col: str) -> dict[str, list[str]]:
    raw_alarms = df_source[alarm_col].dropna().astype(str).str.strip().tolist()
    unique_alarms = list(dict.fromkeys(raw_alarms))
    pattern = re.compile(r'^(2G|3G|4G|5G)_.+$', re.IGNORECASE)
    alarms_by_norm = {'2G': [], '3G': [], '4G': [], '5G': []}
    for alarm in unique_alarms:
        if pattern.match(alarm):
            norm = alarm.split('_')[0].upper()
            alarms_by_norm[norm].append(alarm)
    return alarms_by_norm


def normalize_site_id(value: str | None) -> str:
    if value is None:
        return ''
    return str(value).strip().upper()


def strip_nce_suffix_tokens(alarm: str) -> str:
    if not alarm or not isinstance(alarm, str):
        return alarm

    cleaned = normalize_site_id(alarm)
    if not cleaned:
        return cleaned

    pattern = re.compile(r'(?i)(?:^|_)(?:EBAND\d*|EBAND|NE\d*|NE)(?=_|$)')
    previous = None
    while cleaned != previous:
        previous = cleaned
        cleaned = pattern.sub('', cleaned)
        cleaned = cleaned.strip('_')
        cleaned = re.sub(r'_+', '_', cleaned)

    return cleaned.strip()


def nce_alarm_filter(alarm: str) -> bool:
    if not alarm or not isinstance(alarm, str):
        return False

    alarm = strip_nce_suffix_tokens(alarm)
    if not alarm:
        return False

    return bool(re.match(r'^CI[0-9A-Za-z]+(?:[-_./\s][A-Za-z0-9._/-]+)*$', alarm, re.IGNORECASE))


def normalize_nce_domain_value(domain_value: str) -> str | None:
    if not domain_value or not isinstance(domain_value, str):
        return None

    value = domain_value.strip().lower()
    if 'data' in value:
        return 'Data'
    if any(keyword in value for keyword in ['mw', 'microwave', 'backhaul', 'fronthaul', 'radio', 'microwave transmission']):
        return 'MW'
    if any(keyword in value for keyword in ['transmission', 'xhaul', 'transport', 'trans', 'aggregation', 'tpt']):
        return 'Transmission'
    return None


def partition_by_domain(df_source: pd.DataFrame, alarm_col: str) -> tuple[dict[str, list[str]], list[str]]:
    domain_col = find_column(df_source, ['domain'])
    if domain_col is None:
        raise ValueError('Colonne Domain introuvable dans le fichier source.')

    categories = {'Data': [], 'MW': [], 'Transmission': []}
    seen = {k: set() for k in categories}
    unknown_domains: list[str] = []

    for _, row in df_source.iterrows():
        raw_alarm_value = str(row[alarm_col]).strip()
        normalized_alarm_value = strip_nce_suffix_tokens(raw_alarm_value)
        if not nce_alarm_filter(normalized_alarm_value):
            continue

        raw_domain = str(row[domain_col]).strip()
        category = normalize_nce_domain_value(raw_domain)
        if category and normalized_alarm_value not in seen[category]:
            categories[category].append(raw_alarm_value)
            seen[category].add(normalized_alarm_value)
        elif raw_domain and raw_domain not in unknown_domains:
            unknown_domains.append(raw_domain)

    return categories, unknown_domains


def extract_site_info_for_nce(alarm: str, site_name_map: dict[str, str], site_region_map: dict[str, str]) -> tuple[str, str, str]:
    site_id = ''
    site_name = ''
    region = ''

    if not alarm or not isinstance(alarm, str):
        return site_id, site_name, region

    normalized_alarm = strip_nce_suffix_tokens(alarm).strip()
    normalized_alarm = normalize_site_id(normalized_alarm)
    parts = [part for part in normalized_alarm.split('_') if part]

    if parts:
        site_id = parts[0]
        if len(parts) >= 2:
            site_name = parts[1]

    if site_id and site_name_map:
        mapped_name = site_name_map.get(site_id, '')
        if mapped_name:
            site_name = mapped_name

    if site_id and site_region_map:
        region = site_region_map.get(site_id, '')

    if not site_id and '-' in normalized_alarm:
        candidate = normalized_alarm.split('-', 1)[1].strip()
        if candidate:
            site_id = candidate
            if site_id in site_name_map:
                site_name = site_name_map.get(site_id, '')
            else:
                site_name = candidate

    if not site_id and site_name_map:
        for sid in site_name_map:
            if sid.lower() in normalized_alarm.lower():
                site_id = sid
                site_name = site_name_map.get(sid, '')
                break

    return site_id, site_name, region


def load_dataframe(file) -> pd.DataFrame:
    with warnings.catch_warnings():
        warnings.filterwarnings(
            'ignore',
            message="Workbook contains no default style, apply openpyxl's default",
            category=UserWarning,
            module='openpyxl.styles.stylesheet',
        )
        if file.name.endswith('.csv'):
            return pd.read_csv(file)
        return pd.read_excel(file, engine='openpyxl')


def find_site_info_df(target_file, sheet_names, site_base_df=None) -> pd.DataFrame:
    if site_base_df is not None:
        return normalize_site_info(site_base_df)

    for sheet in sheet_names:
        temp_df = pd.read_excel(target_file, sheet_name=sheet)
        cols_lower = [str(c).lower() for c in temp_df.columns]
        if any('site id' in c for c in cols_lower):
            return normalize_site_info(temp_df)

    if 'Site Information' in sheet_names:
        return normalize_site_info(pd.read_excel(target_file, sheet_name='Site Information'))

    return pd.DataFrame(columns=['Site ID*', 'Site Name*', 'Region(Site)*', 'FM Office*'])


def build_site_maps(site_info_df: pd.DataFrame) -> tuple[dict[str, str], dict[str, str]]:
    site_id_col = [c for c in site_info_df.columns if 'site id' in str(c).lower()]
    site_name_col = [c for c in site_info_df.columns if 'site name' in str(c).lower()]
    region_col = [c for c in site_info_df.columns if 'region' in str(c).lower()]

    if not site_id_col or not site_name_col or not region_col:
        return {}, {}

    site_id_col = site_id_col[0]
    site_name_col = site_name_col[0]
    region_col = region_col[0]

    site_name_map = dict(zip(site_info_df[site_id_col].astype(str).str.strip(), site_info_df[site_name_col]))
    site_region_map = dict(zip(site_info_df[site_id_col].astype(str).str.strip(), site_info_df[region_col]))
    return site_name_map, site_region_map


def _excel_column_letter(index: int) -> str:
    result = ''
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def build_site_info_formulas(output_df: pd.DataFrame, site_info_df: pd.DataFrame, output_columns: list[str]) -> pd.DataFrame:
    if output_df.empty or site_info_df.empty:
        return output_df

    site_id_col = [c for c in site_info_df.columns if 'site id' in str(c).lower()]
    site_name_col = [c for c in site_info_df.columns if 'site name' in str(c).lower()]
    region_col = [c for c in site_info_df.columns if 'region' in str(c).lower()]
    if not site_id_col or not site_name_col or not region_col:
        return output_df

    if 'Site ID' not in output_columns or 'Site Name' not in output_columns or 'Region' not in output_columns:
        return output_df

    site_id_letter = _excel_column_letter(output_columns.index('Site ID') + 1)
    site_name_letter = _excel_column_letter(output_columns.index('Site Name') + 1)
    region_letter = _excel_column_letter(output_columns.index('Region') + 1)

    result_df = output_df.copy()
    for row_idx, _ in result_df.iterrows():
        excel_row = row_idx + 2
        site_id_ref = f"${site_id_letter}${excel_row}"
        result_df.at[row_idx, 'Site Name'] = (
            f"=IFERROR(VLOOKUP({site_id_ref}, 'Site Information'!$A:$C, 2, FALSE), \"\")"
        )
        result_df.at[row_idx, 'Region'] = (
            f"=IFERROR(VLOOKUP({site_id_ref}, 'Site Information'!$A:$C, 3, FALSE), \"\")"
        )

    return result_df


def build_output_rows_for_gsm(alarms: list[str], site_name_map: dict[str, str], site_region_map: dict[str, str], ems_label: str) -> list[dict[str, str]]:
    ne_type_map = {
        '2G': 'GBTS_Virtual_NE',
        '3G': 'NodeB_Virtual_NE',
        '4G': 'eNodeB_Virtual_NE',
        '5G': 'gNodeB_Virtual_NE'
    }
    rows = []
    for alarm in alarms:
        parts = alarm.split('_')
        site_id = parts[1] if len(parts) > 1 else ''
        site_name_val = site_name_map.get(site_id, '')
        region_val = site_region_map.get(site_id, '')
        unpacking_val = '_'.join(parts[1:3]) if len(parts) > 2 else alarm

        if not site_name_val and len(parts) > 1:
            site_name_val = parts[-1]

        row_data = {
            'Device ID': f"{ems_label}:{alarm}",
            'EMS Device ID*': alarm,
            'Device Name*': alarm,
            'Device Name in EMS*': alarm,
            'Device IP address': '',
            'EMS*': ems_label,
            'Vendor Label': ems_label,
            'NE Type Label*': ne_type_map.get(parts[0].upper(), ''),
            'Parent Device': '',
            'Site Name': site_name_val,
            'Site ID': site_id,
            'Device State Label': '',
            'Region': region_val,
            'Version': '',
            'Device Level Label': '',
            'Maintenance personnel': '',
            'Owner': '',
            'Source': '',
            'Is Hub': '',
            'Is Vip': '',
            'Site State': '',
            'Cabinet Type': '',
            'Integration Date': '',
            'License expired from': '',
            'Acceptance Date': '',
            'Rack Type': '',
            'Business Case': '',
            'Asset Number': '',
            'Brand': '',
            'Device Position': '',
            'Capacity': '',
            'Old ID': '',
            'IGWB Software': '',
            'Hardware Lifecycle': '',
            'Ethernet Switch': '',
            'Functional Location': '',
            'Gn Throughput License': '',
            'Payload License': '',
            'Pool': '',
            'Project Definition': '',
            'Unpacking': unpacking_val,
            'SAU License': '',
            'Serial Number': '',
            'Software Version': '',
            'VLR capacity': '',
            'Simultaneous PDP': '',
            'Radius (km)': '',
            'Description': '',
            'Device IPv6 address': '',
            'Project name': ''
        }
        rows.append(row_data)
    return rows


def build_output_rows_for_nce(alarms: list[str], site_name_map: dict[str, str], site_region_map: dict[str, str], domain_category: str | None = None) -> list[dict[str, str]]:
    rows = []
    ne_type_map = {
        'Data': 'ATN',
        'MW': 'RTN',
        'Transmission': 'DWDM',
    }
    for alarm in alarms:
        site_id, site_name, region = extract_site_info_for_nce(alarm, site_name_map, site_region_map)
        ne_type_value = ne_type_map.get(domain_category, 'ATN')
        row_data = {
            'Device ID': f"NCE:{alarm}",
            'EMS Device ID*': alarm,
            'Device Name*': alarm,
            'Device Name in EMS*': alarm,
            'Device IP address': '',
            'EMS*': 'NCE',
            'Vendor Label': 'HUAWEI',
            'NE Type Label*': ne_type_value,
            'Parent Device': '',
            'Site Name': site_name,
            'Site ID': site_id,
            'Device State Label': '',
            'Region': region,
            'Version': '',
            'Device Level Label': '',
            'Maintenance personnel': '',
            'Owner': '',
            'Source': '',
            'Is Hub': '',
            'Is Vip': '',
            'Site State': '',
            'Cabinet Type': '',
            'Integration Date': '',
            'License expired from': '',
            'Acceptance Date': '',
            'Rack Type': '',
            'Business Case': '',
            'Asset Number': '',
            'Brand': '',
            'Device Position': '',
            'Capacity': '',
            'Old ID': '',
            'IGWB Software': '',
            'Hardware Lifecycle': '',
            'Ethernet Switch': '',
            'Functional Location': '',
            'Gn Throughput License': '',
            'Payload License': '',
            'Pool': '',
            'Project Definition': '',
            'Unpacking': '',
            'SAU License': '',
            'Serial Number': '',
            'Software Version': '',
            'VLR capacity': '',
            'Simultaneous PDP': '',
            'Radius (km)': '',
            'Description': '',
            'Device IPv6 address': '',
            'Project name': ''
        }
        rows.append(row_data)
    return rows


st.title("🚀 Application de Traitement des Alarmes Sources & Génération Device Analyse")
st.markdown("""
Cette application web permet de :
1. Charger le fichier source contenant les colonnes **EMS Name**, **Alarm Source** et **Domain**.
2. Détecter les EMS **U2020**, **ZTE** ou **NCE**.
3. Appliquer le traitement U2020/ZTE pour les alarmes GSM (`2G`, `3G`, `4G`, `5G`) et le traitement NCE pour les alarmes basées sur **Domain**.
4. Nettoyer, dédupliquer et filtrer les alarmes selon le format attendu.
5. Générer un fichier Excel final avec des feuilles distinctes par groupe de traitement.
""")

col1, col2, col3 = st.columns([1, 1, 1], gap="large")

with col1:
    st.markdown('<div class="panel-card">', unsafe_allow_html=True)
    st.subheader("📁 Fichier source")
    source_file = st.file_uploader("Importer le fichier source (Excel/CSV)", type=["xlsx", "xls", "csv"], key="source")
    st.caption("Contient les colonnes EMS Name, Alarm Source et Domain")
    st.markdown('</div>', unsafe_allow_html=True)

with col2:
    st.markdown('<div class="panel-card">', unsafe_allow_html=True)
    st.subheader("📄 Fichier cible")
    target_file = st.file_uploader("Importer le fichier cible (Excel)", type=["xlsx", "xls"], key="target")
    st.caption("Base utilisée pour construire les feuilles de sortie")
    st.markdown('</div>', unsafe_allow_html=True)

with col3:
    st.markdown('<div class="panel-card">', unsafe_allow_html=True)
    st.subheader("🏷️ Base site")
    site_base_file = st.file_uploader("Importer la base site (Excel/CSV)", type=["xlsx", "xls", "csv"], key="site_base")
    st.caption("Optionnelle, pour enrichir les informations Site Name et Region")
    st.markdown('</div>', unsafe_allow_html=True)

site_base_df = None
if site_base_file is not None:
    with st.spinner("Importation de la base site en cours..."):
        site_base_df = load_dataframe(site_base_file)
        site_base_df = normalize_site_info(site_base_df)

    if st.button("Actualiser la base site"):
        site_base_df = normalize_site_info(site_base_df)
        st.success("Base site actualisée.")

    st.markdown("### 🔄 Mise à jour de la feuille Site Information")
    st.info("Le fichier de base site est chargé. Les colonnes Site Name et Region seront mises à jour depuis cette base.")
    st.write("Aperçu de la base site :")
    st.dataframe(site_base_df.head(20))

if source_file and target_file:
    if site_base_file is None:
        st.info("Veuillez importer la base site avant de lancer le traitement.")
    else:
        try:
            with st.spinner("Chargement des fichiers source et cible..."):
                df_source = load_dataframe(source_file)
                with warnings.catch_warnings():
                    warnings.filterwarnings(
                        'ignore',
                        message="Workbook contains no default style, apply openpyxl's default",
                        category=UserWarning,
                        module='openpyxl.styles.stylesheet',
                    )
                    xls_target = pd.ExcelFile(target_file, engine='openpyxl')
                sheet_names = xls_target.sheet_names

            st.success(f"Fichiers chargés avec succès ! Feuilles du fichier cible : {sheet_names}")

            ems_col = find_column(df_source, ['ems', 'name'])
            alarm_col = find_column(df_source, ['alarm', 'source'])

            if not ems_col or not alarm_col:
                st.error(f"Colonnes introuvables. Colonnes détectées : {list(df_source.columns)}")
            else:
                ems_type = detect_ems_type(df_source, ems_col)
                if not ems_type:
                    st.error("Aucun EMS valide détecté. Cherchez U2020, ZTE ou NCE dans la colonne EMS Name.")
                else:
                    st.info(f"EMS détecté : {ems_type}")

                    if st.button("Lancer le Traitement et Générer le Fichier Excel"):
                        with st.spinner("Traitement en cours..."):
                            progress = st.progress(0)
                            status_text = st.empty()

                        status_text.text("Étape 1/5 : Chargement des données et détection du EMS...")
                        progress.progress(10)
                        site_info_df = find_site_info_df(target_file, sheet_names, site_base_df)
                        site_name_map, site_region_map = build_site_maps(site_info_df)

                        status_text.text("Étape 2/5 : Préparation des colonnes de sortie...")
                        progress.progress(25)
                        output_columns = [
                            'Device ID', 'EMS Device ID*', 'Device Name*', 'Device Name in EMS*', 'Device IP address', 'EMS*',
                            'Vendor Label', 'NE Type Label*', 'Parent Device', 'Site Name', 'Site ID', 'Device State Label',
                            'Region', 'Version', 'Device Level Label', 'Maintenance personnel', 'Owner', 'Source', 'Is Hub', 'Is Vip',
                            'Site State', 'Cabinet Type', 'Integration Date', 'License expired from', 'Acceptance Date', 'Rack Type',
                            'Business Case', 'Asset Number', 'Brand', 'Device Position', 'Capacity', 'Old ID', 'IGWB Software',
                            'Hardware Lifecycle', 'Ethernet Switch', 'Functional Location', 'Gn Throughput License', 'Payload License',
                            'Pool', 'Project Definition', 'Unpacking', 'SAU License', 'Serial Number', 'Software Version', 'VLR capacity',
                            'Simultaneous PDP', 'Radius (km)', 'Description', 'Device IPv6 address', 'Project name'
                        ]

                        output_dfs = {}

                        if ems_type in ['U2020', 'ZTE']:
                            alarms_by_norm = extract_gsm_alarms(df_source, alarm_col)
                            if not any(alarms_by_norm.values()):
                                st.warning('Aucune alarme GSM trouvée pour le traitement U2020/ZTE.')

                            total_groups = len(alarms_by_norm)
                            current_group = 0
                            for norm, alarms in alarms_by_norm.items():
                                current_group += 1
                                status_text.text(f"Étape 3/5 : Traitement GSM {norm} ({current_group}/{total_groups})...")
                                progress.progress(25 + int(40 * current_group / max(total_groups, 1)))
                                rows = build_output_rows_for_gsm(alarms, site_name_map, site_region_map, ems_type)
                                output_dfs[norm] = pd.DataFrame(rows, columns=output_columns)

                        else:  # NCE
                            alarms_by_category, unknown_domains = partition_by_domain(df_source, alarm_col)
                            if not any(alarms_by_category.values()):
                                st.warning('Aucune alarme NCE valide trouvée pour le traitement Domain.')
                            if unknown_domains:
                                st.warning(f"Domain non reconnu détecté : {', '.join(unknown_domains[:5])}{'...' if len(unknown_domains) > 5 else ''}")

                            for category in ['Data', 'MW', 'Transmission']:
                                output_dfs[category] = pd.DataFrame(columns=output_columns)

                            total_group = len(alarms_by_category)
                            current_group = 0
                            for category, alarms in alarms_by_category.items():
                                current_group += 1
                                status_text.text(f"Étape 3/5 : Traitement NCE {category} ({current_group}/{total_group})...")
                                progress.progress(25 + int(40 * current_group / max(total_group, 1)))
                                rows = build_output_rows_for_nce(alarms, site_name_map, site_region_map, category)
                                output_dfs[category] = pd.DataFrame(rows, columns=output_columns)

                        status_text.text("Étape 4/5 : Génération du fichier Excel...")
                        progress.progress(70)
                        output_buffer = io.BytesIO()
                        with pd.ExcelWriter(output_buffer, engine='openpyxl') as writer:
                            for sheet_name, df_out in output_dfs.items():
                                if not df_out.empty:
                                    df_out = build_site_info_formulas(df_out, site_info_df, output_columns)
                                    df_out.to_excel(writer, sheet_name=sheet_name, index=False)
                            if not site_info_df.empty:
                                if site_base_df is not None:
                                    keep_cols = [col for col in site_info_df.columns if any(k in str(col).lower() for k in ['site id', 'site name', 'region', 'fm office'])]
                                    site_info_output = site_info_df.loc[:, keep_cols]
                                else:
                                    site_info_output = site_info_df
                                site_info_output.to_excel(writer, sheet_name='Site Information', index=False)

                        output_buffer.seek(0)
                        status_text.text("Étape 5/5 : Téléchargement prêt !")
                        progress.progress(100)

                        file_name = f"Processed_Device_Analyse_{ems_type}.xlsx"
                        st.success("Traitement terminé avec succès ! Téléchargez le fichier Excel ci-dessous.")
                        st.download_button(
                            label="📥 Télécharger le fichier Excel traité",
                            data=output_buffer,
                            file_name=file_name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
        except Exception as e:
            st.error(f"Erreur lors du traitement : {e}")
else:
    st.info("Veuillez importer les trois fichiers requis pour démarrer le traitement : fichier source, fichier cible et base site.")
