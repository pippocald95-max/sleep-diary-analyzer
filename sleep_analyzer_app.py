import streamlit as st
import pandas as pd
import re
from typing import Optional
from datetime import datetime, timedelta
import io

# === CONFIGURAZIONE PAGINA ===
st.set_page_config(
    page_title="Sleep Diary Analyzer",
    page_icon="😴",
    layout="wide"
)

st.title("😴 Sleep Diary Analyzer")
st.markdown("Carica uno o più file Excel dei diari del sonno per analizzare i dati dei tuoi clienti.")


# === FUNZIONI DI PARSING (stesso codice del calcolatore) ===

def parse_start_time(s) -> Optional[datetime]:
    if pd.isna(s):
        return None
    return pd.to_datetime(s, errors='coerce')


def strip_parentheses_text(s: str):
    if pd.isna(s):
        return s
    return re.sub(r'\(.*?\)', '', str(s))


def normalize_time_string(s) -> Optional[str]:
    if pd.isna(s):
        return None
    s = strip_parentheses_text(s)
    s = str(s).strip().lower()
    if s == '':
        return None
    s = re.split(r'[/\-]', s)[0].strip()
    s = re.sub(r'[^0-9:.,; ]', '', s)
    s = s.replace(';', ':').replace(',', ':').replace('.', ':')
    s = re.sub(r'\s+', '', s)
    if s == '':
        return None
    if ':' not in s:
        if s.isdigit():
            return f'{int(s):02d}:00'
        else:
            return None
    parts = s.split(':')
    if len(parts) >= 2:
        h_str, m_str = parts[0], parts[1]
    else:
        h_str, m_str = parts[0], '00'
    h_str = re.sub(r'[^0-9]', '', h_str) or '0'
    m_str = re.sub(r'[^0-9]', '', m_str) or '0'
    try:
        h = int(h_str)
        m = int(m_str)
    except ValueError:
        return None
    h = h % 24
    m = m % 60
    return f'{h:02d}:{m:02d}'


def parse_clock_time(s, ref_date: Optional[datetime] = None) -> Optional[datetime]:
    norm = normalize_time_string(s)
    if norm is None:
        return None
    if ref_date is None:
        ref_date = datetime(2026, 1, 1)
    try:
        h, m = map(int, norm.split(':'))
        h = h % 24
        m = m % 60
        return ref_date.replace(hour=h, minute=m, second=0, microsecond=0)
    except (ValueError, OverflowError):
        return None


SPECIAL_WASO = {
    'quasi tutta': timedelta(hours=5),
    'tutta notte': timedelta(hours=7),
}

NO_SLEEP_PATTERNS = [
    'non ho dormito',
    'non penso di aver dormito',
    'penso di non aver dormito',
    'non penso di avere preso sonno',
    'non penso di avere dormito',
]


def looks_like_no_sleep(s) -> bool:
    if pd.isna(s):
        return False
    s = str(s).lower()
    return any(pat in s for pat in NO_SLEEP_PATTERNS)


def parse_duration_hhmm_or_text(s) -> timedelta:
    if pd.isna(s):
        return timedelta(0)
    original = str(s).strip().lower()
    for key, td in SPECIAL_WASO.items():
        if key in original:
            return td
    norm = normalize_time_string(original)
    if norm is not None:
        h, m = map(int, norm.split(':'))
        return timedelta(hours=h, minutes=m)
    nums = re.findall(r'\d+', original)
    if nums:
        if '/' in original:
            vals = list(map(int, nums))
            minutes = sum(vals) / float(len(vals))
            return timedelta(minutes=minutes)
        if 'min' in original:
            return timedelta(minutes=int(nums[0]))
        if 'ore' in original or 'ora' in original:
            return timedelta(hours=int(nums[0]))
    return timedelta(0)


def parse_latency_minutes(s) -> timedelta:
    if pd.isna(s):
        return timedelta(0)
    s = str(s).lower()
    nums = re.findall(r'\d+', s)
    if not nums:
        return timedelta(0)
    minutes = int(nums[0])
    return timedelta(minutes=minutes)


def normalize_client_name(name):
    if pd.isna(name):
        return 'Sconosciuto'
    name = str(name).strip()
    name = re.sub(r'\s+', ' ', name)
    name = re.sub(r'\s+\d{1,2}[./]\d{1,2}$', '', name)
    name = re.sub(r'\s+\d{1,2}\.\d{1,2}$', '', name)
    name_lower = name.lower()
    name_map = {
        'sarah c.': 'Sarah C.',
        'sarah c': 'Sarah C.',
        'nicholas dascanio': 'Nicholas Dascanio',
        'claudia raia': 'Claudia Raia',
        'filippo bittoni': 'Filippo Bittoni',
        'nicola carattini': 'Nicola Carattini',
        'giulio tosatti': 'Giulio Tosatti',
        'gaia leoncini': 'Gaia Leoncini',
        'igor persich': 'Igor Persich',
        'igor': 'Igor Persich',
        'maria iob': 'Maria Iob',
        'maria': 'Maria Iob',
        'erika rossi': 'Erika Rossi',
        'sofia roma': 'Sofia Roma',
        'annalisa percassi': 'Annalisa Percassi',
    }
    if name_lower in name_map:
        return name_map[name_lower]
    words = name.split()
    normalized_words = []
    for word in words:
        if '.' in word:
            normalized_words.append(word.upper())
        else:
            normalized_words.append(word.capitalize())
    return ' '.join(normalized_words)


def safe_time_diff(end_time, start_time):
    if pd.isna(end_time) or pd.isna(start_time):
        return timedelta(0)
    delta = end_time - start_time
    if delta < timedelta(0):
        delta += timedelta(days=1)
    return delta


def td_to_hours(td: timedelta) -> float:
    return td.total_seconds() / 3600.0


# === FUNZIONE PRINCIPALE DI ELABORAZIONE ===

@st.cache_data
def process_sleep_data(uploaded_files):
    """Processa uno o più file Excel e restituisce DataFrame elaborato"""
    
    all_dfs = []
    
    for uploaded_file in uploaded_files:
        try:
            df = pd.read_excel(uploaded_file, sheet_name=0)
            
            # Rinomina colonne
            df = df.rename(columns={
                'Inserisci il tuo Nome e Cognome.': 'Cliente',
                'A che ora sei andato a letto? (utilizza il formato hh:mm)\xa0': 'Letto',
                'A che ora hai spento le luci per andare a dormire? (utilizza il formato hh:mm)': 'Luci_spente',
                'Quanto tempo hai impiegato per addormentarti? (indica il tempo in minuti, utilizza solo cifre numeriche)': 'Latenza_min',
                'Quante volte ti sei svegliato la scorsa notte?': 'N_risvegli',
                'Quanto tempo sei stato sveglio durante la notte? (utilizza il formato hh:mm, ad esempio, se sei stato sveglio un\'ora e mezza scrivi 01:30)': 'WASO_durata',
                'A che ora ti sei svegliato per l\'ultima volta stamattina? (utilizza il formato hh:mm)': 'Ultimo_risveglio',
                'A che ora ti sei alzato dal letto? (utilizza il formato hh:mm)': 'Alzato',
                'Start time': 'Start_time'
            })
            
            # Normalizza nomi
            df['Cliente'] = df['Cliente'].apply(normalize_client_name)
            df['Start_time_dt'] = df['Start_time'].apply(parse_start_time)
            
            # Flag no sleep
            col_ore = "All'incirca, quante ore hai dormito la scorsa notte? (utilizza il formato hh:mm)"
            df['no_sleep_flag'] = False
            if col_ore in df.columns:
                df['no_sleep_flag'] = df['no_sleep_flag'] | df[col_ore].apply(looks_like_no_sleep)
            df['no_sleep_flag'] = df['no_sleep_flag'] | df['WASO_durata'].apply(looks_like_no_sleep)
            
            # Parsing orari
            df['dt_letto'] = df['Letto'].apply(parse_clock_time)
            df['dt_luci_spente'] = df['Luci_spente'].apply(parse_clock_time)
            df['dt_alzato'] = df['Alzato'].apply(parse_clock_time)
            df['dt_ultimo_risveglio'] = df['Ultimo_risveglio'].apply(parse_clock_time)
            
            # Parsing latenza e WASO
            df['latenza'] = df['Latenza_min'].apply(parse_latency_minutes)
            df['WASO'] = df['WASO_durata'].apply(parse_duration_hhmm_or_text)
            
            # Calcoli
            df['TIB'] = df.apply(lambda r: safe_time_diff(r['dt_alzato'], r['dt_letto']), axis=1)
            df['tempo_sveglio_pre_luci'] = df.apply(lambda r: safe_time_diff(r['dt_luci_spente'], r['dt_letto']), axis=1)
            df['inerzia'] = df.apply(lambda r: safe_time_diff(r['dt_alzato'], r['dt_ultimo_risveglio']), axis=1)
            
            df['tempo_sveglio_a_letto'] = df.apply(
                lambda r: r['TIB'] if r['no_sleep_flag'] else r['tempo_sveglio_pre_luci'] + r['latenza'] + r['WASO'] + r['inerzia'],
                axis=1
            )
            
            df['TST'] = df.apply(
                lambda r: timedelta(0) if r['no_sleep_flag'] else max(timedelta(0), r['TIB'] - r['tempo_sveglio_a_letto']),
                axis=1
            )
            
            df['SPT'] = df.apply(lambda r: safe_time_diff(r['dt_ultimo_risveglio'], r['dt_luci_spente']), axis=1)
            
            df['sleep_efficiency'] = df.apply(
                lambda r: (r['TST'] / r['TIB']) if r['TIB'] > timedelta(0) else None,
                axis=1
            )
            
            # Conversioni in ore
            df['TIB_h'] = df['TIB'].apply(td_to_hours)
            df['SPT_h'] = df['SPT'].apply(td_to_hours)
            df['TST_h'] = df['TST'].apply(td_to_hours)
            df['tempo_sveglio_a_letto_h'] = df['tempo_sveglio_a_letto'].apply(td_to_hours)
            df['WASO_h'] = df['WASO'].apply(td_to_hours)
            df['latenza_h'] = df['latenza'].apply(td_to_hours)
            df['inerzia_h'] = df['inerzia'].apply(td_to_hours)
            
            all_dfs.append(df)
            
        except Exception as e:
            st.error(f"Errore nel processare {uploaded_file.name}: {str(e)}")
    
    if all_dfs:
        combined_df = pd.concat(all_dfs, ignore_index=True)
        return combined_df
    else:
        return None


# === INTERFACCIA STREAMLIT ===

# Upload files
uploaded_files = st.file_uploader(
    "Carica uno o più file Excel",
    type=['xlsx', 'xls'],
    accept_multiple_files=True
)

if uploaded_files:
    with st.spinner("Elaborazione dati in corso..."):
        df = process_sleep_data(uploaded_files)
    
    if df is not None and len(df) > 0:
        st.success(f"✅ Elaborati {len(df)} record da {len(uploaded_files)} file")
        
        # Filtro per cliente
        clienti = sorted(df['Cliente'].dropna().unique())
        
        selected_client = st.selectbox(
            "Seleziona Cliente",
            options=['Tutti'] + clienti
        )
        
        # Filtra dati per cliente selezionato
        if selected_client != 'Tutti':
            df_filtered = df[df['Cliente'] == selected_client].copy()
        else:
            df_filtered = df.copy()
        
        df_filtered = df_filtered.sort_values('Start_time_dt', ascending=False)
        
        # Tabs per diverse visualizzazioni
        tab1, tab2, tab3, tab4 = st.tabs([
            "📊 Dashboard",
            "📋 Dati Grezzi",
            "📈 Statistiche Giornaliere",
            "📉 Medie Ultimi 7 Giorni"
        ])
        
        # TAB 1: Dashboard
        with tab1:
            st.header(f"Dashboard - {selected_client}")
            
            if selected_client != 'Tutti':
                col1, col2, col3, col4 = st.columns(4)
                
                with col1:
                    st.metric("Notti Totali", len(df_filtered))
                    st.metric("Efficienza Media", f"{df_filtered['sleep_efficiency'].mean()*100:.1f}%")
                
                with col2:
                    st.metric("TST Medio", f"{df_filtered['TST_h'].mean():.1f}h")
                    st.metric("TIB Medio", f"{df_filtered['TIB_h'].mean():.1f}h")
                
                with col3:
                    st.metric("Latenza Media", f"{df_filtered['latenza_h'].mean()*60:.0f} min")
                    st.metric("WASO Medio", f"{df_filtered['WASO_h'].mean()*60:.0f} min")
                
                with col4:
                    st.metric("Tempo Sveglio a Letto", f"{df_filtered['tempo_sveglio_a_letto_h'].mean():.1f}h")
                    st.metric("Inerzia Media", f"{df_filtered['inerzia_h'].mean()*60:.0f} min")
                
                # Grafico evoluzione TST
                st.subheader("Evoluzione Tempo Totale di Sonno (TST)")
                chart_data = df_filtered[['Start_time_dt', 'TST_h']].dropna()
                chart_data = chart_data.sort_values('Start_time_dt')
                st.line_chart(chart_data.set_index('Start_time_dt')['TST_h'])
                
                # Grafico efficienza
                st.subheader("Evoluzione Efficienza del Sonno")
                chart_eff = df_filtered[['Start_time_dt', 'sleep_efficiency']].dropna()
                chart_eff = chart_eff.sort_values('Start_time_dt')
                chart_eff['sleep_efficiency'] = chart_eff['sleep_efficiency'] * 100
                st.line_chart(chart_eff.set_index('Start_time_dt')['sleep_efficiency'])
            else:
                st.info("Seleziona un cliente specifico per vedere la dashboard dettagliata")
        
        # TAB 2: Dati Grezzi
        with tab2:
            st.header("Dati Grezzi")
            
            cols_to_show = [
                'ID', 'Cliente', 'Start_time_dt',
                'Letto', 'Luci_spente', 'Alzato', 'Ultimo_risveglio',
                'Latenza_min', 'N_risvegli', 'WASO_durata'
            ]
            
            available_cols = [c for c in cols_to_show if c in df_filtered.columns]
            st.dataframe(df_filtered[available_cols], use_container_width=True)
            
            # Download
            csv = df_filtered[available_cols].to_csv(index=False).encode('utf-8')
            st.download_button(
                "📥 Scarica Dati Grezzi (CSV)",
                csv,
                f"dati_grezzi_{selected_client}.csv",
                "text/csv"
            )
        
        # TAB 3: Statistiche Giornaliere
        with tab3:
            st.header("Statistiche Elaborate Giorno per Giorno")
            
            stats_cols = [
                'ID', 'Cliente', 'Start_time_dt',
                'TIB_h', 'tempo_sveglio_a_letto_h', 'TST_h',
                'sleep_efficiency', 'latenza_h', 'inerzia_h', 'WASO_h'
            ]
            
            df_stats = df_filtered[stats_cols].copy()
            df_stats['sleep_efficiency'] = df_stats['sleep_efficiency'] * 100  # converti in %
            
            # Rinomina per leggibilità
            df_stats = df_stats.rename(columns={
                'Start_time_dt': 'Data',
                'TIB_h': 'Tempo a Letto (h)',
                'tempo_sveglio_a_letto_h': 'Tempo Sveglio (h)',
                'TST_h': 'Tempo Dormito (h)',
                'sleep_efficiency': 'Efficienza (%)',
                'latenza_h': 'Latenza (h)',
                'inerzia_h': 'Inerzia (h)',
                'WASO_h': 'WASO (h)'
            })
            
            st.dataframe(df_stats, use_container_width=True)
            
            # Download
            csv_stats = df_stats.to_csv(index=False).encode('utf-8')
            st.download_button(
                "📥 Scarica Statistiche Giornaliere (CSV)",
                csv_stats,
                f"statistiche_giornaliere_{selected_client}.csv",
                "text/csv"
            )
        
        # TAB 4: Medie Ultimi 7 Giorni
        with tab4:
            st.header("Medie degli Ultimi 7 Giorni")
            
            if selected_client != 'Tutti':
                # Calcola medie ultimi 7 giorni
                df_sorted = df_filtered.sort_values('Start_time_dt')
                max_date = df_sorted['Start_time_dt'].max()
                window_start = max_date - pd.Timedelta(days=7)
                df_window = df_sorted[df_sorted['Start_time_dt'] >= window_start]
                
                st.info(f"📅 Periodo: {window_start.strftime('%d/%m/%Y')} - {max_date.strftime('%d/%m/%Y')} ({len(df_window)} notti)")
                
                col1, col2 = st.columns(2)
                
                with col1:
                    st.subheader("Tempi di Sonno")
                    st.metric("TST Medio", f"{df_window['TST_h'].mean():.2f} h")
                    st.metric("TIB Medio", f"{df_window['TIB_h'].mean():.2f} h")
                    st.metric("SPT Medio", f"{df_window['SPT_h'].mean():.2f} h")
                    st.metric("Tempo Sveglio a Letto", f"{df_window['tempo_sveglio_a_letto_h'].mean():.2f} h")
                
                with col2:
                    st.subheader("Qualità del Sonno")
                    st.metric("Efficienza Media", f"{df_window['sleep_efficiency'].mean()*100:.1f}%")
                    st.metric("Latenza Media", f"{df_window['latenza_h'].mean()*60:.1f} min")
                    st.metric("WASO Medio", f"{df_window['WASO_h'].mean()*60:.1f} min")
                    st.metric("Inerzia Media", f"{df_window['inerzia_h'].mean()*60:.1f} min")
                
                # Tabella riassuntiva
                st.subheader("Dettaglio Ultimi 7 Giorni")
                detail_cols = ['Start_time_dt', 'TST_h', 'TIB_h', 'sleep_efficiency', 'latenza_h', 'WASO_h']
                df_detail = df_window[detail_cols].copy()
                df_detail['sleep_efficiency'] = df_detail['sleep_efficiency'] * 100
                df_detail = df_detail.rename(columns={
                    'Start_time_dt': 'Data',
                    'TST_h': 'TST (h)',
                    'TIB_h': 'TIB (h)',
                    'sleep_efficiency': 'Efficienza (%)',
                    'latenza_h': 'Latenza (h)',
                    'WASO_h': 'WASO (h)'
                })
                st.dataframe(df_detail, use_container_width=True)
            else:
                # Mostra medie per tutti i clienti
                st.subheader("Medie Ultimi 7 Giorni per Cliente")
                
                summary_data = []
                for client in clienti:
                    df_client = df[df['Cliente'] == client].sort_values('Start_time_dt')
                    if len(df_client) > 0:
                        max_date = df_client['Start_time_dt'].max()
                        window_start = max_date - pd.Timedelta(days=7)
                        df_window = df_client[df_client['Start_time_dt'] >= window_start]
                        
                        summary_data.append({
                            'Cliente': client,
                            'Notti': len(df_window),
                            'TST Medio (h)': df_window['TST_h'].mean(),
                            'TIB Medio (h)': df_window['TIB_h'].mean(),
                            'Efficienza (%)': df_window['sleep_efficiency'].mean() * 100,
                            'Latenza (min)': df_window['latenza_h'].mean() * 60,
                            'WASO (min)': df_window['WASO_h'].mean() * 60
                        })
                
                df_summary = pd.DataFrame(summary_data)
                st.dataframe(df_summary, use_container_width=True)
                
                # Download
                csv_summary = df_summary.to_csv(index=False).encode('utf-8')
                st.download_button(
                    "📥 Scarica Riepilogo Tutti i Clienti (CSV)",
                    csv_summary,
                    "riepilogo_tutti_clienti_ultimi7giorni.csv",
                    "text/csv"
                )
    else:
        st.error("Nessun dato valido trovato nei file caricati")
else:
    st.info("👆 Carica uno o più file Excel per iniziare l'analisi")
    
    # Istruzioni
    with st.expander("📖 Istruzioni"):
        st.markdown("""
        ### Come usare l'app:
        
        1. **Carica file Excel**: Clicca sul pulsante in alto e seleziona uno o più file Excel dei diari del sonno
        2. **Seleziona cliente**: Usa il menu a tendina per filtrare i dati di un cliente specifico
        3. **Esplora i dati**: Naviga tra le diverse tab per vedere:
           - 📊 **Dashboard**: Metriche principali e grafici
           - 📋 **Dati Grezzi**: Dati originali del questionario
           - 📈 **Statistiche Giornaliere**: Calcoli elaborati per ogni notte
           - 📉 **Medie Ultimi 7 Giorni**: Statistiche aggregate
        
        ### Metriche calcolate:
        - **TIB** (Time in Bed): Tempo totale passato a letto
        - **TST** (Total Sleep Time): Tempo effettivamente dormito
        - **Efficienza**: TST / TIB × 100
        - **Latenza**: Tempo per addormentarsi
        - **WASO**: Tempo sveglio durante la notte
        - **Inerzia**: Tempo tra ultimo risveglio e alzata
        """)
