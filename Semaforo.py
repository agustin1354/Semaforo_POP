import streamlit as st
import pandas as pd
from io import StringIO
import base64
from datetime import datetime
import csv

# Hardcoded data from the provided Excel sheets (parsed as CSV-like strings)
# Sheet 1: semaforo pop ice
semaforo_data = """SITIO,,emplazamiento,EECC,Cabecera,AA FUSION,AA TX,RESTO AA,GE estado,MP GE,GE BAT,UPS BAT,MP UPS,M.T.,MT MP,termografia,termo fecha.,A. T. Enfriamiento,fecha a.t,A. Aceite GE,fecha a.a.,A. combus,fecha a.c.
Colonia Valentina TASA,,,ICE,ANDINA,no ok,,,,45435,45021,no apli,45629,no apli,no apli,ok,45510,no apli,no apli,ok,45539,no normal,45503
Neuquen,,,ICE,ANDINA,no ok,,,,45499,44948,prox,45638,ok,45730,ok,45519,no apli,no apli,ok,45539,no normal,45503
Bariloche,,,ICE,ANDINA,,,,,45394,,prox,45636,no apli,no apli,ok,45498,no apli,no apli,no ok,45503,no normal,45503
MDP CENTRO,,ARBA0032,ICE,BS AS,no ok,ok,ok,ok,45555,45555,ok,45582,ok,45752,ok,45663,no apli,no apli,ok,45511,no normal,45506
ROCHA GE,perkins,ARBA0141,ICE,BS AS,,no ok,,ok,45447,45385,no ok,45835,no apli,no apli,ok,45497,ok,45531,no normal,45470,no normal,45498
,cummins,,,,,,,ok,45392,45484,no ok,,,,,,ok,45531,ok,45574,no normal,45498
CHIVILCOY,,ARBA0150,ICE,BS AS,ok,ok,ok,ok,45489,44998,no ok,45539,pendiente,24/24/25,,45525,no ok,45524,ok,45559,no normal,45567
MDP NORTE,,ARBA0221,ICE,BS AS,ok,ok,no ok,ok,45427,45741,no ok,45580,no apli,no apli,ok,45505,no ok,45524,ok,45470,ok,45510
Bahia Blanca,,ARBA0222,ICE,BS AS,ok,ok,no ok,no ok,45685,45462,prox,45636,ok,45589,ok,45628,no apli,no apli,ok,45511,no normal,45510
Independencia,,ARBA8171,ICE,BS AS,ok,ok,ok,ok,45491,45118,no apli,45624,no apli,no apli,ok,45495,no apli,no apli,ok,45503,no normal,45510
Parque San Martin//bal3 los hornos,,ARBA0679,ICE,BS AS,,,,,45568,45184,ok,45517,no apli,pendiuente,ok,45500,no apli,no apli,ok,45511,no normal,45498
HUB Balcarce,mitsubhisi,ARBA1427,ICE,BS AS,ok,ok,ok,ok,45435,44957,ok,45742,ok,45674,,,no apli,no apli,no normal,45601,no normal,45510
HUB Balcarce,cummins,,,,,,,ok,45673,45261,,,,,,,,,,,no normal,45510
Trelew TASA,,,ICE,PATAGONIA,,,,,45302,45398,prox,45616,no apli,no apli,ok,45517,no apli,no apli,ok,45511,no ok,45541
Comodoro Rivadavia,,,ICE,PATAGONIA,,no ok,,no ok,,45102,prox,45622,no apli,no apli,ok,22/1124,no apli,no apli,,,,
BARRIO PUEYRREDON (CHU),,,ICE,PATAGONIA,,,,,45362,44686,no apli,45630,no apli,no apli,ok,45523,no apli,no apli,no normal,45511,ok,45559
SANTA ROSA,,,ICE,PATAGONIA,,,,,45505,44729,prox,45638,no apli,no apli,ok,45503,no ok,45542,ok,45524,ok,45503
Rio Gallegos TASA,,,ICE,PATAGONIA,,,,,45462,45462,prox,45639,no apli,no apli,ok,45632,no apli,no apli,ok,45511,no ok,45559
"""

# Sheet 2: datos (with escaped commas in complex fields)
datos_data = """EMPLAZAMIENTO,SITIO,EECC,ZONA,Cabecera,CATEGORIA,7.1.1Mantenimiento de Sistemas de AA,7.1.2 Mantenimiento de grupos electrogenos, generadores moviles y generadores para energia no convencional,7.1.3 Mantenimiento tableros de Corriente Alterna (CA),7.1.4 Mantenimiento Subestacion Electrica,7.1.5 Mantenimiento de UPS e Inversores,7.1.6 Mantenimiento de sistemas de monitoreo y Alarmas,7.1.7 Mantenimiento de Sistema SOlar ,7.1.8 Mantenimiento Sistema Eolico,Mes,Fecha Revision,Responsable,Observacion,Relevamiento,Relevado,Redundancia,UPS,Inversor,Rectificadores,Baterias,Detalle,Autonomia,GE,AA,UPS2,Inversores,GE3,Fecha del Relevamiento,Estado,Numero de Semana,Pendientes - Finalizados
ARNQ0026,Colonia Valentina TASA,ICE,INTERIOR,ANDINA,HL3,"2x20TR Westric + 2IW 10TR en falla","ok - service ok - activo","ok - en condiciones",N/A,en curso,programar prueba con el NOC,N/A,N/A,julio,45504,Eduardo Campos,"equipos IW sin refrigerante",8/13/2024,,,,,,,,,,SI,x,SI,SI,45517,Relevado,33,
ARNQ0047,Neuquen,ICE,INTERIOR,ANDINA,HL3,"2x25Tr Westric + 1 IW10TR - operativos","ok - service ok - activo","ok - en condiciones",obra nueva,a programar,programar prueba con el NOC,N/A,N/A,julio,45503,Eduardo Campos,"obra en curso - instalacion en garantia",7/18/2024,,,,,,,,,,SI,SI,x,SI,45491,Relevado,29,
ARRN0050,Bariloche,ICE,INTERIOR,ANDINA,HL3,,,,,,,,,,,Vega,,,,,,,,,,,,SI,SI,x,SI,Pendiente Planificacion,,Pendiente Planificacion,
ARBA0032,MDP CENTRO,ICE,INTERIOR,BS AS,HL3,"ok-- 2 Equipos DW-30 y 3 equipos IW-10","ok--- service 14/9/23-- bateria 29/7/22 (acordado cambiar en service proximo)","ok tablero-- termografia 23/10/23","ok-- 23/3/24","planificado 15 y 16 de octubre",N/A,N/A,N/A,Julio,45502,Cuzzoni,"Error en el diseño de la sala, respecto a los AA. se remplazaron un par de correas en la visita de un aire de Tx 1er piso. la bateria del GEF vencia el dia de la visita, se acordo hacer el remplazo el dia del service (1 mes).",Cuzzoni,SI,"5 (2 DW 30TR + 3 IW 10TR)",Ok,,,2019,,Sin Datos,2050kVA,SI,SI,x,SI,45502,Relevado,31,
ARBA0141,ROCHA,ICE,INTERIOR,BS AS,HL3,"Ok - 2 Westric 30TR Service 1/8(2024","OK - Service 10/04/2024 - Bateria 11/07/2024","Ok Tablero - Ok Termografía (20°)","A cargo de la prestadora","OK -  Mantenimiento 2/8/24 / Autonomía 2Hs",N/A,N/A,N/A,Agosto,45506,Olmedo,"2 bancos nuevos de baterías UPS Shoto 6 - GFMHR - 700XW",Olmedo,SI,"2 EQUIPOS WESTRIC DE 30TR - Modelo: IW","2 UPS Marca ZTE ZXUPSE Q200 Modelo 120 KVA",,,2018,,sin datos,1000kVA,,,,,45505,Relevado,31,
ARBA0150,CHIVILCOY,ICE,INTERIOR,BS AS,HL3,"OK - Con observaciones","OK - Service 16/7/24 / Bateria 13/03/23","OK Tablero",OK,"OK - UPS Septiembre (Bateria A Aut 4 Horas y B aut 1,3 Hs)",N/A,N/A,N/A,Julio,45492,Casella,"Al momento de instalar los AA de fusion (Westric), instalaron mal el cerramiento de cortinas, Hoy no hay problerma, ya que la sala es compartida con la neax, y sobra la refrigeracion.",,,,,,,,,,,SI,SI,x,SI,45492,Relevado,29,
ARBA0221,MDP NORTE,ICE,INTERIOR,BS AS,HL3,"Ok.- 2 RC group de 20tr-- con observaciones.","ok-- service 15/5/24--- Bateria 30/3/23","ok tablero-- termografia pendiente--con observaciones.","No Posee","planificado 17 y 18 de octubre",N/A,N/A,N/A,Julio,45503,Cuzzoni,"Aires de sala fusion, obsoletos y condensadoras afectadas por una pedrada. en proceso de recambio por parte de obras. Se encontro un equipo de Aire de sala Tx pb con el compresor protegido por alta, lo revisaron y quedo en observacion. Se pasara a verificar nuevamente. El TGCA esta obsoleto (cargado en MDR y pasado a planificacion). TTA: Enelec del año 95, con fallas reiteradas pero operativo, cargado en MDR y en proceso de recambio.",Cuzzoni,SI,"2 Equipos RcGroup (20 ton c/u)de 30 años aprox de antigüedad",Ok,,,2019,,Sin Datos,550kVA,SI,SI,x,SI,45503,Relevado,31,
ARBA0222,Bahia Blanca,ICE,INTERIOR,BS AS,HL3,"2 Westric DW-15","ok, ultimo service 01/2024.","ok.. termografia 23-9-23.","Falta Mantenimiento anual","Falta Mantenimiento anual",N/A,N/A,N/A,Agosto,45519,Bonello,,Bonello,SI,"2 equipos de 20tr Westric (modo manual por fallo en PLC) + 3 equipos inrow de 10tr","UPS Huawei 5000E 200KVA por rama",,,2018,,Sin Datos,2000kVA,SI,SI,x,SI,45519,Relevado,33,
ARBA8171,Independencia,ICE,INTERIOR,BS AS,HL3,"3x20Tr. westric Gestión ok. 1 equipo fuera de servicio.","ok--service 18/7/24",,"No Posee","Falta Mantenimiento anual",N/A,N/A,N/A,Agosto,45519,Bonello,,Baja,,,,,,,,,,,,,,45519,Relevado,33,
ARBA9658,Parque San Martin,ICE,INTERIOR,BS AS,HL3,"Ok - 3 Westric 30TR Service 2/8/24","Ok - Service 15/9/23 - Batería 15/9/23","Ok--service 18/7/24","A cargo de la prestadora","OK -  Mantenimiento 18/8/24 / Autonomía 2Hs",N/A,N/A,N/A,Agosto,45516,Olmedo,"UPS 2 bancos de baterías Leoch c/u.",Capo,SI,"3 EQUIPOS WESTRIC DE 30TR - Modelo: DW-030","2 UPS Marca ZTE ZXUPSE Q200 Modelo 120 KVA",,,2019,"2 Bancos de 80 baterías Leoch LPX12-200 por cada UPS",Sin Datos,550kVA,,,,,45509,Relevado,32,
ARBA1427,HUB Balcarce,ICE,INTERIOR,BS AS,E.T,"salon principal 2 DW-30 0km. iptv 2 DW-30 ok.",,,"ok-25/11/23","nov del 23 realizado por la cabecera sin termografia.",N/A,N/A,N/A,Julio,45488,Cuzzoni,,,,,,,,,,,,,,,,,,,
ARCB0034,Trelew TASA,ICE,INTERIOR,PATAGONIA,HL3,"3 Equipos - 2 Westric (Uno nuevo y uno viejo) 1 Trane - Observaciones","OK - Service 11/01/24 / Bateria 16/04/24","ok--service 18/7/24","No Posee","UPS - Huawei (10 Horas)","La hizo la cabecera",N/A,N/A,Agosto,45532,Bolli Sebastian,"Se tiene planificado agregar AA nuevos, se van a cambiar 2 AA, 1 westric y 1 trane. Arrancan en septiembre la obra - UPS lado, una bateria dañada - La descarga la hizo la cabecera - SI mandamos una bateria, ellos la cambian. / Continua, planta de energia Delta, con bateria Enersystem dañadas. Equipos de sala Movistar (Funcionan al 50% hace mas de 10 años) - Sala conmutacion, estan trabajando en los equipos.",,,,,,,,,,,NO,SI,x,SI,45532,Relevado,35,"Madeo de vacaciones - El lunes lo hablo"
ARCB0044,Comodoro Rivadavia,ICE,INTERIOR,PATAGONIA,HL3,"2 Equipos Westric - No estan subido a simor","Fuera de servicio","ok--service 18/7/24","No Posee","UPS - Huawei (Falta rutina anual)",,N/A,N/A,Agosto,45532,Bolli Sebastian,"Sala de TX - Fusion, 1 equipo con perdidas.",,,,,,,,,,,NO,SI,x,SI,45532,Relevado,35,
ARCB0388,BARRIO PUEYRREDON (CHU),ICE,INTERIOR,PATAGONIA,HL3,"3 Equipos - 1 Westric Nuevo OK / 2 Airdata (De los 4 comp 1 comp)","OK - 10/06/24 / Bateria para el cambio (15 dias para el cambio)","ok--service 18/7/24","No Posee","Inversores - Hablar con la cabecera",,N/A,N/A,Agosto,45532,De Tapia,"Los AA airdata estan obsoletos, lo tiene madeo.",,,,,,,,,,,NO,NO,,NO,45532,Relevado,35,"Madeo de vacaciones - El lunes lo hablo"
ARPA0040,SANTA ROSA,ICE,INTERIOR,PATAGONIA,HL3,"3x30Tr Westric - operativos al 100%","service en fecha - observado por fallo en intercambiador","ok--service 18/7/24",N/A,"2 equipos emerson - no programado","programar prueba con el NOC",N/A,N/A,agosto,12-Aug,Eduardo Campos,"GEF con fallo de intercambiador",7/30/2024,finalizado,,,,,,,,,SI,x,SI,SI,45503,Relevado,31,
ARSC0007,Rio Gallegos TASA,ICE,INTERIOR,PATAGONIA,HL3,OK,"OK - Service 19/06/24 - Bateria sin datos.","ok--service 18/7/24","No posee","OK - UPS (Sin rutina mayor) Huawei UPS500E - NARADA 12HRL700 Cantidad 160",N/A,N/A,N/A,Agosto,45526,Urrusuno Leandro Antonio,"Fernando Arugchet - Sala fusion 4, 2 - Westric DW - 020. 2 Westric DW - 008 (Son 6 Compresores OK) Carel subida a simor (EPSTP 1678 250919) / EWSD De 2 compresores andan uno solo. (15 dias)",,,,,,,,,,,SI,SI,x,SI,45526,Relevado,34,
"""

# Function to preprocess CSV string (quote fields with commas)
def preprocess_csv_string(csv_string):
    lines = csv_string.splitlines()
    header = lines[0]
    rows = lines[1:]
    processed_rows = [header]
    for row in rows:
        # Split row by commas, but preserve commas within quoted fields
        try:
            parsed_row = list(csv.reader([row], skipinitialspace=True))[0]
            # Ensure the row has the same number of columns as the header
            header_len = len(header.split(','))
            if len(parsed_row) < header_len:
                parsed_row.extend([''] * (header_len - len(parsed_row)))
            elif len(parsed_row) > header_len:
                parsed_row = parsed_row[:header_len]
            # Quote fields that contain commas
            parsed_row = [f'"{x}"' if ',' in x and not x.startswith('"') else x for x in parsed_row]
            processed_rows.append(','.join(parsed_row))
        except Exception as e:
            st.warning(f"Skipping problematic row: {row}. Error: {e}")
            continue
    return '\n'.join(processed_rows)

# Load data into DataFrames with error handling
try:
    df_semaforo = pd.read_csv(StringIO(semaforo_data), quoting=csv.QUOTE_ALL, on_bad_lines='skip')
except Exception as e:
    st.error(f"Error loading semaforo_data: {e}")
    df_semaforo = pd.DataFrame()

try:
    processed_datos = preprocess_csv_string(datos_data)
    df_datos = pd.read_csv(StringIO(processed_datos), quoting=csv.QUOTE_ALL, on_bad_lines='skip')
except Exception as e:
    st.error(f"Error loading datos_data: {e}")
    df_datos = pd.DataFrame()

# Function to convert Excel serial dates to datetime
def excel_date_to_datetime(serial):
    try:
        if pd.isna(serial) or serial in ['', 'no apli', 'prox', 'pendiente']:
            return serial
        if isinstance(serial, str) and '/' in serial:
            return serial  # Keep date strings like '24/24/25' as is
        serial = float(serial)
        return datetime(1899, 12, 30) + pd.Timedelta(days=serial)
    except:
        return serial

# Apply conversion to date columns in df_semaforo
date_cols_semaforo = ['GE estado', 'MP GE', 'GE BAT', 'UPS BAT', 'MP UPS', 'M.T.', 'MT MP', 'termografia', 'termo fecha.', 'A. T. Enfriamiento', 'fecha a.t', 'A. Aceite GE', 'fecha a.a.', 'A. combus', 'fecha a.c.']
if not df_semaforo.empty:
    for col in date_cols_semaforo:
        if col in df_semaforo.columns:
            df_semaforo[col] = df_semaforo[col].apply(excel_date_to_datetime)

# Apply conversion to date columns in df_datos
date_cols_datos = ['Fecha Revision', 'Fecha del Relevamiento']
if not df_datos.empty:
    for col in date_cols_datos:
        if col in df_datos.columns:
            df_datos[col] = pd.to_datetime(df_datos[col], errors='coerce', dayfirst=False)

# Merge the two DataFrames
if not df_semaforo.empty and not df_datos.empty:
    df_merged = pd.merge(df_semaforo, df_datos, left_on='SITIO', right_on='SITIO', how='outer', suffixes=('_semaforo', '_datos'))
else:
    df_merged = pd.DataFrame()
    st.error("No se pudieron cargar los datos. Verifica los archivos de entrada.")

# Streamlit App
st.title("Dashboard Ejecutivo para Semaforo POP ICE")

if not df_merged.empty:
    # Sidebar for filters
    st.sidebar.header("Filtros")
    cabecera_col = 'Cabecera_semaforo' if 'Cabecera_semaforo' in df_merged.columns else 'Cabecera_datos'
    zona_col = 'ZONA' if 'ZONA' in df_merged.columns else None
    selected_cabecera = st.sidebar.multiselect("Cabecera", options=df_merged[cabecera_col].dropna().unique(), default=df_merged[cabecera_col].dropna().unique())
    if zona_col:
        selected_zona = st.sidebar.multiselect("Zona", options=df_merged[zona_col].dropna().unique(), default=df_merged[zona_col].dropna().unique())
    else:
        selected_zona = []

    # Filter data
    filtered_df = df_merged
    if selected_cabecera:
        filtered_df = filtered_df[filtered_df[cabecera_col].isin(selected_cabecera)]
    if selected_zona and zona_col:
        filtered_df = filtered_df[filtered_df[zona_col].isin(selected_zona)]

    # Executive Summary
    st.header("Resumen Ejecutivo")
    col1, col2, col3 = st.columns(3)

    # Count OK/NO OK in key status columns
    status_cols = ['AA FUSION', 'AA TX', 'RESTO AA', 'GE BAT', 'UPS BAT', 'M.T.', 'termografia', 'A. T. Enfriamiento', 'A. Aceite GE', 'A. combus']
    status_cols = [col for col in status_cols if col in df_merged.columns]
    if status_cols:
        ok_count = (filtered_df[status_cols] == 'ok').sum().sum()
        no_ok_count = (filtered_df[status_cols].isin(['no ok', 'no normal', 'prox', 'pendiente'])).sum().sum()
        total = ok_count + no_ok_count
        col1.metric("Estados OK", ok_count)
        col2.metric("Estados NO OK", no_ok_count)
        col3.metric("Porcentaje OK", f"{(ok_count / total * 100):.1f}%" if total > 0 else "N/A")
    else:
        st.warning("No se encontraron columnas de estado para el resumen.")

    # Color-coded Table (Semaforo style)
    st.header("Tabla Semaforo (Color-coded)")
    def color_status(val):
        if str(val).lower() == 'ok':
            return 'background-color: green; color: white'
        elif str(val).lower() in ['no ok', 'no normal', 'prox', 'pendiente']:
            return 'background-color: red; color: white'
        elif str(val).lower() == 'no apli':
            return 'background-color: gray; color: white'
        return ''

    styled_df = filtered_df.style.applymap(color_status, subset=status_cols)
    st.dataframe(styled_df)

    # Detailed Data with PDF Uploads
    st.header("Datos Detallados con Evidencias PDF")
    if 'evidences' not in st.session_state:
        st.session_state.evidences = {}

    # Identify date columns for PDF uploads
    all_date_cols = list(set(date_cols_semaforo + date_cols_datos))

    for index, row in filtered_df.iterrows():
        with st.expander(f"Sitio: {row['SITIO']} - Emplazamiento: {row.get('emplazamiento', 'N/A')}"):
            st.write(row.to_dict())
            
            # For each date column, allow PDF upload
            for date_col in all_date_cols:
                if date_col in row and pd.notna(row[date_col]) and str(row[date_col]).lower() not in ['no apli', 'prox', 'pendiente']:
                    date_key = f"{row['SITIO']}_{date_col}_{row[date_col]}"
                    st.subheader(f"Evidencia para {date_col}: {row[date_col]}")
                    
                    # Upload PDF
                    uploaded_file = st.file_uploader(f"Subir PDF para {date_col}", type="pdf", key=date_key)
                    if uploaded_file:
                        st.session_state.evidences[date_key] = uploaded_file
                    
                    # Display existing PDF if uploaded
                    if date_key in st.session_state.evidences:
                        pdf_file = st.session_state.evidences[date_key]
                        try:
                            base64_pdf = base64.b64encode(pdf_file.getvalue()).decode('utf-8')
                            pdf_display = f'<iframe src="data:application/pdf;base64,{base64_pdf}" width="700" height="1000" type="application/pdf"></iframe>'
                            st.markdown(pdf_display, unsafe_allow_html=True)
                        except Exception as e:
                            st.error(f"Error displaying PDF for {date_key}: {e}")

# Instructions to run the app
st.markdown("---")
st.info("Para ejecutar esta aplicación: 1. Instala Streamlit con `pip install streamlit pandas`. 2. Guarda este código en un archivo .py. 3. Ejecuta `streamlit run tu_archivo.py`. La app se abrirá en tu navegador para visualización interactiva y subida de PDFs.")
