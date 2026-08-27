import streamlit as st
import openpyxl
import os
import csv
from datetime import datetime

# --- 1. CONFIGURACIÓN: RUTA DEL ARCHIVO MAESTRO ---
# El archivo debe estar en la misma carpeta que app.py
RUTA_PLANTILLA_MAESTRA = "Plantilla.xlsx"
ARCHIVO_LOG = "historial_correcciones.csv" # Nombre del archivo de registro
CARPETA_SUBIDAS = "examenes_subidos"  # Nombre de la carpeta donde se guardarán

# --- 2. CONFIGURACIÓN DEL EXAMEN ---
CONFIGURACION_EXAMEN = {
    'ESTADISTICA (25 PTOS)': {
        'J6':  {'puntos': 2, 'regla': 'formula', 'keyword': 'COUNT'},  
        'J7':  {'puntos': 3, 'regla': 'formula', 'keyword': 'BLANK'},  
        'J9':  {'puntos': 2, 'regla': 'formula', 'keyword': 'COUNTA'}, 
        'J10': {'puntos': 3, 'regla': 'formula', 'keyword': 'BLANK'}, 
        'J14': {'puntos': 5, 'regla': 'formula', 'keyword': 'IF', 'fijar_rango': True}, 
        'J15': {'puntos': 5, 'regla': 'formula', 'keyword': 'IF', 'fijar_rango': True},
        'J16': {'puntos': 5, 'regla': 'formula', 'keyword': 'IF', 'fijar_rango': True},
    },
    'MATEMATICA (20 PTOS)': {
        'G6':  {'puntos': 5, 'regla': 'formula', 'keyword': 'SUM'},    
        'G10': {'puntos': 5, 'regla': 'formula', 'keyword': 'SUMIF', 'fijar_rango': True}, 
        'G11': {'puntos': 5, 'regla': 'formula', 'keyword': 'SUMIF', 'fijar_rango': True},
        'G12': {'puntos': 5, 'regla': 'formula', 'keyword': 'SUMIF', 'fijar_rango': True},
    },
    'BASE DATOS - GRAFICO (50 ptos)': {
        'G5': {'puntos': 10, 'regla': 'formula', 'keyword': 'VLOOKUP', 'fijar_rango': True}, 
        'H5': {'puntos': 5,  'regla': 'valor',   'keyword': None},      
        'I5': {'puntos': 10, 'regla': 'formula', 'keyword': 'VLOOKUP', 'fijar_rango': True}, 
        'J5': {'puntos': 10, 'regla': 'formula', 'keyword': 'VLOOKUP', 'fijar_rango': True}, 
        'K5': {'puntos': 5,  'regla': 'valor',   'keyword': None},      
    }
}

PUNTAJE_GRAFICO = 10
PENALIDAD_FIJAR_RANGO = 0.5  # Cambio solicitado

def guardar_archivo_en_servidor(archivo_subido):
    """Guarda el archivo subido en una carpeta con fecha y hora."""
    try:
        if not os.path.exists(CARPETA_SUBIDAS):
            os.makedirs(CARPETA_SUBIDAS)
        
        # Generar nombre único: YYYYMMDD_HHMMSS_Nombre.xlsx
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nuevo_nombre = f"{timestamp}_{archivo_subido.name.replace(' ', '_')}"
        ruta_completa = os.path.join(CARPETA_SUBIDAS, nuevo_nombre)
        
        with open(ruta_completa, "wb") as f:
            f.write(archivo_subido.getbuffer())
        return True, nuevo_nombre
    except Exception as e:
        return False, str(e)

def guardar_log(nombre_archivo, puntos, maximo):
    """Guarda un registro en un archivo CSV."""
    existe = os.path.exists(ARCHIVO_LOG)
    
    try:
        with open(ARCHIVO_LOG, mode='a', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            
            # Si el archivo es nuevo, escribimos los encabezados
            if not existe:
                writer.writerow(["Fecha", "Hora", "Archivo Analizado", "Puntaje", "Maximo", "Nota (0-20)"])
            
            # Datos del registro
            ahora = datetime.now()
            fecha = ahora.strftime("%Y-%m-%d")
            hora = ahora.strftime("%H:%M:%S")
            nota = (puntos/maximo)*20 if maximo > 0 else 0
            
            writer.writerow([fecha, hora, nombre_archivo, round(puntos, 2), maximo, round(nota, 2)])
    except Exception as e:
        st.error(f"No se pudo guardar el log: {e}")

def verificar_fijar_rango(formula):
    """Verifica si la fórmula contiene '$'."""
    return "$" in str(formula)

def corregir_hoja_validacion(wb_alumno):
    """
    Lógica especial para la hoja VALIDACIÓN (5 PTOS)
    Revisa Nombres de Rango y Listas de Validación.
    """
    puntos = 0
    max_puntos = 5
    log = []
    nombre_hoja = "VALIDACIÓN (5 PTOS)"
    
##    log.append(f"**--- {nombre_hoja} ---**")

    if nombre_hoja not in wb_alumno.sheetnames:
        log.append(f"**--- {nombre_hoja} (0/{max_puntos} pts) ---**")
        log.append(f"❌ Falta la hoja {nombre_hoja}")
        return 0, max_puntos, log

    ws = wb_alumno[nombre_hoja]

    # --- 1. Validar Nombre de Rango (A5:C8 -> PRODUCTO/S) ---
    # Los nombres se guardan a nivel de libro (workbook)
    nombres_aceptados = ["PRODUCTO", "Producto", "PRODUCTOS", "Productos"]
    rango_encontrado = False
    
    # Iteramos sobre todos los nombres definidos en el Excel
    if wb_alumno.defined_names:
        for dn in wb_alumno.defined_names.values():
            if dn.name.upper() in nombres_aceptados:
                # Verificamos que apunte a A5:C8 (aproximadamente, openpyxl devuelve strings complejos)
                referencia = str(dn.attr_text).upper().replace("$", "") # Ej: 'VALIDACION (5PTOS)'!$A$5:$C$8
                # Caso A: Referencia a celdas normales ($A$5:$C$8)
                es_rango_celdas = "A5" in referencia and "C8" in referencia
                # Caso B: Referencia a una Tabla (Tabla1[#Todo], Table1[#All])
                # Las tablas siempre usan corchetes [] o la palabra Tabla/Table
                es_tabla = "Tabla" in referencia or "Table" in referencia or "[" in referencia
                
                if es_rango_celdas or es_tabla:
                    rango_encontrado = True
                    break
    
    if rango_encontrado:
        puntos += 2
        log.append("✅ Nombre de Rango (A5:C8): Correcto (+2 pts)")
    else:
        log.append("❌ Nombre de Rango: No se encontró el nombre 'Producto' o 'Productos' asignado a A5:C8.")

    # --- 2. Validar Lista en G11 (Fuente B12:B14) ---
    validacion_correcta = False
    try:
        # openpyxl guarda las validaciones en una lista
        validaciones = ws.data_validations.dataValidation
        for val in validaciones:
            # val.sqref es el rango donde aplica la validación (puede ser 'G11' o 'G11 G12')
            if "G11" in str(val.sqref):
                # Verificar que sea tipo Lista
                if val.type == "list":
                    # Verificar la fórmula (source). Debe contener B12 y B14
                    formula = str(val.formula1).upper().replace("$", "")
                    if "B12" in formula and "B14" in formula:
                        validacion_correcta = True
    except:
        pass # Si falla leyendo validaciones, asumimos incorrecto

    if validacion_correcta:
        puntos += 3
        log.append("✅ Validación de Datos (G11): Correcto (+3 pts)")
    else:
        log.append("❌ Validación de Datos (G11): No se encontró una lista desplegable referenciando a B12:B14.")

    # Insertar encabezado con puntaje al final
    log.insert(0, f"**--- {nombre_hoja} ({puntos}/{max_puntos} pts) ---**")
    return puntos, max_puntos, log

def corregir_examen(archivo_maestro, archivo_alumno):
    # Cargar libros
    try:
        # data_only=True lee los valores calculados
        wb_m_val = openpyxl.load_workbook(archivo_maestro, data_only=True)
        wb_a_val = openpyxl.load_workbook(archivo_alumno, data_only=True)
        # data_only=False lee las fórmulas
        wb_a_form = openpyxl.load_workbook(archivo_alumno, data_only=False)
    except Exception as e:
        return 0, 0, [f"❌ Error crítico leyendo archivos Excel: {e}"]

    puntaje_total = 0.0
    puntaje_maximo = 0
    
    # Listas para ordenar el reporte final
    reporte_inicial = [] # Estadística y Matemática
    reporte_bd = []      # Base de Datos y Gráfico

    # 1. Corregir Hojas Estándar
    for hoja, celdas in CONFIGURACION_EXAMEN.items():
        # Calcular puntos totales posibles de esta hoja
        pts_posibles_hoja = sum(c['puntos'] for c in celdas.values())
        
        if hoja not in wb_a_val.sheetnames:
            puntaje_maximo += pts_posibles_hoja
            msg = f"**--- {hoja} (0/{pts_posibles_hoja} pts) ---**\n❌ **Falta Hoja**: {hoja}"
            
            # Agregamos error a la lista correspondiente
            if "BASE DATOS" in hoja:
                reporte_bd.append(msg)
            else:
                reporte_inicial.append(msg)
            continue

        ws_m_v = wb_m_val[hoja]
        ws_a_v = wb_a_val[hoja]
        ws_a_f = wb_a_form[hoja]

        # Buffer temporal para la hoja actual
        buffer_hoja = []
        puntos_seccion = 0.0 # Nuevo acumulador local
        #buffer_hoja.append(f"**--- {hoja} ---**")        
        
        for celda_coord, config in celdas.items():
            pts_posibles = config['puntos']
            puntaje_maximo += pts_posibles
            
            try:
                val_maestro = ws_m_v[celda_coord].value
                val_alumno = ws_a_v[celda_coord].value
                form_alumno = str(ws_a_f[celda_coord].value)
            except:
                #reporte.append(f"⚠️ Error leyendo celda {celda_coord}")
                buffer_hoja.append(f"⚠️ Error leyendo celda {celda_coord}")
                continue

            # Comparar VALOR
            es_correcto = False
            try:
                if val_maestro is None:
                    es_correcto = False
                elif isinstance(val_maestro, (int, float)) and isinstance(val_alumno, (int, float)):
                    es_correcto = abs(val_maestro - val_alumno) < 0.01
                else:
                    es_correcto = str(val_maestro).strip() == str(val_alumno).strip()
            except:
                es_correcto = False

            # Calcular Puntos
            comentarios = []
            pts_ganados = 0.0
            formula_correcta = True

            if es_correcto:
                pts_ganados = float(pts_posibles)
                #comentarios = []
                
                # Chequeo de función específica (Keyword)
                if config.get('keyword'):
                    keyword = config['keyword']
                    if keyword not in form_alumno.upper():
                        pts_ganados = 0.5
                        formula_correcta = False
                        comentarios.append(f"(Valor OK, pero fórmula incorrecta. Se esperaba: {keyword}. Se otorgan 0.5 pts)")
                
                # 2. Validar Fijar Rangos (SOLO si todavía tiene puntos)
                # Si pts_ganados es 0 (porque falló la keyword), saltamos esta validación.
                if formula_correcta and config.get('fijar_rango', False):
                    if not verificar_fijar_rango(form_alumno):
                        pts_ganados -= PENALIDAD_FIJAR_RANGO
                        comentarios.append(f"(Falta $) -{PENALIDAD_FIJAR_RANGO}")
                        
                        # Asegurar que no bajemos de 0 (por si acaso)
                        if pts_ganados < 0: pts_ganados = 0                

                icono = "✅" if pts_ganados == pts_posibles else "⚠️"
                msg = f"{icono} **{celda_coord}**: Correcto."
                if comentarios:
                    msg += " " + " ".join(comentarios)
                
                buffer_hoja.append(msg)
                #puntaje_total += pts_ganados
                #puntos_seccion += pts_ganados
            else:
                #buffer_hoja.append(f"❌ **{celda_coord}**: Incorrecto. (Esperado: {val_maestro} | Postulante: {val_alumno})")
                # LÓGICA DE CRÉDITO PARCIAL (Valor mal, Fórmula bien)
                # Verificamos si existe una keyword requerida y si el alumno la usó
                keyword = config.get('keyword')

                if keyword and keyword in form_alumno.upper():
                    # Calculamos la mitad del puntaje
                    pts_ganados = pts_posibles / 2
                    
                    # Sumamos los puntos
                    #pts_ganados = pts_parciales
                    #puntaje_total += pts_ganados
                    #puntos_seccion += pts_ganados
                    
                    buffer_hoja.append(f"⚠️ **{celda_coord}**: Valor incorrecto, pero usó fórmula '{keyword}'. (+{pts_ganados} pts).")
                else:
                    # Si el valor está mal Y la fórmula tampoco es la esperada -> 0 puntos
                    pts_ganados = 0.0
                    buffer_hoja.append(f"❌ **{celda_coord}**: Incorrecto. (Esperado: {val_maestro} | Postulante: {val_alumno})")

            puntaje_total += pts_ganados
            puntos_seccion += pts_ganados
            
        # Insertamos el título con la nota calculada al inicio del buffer
        buffer_hoja.insert(0, f"**--- {hoja} ({puntos_seccion:.1f}/{pts_posibles_hoja} pts) ---**")

        # Separar lógica de reporte por orden deseado
        if "BASE DATOS" in hoja:
            reporte_bd.extend(buffer_hoja)
        else:
            reporte_inicial.extend(buffer_hoja)

    # 2. Corregir Hoja VALIDACIÓN (Nueva lógica)
    pts_val, max_val, reporte_val = corregir_hoja_validacion(wb_a_val) # Usamos wb_a_val porque valida metadatos, no formulas de celdas per se
    puntaje_total += pts_val
    puntaje_maximo += max_val
    #reporte.extend(log_val)

    # 3. Revisión Gráfico
    puntaje_maximo += PUNTAJE_GRAFICO
    tiene_grafico = False    
            
    if not tiene_grafico:
        posibles_hojas_con_grafico = [
            "Hoja1",
            "Tabla Dinamica",
            "TABLA DINAMICA",
            "BASE DATOS - GRAFICO (50 ptos)",
            "EVOLUCIÓN DE VENTAS",
            "EVOLUCION DE VENTAS",
            "EVALUACION DE VENTAS"
        ]

        for hoja_candidata in posibles_hojas_con_grafico:
            if hoja_candidata in wb_a_val.sheetnames:
                try:
                    # _charts contiene la lista de gráficos en esa hoja
                    if len(wb_a_val[hoja_candidata]._charts) > 0:
                        tiene_grafico = True
                        break # ¡Encontrado! Dejamos de buscar.
                except:
                    pass
    
    if tiene_grafico:
        puntaje_total += PUNTAJE_GRAFICO
        reporte_bd.append(f"📊 **Gráfico Dinámico**: Detectado (+{PUNTAJE_GRAFICO} pts)")
    else:
        reporte_bd.append(f"❌ **Gráfico Dinámico**: No encontrado.")

    # --- ENSAMBLAR REPORTE FINAL EN ORDEN ---
    # Orden: 1.Est/Mat  ->  2.Validacion  ->  3.BaseDatos/Grafico
    reporte = reporte_inicial + reporte_val + reporte_bd

    return puntaje_total, puntaje_maximo, reporte

# --- INTERFAZ DE USUARIO ---
st.set_page_config(page_title="Corrector Pruebas Excel - ISG", page_icon="📝")
st.title("🤖 Corrector Automático de Pruebas Excel - ISG")

# Validación de existencia de plantilla
if not os.path.exists(RUTA_PLANTILLA_MAESTRA):
    st.error(f"❌ ERROR: No se encuentra el archivo '{RUTA_PLANTILLA_MAESTRA}' en la carpeta del proyecto.")
    st.info("Por favor coloca el Excel con las respuestas correctas en la misma carpeta que este código.")
    st.stop()

st.success(f"Plantilla cargada: {RUTA_PLANTILLA_MAESTRA}")

file_alumno = st.file_uploader("Subir Examen del Postulante (.xlsx)", type=['xlsx'])

if st.button("Corregir Examen", type="primary"):
    # CORRECCIÓN: Aquí eliminamos la referencia a file_maestro en el 'if'
    if file_alumno:
        with st.spinner("Analizando..."):

            # --- AGREGAR ESTO ---
            ok, nombre_guardado = guardar_archivo_en_servidor(file_alumno)
            if ok:
                st.toast(f"Respaldo guardado: {nombre_guardado}", icon="💾")

            # Pasamos la RUTA (string) para el maestro y el ARCHIVO (objeto) para el alumno
            puntos, maximo, log = corregir_examen(RUTA_PLANTILLA_MAESTRA, file_alumno)

            guardar_log(file_alumno.name, puntos, maximo)
            
            st.divider()
            if maximo > 0:
                nota_percent = (puntos / maximo) * 100
                nota_escala_20 = (nota_percent / 100) * 20
            else:
                nota_percent = 0
                nota_escala_20 = 0
            
            c1, c2, c3 = st.columns(3)
            c1.metric("Puntos", f"{puntos}/{maximo}")
            c2.metric("Nota (0-20)", f"{nota_escala_20:.1f}")
            c3.metric("Rendimiento", f"{nota_percent:.1f}%")
            
            st.subheader("📝 Reporte Detallado")
            with st.expander("Ver corrección celda por celda", expanded=True):
                for linea in log:
                    st.write(linea)
                    
            st.toast(f"Resultado guardado en historial_correcciones.csv", icon="💾")
    else:
        st.warning("⚠️ Debes subir el archivo del postulante para continuar.")
