#!/usr/bin/env python3
"""
Webapp v2 - Presupuesto Canoa de Hormigón Armado (con cálculos automáticos)
ID ESIIR 41589 | Bellavista Bajo
Inputs de diseño → Cálculo automático de cubicación → Presupuesto
"""

import streamlit as st
import pandas as pd
from datetime import datetime
from io import BytesIO
import xlsxwriter

# ============================================================
# CONFIGURACIÓN
# ============================================================
st.set_page_config(
    page_title="Canoa Hormigón v2 - Cálculo Automático",
    page_icon="🌊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ============================================================
# DATOS DEL PROYECTO
# ============================================================
PROYECTO = {
    "id": "41589",
    "nombre": "Canoa de Hormigón Armado - Bellavista Bajo",
    "ubicacion": "Illapel, Coquimbo - Río Choapa",
    "tipo_obra": "Cruce de Cauce Natural",
    "fecha_precios": "19 de marzo de 2026",
    "uf_valor": 39841.72,
}

# ============================================================
# FUNCIÓN DE CÁLCULO AUTOMÁTICO DE CUBICACIÓN (CAJA NEGRA)
# ============================================================
def calcular_cubicacion(largo, ancho_int, alto_int, n_estribos, espesor=0.20):
    """
    Calcula volúmenes de hormigón, enfierradura y moldaje
    a partir de los datos de diseño.
    """
    t = espesor  # 0.20 m fijo

    # --- Volumen de hormigón de la CANOA ---
    # Losa inferior + 2 muros laterales (simplificación rectangular)
    # Losa: (ancho_int + 2t) * t * largo
    # Muros: 2 * (alto_int + t) * t * largo
    vol_losa = (ancho_int + 2 * t) * t * largo
    vol_muros = 2 * (alto_int + t) * t * largo
    vol_canoa = vol_losa + vol_muros

    # --- Volumen de hormigón de ESTRIBOS ---
    # Estimación simple: cada estribo intermedio ≈ 1.5 - 2.5 m³ (ajustable)
    # Usamos un valor base de 2.0 m³ por estribo intermedio + algo por los estribos de extremo
    vol_estribo_por_unidad = 2.2  # m³ por estribo (valor conservador)
    vol_estribos = n_estribos * vol_estribo_por_unidad

    # Total hormigón G25
    vol_total_hormigon = vol_canoa + vol_estribos

    # --- Enfierradura (coeficiente típico 100 kg/m³ como en el original) ---
    coef_acero = 100  # kg/m³
    kg_acero = vol_total_hormigon * coef_acero

    # --- Moldaje (aproximado: 2 muros + base de la canoa) ---
    area_moldaje_canoa = largo * (2 * (alto_int + t) + (ancho_int + 2 * t))
    # Estribos también consumen moldaje (estimación)
    area_moldaje_estribos = n_estribos * 8.0  # m² por estribo (valor aproximado)
    area_moldaje_total = area_moldaje_canoa + area_moldaje_estribos

    # --- Movimiento de tierras (valores base del Excel, escalados por largo) ---
    factor_largo = largo / 24.0  # referencia original = 24 m
    escarpe = round(7.2 * factor_largo, 2)
    excavacion = round(50.4 * factor_largo, 2)
    relleno = round(25.9 * factor_largo, 2)
    botadero = round(31.7 * factor_largo, 2)
    emplantillado = round(0.22 * factor_largo, 2)

    return {
        "vol_canoa": round(vol_canoa, 2),
        "vol_estribos": round(vol_estribos, 2),
        "vol_total_hormigon": round(vol_total_hormigon, 2),
        "kg_acero": round(kg_acero, 0),
        "area_moldaje": round(area_moldaje_total, 1),
        "escarpe": escarpe,
        "excavacion": excavacion,
        "relleno": relleno,
        "botadero": botadero,
        "emplantillado": emplantillado,
        "area_antisol": round(area_moldaje_total, 1),
    }

# ============================================================
# DATOS DEL PRESUPUESTO (estructura base)
# ============================================================
def get_presupuesto_base(cubicacion):
    """Genera el DataFrame del presupuesto usando las cantidades calculadas"""
    data = [
        {"capitulo": "1", "item": "1", "descripcion": "INSTALACIÓN DE FAENAS", "unidad": "gl", "cantidad": 1.0, "pu_uf": 50.1811, "pu_clp": 1999300},
        {"capitulo": "2", "item": "2", "descripcion": "CANOA DE HORMIGÓN", "unidad": "", "cantidad": 0, "pu_uf": 0, "pu_clp": 0},
        {"capitulo": "2.1", "item": "2.1", "descripcion": "MOVIMIENTO DE TIERRAS", "unidad": "", "cantidad": 0, "pu_uf": 0, "pu_clp": 0},
        {"capitulo": "2.1.1", "item": "2.1.1", "descripcion": "Escarpe y destronque de la faja", "unidad": "m3", "cantidad": cubicacion["escarpe"], "pu_uf": 0.03004, "pu_clp": 1197},
        {"capitulo": "2.1.2", "item": "2.1.2", "descripcion": "Excavación con Máquina", "unidad": "m3", "cantidad": cubicacion["excavacion"], "pu_uf": 0.10903, "pu_clp": 4344},
        {"capitulo": "2.1.3", "item": "2.1.3", "descripcion": "Rellenos (material granular compactado)", "unidad": "m3", "cantidad": cubicacion["relleno"], "pu_uf": 0.80338, "pu_clp": 32008},
        {"capitulo": "2.1.4", "item": "2.1.4", "descripcion": "Manejo y transporte a botadero", "unidad": "m3", "cantidad": cubicacion["botadero"], "pu_uf": 0.09036, "pu_clp": 3600},
        {"capitulo": "2.2", "item": "2.2", "descripcion": "HORMIGONES Y ESTRUCTURA", "unidad": "", "cantidad": 0, "pu_uf": 0, "pu_clp": 0},
        {"capitulo": "2.2.1", "item": "2.2.1", "descripcion": "Emplantillado (Hormigón de limpieza)", "unidad": "m3", "cantidad": cubicacion["emplantillado"], "pu_uf": 4.5464, "pu_clp": 181136},
        {"capitulo": "2.2.2", "item": "2.2.2", "descripcion": "Hormigón estructural G25 (f'c = 25 MPa)", "unidad": "m3", "cantidad": cubicacion["vol_total_hormigon"], "pu_uf": 4.7493, "pu_clp": 189220},
        {"capitulo": "2.2.3", "item": "2.2.3", "descripcion": "Malla electrosoldada A63-42ES (refuerzo)", "unidad": "kg", "cantidad": cubicacion["kg_acero"], "pu_uf": 0.09937, "pu_clp": 3959},
        {"capitulo": "2.2.4", "item": "2.2.4", "descripcion": "Moldaje tablero (3 usos) - Muros y losa", "unidad": "m2", "cantidad": cubicacion["area_moldaje"], "pu_uf": 0.49235, "pu_clp": 19616},
        {"capitulo": "3", "item": "3", "descripcion": "OBRAS ADICIONALES", "unidad": "", "cantidad": 0, "pu_uf": 0, "pu_clp": 0},
        {"capitulo": "3.1", "item": "3.1", "descripcion": "Aplicación de Antisol (curado químico)", "unidad": "m2", "cantidad": cubicacion["area_antisol"], "pu_uf": 0.00899, "pu_clp": 358},
    ]
    df = pd.DataFrame(data)
    df["subtotal_uf"] = df["cantidad"] * df["pu_uf"]
    df["subtotal_clp"] = df["cantidad"] * df["pu_clp"]
    return df

# ============================================================
# INTERFAZ PRINCIPAL
# ============================================================
st.title("🌊 Canoa de Hormigón Armado v2")
st.caption(f"ID ESIIR {PROYECTO['id']} | {PROYECTO['ubicacion']} | Cálculos automáticos desde geometría")

# ============================================================
# PESTAÑA INICIAL - DATOS DE DISEÑO
# ============================================================
tab_inicial, tab_presupuesto, tab_export = st.tabs(["📐 Inicial (Datos de Diseño)", "💰 Presupuesto", "📤 Exportar Excel"])

with tab_inicial:
    st.header("Datos de Diseño de la Canoa")

    col_izq, col_der = st.columns([1.1, 1])

    # ========== COLUMNA IZQUIERDA: INPUTS ==========
    with col_izq:
        st.subheader("Parámetros de entrada")

        with st.container(border=True):
            caudal = st.number_input("Caudal de porteo del canal (m³/s)", 
                                     min_value=0.1, max_value=10.0, value=0.67, step=0.01, format="%.2f")
            
            largo = st.number_input("Largo total del cruce (m)", 
                                    min_value=5.0, max_value=100.0, value=24.0, step=0.5, format="%.1f")
            
            n_estribos = st.number_input("Cantidad de estribos intermedios", 
                                         min_value=0, max_value=10, value=2, step=1)
            
            ancho_int = st.number_input("Ancho interior de la canoa (m)", 
                                        min_value=0.5, max_value=3.0, value=1.0, step=0.05, format="%.2f")
            
            alto_int = st.number_input("Alto interior de la canoa (m)", 
                                       min_value=0.5, max_value=3.0, value=1.0, step=0.05, format="%.2f")
            
            st.markdown("**Espesor de muros y losa:** `0.20 m` (fijo)")

        st.caption("Los valores por defecto corresponden al caso real del ID 41589.")

        # Botón para recalcular
        if st.button("🔄 Calcular Cubicación Automática", type="primary", use_container_width=True):
            st.session_state.cubicacion = calcular_cubicacion(largo, ancho_int, alto_int, n_estribos)
            st.success("Cubicación calculada correctamente")

    # ========== COLUMNA DERECHA: EXPLICACIÓN GEOMÉTRICA ==========
    with col_der:
        st.subheader("Lógica de cálculo de volúmenes")

        st.markdown("""
        **Geometría considerada (sección rectangular)**

        La canoa se modela como una sección rectangular con espesor constante de **0.20 m** en:
        - Losa inferior
        - Dos muros laterales

        **Fórmulas utilizadas:**

        **1. Volumen de hormigón de la canoa**
        """)

        st.latex(r"""
        V_{canoa} = L \times \left[ (b + 2t) \cdot t + 2 \cdot (h + t) \cdot t \right]
        """)

        st.markdown("""
        Donde:  
        - $L$ = Largo total del cruce (m)  
        - $b$ = Ancho interior (m)  
        - $h$ = Alto interior (m)  
        - $t$ = Espesor = **0.20 m** (fijo)
        """)

        st.markdown("""
        **2. Volumen de estribos**  
        Se estima un volumen promedio de **2.2 m³ por estribo intermedio** (valor conservador basado en casos típicos de cruces de quebrada en la zona).

        **3. Enfierradura**  
        Se aplica un coeficiente de **100 kg de acero por m³ de hormigón** (igual al caso real del Excel original).

        **4. Moldaje**  
        Se calcula el área de contacto de la canoa + un estimado por estribo.
        """)

        st.info("Esta es una primera versión de la 'caja negra'. Los resultados son aproximados pero muy útiles para estimaciones rápidas y consistentes.")

# ============================================================
# PESTAÑA PRESUPUESTO
# ============================================================
with tab_presupuesto:
    st.header("Presupuesto Automático")

    if "cubicacion" not in st.session_state:
        st.warning("Primero ve a la pestaña **Inicial** e ingresa los datos de diseño para calcular la cubicación.")
        st.stop()

    cubicacion = st.session_state.cubicacion

    # Mostrar resumen de cubicación calculada
    with st.expander("📊 Resumen de Cubicación Calculada (automática)", expanded=True):
        col1, col2, col3 = st.columns(3)
        col1.metric("Vol. Hormigón Canoa", f"{cubicacion['vol_canoa']} m³")
        col2.metric("Vol. Hormigón Estribos", f"{cubicacion['vol_estribos']} m³")
        col3.metric("Vol. Total Hormigón G25", f"{cubicacion['vol_total_hormigon']} m³")

        col4, col5, col6 = st.columns(3)
        col4.metric("Enfierradura (≈100 kg/m³)", f"{cubicacion['kg_acero']:,.0f} kg")
        col5.metric("Área de Moldaje", f"{cubicacion['area_moldaje']} m²")
        col6.metric("Área Antisol", f"{cubicacion['area_antisol']} m²")

    # Generar presupuesto con las cantidades calculadas
    df_pres = get_presupuesto_base(cubicacion)

    st.subheader("Presupuesto Detallado (precios unitarios editables)")

    # Editor de precios y cantidades (el usuario puede ajustar si lo desea)
    edited_df = st.data_editor(
        df_pres,
        column_config={
            "capitulo": st.column_config.TextColumn("Cap.", disabled=True, width="small"),
            "item": st.column_config.TextColumn("Ítem", disabled=True, width="small"),
            "descripcion": st.column_config.TextColumn("Descripción", width="large"),
            "unidad": st.column_config.TextColumn("Un.", disabled=True, width="small"),
            "cantidad": st.column_config.NumberColumn("Cantidad", min_value=0.0, step=0.01, format="%.2f"),
            "pu_uf": st.column_config.NumberColumn("P.U. UF", min_value=0.0, step=0.001, format="%.4f"),
            "pu_clp": st.column_config.NumberColumn("P.U. $", min_value=0, step=1, format="%d"),
            "subtotal_uf": st.column_config.NumberColumn("Subtotal UF", disabled=True, format="%.2f"),
            "subtotal_clp": st.column_config.NumberColumn("Subtotal $", disabled=True, format="%d"),
        },
        hide_index=True,
        use_container_width=True,
        key="presupuesto_v2"
    )

    # Recalcular totales
    edited_df["subtotal_uf"] = edited_df["cantidad"] * edited_df["pu_uf"]
    edited_df["subtotal_clp"] = edited_df["cantidad"] * edited_df["pu_clp"]

    # Resumen financiero
    costo_directo_uf = edited_df["subtotal_uf"].sum()
    costo_directo_clp = edited_df["subtotal_clp"].sum()

    gg = 0.08
    util = 0.05
    imprev = 0.02
    iva = 0.19

    gg_uf = costo_directo_uf * gg
    util_uf = costo_directo_uf * util
    imprev_uf = costo_directo_uf * imprev
    neto_uf = costo_directo_uf + gg_uf + util_uf + imprev_uf
    iva_uf = neto_uf * iva
    total_uf = neto_uf + iva_uf

    st.divider()

    col_a, col_b, col_c = st.columns(3)
    col_a.metric("Costo Directo", f"{costo_directo_uf:.2f} UF", f"${costo_directo_clp:,.0f}")
    col_b.metric("Costo Total Neto", f"{neto_uf:.2f} UF", f"${neto_uf * PROYECTO['uf_valor']:,.0f}")
    col_c.metric("TOTAL CON IVA (19%)", f"{total_uf:.2f} UF", f"${total_uf * PROYECTO['uf_valor']:,.0f}")

# ============================================================
# PESTAÑA EXPORTAR
# ============================================================
with tab_export:
    st.header("Exportar Presupuesto a Excel")

    if st.button("📥 Generar Excel con valores actuales", type="primary", use_container_width=True):
        # Usar los datos editados de la pestaña de presupuesto
        df_export = edited_df.copy()

        output = BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        ws = workbook.add_worksheet("Presupuesto")

        # Estilos
        header_fmt = workbook.add_format({'bold': True, 'bg_color': '#1F4E79', 'font_color': 'white', 'border': 1})
        title_fmt = workbook.add_format({'bold': True, 'font_size': 14, 'bg_color': '#2E75B6', 'font_color': 'white'})
        total_fmt = workbook.add_format({'bold': True, 'bg_color': '#C6EFCE', 'border': 1})

        # Título
        ws.merge_range('A1:H1', f"PRESUPUESTO v2 - Canoa ID {PROYECTO['id']} | {PROYECTO['nombre']}", title_fmt)
        ws.merge_range('A2:H2', f"Generado automáticamente el {datetime.now().strftime('%d/%m/%Y %H:%M')} | UF = ${PROYECTO['uf_valor']:,.2f}")

        # Encabezados
        headers = ["ITEM", "DESCRIPCIÓN", "Un.", "Cant.", "PU (UF)", "PU ($)", "TOTAL UF", "TOTAL ($)"]
        for col, h in enumerate(headers, 1):
            ws.write(4, col, h, header_fmt)

        # Datos
        for i, row in df_export.iterrows():
            ws.write(5 + i, 1, row['item'])
            ws.write(5 + i, 2, row['descripcion'])
            ws.write(5 + i, 3, row['unidad'])
            ws.write(5 + i, 4, row['cantidad'])
            ws.write(5 + i, 5, row['pu_uf'])
            ws.write(5 + i, 6, row['pu_clp'])
            ws.write(5 + i, 7, row['subtotal_uf'])
            ws.write(5 + i, 8, row['subtotal_clp'])

        # Totales
        last_row = 5 + len(df_export)
        ws.write(last_row + 1, 6, "COSTO DIRECTO", total_fmt)
        ws.write(last_row + 1, 7, costo_directo_uf, total_fmt)
        ws.write(last_row + 1, 8, costo_directo_clp, total_fmt)

        ws.write(last_row + 2, 6, "TOTAL CON IVA", workbook.add_format({'bold': True, 'bg_color': '#006400', 'font_color': 'white'}))
        ws.write(last_row + 2, 7, total_uf, workbook.add_format({'bold': True, 'bg_color': '#006400', 'font_color': 'white'}))
        ws.write(last_row + 2, 8, total_uf * PROYECTO['uf_valor'], workbook.add_format({'bold': True, 'bg_color': '#006400', 'font_color': 'white'}))

        ws.set_column('B:B', 55)
        ws.set_column('G:H', 14)

        workbook.close()
        output.seek(0)

        st.download_button(
            "⬇️ Descargar Presupuesto_v2.xlsx",
            data=output,
            file_name=f"Presupuesto_Canoa_v2_{PROYECTO['id']}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

st.divider()
st.caption("v2 - Cálculos automáticos desde geometría | Espesor fijo 0.20 m | Modo caja negra con explicaciones")