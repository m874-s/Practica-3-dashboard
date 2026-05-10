"""
=============================================================================
Dashboard Analítico - Wide World Importers
Laboratorio de Visualización de Datos Financieros
ITESO - Práctica 3: Comparativa de Herramientas de BI
=============================================================================
Requisitos:
    pip install streamlit pandas plotly openpyxl

Ejecutar:
    streamlit run dashboard_wwi.py
=============================================================================
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import json
import warnings
import os

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
# CONFIGURACIÓN GLOBAL
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="WWI Analytics Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Paleta ejecutiva
COLOR_PRIMARY   = "#1E3A5F"
COLOR_SECONDARY = "#2E86AB"
COLOR_ACCENT    = "#E8A838"
COLOR_SUCCESS   = "#27AE60"
COLOR_DANGER    = "#E74C3C"
COLOR_BG        = "#F5F7FA"
COLOR_CARD      = "#FFFFFF"

PALETTE = [
    "#1E3A5F", "#2E86AB", "#E8A838", "#27AE60",
    "#E74C3C", "#8E44AD", "#16A085", "#D35400",
]

# ─────────────────────────────────────────────
# CSS PERSONALIZADO
# ─────────────────────────────────────────────
st.markdown(f"""
<style>
    /* Fondo general */
    .stApp {{ background-color: {COLOR_BG}; }}

    /* Sidebar */
    [data-testid="stSidebar"] {{
        background: linear-gradient(180deg, {COLOR_PRIMARY} 0%, #0d2137 100%);
    }}
    [data-testid="stSidebar"] * {{ color: white !important; }}
    [data-testid="stSidebar"] .stSelectbox label,
    [data-testid="stSidebar"] .stMultiSelect label {{ color: #CBD5E0 !important; }}

    /* Tarjetas KPI */
    .kpi-card {{
        background: {COLOR_CARD};
        border-radius: 12px;
        padding: 20px 24px;
        box-shadow: 0 2px 12px rgba(0,0,0,0.08);
        border-left: 5px solid {COLOR_PRIMARY};
        margin-bottom: 8px;
    }}
    .kpi-card.accent {{ border-left-color: {COLOR_ACCENT}; }}
    .kpi-card.success {{ border-left-color: {COLOR_SUCCESS}; }}
    .kpi-card.secondary {{ border-left-color: {COLOR_SECONDARY}; }}

    .kpi-value {{
        font-size: 2rem;
        font-weight: 700;
        color: {COLOR_PRIMARY};
        margin: 0;
        line-height: 1.1;
    }}
    .kpi-label {{
        font-size: 0.8rem;
        color: #718096;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        margin-top: 4px;
    }}
    .kpi-delta {{
        font-size: 0.85rem;
        margin-top: 6px;
    }}
    .kpi-delta.up {{ color: {COLOR_SUCCESS}; }}
    .kpi-delta.down {{ color: {COLOR_DANGER}; }}

    /* Títulos de sección */
    .section-title {{
        font-size: 1.5rem;
        font-weight: 700;
        color: {COLOR_PRIMARY};
        padding-bottom: 4px;
        border-bottom: 3px solid {COLOR_ACCENT};
        margin-bottom: 20px;
        display: inline-block;
    }}

    /* Header de página */
    .page-header {{
        background: linear-gradient(135deg, {COLOR_PRIMARY} 0%, {COLOR_SECONDARY} 100%);
        border-radius: 12px;
        padding: 24px 32px;
        margin-bottom: 24px;
        color: white;
    }}
    .page-header h1 {{
        color: white;
        margin: 0;
        font-size: 1.8rem;
        font-weight: 700;
    }}
    .page-header p {{
        color: #CBD5E0;
        margin: 4px 0 0 0;
        font-size: 0.9rem;
    }}

    /* Divider */
    .divider {{
        height: 2px;
        background: linear-gradient(90deg, {COLOR_PRIMARY}, transparent);
        margin: 20px 0;
        border-radius: 2px;
    }}

    /* Ocultar footer de Streamlit */
    footer {{ visibility: hidden; }}
    #MainMenu {{ visibility: hidden; }}
</style>
""", unsafe_allow_html=True)


# ─────────────────────────────────────────────
# CARGA Y PREPARACIÓN DE DATOS
# ─────────────────────────────────────────────
@st.cache_data(show_spinner="Cargando datos...")
def load_data():
    base = os.path.dirname(os.path.abspath(__file__))

    # ── Sales ──
    sales = pd.read_csv(os.path.join(base, "Sales.csv"))
    sales["Delivery Date Key"] = pd.to_datetime(
        sales["Delivery Date Key"], errors="coerce"
    )
    sales = sales.dropna(subset=["Delivery Date Key"])
    sales["Year"]      = sales["Delivery Date Key"].dt.year
    sales["Month"]     = sales["Delivery Date Key"].dt.month
    sales["MonthName"] = sales["Delivery Date Key"].dt.strftime("%B")
    sales["Quarter"]   = "Q" + sales["Delivery Date Key"].dt.quarter.astype(str)
    sales["YearMonth"] = sales["Delivery Date Key"].dt.to_period("M").astype(str)
    sales["WeekDay"]   = sales["Delivery Date Key"].dt.day_name()
    sales["IsWeekend"] = sales["WeekDay"].isin(["Saturday", "Sunday"])

    for col in ["CityID", "CustomerID", "ItemID", "Salesperson Employee ID"]:
        sales[col] = pd.to_numeric(sales[col], errors="coerce")

    # ── Customers ──
    cust = pd.read_csv(os.path.join(base, "CustomerInformation.csv"), header=1)
    cust["Customer Key"] = pd.to_numeric(cust["Customer Key"], errors="coerce")
    cust = cust[cust["Customer"] != "Unknown"].drop_duplicates("Customer Key")

    # ── Inventory ──
    inv = pd.read_csv(os.path.join(base, "InventoryDetail.csv"), header=1)
    inv["Stock Item Key"] = pd.to_numeric(inv["Stock Item Key"], errors="coerce")
    inv = inv[inv["Stock Item"] != "Unknown"].drop_duplicates("Stock Item Key")

    # ── Cities ──
    with open(os.path.join(base, "Cities.json")) as f:
        cities_raw = json.load(f)
    cities = pd.DataFrame(cities_raw)
    cities["City Key"] = pd.to_numeric(cities["City Key"], errors="coerce")
    cities = cities[cities["City"] != "Unknown"]
    cities = cities.sort_values("Valid To").drop_duplicates("City Key", keep="last")

    # ── Employees ──
    emp = pd.read_excel(
        os.path.join(base, "EmployeeInformation.xlsx"),
        sheet_name="DimEmployee"
    )
    emp["Employee Key"] = pd.to_numeric(emp["Employee Key"], errors="coerce")
    emp = emp[emp["Employee"] != "Unknown"].drop_duplicates("Employee Key")

    # ── Merge principal ──
    df = sales.merge(
        cust[["Customer Key", "Customer", "Buying Group", "Category"]],
        left_on="CustomerID", right_on="Customer Key", how="left"
    ).merge(
        inv[["Stock Item Key", "Stock Item", "Color", "Selling Package", "Brand"]],
        left_on="ItemID", right_on="Stock Item Key", how="left"
    ).merge(
        cities[["City Key", "City", "State Province", "Country",
                "Sales Territory", "Region"]],
        left_on="CityID", right_on="City Key", how="left"
    ).merge(
        emp[["Employee Key", "Employee", "Is Salesperson"]],
        left_on="Salesperson Employee ID", right_on="Employee Key", how="left"
    )

    df = df[df["Year"].isin([2013, 2014, 2015])]
    return df


df = load_data()


# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def fmt_currency(val):
    if val >= 1e6:
        return f"${val/1e6:,.2f}M"
    elif val >= 1e3:
        return f"${val/1e3:,.1f}K"
    return f"${val:,.0f}"

def fmt_number(val):
    if val >= 1e6:
        return f"{val/1e6:,.2f}M"
    elif val >= 1e3:
        return f"{val/1e3:,.1f}K"
    return f"{val:,.0f}"

def kpi_card(label, value, css_class="", delta=None, delta_label=""):
    delta_html = ""
    if delta is not None:
        direction = "up" if delta >= 0 else "down"
        arrow = "▲" if delta >= 0 else "▼"
        delta_html = f'<div class="kpi-delta {direction}">{arrow} {abs(delta):.1f}% {delta_label}</div>'
    return f"""
    <div class="kpi-card {css_class}">
        <div class="kpi-value">{value}</div>
        <div class="kpi-label">{label}</div>
        {delta_html}
    </div>
    """

def chart_layout(fig, title="", height=380):
    fig.update_layout(
        title=dict(text=title, font=dict(size=14, color=COLOR_PRIMARY, family="Arial"),
                   x=0, xanchor="left"),
        paper_bgcolor="white",
        plot_bgcolor="white",
        font=dict(family="Arial", color="#4A5568"),
        height=height,
        margin=dict(l=20, r=20, t=50, b=20),
        legend=dict(bgcolor="rgba(0,0,0,0)", borderwidth=0,
                    font=dict(size=11)),
        xaxis=dict(gridcolor="#EDF2F7", linecolor="#CBD5E0"),
        yaxis=dict(gridcolor="#EDF2F7", linecolor="#CBD5E0"),
    )
    return fig


# ─────────────────────────────────────────────
# SIDEBAR — NAVEGACIÓN Y FILTROS
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 📊 WWI Analytics")
    st.markdown("**Wide World Importers**")
    st.markdown("---")

    page = st.selectbox(
        "📄 Seleccionar página",
        ["🏠 Ventas Generales",
         "📦 Ventas por Inventario",
         "👥 Ventas por Empleado",
         "🤝 Ventas por Cliente"],
    )

    st.markdown("---")
    st.markdown("### 🔍 Filtros Globales")

    years = sorted(df["Year"].unique())
    sel_years = st.multiselect("Año", years, default=years)

    territories = sorted(df["Sales Territory"].dropna().unique())
    sel_territories = st.multiselect("Territorio", territories, default=territories)

    st.markdown("---")
    st.markdown("### ℹ️ Acerca de")
    st.markdown(
        "Dashboard desarrollado con **Python + Streamlit + Plotly**  \n"
        "ITESO · DMAF · Primavera 2026"
    )

# ── Aplicar filtros globales ──
mask = (df["Year"].isin(sel_years)) & (df["Sales Territory"].isin(sel_territories))
dff = df[mask].copy()


# ─────────────────────────────────────────────
# PÁGINA 1 — VENTAS GENERALES
# ─────────────────────────────────────────────
if page == "🏠 Ventas Generales":

    st.markdown("""
    <div class="page-header">
        <h1>🏠 Resumen Ejecutivo de Ventas</h1>
        <p>Panorama general del desempeño comercial · Wide World Importers 2013–2015</p>
    </div>
    """, unsafe_allow_html=True)

    # ── KPIs ──
    total_ventas    = dff["Total Including Tax"].sum()
    total_unidades  = dff["Quantity"].sum()
    total_transac   = len(dff)
    total_ganancia  = dff["Profit"].sum()

    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(kpi_card("Total Ventas", fmt_currency(total_ventas), "accent"), unsafe_allow_html=True)
    k2.markdown(kpi_card("Total Unidades", fmt_number(total_unidades), "secondary"), unsafe_allow_html=True)
    k3.markdown(kpi_card("Transacciones", fmt_number(total_transac), "success"), unsafe_allow_html=True)
    k4.markdown(kpi_card("Ganancia Total", fmt_currency(total_ganancia)), unsafe_allow_html=True)

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # ── Fila 1: Tendencia + Dona por año ──
    c1, c2 = st.columns([2, 1])

    with c1:
        trend = (dff.groupby("YearMonth")["Total Including Tax"]
                    .sum().reset_index().sort_values("YearMonth"))
        fig = px.area(trend, x="YearMonth", y="Total Including Tax",
                      color_discrete_sequence=[COLOR_SECONDARY])
        fig.update_traces(line_width=2, fillcolor=f"rgba(46,134,171,0.15)")
        fig = chart_layout(fig, "📈 Tendencia de Ventas Mensual", 380)
        fig.update_xaxes(tickangle=45, title="")
        fig.update_yaxes(title="Ventas ($)")
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        dona_year = dff.groupby("Year")["Total Including Tax"].sum().reset_index()
        fig2 = px.pie(dona_year, names="Year", values="Total Including Tax",
                      hole=0.55, color_discrete_sequence=PALETTE)
        fig2 = chart_layout(fig2, "🗓 Distribución por Año", 380)
        fig2.update_traces(textinfo="percent+label", textfont_size=12)
        st.plotly_chart(fig2, use_container_width=True)

    # ── Fila 2: Barras territorio + Trimestral ──
    c3, c4 = st.columns(2)

    with c3:
        terr = (dff.groupby("Sales Territory")["Total Including Tax"]
                   .sum().reset_index()
                   .sort_values("Total Including Tax", ascending=True))
        fig3 = px.bar(terr, x="Total Including Tax", y="Sales Territory",
                      orientation="h", color_discrete_sequence=[COLOR_PRIMARY])
        fig3 = chart_layout(fig3, "🗺 Ventas por Territorio", 380)
        fig3.update_traces(text=terr["Total Including Tax"].apply(fmt_currency),
                           textposition="outside")
        fig3.update_xaxes(title="")
        fig3.update_yaxes(title="")
        st.plotly_chart(fig3, use_container_width=True)

    with c4:
        trim = (dff.groupby(["Year", "Quarter"])["Total Including Tax"]
                   .sum().reset_index())
        fig4 = px.bar(trim, x="Quarter", y="Total Including Tax",
                      color="Year", barmode="group",
                      color_discrete_sequence=PALETTE)
        fig4 = chart_layout(fig4, "📊 Ventas por Trimestre y Año", 380)
        fig4.update_xaxes(title="")
        fig4.update_yaxes(title="Ventas ($)")
        st.plotly_chart(fig4, use_container_width=True)

    # ── Fila 3: Heatmap día de semana ──
    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)
    st.markdown('<span class="section-title">Patrones de Ventas</span>', unsafe_allow_html=True)

    heat = (dff.groupby(["Year", "WeekDay"])["Total Including Tax"]
               .sum().reset_index())
    day_order = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]
    heat["WeekDay"] = pd.Categorical(heat["WeekDay"], categories=day_order, ordered=True)
    heat = heat.sort_values("WeekDay")
    heat_pivot = heat.pivot(index="Year", columns="WeekDay",
                             values="Total Including Tax").fillna(0)

    fig5 = px.imshow(heat_pivot, color_continuous_scale="Blues",
                     aspect="auto", text_auto=False)
    fig5 = chart_layout(fig5, "🗓 Mapa de Calor: Ventas por Día de la Semana y Año", 220)
    fig5.update_coloraxes(colorbar_title="Ventas ($)")
    st.plotly_chart(fig5, use_container_width=True)


# ─────────────────────────────────────────────
# PÁGINA 2 — VENTAS POR INVENTARIO
# ─────────────────────────────────────────────
elif page == "📦 Ventas por Inventario":

    st.markdown("""
    <div class="page-header">
        <h1>📦 Análisis de Ventas por Producto</h1>
        <p>Rendimiento del catálogo de productos · Márgenes, volumen y categorías</p>
    </div>
    """, unsafe_allow_html=True)

    # ── KPIs ──
    ganancia     = dff["Profit"].sum()
    precio_prom  = dff["Unit Price"].mean()
    prod_distintos = dff["ItemID"].nunique()

    k1, k2, k3 = st.columns(3)
    k1.markdown(kpi_card("Ganancia Total", fmt_currency(ganancia), "accent"), unsafe_allow_html=True)
    k2.markdown(kpi_card("Precio Promedio por Unidad", f"${precio_prom:,.2f}", "secondary"), unsafe_allow_html=True)
    k3.markdown(kpi_card("Productos Distintos Vendidos", fmt_number(prod_distintos), "success"), unsafe_allow_html=True)

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # ── Fila 1: Top 10 productos + Treemap color ──
    c1, c2 = st.columns([3, 2])

    with c1:
        top_prod = (dff.groupby("Stock Item")["Total Including Tax"]
                       .sum().reset_index()
                       .sort_values("Total Including Tax", ascending=False)
                       .head(10)
                       .sort_values("Total Including Tax", ascending=True))
        fig = px.bar(top_prod, x="Total Including Tax", y="Stock Item",
                     orientation="h", color_discrete_sequence=[COLOR_PRIMARY])
        fig.update_traces(text=top_prod["Total Including Tax"].apply(fmt_currency),
                          textposition="outside")
        fig = chart_layout(fig, "🏆 Top 10 Productos por Ventas", 400)
        fig.update_xaxes(title="")
        fig.update_yaxes(title="")
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        color_data = (dff.groupby("Color")["Total Including Tax"]
                         .sum().reset_index()
                         .sort_values("Total Including Tax", ascending=False))
        fig2 = px.treemap(color_data, path=["Color"],
                          values="Total Including Tax",
                          color_discrete_sequence=PALETTE)
        fig2 = chart_layout(fig2, "🎨 Ventas por Color de Producto", 400)
        st.plotly_chart(fig2, use_container_width=True)

    # ── Fila 2: Ganancia vs Ventas scatter + Evolución productos top ──
    c3, c4 = st.columns(2)

    with c3:
        margin = (dff.groupby("Stock Item")
                     .agg(Ventas=("Total Including Tax","sum"),
                          Ganancia=("Profit","sum"),
                          Unidades=("Quantity","sum"))
                     .reset_index())
        margin["Margen %"] = (margin["Ganancia"] / margin["Ventas"] * 100).round(1)
        top20 = margin.nlargest(20, "Ventas")

        fig3 = px.scatter(top20, x="Ventas", y="Margen %",
                          size="Unidades", hover_name="Stock Item",
                          color="Margen %",
                          color_continuous_scale="RdYlGn",
                          size_max=40)
        fig3 = chart_layout(fig3, "📉 Margen vs Ventas (Top 20 Productos)", 380)
        st.plotly_chart(fig3, use_container_width=True)

    with c4:
        top5_names = (dff.groupby("Stock Item")["Total Including Tax"]
                         .sum().nlargest(5).index.tolist())
        evol = (dff[dff["Stock Item"].isin(top5_names)]
                   .groupby(["Year","Stock Item"])["Total Including Tax"]
                   .sum().reset_index())
        fig4 = px.line(evol, x="Year", y="Total Including Tax",
                       color="Stock Item",
                       markers=True,
                       color_discrete_sequence=PALETTE)
        fig4 = chart_layout(fig4, "📈 Evolución Top 5 Productos por Año", 380)
        fig4.update_xaxes(title="", tickvals=[2013,2014,2015])
        fig4.update_yaxes(title="Ventas ($)")
        st.plotly_chart(fig4, use_container_width=True)

    # ── Tabla detalle ──
    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)
    st.markdown('<span class="section-title">Detalle por Producto</span>', unsafe_allow_html=True)

    tabla_inv = (dff.groupby("Stock Item")
                    .agg(
                        Color=("Color","first"),
                        Ventas=("Total Including Tax","sum"),
                        Unidades=("Quantity","sum"),
                        Ganancia=("Profit","sum"),
                        Transacciones=("Sale Key","count"),
                    ).reset_index()
                    .sort_values("Ventas", ascending=False)
                    .head(20))
    tabla_inv["Margen %"] = (tabla_inv["Ganancia"] / tabla_inv["Ventas"] * 100).round(1)
    tabla_inv["Ventas"]   = tabla_inv["Ventas"].apply(fmt_currency)
    tabla_inv["Ganancia"] = tabla_inv["Ganancia"].apply(fmt_currency)

    st.dataframe(
        tabla_inv.rename(columns={"Stock Item":"Producto"}),
        use_container_width=True,
        hide_index=True,
    )


# ─────────────────────────────────────────────
# PÁGINA 3 — VENTAS POR EMPLEADO
# ─────────────────────────────────────────────
elif page == "👥 Ventas por Empleado":

    st.markdown("""
    <div class="page-header">
        <h1>👥 Análisis de Ventas por Empleado</h1>
        <p>Desempeño individual del equipo de ventas · Rankings y tendencias</p>
    </div>
    """, unsafe_allow_html=True)

    emp_data = dff[dff["Is Salesperson"] == 1].copy()

    # ── KPIs ──
    total_v     = emp_data["Total Including Tax"].sum()
    vendedores  = emp_data["Salesperson Employee ID"].nunique()
    prom_emp    = total_v / vendedores if vendedores > 0 else 0

    k1, k2, k3 = st.columns(3)
    k1.markdown(kpi_card("Total Ventas", fmt_currency(total_v), "accent"), unsafe_allow_html=True)
    k2.markdown(kpi_card("Vendedores Activos", str(vendedores), "secondary"), unsafe_allow_html=True)
    k3.markdown(kpi_card("Venta Promedio x Empleado", fmt_currency(prom_emp), "success"), unsafe_allow_html=True)

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # ── Fila 1: Ranking + Dona ──
    c1, c2 = st.columns([3, 2])

    with c1:
        ranking = (emp_data.groupby("Employee")["Total Including Tax"]
                           .sum().reset_index()
                           .sort_values("Total Including Tax", ascending=False)
                           .head(10)
                           .sort_values("Total Including Tax", ascending=True))
        colors_bar = [COLOR_ACCENT if i == len(ranking)-1 else COLOR_PRIMARY
                      for i in range(len(ranking))]
        fig = px.bar(ranking, x="Total Including Tax", y="Employee",
                     orientation="h",
                     color_discrete_sequence=[COLOR_PRIMARY])
        fig.update_traces(marker_color=colors_bar,
                          text=ranking["Total Including Tax"].apply(fmt_currency),
                          textposition="outside")
        fig = chart_layout(fig, "🏆 Top 10 Vendedores por Ventas Totales", 420)
        fig.update_xaxes(title="")
        fig.update_yaxes(title="")
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        top5_emp = (emp_data.groupby("Employee")["Total Including Tax"]
                            .sum().nlargest(5).reset_index())
        fig2 = px.pie(top5_emp, names="Employee", values="Total Including Tax",
                      hole=0.5, color_discrete_sequence=PALETTE)
        fig2 = chart_layout(fig2, "🥧 Participación Top 5 Vendedores", 420)
        fig2.update_traces(textinfo="percent+label", textfont_size=11)
        st.plotly_chart(fig2, use_container_width=True)

    # ── Fila 2: Evolución anual ──
    c3, c4 = st.columns(2)

    with c3:
        top5_names = (emp_data.groupby("Employee")["Total Including Tax"]
                              .sum().nlargest(5).index.tolist())
        evol = (emp_data[emp_data["Employee"].isin(top5_names)]
                        .groupby(["Year","Employee"])["Total Including Tax"]
                        .sum().reset_index())
        fig3 = px.bar(evol, x="Year", y="Total Including Tax",
                      color="Employee", barmode="group",
                      color_discrete_sequence=PALETTE)
        fig3 = chart_layout(fig3, "📊 Evolución Top 5 Vendedores por Año", 380)
        fig3.update_xaxes(title="", tickvals=[2013,2014,2015])
        fig3.update_yaxes(title="Ventas ($)")
        st.plotly_chart(fig3, use_container_width=True)

    with c4:
        trimestre = (emp_data[emp_data["Employee"].isin(top5_names)]
                             .groupby(["Quarter","Employee"])["Total Including Tax"]
                             .sum().reset_index())
        fig4 = px.line(trimestre, x="Quarter", y="Total Including Tax",
                       color="Employee", markers=True,
                       color_discrete_sequence=PALETTE)
        fig4 = chart_layout(fig4, "📈 Ventas por Trimestre (Top 5)", 380)
        fig4.update_xaxes(title="")
        fig4.update_yaxes(title="Ventas ($)")
        st.plotly_chart(fig4, use_container_width=True)

    # ── Tabla detalle ──
    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)
    st.markdown('<span class="section-title">Tabla de Desempeño Individual</span>', unsafe_allow_html=True)

    tabla_emp = (emp_data.groupby("Employee")
                         .agg(
                             Ventas=("Total Including Tax","sum"),
                             Ganancia=("Profit","sum"),
                             Transacciones=("Sale Key","count"),
                             Unidades=("Quantity","sum"),
                         ).reset_index()
                         .sort_values("Ventas", ascending=False))
    tabla_emp["Ticket Prom"] = tabla_emp["Ventas"] / tabla_emp["Transacciones"]
    tabla_emp["Margen %"]    = (tabla_emp["Ganancia"] / tabla_emp["Ventas"] * 100).round(1)
    tabla_emp["Ventas"]      = tabla_emp["Ventas"].apply(fmt_currency)
    tabla_emp["Ganancia"]    = tabla_emp["Ganancia"].apply(fmt_currency)
    tabla_emp["Ticket Prom"] = tabla_emp["Ticket Prom"].apply(fmt_currency)

    st.dataframe(
        tabla_emp.rename(columns={"Employee":"Empleado"}),
        use_container_width=True,
        hide_index=True,
    )


# ─────────────────────────────────────────────
# PÁGINA 4 — VENTAS POR CLIENTE
# ─────────────────────────────────────────────
elif page == "🤝 Ventas por Cliente":

    st.markdown("""
    <div class="page-header">
        <h1>🤝 Análisis de Ventas por Cliente</h1>
        <p>Segmentación y comportamiento de la cartera de clientes · 2013–2015</p>
    </div>
    """, unsafe_allow_html=True)

    # ── KPIs ──
    total_v       = dff["Total Including Tax"].sum()
    clientes_act  = dff["CustomerID"].nunique()
    prom_cliente  = total_v / clientes_act if clientes_act > 0 else 0

    k1, k2, k3 = st.columns(3)
    k1.markdown(kpi_card("Total Ventas", fmt_currency(total_v), "accent"), unsafe_allow_html=True)
    k2.markdown(kpi_card("Clientes Activos", fmt_number(clientes_act), "secondary"), unsafe_allow_html=True)
    k3.markdown(kpi_card("Venta Promedio x Cliente", fmt_currency(prom_cliente), "success"), unsafe_allow_html=True)

    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)

    # ── Fila 1: Top 10 clientes + Dona Buying Group ──
    c1, c2 = st.columns([3, 2])

    with c1:
        top_cli = (dff.groupby("Customer")["Total Including Tax"]
                      .sum().reset_index()
                      .sort_values("Total Including Tax", ascending=False)
                      .head(10)
                      .sort_values("Total Including Tax", ascending=True))
        fig = px.bar(top_cli, x="Total Including Tax", y="Customer",
                     orientation="h", color_discrete_sequence=[COLOR_PRIMARY])
        fig.update_traces(text=top_cli["Total Including Tax"].apply(fmt_currency),
                          textposition="outside")
        fig = chart_layout(fig, "🏆 Top 10 Clientes por Ventas", 420)
        fig.update_xaxes(title="")
        fig.update_yaxes(title="")
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        buying = (dff.groupby("Buying Group")["Total Including Tax"]
                     .sum().reset_index()
                     .sort_values("Total Including Tax", ascending=False))
        fig2 = px.pie(buying, names="Buying Group", values="Total Including Tax",
                      hole=0.5, color_discrete_sequence=PALETTE)
        fig2 = chart_layout(fig2, "🥧 Ventas por Grupo de Compra", 420)
        fig2.update_traces(textinfo="percent+label", textfont_size=12)
        st.plotly_chart(fig2, use_container_width=True)

    # ── Fila 2: Evolución top clientes + Scatter ──
    c3, c4 = st.columns(2)

    with c3:
        top5_cli = (dff.groupby("Customer")["Total Including Tax"]
                       .sum().nlargest(5).index.tolist())
        evol_cli = (dff[dff["Customer"].isin(top5_cli)]
                       .groupby(["Year","Customer"])["Total Including Tax"]
                       .sum().reset_index())
        fig3 = px.bar(evol_cli, x="Year", y="Total Including Tax",
                      color="Customer", barmode="group",
                      color_discrete_sequence=PALETTE)
        fig3 = chart_layout(fig3, "📊 Evolución Top 5 Clientes por Año", 380)
        fig3.update_xaxes(title="", tickvals=[2013,2014,2015])
        fig3.update_yaxes(title="Ventas ($)")
        st.plotly_chart(fig3, use_container_width=True)

    with c4:
        cli_scatter = (dff.groupby("Customer")
                          .agg(Ventas=("Total Including Tax","sum"),
                               Transacciones=("Sale Key","count"),
                               Unidades=("Quantity","sum"))
                          .reset_index()
                          .nlargest(30, "Ventas"))
        fig4 = px.scatter(cli_scatter, x="Transacciones", y="Ventas",
                          size="Unidades", hover_name="Customer",
                          color="Ventas",
                          color_continuous_scale="Blues",
                          size_max=40)
        fig4 = chart_layout(fig4, "💡 Ventas vs Frecuencia de Compra (Top 30)", 380)
        fig4.update_xaxes(title="Número de Transacciones")
        fig4.update_yaxes(title="Ventas Totales ($)")
        st.plotly_chart(fig4, use_container_width=True)

    # ── Tabla detalle clientes ──
    st.markdown('<div class="divider"></div>', unsafe_allow_html=True)
    st.markdown('<span class="section-title">Detalle por Cliente</span>', unsafe_allow_html=True)

    tabla_cli = (dff.groupby(["Customer","Buying Group"])
                    .agg(
                        Ventas=("Total Including Tax","sum"),
                        Ganancia=("Profit","sum"),
                        Transacciones=("Sale Key","count"),
                        Unidades=("Quantity","sum"),
                    ).reset_index()
                    .sort_values("Ventas", ascending=False)
                    .head(20))
    tabla_cli["Ticket Prom"] = tabla_cli["Ventas"] / tabla_cli["Transacciones"]
    tabla_cli["Margen %"]    = (tabla_cli["Ganancia"] / tabla_cli["Ventas"] * 100).round(1)
    tabla_cli["Ventas"]      = tabla_cli["Ventas"].apply(fmt_currency)
    tabla_cli["Ganancia"]    = tabla_cli["Ganancia"].apply(fmt_currency)
    tabla_cli["Ticket Prom"] = tabla_cli["Ticket Prom"].apply(fmt_currency)

    st.dataframe(
        tabla_cli.rename(columns={"Customer":"Cliente","Buying Group":"Grupo"}),
        use_container_width=True,
        hide_index=True,
    )