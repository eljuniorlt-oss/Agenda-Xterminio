
import sqlite3
from contextlib import closing
from datetime import datetime, date
import calendar
import pandas as pd
import streamlit as st

DB_PATH = "agenda.db"

SCHEMA = """
CREATE TABLE IF NOT EXISTS clients (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    phone TEXT,
    address TEXT,
    notes TEXT
);
CREATE TABLE IF NOT EXISTS services (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    service_date DATE NOT NULL,
    service_time TEXT,
    client_id INTEGER,
    service_type TEXT,
    amount REAL DEFAULT 0,
    status TEXT CHECK(status IN ('Pagado','Pendiente')) DEFAULT 'Pendiente',
    notes TEXT,
    FOREIGN KEY(client_id) REFERENCES clients(id)
);
"""

def init_db():
    with closing(sqlite3.connect(DB_PATH)) as con:
        cur = con.cursor()
        for stmt in SCHEMA.strip().split(";"):
            s = stmt.strip()
            if s:
                cur.execute(s + ";")
        con.commit()

@st.cache_data(ttl=5.0)
def get_clients_df():
    with closing(sqlite3.connect(DB_PATH)) as con:
        return pd.read_sql_query("SELECT id, name, phone, address, notes FROM clients ORDER BY name", con)

@st.cache_data(ttl=5.0)
def get_services_df(start=None, end=None):
    query = "SELECT s.id, s.service_date, s.service_time, c.name as client, c.phone, c.address, s.service_type, s.amount, s.status, s.notes FROM services s LEFT JOIN clients c ON c.id=s.client_id"
    params = []
    if start and end:
        query += " WHERE date(s.service_date) >= date(?) AND date(s.service_date) < date(?)"
        params = [start, end]
    query += " ORDER BY s.service_date, s.service_time"
    with closing(sqlite3.connect(DB_PATH)) as con:
        return pd.read_sql_query(query, con, params=params, parse_dates=["service_date"])

def add_client(name, phone, address, notes):
    with closing(sqlite3.connect(DB_PATH)) as con:
        cur = con.cursor()
        cur.execute("INSERT INTO clients (name, phone, address, notes) VALUES (?,?,?,?)",
                    (name.strip(), phone.strip(), address.strip(), notes.strip()))
        con.commit()

def add_service(service_date, service_time, client_id, service_type, amount, status, notes):
    with closing(sqlite3.connect(DB_PATH)) as con:
        cur = con.cursor()
        cur.execute("""INSERT INTO services
            (service_date, service_time, client_id, service_type, amount, status, notes)
            VALUES (?,?,?,?,?,?,?)""",
            (service_date, service_time, client_id, service_type, amount, status, notes))
        con.commit()

def update_cache():
    get_clients_df.clear()
    get_services_df.clear()

def month_bounds(year:int, month:int):
    first = date(year, month, 1)
    if month == 12:
        nxt = date(year+1, 1, 1)
    else:
        nxt = date(year, month+1, 1)
    return first, nxt

def calendar_dataframe(year:int, month:int, services_df:pd.DataFrame):
    cal = calendar.Calendar(firstweekday=0) # Monday=0? In Python Monday=0, but calendar module uses Monday=0 indeed.
    days = list(cal.itermonthdates(year, month))
    df = pd.DataFrame({"date": days})
    df["in_month"] = df["date"].apply(lambda d: d.month == month)
    if not services_df.empty:
        counts = services_df.groupby(services_df["service_date"].dt.date).size().rename("servicios")
        df = df.merge(counts, how="left", left_on="date", right_index=True)
    df["servicios"] = df["servicios"].fillna(0).astype(int)
    return df

def export_excel(start, end):
    # Exporta servicios y clientes a un Excel con 2 hojas
    with closing(sqlite3.connect(DB_PATH)) as con:
        servicios = pd.read_sql_query("""
            SELECT s.service_date as Fecha, s.service_time as Hora, c.name as Cliente, c.phone as Telefono,
                   c.address as Direccion, s.service_type as Servicio, s.amount as Monto, s.status as Estatus, s.notes as Observaciones
            FROM services s LEFT JOIN clients c ON c.id=s.client_id
            WHERE date(s.service_date) >= date(?) AND date(s.service_date) < date(?)
            ORDER BY s.service_date, s.service_time
        """, con, params=[start, end], parse_dates=["Fecha"])
        clientes = pd.read_sql_query("""SELECT name as Cliente, phone as Telefono, address as Direccion, notes as Notas FROM clients ORDER BY name""", con)
    buf = pd.ExcelWriter("export_agenda.xlsx", engine="openpyxl")
    servicios.to_excel(buf, index=False, sheet_name="Agenda")
    clientes.to_excel(buf, index=False, sheet_name="Clientes")
    buf.close()
    return "export_agenda.xlsx"

def main():
    st.set_page_config(page_title="Agenda de Trabajo — Fumigaciones Xterminio", layout="wide")
    st.title("Agenda de Trabajo — Fumigaciones Xterminio")
    init_db()

    # Sidebar: mes/año
    today = date.today()
    col1, col2 = st.sidebar.columns(2)
    year = col1.number_input("Año", min_value=2020, max_value=2100, value=today.year, step=1)
    month = col2.number_input("Mes", min_value=1, max_value=12, value=today.month, step=1)
    first, nxt = month_bounds(int(year), int(month))

    st.sidebar.markdown("### Filtros")
    status_filter = st.sidebar.multiselect("Estatus", ["Pendiente","Pagado"], default=["Pendiente","Pagado"])
    client_search = st.sidebar.text_input("Buscar cliente")

    # Tabs
    tab_agregar, tab_agenda, tab_clientes, tab_resumen = st.tabs(["➕ Agregar", "📅 Agenda", "👥 Clientes", "📈 Resumen"])

    # --- TAB: Agregar ---
    with tab_agregar:
        st.subheader("Agregar servicio")
        clients_df = get_clients_df()
        client_names = ["(Nuevo cliente)"] + clients_df["name"].tolist()
        client_choice = st.selectbox("Cliente", client_names, index=0)

        if client_choice == "(Nuevo cliente)":
            new_name = st.text_input("Nombre del cliente *")
            new_phone = st.text_input("Teléfono")
            new_address = st.text_input("Dirección")
            new_notes = st.text_area("Notas del cliente")
            if st.button("Guardar cliente nuevo"):
                if not new_name.strip():
                    st.error("El nombre del cliente es obligatorio.")
                else:
                    add_client(new_name, new_phone, new_address, new_notes)
                    update_cache()
                    st.success("Cliente guardado.")
        else:
            # Datos autocompletados
            row = clients_df.loc[clients_df["name"] == client_choice].iloc[0]
            st.info(f"Tel: {row['phone'] or ''} | Dir: {row['address'] or ''}")

        st.divider()
        service_date = st.date_input("Fecha del servicio", today, format="DD/MM/YYYY")
        service_time = st.time_input("Hora", step=300)
        service_type = st.text_input("Tipo de servicio", value="Fumigación general")
        amount = st.number_input("Monto", min_value=0.0, step=50.0, value=0.0)
        status = st.selectbox("Estatus de pago", ["Pendiente","Pagado"], index=0)
        notes = st.text_area("Observaciones")

        if st.button("Agregar servicio a la Agenda"):
            # Ensure client id
            with closing(sqlite3.connect(DB_PATH)) as con:
                cur = con.cursor()
                if client_choice == "(Nuevo cliente)":
                    # create on the fly if not created
                    if new_name.strip():
                        cur.execute("INSERT INTO clients (name, phone, address, notes) VALUES (?,?,?,?)",
                                    (new_name.strip(), new_phone.strip(), new_address.strip(), new_notes.strip()))
                        con.commit()
                        client_id = cur.lastrowid
                    else:
                        st.error("Debes especificar el nombre del cliente.")
                        st.stop()
                else:
                    cur.execute("SELECT id FROM clients WHERE name=?", (client_choice,))
                    r = cur.fetchone()
                    client_id = r[0] if r else None

                cur.execute("""INSERT INTO services
                               (service_date, service_time, client_id, service_type, amount, status, notes)
                               VALUES (?,?,?,?,?,?,?)""",
                            (service_date.isoformat(), service_time.strftime("%H:%M"),
                             client_id, service_type.strip(), float(amount), status, notes.strip()))
                con.commit()
            update_cache()
            st.success("Servicio agregado.")

    # --- TAB: Agenda (vista mensual) ---
    with tab_agenda:
        st.subheader(f"Agenda — {calendar.month_name[int(month)]} {int(year)}")
        df = get_services_df(first.isoformat(), nxt.isoformat())
        if status_filter:
            df = df[df["status"].isin(status_filter)]
        if client_search.strip():
            df = df[df["client"].fillna("").str.contains(client_search.strip(), case=False, na=False)]

        # Tabla
        st.dataframe(df, use_container_width=True, hide_index=True)

        # Descarga Excel del mes
        if st.button("Exportar a Excel (mes actual)"):
            file_path = export_excel(first.isoformat(), nxt.isoformat())
            with open(file_path, "rb") as f:
                st.download_button("Descargar export_agenda.xlsx", f, file_name="export_agenda.xlsx")

    # --- TAB: Clientes ---
    with tab_clientes:
        st.subheader("Directorio de clientes")
        cdf = get_clients_df()
        st.dataframe(cdf, use_container_width=True, hide_index=True)

    # --- TAB: Resumen ---
    with tab_resumen:
        st.subheader("Resumen mensual")
        df = get_services_df(first.isoformat(), nxt.isoformat())
        ingresos_pagados = float(df.loc[df["status"]=="Pagado", "amount"].sum()) if not df.empty else 0.0
        cobros_pendientes = float(df.loc[df["status"]=="Pendiente", "amount"].sum()) if not df.empty else 0.0
        total_servicios = int(len(df)) if not df.empty else 0

        c1, c2, c3 = st.columns(3)
        c1.metric("Ingresos PAGADOS", f"${ingresos_pagados:,.2f}")
        c2.metric("Cobros PENDIENTES", f"${cobros_pendientes:,.2f}")
        c3.metric("Servicios en el mes", f"{total_servicios}")

        # Conteo por día
        if not df.empty:
            counts = df.groupby(df["service_date"].dt.date).size().rename("Servicios")
            counts = counts.reset_index().rename(columns={"service_date":"Fecha"})
            st.bar_chart(counts.set_index("Fecha"))

if __name__ == "__main__":
    main()
