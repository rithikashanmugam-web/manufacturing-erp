import streamlit as st
import pandas as pd
import sqlite3
import plotly.express as px
from io import BytesIO

# Page configuration
st.set_page_config(page_title="Manufacturing ERP", layout="wide")

# Database helper functions
def get_connection():
    return sqlite3.connect('erp.db')

def init_db():
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS production (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            material_name TEXT NOT NULL,
            quantity REAL NOT NULL
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            material_name TEXT NOT NULL,
            quantity REAL NOT NULL
        )
    ''')
    
    # SYSTEM UPGRADE: Automatically adds the client_name column if it's missing
    try:
        cursor.execute("ALTER TABLE sales ADD COLUMN client_name TEXT DEFAULT 'UNKNOWN'")
    except sqlite3.OperationalError:
        # This error means the column already exists, so we can safely ignore it!
        pass
        
    conn.commit()
    conn.close()

def load_data(table_name):
    init_db()
    conn = get_connection()
    df = pd.read_sql_query(f"SELECT * FROM {table_name} ORDER BY date DESC, id DESC", conn)
    conn.close()
    return df

# Sidebar Navigation
st.sidebar.title("🏭 Manufacturing ERP")
page = st.sidebar.radio("Go to:", ["Assembly Production", "Assembly Sales"])

# --- ASSEMBLY PRODUCTION PAGE ---
if page == "Assembly Production":
    st.title("⚙️ Assembly Production Page")
    
    with st.form("production_form", clear_on_submit=True):
        col1, col2, col3 = st.columns(3)
        prod_date = col1.date_input("Date")
        prod_material = col2.text_input("Material Name")
        prod_qty = col3.number_input("Quantity Produced", min_value=0.0, step=1.0)
        
        submit_prod = st.form_submit_button("Add Production Entry")
        
        if submit_prod:
            if prod_material:
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("INSERT INTO production (date, material_name, quantity) VALUES (?, ?, ?)",
                               (str(prod_date), prod_material.strip().upper(), prod_qty))
                conn.commit()
                conn.close()
                st.success(f"Added: {prod_material.upper()} - {prod_qty} units")
                st.rerun()
            else:
                st.error("Please enter a material name.")

    df_prod = load_data("production")

    col_ref, col_exp, _ = st.columns([1.5, 2, 6.5])
    if col_ref.button("🔄 Refresh Data", key="prod_refresh"):
        st.rerun()
        
    if not df_prod.empty:
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            df_prod.to_excel(writer, index=False, sheet_name='Production')
        col_exp.download_button(
            label="📥 Export Production to Excel",
            data=buffer.getvalue(),
            file_name="production_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    st.subheader("Daily Logs")
    if not df_prod.empty:
        selected_ids = []
        h_del, h_dt, h_mat, h_q = st.columns([1, 2, 4, 3])
        h_del.markdown("**Select**")
        h_dt.markdown("**Date**")
        h_mat.markdown("**Material Name**")
        h_q.markdown("**Quantity**")
        st.markdown("---")
        
        for idx, row in df_prod.iterrows():
            col_del, col_dt, col_mat, col_q = st.columns([1, 2, 4, 3])
            if col_del.checkbox("🗑️", key=f"del_prod_{row['id']}"):
                selected_ids.append(row['id'])
            col_dt.write(row['date'])
            col_mat.write(row['material_name'])
            col_q.write(str(row['quantity']))
            
        if selected_ids:
            if st.button("Delete Selected Entries", type="primary"):
                conn = get_connection()
                cursor = conn.cursor()
                cursor.executemany("DELETE FROM production WHERE id = ?", [(i,) for i in selected_ids])
                conn.commit()
                conn.close()
                st.success("Selected records deleted!")
                st.rerun()
    else:
        st.info("No production data recorded yet.")

    st.markdown("---")
    st.subheader("📊 Assembly Production Dashboards (Separate Analysis)")
    if not df_prod.empty:
        p_tab1, p_tab2 = st.tabs(["Material-Wise Volume", "Production Timeline Trends"])
        with p_tab1:
            df_summary = df_prod.groupby("material_name")["quantity"].sum().reset_index()
            fig_p1 = px.bar(df_summary, x="material_name", y="quantity", title="Total Volume Fabricated per Material Class", color="material_name")
            st.plotly_chart(fig_p1, use_container_width=True)
        with p_tab2:
            df_prod_time = df_prod.groupby("date")["quantity"].sum().reset_index().sort_values(by="date")
            fig_p2 = px.line(df_prod_time, x="date", y="quantity", title="Daily Manufacturing Throughput Trend Line", markers=True)
            st.plotly_chart(fig_p2, use_container_width=True)

# --- ASSEMBLY SALES PAGE (UPDATED WITH CLIENT NAME) ---
elif page == "Assembly Sales":
    st.title("💼 Assembly Sales Page")
    
    # 1. Entry Form with New Client Name Column
    with st.form("sales_form", clear_on_submit=True):
        col1, col2, col3, col4 = st.columns(4)
        sales_date = col1.date_input("Date")
        sales_client = col2.text_input("Client Name")
        sales_material = col3.text_input("Material Name")
        sales_qty = col4.number_input("Quantity Sold", min_value=0.0, step=1.0)
        
        submit_sales = st.form_submit_button("Add Sales Entry")
        
        if submit_sales:
            if sales_material and sales_client:
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute("INSERT INTO sales (date, client_name, material_name, quantity) VALUES (?, ?, ?, ?)",
                               (str(sales_date), sales_client.strip().upper(), sales_material.strip().upper(), sales_qty))
                conn.commit()
                conn.close()
                st.success(f"Added Sale: {sales_client.upper()} purchased {sales_qty} units of {sales_material.upper()}")
                st.rerun()
            elif not sales_client:
                st.error("Please enter a client name.")
            else:
                st.error("Please enter a material name.")

    df_sales = load_data("sales")

    # 2. Controls (Refresh & Export)
    col_ref, col_exp, _ = st.columns([1.5, 2, 6.5])
    if col_ref.button("🔄 Refresh Data", key="sales_refresh"):
        st.rerun()
        
    if not df_sales.empty:
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            df_sales.to_excel(writer, index=False, sheet_name='Sales')
        col_exp.download_button(
            label="📥 Export Sales to Excel",
            data=buffer.getvalue(),
            file_name="sales_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    # 3. Data Table & Delete Option with Client Name
    st.subheader("Daily Sales Logs")
    if not df_sales.empty:
        selected_ids = []
        # Adjusted Column Width Grid to display Client Name cleanly
        h_del, h_dt, h_cli, h_mat, h_q = st.columns([1, 2, 3, 3, 2])
        h_del.markdown("**Select**")
        h_dt.markdown("**Date**")
        h_cli.markdown("**Client Name**")
        h_mat.markdown("**Material Name**")
        h_q.markdown("**Quantity**")
        st.markdown("---")
        
        for idx, row in df_sales.iterrows():
            col_del, col_dt, col_cli, col_mat, col_q = st.columns([1, 2, 3, 3, 2])
            if col_del.checkbox("🗑️", key=f"del_sales_{row['id']}"):
                selected_ids.append(row['id'])
            col_dt.write(row['date'])
            col_cli.write(row.get('client_name', 'UNKNOWN'))
            col_mat.write(row['material_name'])
            col_q.write(str(row['quantity']))
            
        if selected_ids:
            if st.button("Delete Selected Sales", type="primary"):
                conn = get_connection()
                cursor = conn.cursor()
                cursor.executemany("DELETE FROM sales WHERE id = ?", [(i,) for i in selected_ids])
                conn.commit()
                conn.close()
                st.success("Selected records deleted!")
                st.rerun()
    else:
        st.info("No sales data recorded yet.")

    # 4. EXCLUSIVE SALES ANALYSIS DASHBOARD (Enhanced for Client Analysis)
    st.markdown("---")
    st.subheader("📊 Assembly Sales Dashboards")
    if not df_sales.empty:
        s_tab1, s_tab2, s_tab3 = st.tabs(["Material Volumes Sold", "Top Clients Ledger", "Sales Timeline Trends"])
        
        with s_tab1:
            df_sales_summary = df_sales.groupby("material_name")["quantity"].sum().reset_index()
            fig_s1 = px.bar(df_sales_summary, x="material_name", y="quantity", title="Total Outward Sales Volume by Material Portfolio", color="material_name", color_discrete_sequence=px.colors.qualitative.Set2)
            st.plotly_chart(fig_s1, use_container_width=True)
            
        with s_tab2:
            # NEW DASHBOARD: Analyze sales volume grouped by client name
            df_client_summary = df_sales.groupby("client_name")["quantity"].sum().reset_index().sort_values(by="quantity", ascending=False)
            fig_client = px.bar(df_client_summary, x="quantity", y="client_name", orientation='h', title="Top Clients by Volume Purchased", color="client_name", labels={'quantity': 'Total Units Bought', 'client_name': 'Client'})
            st.plotly_chart(fig_client, use_container_width=True)
            
        with s_tab3:
            df_time = df_sales.groupby("date")["quantity"].sum().reset_index().sort_values(by="date")
            fig_s2 = px.line(df_time, x="date", y="quantity", title="Chronological Sales Run Rates (Outflow Trends)", markers=True)
            st.plotly_chart(fig_s2, use_container_width=True)
    else:
        st.info("Add outbound transaction records to build target charts.")