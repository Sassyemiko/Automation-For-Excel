import streamlit as st
import pandas as pd
import plotly.express as px
import pdfplumber
import io
from datetime import datetime

# --- Page Configuration ---
st.set_page_config(page_title="Advanced Excel Automator", layout="wide")
st.title("🚀 Advanced Excel & PDF Automation Tool")

# --- Helper Functions ---

def convert_pdf_to_excel(pdf_file):
    """Extracts tables from PDF and returns a DataFrame"""
    all_tables = []
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            table = page.extract_table()
            if table:
                df_table = pd.DataFrame(table[1:], columns=table[0])
                all_tables.append(df_table)
    
    if not all_tables:
        return None
    
    final_df = pd.concat(all_tables, ignore_index=True)
    return final_df

def process_dates(df, date_col):
    """Extracts Year, Month, Day, Weekday info from a date column"""
    df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
    df['Year'] = df[date_col].dt.year
    df['Month'] = df[date_col].dt.month
    df['Month_Name'] = df[date_col].dt.month_name()
    df['Day'] = df[date_col].dt.day
    df['Day_Name'] = df[date_col].dt.day_name()
    df['Day_Type'] = df['Day_Name'].apply(lambda x: 'Weekend' if x in ['Saturday', 'Sunday'] else 'Weekday')
    return df

# --- Sidebar: File Upload ---
st.sidebar.header("📂 1. Upload File")
file_type = st.sidebar.radio("Select File Type", ["Excel/CSV", "PDF"])

df = None

if file_type == "Excel/CSV":
    uploaded_file = st.sidebar.file_uploader("Upload Excel/CSV", type=['xlsx', 'xls', 'csv'])
    if uploaded_file:
        if uploaded_file.name.endswith('.csv'):
            df = pd.read_csv(uploaded_file)
        else:
            df = pd.read_excel(uploaded_file)
            
elif file_type == "PDF":
    uploaded_file = st.sidebar.file_uploader("Upload PDF", type=['pdf'])
    if uploaded_file:
        with st.spinner("Extracting tables from PDF..."):
            df = convert_pdf_to_excel(uploaded_file)
            if df is None:
                st.error("No tables found in this PDF.")
            else:
                st.success("PDF Tables extracted successfully!")

# --- Main Logic (Only runs if file is loaded) ---
if df is not None:
    
    # Show Raw Data
    with st.expander("👀 View Raw Data"):
        st.dataframe(df)

    st.sidebar.header("⚙️ 2. Select Operations")
    
    # --- Option Group A: Cleaning ---
    st.sidebar.subheader("🧹 Cleaning")
    op_remove_duplicates = st.sidebar.checkbox("Remove Duplicates")
    op_drop_empty = st.sidebar.checkbox("Drop Empty Rows")
    op_fill_zero = st.sidebar.checkbox("Fill Empty Cells with 0")

    # --- Option Group B: Date Magic ---
    st.sidebar.subheader("📅 Date & Time Logic")
    date_col = st.sidebar.selectbox("Select Date Column", ["None"] + list(df.columns))
    
    # Initialize filter flags
    enable_date_filter = False
    
    if date_col != "None":
        enable_date_filter = st.sidebar.checkbox("Enable Date Filtering", value=False)
        
        if enable_date_filter:
            st.sidebar.markdown("---")
            
            # === YEAR FILTER ===
            st.sidebar.markdown("### 📆 Year Filter")
            year_mode = st.sidebar.radio("Year Selection", ["No Filter", "Single Year", "Year Range"], index=0)
            
            year_start = None
            year_end = None
            
            if year_mode == "Single Year":
                year_start = st.sidebar.number_input("Select Year", min_value=1900, max_value=2100, value=2023)
                year_end = year_start
            elif year_mode == "Year Range":
                col1, col2 = st.sidebar.columns(2)
                with col1:
                    year_start = st.sidebar.number_input("From Year", min_value=1900, max_value=2100, value=2020)
                with col2:
                    year_end = st.sidebar.number_input("To Year", min_value=1900, max_value=2100, value=2024)
                if year_start > year_end:
                    st.sidebar.error("Start year must be <= End year")
                    year_start, year_end = year_end, year_start
            
            # === MONTH FILTER ===
            st.sidebar.markdown("---")
            st.sidebar.markdown("### 📆 Month Filter")
            month_mode = st.sidebar.radio("Month Selection", ["No Filter", "Single Month", "Month Range"], index=0)
            
            month_list = ["January", "February", "March", "April", "May", "June", 
                         "July", "August", "September", "October", "November", "December"]
            month_num = {"January": 1, "February": 2, "March": 3, "April": 4, "May": 5, "June": 6,
                        "July": 7, "August": 8, "September": 9, "October": 10, "November": 11, "December": 12}
            
            month_start = None
            month_end = None
            
            if month_mode == "Single Month":
                selected_month = st.sidebar.selectbox("Select Month", month_list)
                month_start = month_num[selected_month]
                month_end = month_start
            elif month_mode == "Month Range":
                col1, col2 = st.sidebar.columns(2)
                with col1:
                    start_month = st.sidebar.selectbox("From Month", month_list, index=0)
                with col2:
                    end_month = st.sidebar.selectbox("To Month", month_list, index=11)
                month_start = month_num[start_month]
                month_end = month_num[end_month]
                # Handle year wrap (e.g., November to February)
                if month_start > month_end:
                    st.sidebar.info("📌 Range wraps across year end")
            
            # === DAY FILTER ===
            st.sidebar.markdown("---")
            st.sidebar.markdown("### 📆 Day Filter")
            day_mode = st.sidebar.radio("Day Selection", 
                                       ["No Filter", "Day Range", "All Weekdays", "All Weekends"], 
                                       index=0)
            
            day_start = None
            day_end = None
            
            if day_mode == "Day Range":
                col1, col2 = st.sidebar.columns(2)
                with col1:
                    day_start = st.sidebar.number_input("From Day", min_value=1, max_value=31, value=1)
                with col2:
                    day_end = st.sidebar.number_input("To Day", min_value=1, max_value=31, value=31)
                if day_start > day_end:
                    st.sidebar.error("Start day must be <= End day")
                    day_start, day_end = day_end, day_start
            
            # === SORT ORDER ===
            st.sidebar.markdown("---")
            st.sidebar.markdown("### 📊 Sort Order")
            sort_order = st.sidebar.selectbox("Sort Direction", ["Ascending (Oldest First)", "Descending (Newest First)"])

    # --- Option Group C: Visualization ---
    st.sidebar.subheader("📈 Visualization")
    create_chart = st.sidebar.checkbox("Create Visual Chart")
    chart_type = st.sidebar.selectbox("Chart Type", ["Bar", "Line", "Pie", "Scatter"])
    
    # --- Process Button ---
    process_btn = st.sidebar.button("🚀 Run Automation", type="primary")

    if process_btn:
        working_df = df.copy()
        logs = []

        # 1. Cleaning Operations
        if op_remove_duplicates:
            before = len(working_df)
            working_df = working_df.drop_duplicates()
            logs.append(f"🧹 Removed {before - len(working_df)} duplicates.")
        
        if op_drop_empty:
            before = len(working_df)
            working_df = working_df.dropna(how='all')
            logs.append(f"🧹 Removed {before - len(working_df)} empty rows.")
            
        if op_fill_zero:
            working_df = working_df.fillna(0)
            logs.append("🧹 Filled empty cells with 0.")

        # 2. Date Operations
        if date_col != "None" and enable_date_filter:
            try:
                working_df = process_dates(working_df, date_col)
                logs.append(f"📅 Processed dates from column '{date_col}'.")
                
                # Year Filter
                if year_mode != "No Filter":
                    if year_start == year_end:
                        working_df = working_df[working_df['Year'] == year_start]
                        logs.append(f"📆 Filtered: Year {year_start}")
                    else:
                        working_df = working_df[(working_df['Year'] >= year_start) & (working_df['Year'] <= year_end)]
                        logs.append(f"📆 Filtered: Years {year_start} to {year_end}")
                
                # Month Filter
                if month_mode != "No Filter":
                    if month_start == month_end:
                        working_df = working_df[working_df['Month'] == month_start]
                        logs.append(f"📆 Filtered: Month {month_list[month_start-1]}")
                    else:
                        # Handle year wrap
                        if month_start <= month_end:
                            working_df = working_df[(working_df['Month'] >= month_start) & (working_df['Month'] <= month_end)]
                        else:
                            working_df = working_df[(working_df['Month'] >= month_start) | (working_df['Month'] <= month_end)]
                        logs.append(f"📆 Filtered: Months {month_list[month_start-1]} to {month_list[month_end-1]}")
                
                # Day Filter
                if day_mode == "Day Range":
                    working_df = working_df[(working_df['Day'] >= day_start) & (working_df['Day'] <= day_end)]
                    logs.append(f"📆 Filtered: Days {day_start} to {day_end}")
                elif day_mode == "All Weekdays":
                    working_df = working_df[working_df['Day_Type'] == 'Weekday']
                    logs.append("📆 Filtered: Weekdays Only (Mon-Fri)")
                elif day_mode == "All Weekends":
                    working_df = working_df[working_df['Day_Type'] == 'Weekend']
                    logs.append("📆 Filtered: Weekends Only (Sat-Sun)")
                
                # Sort by Date
                ascending = True if sort_order == "Ascending (Oldest First)" else False
                working_df = working_df.sort_values(by=date_col, ascending=ascending)
                logs.append(f"📊 Sorted: {sort_order}")
                
            except Exception as e:
                st.error(f"Date processing failed. Ensure column contains valid dates. Error: {e}")

        # Save Processed Data to Session
        st.session_state.processed_df = working_df
        st.session_state.logs = logs
        
        st.success("✅ Processing Complete!")
        
        # Display Logs in a nice format
        st.subheader("📋 Operation Log")
        for log in logs:
            st.markdown(f"- {log}")
        
        st.write(f"**Original Rows:** {len(df)} | **Final Rows:** {len(working_df)} | **Removed:** {len(df) - len(working_df)}")

        # 3. Visualization
        if create_chart and 'processed_df' in st.session_state:
            st.divider()
            st.subheader("📈 Data Visualization")
            chart_df = st.session_state.processed_df
            
            numeric_cols = chart_df.select_dtypes(include=['number']).columns.tolist()
            all_cols = chart_df.columns.tolist()
            
            if len(numeric_cols) > 0:
                c1, c2, c3 = st.columns(3)
                with c1:
                    x_axis = st.selectbox("X Axis", all_cols, index=0, key="x_axis")
                with c2:
                    y_axis = st.selectbox("Y Axis", numeric_cols, index=0, key="y_axis")
                with c3:
                    color_col = st.selectbox("Color By (Optional)", ["None"] + all_cols, key="color_col")
                
                if x_axis and y_axis:
                    if color_col != "None":
                        fig = px.__dict__[chart_type.lower()](chart_df, x=x_axis, y=y_axis, color=color_col, 
                                                               title=f"{y_axis} by {x_axis}")
                    else:
                        fig = px.__dict__[chart_type.lower()](chart_df, x=x_axis, y=y_axis, 
                                                               title=f"{y_axis} by {x_axis}")
                    
                    st.plotly_chart(fig, use_container_width=True)
            else:
                st.warning("⚠️ No numeric columns found to create charts.")

    # --- Download Section ---
    if 'processed_df' in st.session_state:
        st.divider()
        st.subheader("💾 Save Result to Laptop")
        
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
            st.session_state.processed_df.to_excel(writer, index=False, sheet_name='Processed_Result')
            # Also save a summary sheet
            summary_df = pd.DataFrame({
                'Metric': ['Original Rows', 'Final Rows', 'Rows Removed', 'Date Column'],
                'Value': [len(df), len(working_df), len(df) - len(working_df), date_col]
            })
            summary_df.to_excel(writer, index=False, sheet_name='Summary')
        
        st.download_button(
            label="📥 Download Processed Excel File",
            data=buffer.getvalue(),
            file_name=f"automated_result_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mime="application/vnd.ms-excel",
            icon="💾"
        )
        
        # Preview of final data
        with st.expander("👀 View Final Processed Data"):
            st.dataframe(st.session_state.processed_df)

else:
    st.info("👈 Please upload a file from the sidebar to begin.")

# Footer
st.markdown("---")
st.caption("✨ Features: PDF→Excel | Date Filtering (Year/Month/Day Ranges) | Weekday/Weekend | Visualization | Cleaning")