import streamlit as st
import pandas as pd
import plotly.express as px
import io

st.set_page_config(page_title="Crane Data Analyzer", layout="wide")

st.title("🏗️ Crane Telemetry")
st.write("Upload your crane CSV logs to filter, visualize, and export data with embedded charts.")

# Advanced function to generate Excel with 6 embedded native charts
def to_excel_with_all_charts(data_frame, metrics_columns):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        # 1. Write telemetry data to the first sheet
        data_frame.to_excel(writer, sheet_name='Telemetry_Data', index=False)
        
        workbook = writer.book
        worksheet_data = writer.sheets['Telemetry_Data']
        
        # Create a dedicated sheet for the embedded Excel charts
        worksheet_charts = workbook.add_worksheet('Telemetry_Charts')
        
        num_rows = len(data_frame)
        
        # Colors to distinguish charts in Excel (optional customization)
        chart_positions = ["B2", "B26", "B50", "B74", "B98", "B122"]
        
        # 2. Dynamically generate an independent chart for each telemetry metric
        for idx, col_name in enumerate(metrics_columns):
            chart = workbook.add_chart({'type': 'line'})
            
            # col_idx = idx + 1 because column 0 is the datetime
            col_idx = idx + 1
            
            chart.add_series({
                'name':       ['Telemetry_Data', 0, col_idx],
                'categories': ['Telemetry_Data', 1, 0, num_rows, 0],
                'values':     ['Telemetry_Data', 1, col_idx, num_rows, col_idx],
                'line':       {'width': 1.25}
            })
            
            chart.set_title({'name': f"Telemetry: {col_name}"})
            chart.set_x_axis({'name': 'Time', 'num_format': 'yyyy-mm-dd hh:mm:ss'})
            chart.set_size({'width': 1000, 'height': 420})
            
            # Specific Y-axis scaling for Direction values
            if "Direction" in col_name:
                chart.set_y_axis({'name': 'Degrees [°]', 'min': 0, 'max': 360})
            
            # Insert the chart into its calculated position to stack them neatly
            pos = chart_positions[idx] if idx < len(chart_positions) else f"B{2 + idx*24}"
            worksheet_charts.insert_chart(pos, chart)
            
    return output.getvalue()

uploaded_file = st.file_uploader("Choose Crane Log File (CSV format)", type=["csv", "txt"])

if uploaded_file is not None:
    try:
        with st.spinner("Processing high-resolution data..."):
            # Read CSV with semicolon separator
            df = pd.read_csv(uploaded_file, sep=';')
            
            if df.empty:
                st.error("The uploaded file is empty.")
                st.stop()
                
            dt_col = df.columns[0]
            
            # Convert first column to datetime safely
            df[dt_col] = pd.to_datetime(df[dt_col], errors='coerce')
            df = df.dropna(subset=[dt_col])
            df = df.sort_values(by=dt_col)
            
            # Clean up column names dynamically to make charts look professional
            rename_dict = {}
            for col in df.columns[1:]:
                clean_name = col.replace("Environmental Conditions ", "")
                clean_name = clean_name.replace("Platform ", "")
                clean_name = clean_name.replace("Main Hoist ", "")
                rename_dict[col] = clean_name
                
            df = df.rename(columns=rename_dict)
            metrics_cols = list(rename_dict.values())
            
            # Coerce all metric columns to numeric
            for col in metrics_cols:
                df[col] = pd.to_numeric(df[col], errors='coerce')
            
            st.success(f"Successfully loaded {len(df):,} records at 1-second resolution!")
            
            # --- Time Range Selector Slider ---
            min_date = df[dt_col].min()
            max_date = df[dt_col].max()
            
            st.subheader("⏱️ Select Mission Timeframe")
            selected_range = st.slider(
                "Filter specific event duration:",
                min_value=min_date.to_pydatetime(),
                max_value=max_date.to_pydatetime(),
                value=(min_date.to_pydatetime(), max_date.to_pydatetime()),
                format="YYYY-MM-DD HH:mm:ss"
            )
            
            # Filter rows based on selection
            filtered_df = df[
                (df[dt_col] >= selected_range[0]) & 
                (df[dt_col] <= selected_range[1])
            ]
            
            if filtered_df.empty:
                st.warning("No data found within the selected time window.")
                st.stop()
                
            # --- EXCEL EXPORT BUTTON ---
            st.subheader("💾 Export Repositories")
            
            # Prepare clean dataframe for Excel reporting
            excel_df = filtered_df.copy()
            excel_df[dt_col] = excel_df[dt_col].dt.strftime('%Y-%m-%d %H:%M:%S')
            
            excel_data = to_excel_with_all_charts(excel_df, metrics_cols)
            
            st.download_button(
                label="📥 Download Excel",
                data=excel_data,
                file_name=f"crane_mission_{selected_range[0].strftime('%Y%m%d_%H%M%S')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
            # --- Generating Separate Interactive Charts for Web View ---
            st.markdown("---")
            st.subheader("📈 Independent Parameter Telemetry")
            
            chart_colors = {
                0: "#1f77b4", 1: "#ff7f0e", 2: "#2ca02c", 
                3: "#9467bd", 4: "#d62728", 5: "#17becf"
            }
            
            for idx, column in enumerate(metrics_cols):
                with st.container():
                    fig = px.line(
                        filtered_df,
                        x=dt_col,
                        y=column,
                        title=f"🔹 {column}",
                        labels={dt_col: "Time"}
                    )
                    
                    color = chart_colors.get(idx, "#7f7f7f")
                    fig.update_traces(line=dict(color=color, width=1.5))
                    
                    fig.update_layout(
                        height=280,
                        margin=dict(l=40, r=40, t=40, b=40),
                        hovermode="x unified",
                        xaxis=dict(showgrid=True, gridcolor='rgba(200, 200, 200, 0.2)'),
                        yaxis=dict(showgrid=True, gridcolor='rgba(200, 200, 200, 0.2)')
                    )
                    
                    if "Direction" in column:
                        fig.update_layout(yaxis_range=[0, 360])
                        
                    st.plotly_chart(fig, use_container_width=True)
                    
            # --- Raw Data Table View ---
            with st.expander("🔍 View raw data table for selected timeframe"):
                st.dataframe(filtered_df)
                
    except Exception as e:
        st.error(f"An error occurred while analyzing telemetry: {e}")
else:
    st.info("Awaiting crane 1-second telemetry CSV log file...")