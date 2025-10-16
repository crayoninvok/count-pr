import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
from count import calculate_pr_counts, validate_dataframe, TRANSACTION_RANGES
from export_utils import export_to_excel, export_to_pdf

def main():
    st.set_page_config(
        page_title="PR Transaction Counter",
        layout="wide",
        initial_sidebar_state="expanded"
    )
    
    # Custom CSS for better styling
    st.markdown("""
        <style>
        .main-header {
            font-size: 2.5em;
            font-weight: bold;
            color: #1f77b4;
            margin-bottom: 0.5em;
        }
        .metric-card {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 20px;
            border-radius: 10px;
            box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        }
        .subheader-style {
            font-size: 1.5em;
            font-weight: bold;
            color: #333;
            margin-top: 1.5em;
            margin-bottom: 0.5em;
            border-bottom: 3px solid #1f77b4;
            padding-bottom: 0.3em;
        }
        .info-box {
            background-color: #e3f2fd;
            border-left: 4px solid #1976d2;
            padding: 15px;
            border-radius: 5px;
            margin-bottom: 15px;
        }
        </style>
    """, unsafe_allow_html=True)
    
    st.markdown('<div class="main-header">📊 PR Transaction Counter Dashboard</div>', unsafe_allow_html=True)
    
    # Sidebar for file upload and settings
    with st.sidebar:
        st.header("⚙️ Upload File")
        uploaded_file = st.file_uploader("Upload your Excel file", type="xlsx", help="Select an Excel file containing PR data")
        
        st.markdown("---")
        st.subheader("📋 File Information")
        if uploaded_file:
            st.info(f"✅ File: {uploaded_file.name}\n\nSize: {uploaded_file.size / 1024:.2f} KB")
    
    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file)
            
            # Validate required columns
            error = validate_dataframe(df)
            if error:
                st.error(f"❌ {error}")
                st.info("Required columns: pr_code, qty_po, cost_pr, doc_status")
                return
            
            # Calculate all data
            pr_counts, summary_stats, breakdown_df = calculate_pr_counts(df)
            
            # Store original numeric values for export
            summary_stats_original = summary_stats.copy()
            
            # Display Info Box
            st.markdown('<div class="info-box">✨ Analysis completed successfully. Scroll down to see detailed results and exports.</div>', unsafe_allow_html=True)
            
            # Key Metrics Section
            st.markdown('<div class="subheader-style">📈 Key Metrics</div>', unsafe_allow_html=True)
            
            col1, col2, col3, col4, col5 = st.columns(5)
            
            with col1:
                st.metric(
                    "Total Approved PRs",
                    f"{summary_stats['total_approved_prs']:,}",
                    help="Total number of unique approved PRs"
                )
            
            with col2:
                st.metric(
                    "Total Value",
                    f"Rp {summary_stats['total_value']:,.0f}",
                    help="Sum of all PR transaction values"
                )
            
            with col3:
                st.metric(
                    "Avg Value/PR",
                    f"Rp {summary_stats['avg_value_per_pr']:,.0f}",
                    help="Average transaction value per PR"
                )
            
            with col4:
                total_transactions = len(df)
                st.metric(
                    "Total Transactions",
                    f"{total_transactions:,}",
                    help="Total number of transaction records"
                )
            
            with col5:
                unique_prs = df['pr_code'].nunique()
                st.metric(
                    "Unique PRs",
                    f"{unique_prs:,}",
                    help="Total unique PR codes in file"
                )
            
            # Data Preview Section
            with st.expander("📋 View Raw Data Preview", expanded=False):
                col_preview1, col_preview2 = st.columns([3, 1])
                with col_preview1:
                    st.subheader("First 10 Records")
                    st.dataframe(df.head(10), use_container_width=True)
                with col_preview2:
                    st.subheader("Data Info")
                    st.write(f"**Total Rows:** {len(df):,}")
                    st.write(f"**Total Columns:** {len(df.columns)}")
                    st.write(f"**Columns:** {', '.join(df.columns.tolist())}")
            
            # PR Count by Range Section
            st.markdown('<div class="subheader-style">📊 PR Distribution by Transaction Range</div>', unsafe_allow_html=True)
            
            # Create results dataframe
            results_data = []
            for range_label, count in pr_counts.items():
                percentage = (count / summary_stats['total_approved_prs'] * 100) if summary_stats['total_approved_prs'] > 0 else 0
                results_data.append({
                    'Transaction Range': range_label,
                    'Number of PRs': count,
                    'Percentage': f"{percentage:.1f}%",
                    'Percentage_Value': percentage
                })
            
            results_df = pd.DataFrame(results_data)
            
            # Display results table and summary
            col_table, col_summary = st.columns([2, 1])
            
            with col_table:
                display_df = results_df[['Transaction Range', 'Number of PRs', 'Percentage']].copy()
                st.dataframe(display_df, use_container_width=True, hide_index=True)
            
            with col_summary:
                st.subheader("📌 Summary Stats")
                st.metric("Total Approved PRs", summary_stats['total_approved_prs'])
                st.metric("Total Value", f"Rp {summary_stats['total_value']:,.0f}")
                st.metric("Avg Value/PR", f"Rp {summary_stats['avg_value_per_pr']:,.0f}")
            
            # Charts Section
            st.markdown('<div class="subheader-style">📊 Visualizations</div>', unsafe_allow_html=True)
            
            chart_col1, chart_col2 = st.columns(2)
            
            with chart_col1:
                # Pie chart
                fig_pie = px.pie(
                    results_df,
                    values='Number of PRs',
                    names='Transaction Range',
                    title='PR Distribution by Range',
                    hole=0.3,
                    color_discrete_sequence=px.colors.qualitative.Set2
                )
                fig_pie.update_traces(
                    textposition='inside',
                    textinfo='percent+label',
                    hovertemplate='<b>%{label}</b><br>Count: %{value}<br>Percentage: %{percent}<extra></extra>'
                )
                fig_pie.update_layout(height=450, font=dict(size=11))
                st.plotly_chart(fig_pie, use_container_width=True)
            
            with chart_col2:
                # Bar chart
                fig_bar = px.bar(
                    results_df,
                    x='Transaction Range',
                    y='Number of PRs',
                    title='Number of PRs per Transaction Range',
                    color='Number of PRs',
                    color_continuous_scale='Viridis',
                    text='Number of PRs',
                    labels={'Number of PRs': 'Count'}
                )
                fig_bar.update_traces(
                    textposition='auto',
                    hovertemplate='<b>%{x}</b><br>Count: %{y}<extra></extra>'
                )
                fig_bar.update_xaxes(tickangle=-45)
                fig_bar.update_layout(height=450, showlegend=False)
                st.plotly_chart(fig_bar, use_container_width=True)
            
            # Detailed PR Breakdown Section
            st.markdown('<div class="subheader-style">🔍 Detailed PR Breakdown</div>', unsafe_allow_html=True)
            
            if not breakdown_df.empty:
                for lower, upper, range_label in TRANSACTION_RANGES:
                    range_data = breakdown_df[breakdown_df['Range'] == range_label].sort_values('Total Value', ascending=False)
                    
                    if len(range_data) > 0:
                        with st.expander(f"📊 {range_label} ({len(range_data)} PRs) - Rp {range_data['Total Value'].sum():,.0f}"):
                            # Display statistics for this range
                            col_stat1, col_stat2, col_stat3 = st.columns(3)
                            with col_stat1:
                                st.metric("PRs in Range", len(range_data))
                            with col_stat2:
                                st.metric("Total Value", f"Rp {range_data['Total Value'].sum():,.0f}")
                            with col_stat3:
                                st.metric("Avg Value", f"Rp {range_data['Total Value'].mean():,.0f}")
                            
                            st.markdown("---")
                            
                            # Format data for display
                            display_data = range_data[['PR Code', 'Quantity', 'Cost', 'Total Value']].copy()
                            display_data['Cost'] = display_data['Cost'].apply(lambda x: f"Rp {x:,.0f}")
                            display_data['Total Value'] = display_data['Total Value'].apply(lambda x: f"Rp {x:,.0f}")
                            display_data['Quantity'] = display_data['Quantity'].apply(lambda x: f"{x:,.0f}")
                            
                            st.dataframe(
                                display_data.reset_index(drop=True),
                                use_container_width=True,
                                hide_index=True
                            )
                            
                            # Download button for this range
                            csv = range_data[['PR Code', 'Quantity', 'Cost', 'Total Value', 'Range']].to_csv(index=False)
                            st.download_button(
                                label=f"📥 Download {range_label} as CSV",
                                data=csv,
                                file_name=f"pr_breakdown_{range_label.replace(' ', '_').replace('.', '').replace('-', 'to')}.csv",
                                mime="text/csv",
                                key=f"download_csv_{range_label}"
                            )
            
            # Export Section
            st.markdown('<div class="subheader-style">📤 Export Reports</div>', unsafe_allow_html=True)
            
            col_export1, col_export2, col_export3 = st.columns(3)
            
            with col_export1:
                if st.button("📊 Export to Excel", key="excel_export", use_container_width=True):
                    excel_file = export_to_excel(summary_stats, results_df, breakdown_df, TRANSACTION_RANGES, df)
                    st.download_button(
                        label="📥 Download Excel Report",
                        data=excel_file,
                        file_name=f"PR_Transaction_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="download_excel"
                    )
            
            with col_export2:
                if st.button("📄 Export to PDF", key="pdf_export", use_container_width=True):
                    pdf_file = export_to_pdf(summary_stats, results_df, breakdown_df, TRANSACTION_RANGES)
                    st.download_button(
                        label="📥 Download PDF Report",
                        data=pdf_file,
                        file_name=f"PR_Transaction_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
                        mime="application/pdf",
                        key="download_pdf"
                    )
            
            with col_export3:
                st.info(f"📅 Generated: {datetime.now().strftime('%d-%m-%Y %H:%M:%S')}")
        
        except Exception as e:
            st.error(f"❌ Error processing file: {str(e)}")
            st.warning("Please ensure your Excel file has the correct format and columns.")

if __name__ == '__main__':
    main()