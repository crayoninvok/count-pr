import pandas as pd
from datetime import datetime
from io import BytesIO
from openpyxl import Workbook
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def export_to_excel(summary_stats, results_df, breakdown_df, transaction_ranges, raw_df=None):
    """
    Export PR data to Excel with a dashboard sheet containing summary, data tables, and charts.
    Charts are linked to Excel data, not images.
    
    Args:
        summary_stats: Dictionary with summary statistics
        results_df: DataFrame with PR counts by range
        breakdown_df: DataFrame with detailed PR breakdown
        transaction_ranges: List of transaction range tuples
        raw_df: Original raw dataframe (optional)
        
    Returns:
        BytesIO object containing Excel file
    """
    output = BytesIO()
    workbook = Workbook()
    
    # Remove default sheet
    workbook.remove(workbook.active)
    
    # Create Dashboard sheet
    ws_dashboard = workbook.create_sheet('Dashboard')
    
    # Define styling
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    header_fill = PatternFill(start_color='1F77B4', end_color='1F77B4', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF', size=12)
    title_font = Font(bold=True, size=16, color='1F77B4')
    metric_fill = PatternFill(start_color='E3F2FD', end_color='E3F2FD', fill_type='solid')
    metric_font = Font(bold=True, size=11)
    
    # Set column widths
    ws_dashboard.column_dimensions['A'].width = 25
    ws_dashboard.column_dimensions['B'].width = 20
    ws_dashboard.column_dimensions['C'].width = 5
    ws_dashboard.column_dimensions['D'].width = 25
    ws_dashboard.column_dimensions['E'].width = 20
    
    # Title
    ws_dashboard['A1'] = 'PR TRANSACTION COUNTER DASHBOARD'
    ws_dashboard['A1'].font = title_font
    ws_dashboard.merge_cells('A1:E1')
    ws_dashboard['A1'].alignment = Alignment(horizontal='left', vertical='center')
    
    # Report date
    ws_dashboard['A2'] = f"Report Generated: {datetime.now().strftime('%d-%m-%Y %H:%M:%S')}"
    ws_dashboard['A2'].font = Font(italic=True, size=10)
    ws_dashboard.merge_cells('A2:E2')
    
    # Summary Section Header
    ws_dashboard['A4'] = 'KEY METRICS'
    ws_dashboard['A4'].font = header_font
    ws_dashboard['A4'].fill = header_fill
    ws_dashboard['A4'].border = thin_border
    ws_dashboard['B4'].fill = header_fill
    ws_dashboard['B4'].border = thin_border
    ws_dashboard.merge_cells('A4:B4')
    ws_dashboard['A4'].alignment = Alignment(horizontal='center', vertical='center')
    
    # Summary Metrics
    metrics_data = [
        ('Total Approved PRs', summary_stats['total_approved_prs']),
        ('Total Value (Rp)', summary_stats['total_value']),
        ('Average Value per PR (Rp)', summary_stats['avg_value_per_pr']),
        ('Min Value per PR (Rp)', summary_stats['min_value_per_pr']),
        ('Max Value per PR (Rp)', summary_stats['max_value_per_pr']),
        ('Total Quantity', summary_stats['total_quantity']),
        ('Total Records', summary_stats['total_records']),
    ]
    
    row = 5
    for metric_name, metric_value in metrics_data:
        ws_dashboard[f'A{row}'] = metric_name
        ws_dashboard[f'A{row}'].font = metric_font
        ws_dashboard[f'A{row}'].fill = metric_fill
        ws_dashboard[f'A{row}'].border = thin_border
        ws_dashboard[f'A{row}'].alignment = Alignment(horizontal='left', vertical='center')
        
        ws_dashboard[f'B{row}'] = metric_value
        ws_dashboard[f'B{row}'].fill = metric_fill
        ws_dashboard[f'B{row}'].border = thin_border
        ws_dashboard[f'B{row}'].number_format = '#,##0'
        ws_dashboard[f'B{row}'].alignment = Alignment(horizontal='right', vertical='center')
        
        row += 1
    
    # PR Distribution by Range Section
    range_row = 14
    ws_dashboard[f'A{range_row}'] = 'PR DISTRIBUTION BY RANGE'
    ws_dashboard[f'A{range_row}'].font = header_font
    ws_dashboard[f'A{range_row}'].fill = header_fill
    ws_dashboard[f'A{range_row}'].border = thin_border
    ws_dashboard[f'B{range_row}'].fill = header_fill
    ws_dashboard[f'B{range_row}'].border = thin_border
    ws_dashboard.merge_cells(f'A{range_row}:B{range_row}')
    ws_dashboard[f'A{range_row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # Range data headers
    range_row += 1
    ws_dashboard[f'A{range_row}'] = 'Transaction Range'
    ws_dashboard[f'B{range_row}'] = 'Number of PRs'
    
    for col in ['A', 'B']:
        ws_dashboard[f'{col}{range_row}'].font = Font(bold=True, color='FFFFFF', size=10)
        ws_dashboard[f'{col}{range_row}'].fill = PatternFill(start_color='667EEA', end_color='667EEA', fill_type='solid')
        ws_dashboard[f'{col}{range_row}'].border = thin_border
        ws_dashboard[f'{col}{range_row}'].alignment = Alignment(horizontal='center', vertical='center')
    
    # Add range data
    range_row += 1
    range_start_row = range_row
    for lower, upper, label in transaction_ranges:
        count = results_df[results_df['Transaction Range'] == label]['Number of PRs'].values
        if len(count) > 0:
            ws_dashboard[f'A{range_row}'] = label
            ws_dashboard[f'B{range_row}'] = count[0]
            
            ws_dashboard[f'A{range_row}'].border = thin_border
            ws_dashboard[f'B{range_row}'].border = thin_border
            ws_dashboard[f'B{range_row}'].number_format = '#,##0'
            ws_dashboard[f'B{range_row}'].alignment = Alignment(horizontal='right', vertical='center')
            
            range_row += 1
    
    range_end_row = range_row - 1
    
    # Create Pie Chart from Excel data
    pie = PieChart()
    pie.title = "PR Distribution by Transaction Range"
    pie.style = 10
    pie.height = 9  # Height in cm
    pie.width = 14  # Width in cm
    
    # Data for pie chart (from range data)
    labels = Reference(ws_dashboard, min_col=1, min_row=range_start_row, max_row=range_end_row)
    data = Reference(ws_dashboard, min_col=2, min_row=range_start_row - 1, max_row=range_end_row)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    pie.legend.position = 'r'  # Position legend on the right
    pie.legend.showLegendKey = True  # Show legend
    
    # Add data labels with percentage
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True  # Show percentage
    pie.dataLabels.showVal = False  # Hide values
    pie.dataLabels.showLegendKey = False  # Don't show legend key
    
    # Add pie chart to dashboard
    ws_dashboard.add_chart(pie, "D5")
    
    # Create Bar Chart from Excel data
    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = "Number of PRs per Transaction Range"
    bar.y_axis.title = 'Count'
    bar.x_axis.title = 'Transaction Range'
    bar.height = 9
    bar.width = 14
    
    # Data for bar chart
    data_bar = Reference(ws_dashboard, min_col=2, min_row=range_start_row - 1, max_row=range_end_row)
    bar.add_data(data_bar, titles_from_data=True)
    bar.set_categories(labels)
    bar.legend.position = 'r'  # Position legend on the right
    bar.legend.showLegendKey = True  # Show legend
    
    # Add data labels to show count values on bars
    bar.dataLabels = DataLabelList()
    bar.dataLabels.showVal = True  # Show values on bars
    bar.dataLabels.showLegendKey = False
    
    # Add bar chart to dashboard
    ws_dashboard.add_chart(bar, "D22")
    
    # Create Range Summary Sheet
    ws_range = workbook.create_sheet('Range Summary')
    range_summary = []
    for lower, upper, label in transaction_ranges:
        count = results_df[results_df['Transaction Range'] == label]['Number of PRs'].values
        if len(count) > 0 and count[0] > 0:
            range_data = breakdown_df[breakdown_df['Range'] == label]
            if len(range_data) > 0:
                range_summary.append({
                    'Transaction Range': label,
                    'Number of PRs': count[0],
                    'Total Value (Rp)': range_data['Total Value'].sum(),
                    'Average Value (Rp)': range_data['Total Value'].mean(),
                    'Total Quantity': range_data['Quantity'].sum()
                })
    
    range_summary_df = pd.DataFrame(range_summary)
    
    # Add headers
    for col_num, header in enumerate(['Transaction Range', 'Number of PRs', 'Total Value (Rp)', 'Average Value (Rp)', 'Total Quantity'], 1):
        cell = ws_range.cell(row=1, column=col_num)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Add data
    for row_num, row_data in enumerate(range_summary_df.values, 2):
        for col_num, value in enumerate(row_data, 1):
            cell = ws_range.cell(row=row_num, column=col_num)
            cell.value = value
            cell.border = thin_border
            if col_num > 1:
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='right', vertical='center')
    
    # Set column widths for range summary
    ws_range.column_dimensions['A'].width = 25
    for col in ['B', 'C', 'D', 'E']:
        ws_range.column_dimensions[col].width = 18
    
    # Create Detailed Breakdown Sheet
    ws_detail = workbook.create_sheet('Detailed Breakdown')
    
    # Add headers
    headers = ['PR Code', 'Quantity', 'Cost', 'Total Value', 'Range']
    for col_num, header in enumerate(headers, 1):
        cell = ws_detail.cell(row=1, column=col_num)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Add data
    for row_num, row_data in enumerate(breakdown_df.values, 2):
        for col_num, value in enumerate(row_data, 1):
            cell = ws_detail.cell(row=row_num, column=col_num)
            cell.value = value
            cell.border = thin_border
            if col_num in [2, 3, 4]:
                cell.number_format = '#,##0'
                cell.alignment = Alignment(horizontal='right', vertical='center')
    
    # Set column widths for detailed breakdown
    ws_detail.column_dimensions['A'].width = 15
    for col in ['B', 'C', 'D', 'E']:
        ws_detail.column_dimensions[col].width = 15
    
    # Create All Ranges in One Sheet (sorted by range then by value)
    ws_all_ranges = workbook.create_sheet('All Ranges Detail')
    
    # Add headers
    for col_num, header in enumerate(headers, 1):
        cell = ws_all_ranges.cell(row=1, column=col_num)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Add all data sorted by range
    current_row = 2
    for lower, upper, label in transaction_ranges:
        range_data = breakdown_df[breakdown_df['Range'] == label].sort_values('Total Value', ascending=False)
        if len(range_data) > 0:
            for row_data in range_data.values:
                for col_num, value in enumerate(row_data, 1):
                    cell = ws_all_ranges.cell(row=current_row, column=col_num)
                    cell.value = value
                    cell.border = thin_border
                    if col_num in [2, 3, 4]:
                        cell.number_format = '#,##0'
                        cell.alignment = Alignment(horizontal='right', vertical='center')
                current_row += 1
    
    # Set column widths
    ws_all_ranges.column_dimensions['A'].width = 15
    for col in ['B', 'C', 'D', 'E']:
        ws_all_ranges.column_dimensions[col].width = 15
    
    # Create Raw Data Sheet (if provided)
    if raw_df is not None:
        ws_raw = workbook.create_sheet('Raw Data')
        
        # Add headers
        for col_num, header in enumerate(raw_df.columns, 1):
            cell = ws_raw.cell(row=1, column=col_num)
            cell.value = header
            cell.font = header_font
            cell.fill = header_fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Add all raw data
        for row_num, row_data in enumerate(raw_df.values, 2):
            for col_num, value in enumerate(row_data, 1):
                cell = ws_raw.cell(row=row_num, column=col_num)
                cell.value = value
                cell.border = thin_border
                # Format numeric columns
                if isinstance(value, (int, float)) and not pd.isna(value):
                    cell.number_format = '#,##0.00'
                    cell.alignment = Alignment(horizontal='right', vertical='center')
        
        # Auto-adjust column widths for raw data
        for col_num, column in enumerate(raw_df.columns, 1):
            col_letter = get_column_letter(col_num)
            max_length = len(str(column))
            for row in ws_raw.iter_rows(min_row=2, max_row=min(100, len(raw_df)+1), min_col=col_num, max_col=col_num):
                for cell in row:
                    try:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    except:
                        pass
            adjusted_width = min(max_length + 2, 50)
            ws_raw.column_dimensions[col_letter].width = adjusted_width
    
    workbook.save(output)
    output.seek(0)
    return output.getvalue()


def export_to_pdf(summary_stats, results_df, breakdown_df, transaction_ranges):
    """
    Export PR data to PDF with formatted tables, charts (as images), and summary.
    
    Args:
        summary_stats: Dictionary with summary statistics
        results_df: DataFrame with PR counts by range
        breakdown_df: DataFrame with detailed PR breakdown
        transaction_ranges: List of transaction range tuples
        
    Returns:
        BytesIO object containing PDF file
    """
    import plotly.graph_objects as go
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak, Image
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from PIL import Image as PILImage
    
    output = BytesIO()
    doc = SimpleDocTemplate(output, pagesize=letter, topMargin=0.5*inch, bottomMargin=0.5*inch)
    story = []
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#1f77b4'),
        spaceAfter=30,
        alignment=1
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=colors.HexColor('#333333'),
        spaceAfter=12,
        spaceBefore=12
    )
    
    # Title
    story.append(Paragraph('PR Transaction Counter Report', title_style))
    story.append(Paragraph(f'Generated: {datetime.now().strftime("%d-%m-%Y %H:%M:%S")}', styles['Normal']))
    story.append(Spacer(1, 0.3*inch))
    
    # Summary Section
    story.append(Paragraph('Summary Statistics', heading_style))
    summary_data = [
        ['Metric', 'Value'],
        ['Total Approved PRs', str(summary_stats['total_approved_prs'])],
        ['Total Value', f"Rp {summary_stats['total_value']:,.0f}"],
        ['Average Value per PR', f"Rp {summary_stats['avg_value_per_pr']:,.0f}"],
        ['Minimum Value', f"Rp {summary_stats['min_value_per_pr']:,.0f}"],
        ['Maximum Value', f"Rp {summary_stats['max_value_per_pr']:,.0f}"],
        ['Total Quantity', f"{summary_stats['total_quantity']:,.0f}"],
    ]
    
    summary_table = Table(summary_data, colWidths=[3*inch, 3*inch])
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f77b4')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 12),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black)
    ]))
    story.append(summary_table)
    story.append(Spacer(1, 0.3*inch))
    
    # Create and add Pie Chart with percentages
    try:
        pie_data = results_df[results_df['Number of PRs'] > 0].copy()
        
        fig_pie = go.Figure(data=[go.Pie(
            labels=pie_data['Transaction Range'],
            values=pie_data['Number of PRs'],
            textposition='inside',
            textinfo='percent+label',
            marker=dict(colors=['#636EFA', '#EF553B', '#00CC96', '#AB63FA', '#FFA15A', '#19D3F3', '#FF6692', '#B6E880']),
            hovertemplate='<b>%{label}</b><br>Count: %{value}<br>Percentage: %{percent}<extra></extra>'
        )])
        fig_pie.update_layout(
            title='PR Distribution by Transaction Range',
            height=500,
            width=650,
            showlegend=True,
            font=dict(size=10),
            margin=dict(l=50, r=50, t=100, b=50)
        )
        
        # Save pie chart as image
        pie_img_bytes = fig_pie.to_image(format='png', width=650, height=500)
        pie_img = PILImage.open(BytesIO(pie_img_bytes))
        pie_img_path = BytesIO()
        pie_img.save(pie_img_path, format='PNG')
        pie_img_path.seek(0)
        
        # Add pie chart to PDF
        story.append(Paragraph('Charts', heading_style))
        img_pie = Image(pie_img_path, width=5.5*inch, height=4.2*inch)
        story.append(img_pie)
        story.append(Spacer(1, 0.2*inch))
        
    except Exception as e:
        story.append(Paragraph(f'Error generating pie chart: {str(e)}', styles['Normal']))
    
    # Create and add Bar Chart
    try:
        bar_data = results_df[results_df['Number of PRs'] > 0].copy()
        
        fig_bar = go.Figure(data=[go.Bar(
            x=bar_data['Transaction Range'],
            y=bar_data['Number of PRs'],
            text=bar_data['Number of PRs'],
            textposition='auto',
            marker_color='#667eea',
            hovertemplate='<b>%{x}</b><br>Count: %{y}<extra></extra>'
        )])
        fig_bar.update_layout(
            title='Number of PRs per Transaction Range',
            xaxis_title='Transaction Range',
            yaxis_title='Count',
            height=500,
            width=650,
            showlegend=True,
            font=dict(size=10),
            margin=dict(l=50, r=50, t=100, b=100),
            xaxis=dict(tickangle=-45)
        )
        
        # Save bar chart as image
        bar_img_bytes = fig_bar.to_image(format='png', width=650, height=500)
        bar_img = PILImage.open(BytesIO(bar_img_bytes))
        bar_img_path = BytesIO()
        bar_img.save(bar_img_path, format='PNG')
        bar_img_path.seek(0)
        
        # Add bar chart to PDF
        img_bar = Image(bar_img_path, width=5.5*inch, height=4.2*inch)
        story.append(img_bar)
        story.append(Spacer(1, 0.3*inch))
        
    except Exception as e:
        story.append(Paragraph(f'Error generating bar chart: {str(e)}', styles['Normal']))
    
    story.append(PageBreak())
    
    # PR Distribution by Range
    story.append(Paragraph('PR Distribution by Transaction Range', heading_style))
    
    range_data = [['Transaction Range', 'Number of PRs', 'Percentage', 'Total Value']]
    for lower, upper, label in transaction_ranges:
        count_data = results_df[results_df['Transaction Range'] == label]
        if len(count_data) > 0:
            count = count_data['Number of PRs'].values[0]
            range_breakdown = breakdown_df[breakdown_df['Range'] == label]
            if len(range_breakdown) > 0:
                total_val = range_breakdown['Total Value'].sum()
                percentage = (count / summary_stats['total_approved_prs'] * 100) if summary_stats['total_approved_prs'] > 0 else 0
                range_data.append([
                    label,
                    str(count),
                    f"{percentage:.1f}%",
                    f"Rp {total_val:,.0f}"
                ])
    
    range_table = Table(range_data, colWidths=[2.5*inch, 1.2*inch, 1*inch, 1.3*inch])
    range_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#667eea')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.lightgrey),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 9)
    ]))
    story.append(range_table)
    story.append(PageBreak())
    
    # Detailed Breakdown
    story.append(Paragraph('Detailed PR Breakdown by Range', heading_style))
    
    for lower, upper, label in transaction_ranges:
        range_breakdown = breakdown_df[breakdown_df['Range'] == label].sort_values('Total Value', ascending=False)
        
        if len(range_breakdown) > 0:
            story.append(Paragraph(f'{label} ({len(range_breakdown)} PRs)', styles['Heading3']))
            
            # Prepare data for table
            breakdown_table_data = [['PR Code', 'Quantity', 'Cost (Rp)', 'Total Value (Rp)']]
            for _, row in range_breakdown.iterrows():
                breakdown_table_data.append([
                    str(row['PR Code']),
                    f"{row['Quantity']:,.0f}",
                    f"{row['Cost']:,.0f}",
                    f"{row['Total Value']:,.0f}"
                ])
            
            breakdown_table = Table(breakdown_table_data, colWidths=[1.5*inch, 1.2*inch, 1.5*inch, 1.3*inch])
            breakdown_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#764ba2')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'RIGHT'),
                ('ALIGN', (0, 0), (0, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, 0), 9),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
                ('BACKGROUND', (0, 1), (-1, -1), colors.lightgrey),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
                ('FONTSIZE', (0, 1), (-1, -1), 8),
                ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey])
            ]))
            story.append(breakdown_table)
            story.append(Spacer(1, 0.2*inch))
    
    doc.build(story)
    output.seek(0)
    return output.getvalue()