"""
Pay Slip Generator Web Application
Upload attendance files and automatically generate professional PDF pay slips
"""

import streamlit as st
import pandas as pd
import os
import io
import zipfile
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.colors import HexColor, black, white
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER

# Page configuration
st.set_page_config(
    page_title="ASTROBSM Account Department",
    page_icon="🏢",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS - Navy Blue Theme with White and Yellow Text
st.markdown("""
<style>
    .stApp {
        background: linear-gradient(135deg, #001F3F 0%, #003366 100%);
    }
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #FFD700;
        text-align: center;
        margin-bottom: 0.5rem;
        text-shadow: 2px 2px 4px rgba(0,0,0,0.3);
    }
    .sub-header {
        font-size: 1.2rem;
        color: #FFFFFF;
        text-align: center;
        margin-bottom: 2rem;
        font-weight: 500;
    }
    .metric-card {
        background-color: #002B5C;
        border-radius: 10px;
        padding: 1rem;
        border-left: 4px solid #FFD700;
        color: #FFFFFF;
    }
    .success-box {
        background-color: #002B5C;
        border: 1px solid #FFD700;
        border-radius: 5px;
        padding: 1rem;
        margin: 1rem 0;
        color: #FFFFFF;
    }
    .stDownloadButton > button {
        background-color: #FFD700;
        color: #001F3F;
        font-weight: bold;
    }
    .stDownloadButton > button:hover {
        background-color: #FFFFFF;
        color: #001F3F;
    }
    .stTabs [data-baseweb="tab-list"] {
        background-color: #002B5C;
        border-radius: 10px;
        padding: 5px;
    }
    .stTabs [data-baseweb="tab"] {
        color: #FFFFFF;
    }
    .stTabs [aria-selected="true"] {
        background-color: #FFD700;
        color: #001F3F;
        border-radius: 5px;
    }
    .stSidebar {
        background: linear-gradient(180deg, #001F3F 0%, #002B5C 100%);
    }
    .stSidebar .stMarkdown {
        color: #FFFFFF;
    }
    .stSidebar [data-testid="stSidebarHeader"] {
        color: #FFD700;
    }
    .stSidebar label {
        color: #FFFFFF !important;
    }
    .stSidebar .stTextInput label, .stSidebar .stNumberInput label, .stSidebar .stSelectbox label {
        color: #FFFFFF !important;
    }
    h1, h2, h3 {
        color: #FFD700;
    }
    p, span, label, .stMarkdown {
        color: #FFFFFF;
    }
    .stDataFrame {
        color: #FFFFFF;
    }
    [data-testid="stMetricValue"] {
        color: #FFD700 !important;
    }
    [data-testid="stMetricLabel"] {
        color: #FFFFFF !important;
    }
    .stSelectbox label, .stTextInput label, .stNumberInput label {
        color: #FFFFFF !important;
    }
    .stButton > button {
        background-color: #FFD700;
        color: #001F3F;
        border: none;
        border-radius: 5px;
        font-weight: bold;
    }
    .stButton > button:hover {
        background-color: #FFFFFF;
        color: #001F3F;
    }
    .stFileUploader label {
        color: #FFFFFF !important;
    }
    .stInfo {
        background-color: #002B5C;
        color: #FFFFFF;
    }
    [data-testid="stExpander"] {
        background-color: #002B5C;
        border: 1px solid #FFD700;
    }
    .streamlit-expanderHeader {
        color: #FFD700 !important;
    }
    .stCheckbox label {
        color: #FFFFFF !important;
    }
    div[data-testid="stMarkdownContainer"] p {
        color: #FFFFFF;
    }
    .stAlert {
        background-color: #002B5C;
        color: #FFFFFF;
    }
</style>
""", unsafe_allow_html=True)

# Colors for PDF - Navy Blue Theme with Yellow Accents
PRIMARY_COLOR = HexColor('#FFD700')  # Yellow/Gold
SECONDARY_COLOR = HexColor('#001F3F')  # Navy Blue
ACCENT_COLOR = HexColor('#002B5C')  # Dark Navy Blue
SUCCESS_COLOR = HexColor('#FFD700')  # Yellow/Gold


def process_attendance_file(uploaded_file):
    """
    Process an uploaded attendance Excel file and extract staff data
    """
    try:
        # Read the Excel file
        if uploaded_file.name.endswith('.xls'):
            df = pd.read_excel(uploaded_file, engine='xlrd')
        else:
            df = pd.read_excel(uploaded_file)
        
        return df, None
    except Exception as e:
        return None, str(e)


def calculate_pay_from_attendance(df, month_name, hourly_rate=425, hours_per_day=7):
    """
    Calculate pay from raw attendance data
    Expected columns: Staff ID, Staff Name, and date columns with attendance markers
    """
    # Try to identify the structure
    columns = df.columns.tolist()
    
    # Check if it's already processed data
    if 'Total Pay (Naira)' in columns:
        return df
    
    # Find staff identifier columns
    staff_id_col = None
    staff_name_col = None
    
    for col in columns:
        col_lower = str(col).lower()
        if 'id' in col_lower or 'no' in col_lower or 'number' in col_lower:
            staff_id_col = col
        if 'name' in col_lower:
            staff_name_col = col
    
    if staff_id_col is None:
        staff_id_col = columns[0]
    if staff_name_col is None:
        staff_name_col = columns[1] if len(columns) > 1 else columns[0]
    
    # Count attendance days (columns with dates or day numbers)
    date_columns = []
    for col in columns:
        if col not in [staff_id_col, staff_name_col]:
            # Check if column might be a date or day number
            try:
                if isinstance(col, (int, float)) or (isinstance(col, str) and col.isdigit()):
                    date_columns.append(col)
                elif isinstance(col, datetime):
                    date_columns.append(col)
            except:
                pass
    
    # If no date columns found, assume all non-ID/Name columns are dates
    if not date_columns:
        date_columns = [c for c in columns if c not in [staff_id_col, staff_name_col]]
    
    results = []
    standard_days = len(date_columns)
    
    for idx, row in df.iterrows():
        staff_id = row[staff_id_col]
        staff_name = row[staff_name_col]
        
        # Skip if no valid staff info
        if pd.isna(staff_id) and pd.isna(staff_name):
            continue
        
        # Count days worked (any non-empty, non-zero value)
        days_worked = 0
        for col in date_columns:
            val = row[col]
            if pd.notna(val) and val not in [0, '0', '', 'A', 'a', 'Absent', 'absent']:
                days_worked += 1
        
        hours_worked = days_worked * hours_per_day
        total_pay = hours_worked * hourly_rate
        
        results.append({
            'Month': month_name,
            'Staff ID': staff_id,
            'Staff Name': staff_name,
            'Standard Days': standard_days,
            'Days Worked': days_worked,
            'Hours Worked': hours_worked,
            'Hourly Rate (Naira)': hourly_rate,
            'Total Pay (Naira)': total_pay
        })
    
    return pd.DataFrame(results)


def create_payslip_pdf_bytes(staff_data, company_name):
    """
    Create a PDF pay slip and return as bytes
    """
    buffer = io.BytesIO()
    
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=1*cm,
        leftMargin=1*cm,
        topMargin=1*cm,
        bottomMargin=1*cm
    )
    
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle(
        'TitleStyle',
        parent=styles['Heading1'],
        fontSize=20,
        textColor=SECONDARY_COLOR,
        alignment=TA_CENTER,
        spaceAfter=5
    )
    
    subtitle_style = ParagraphStyle(
        'SubtitleStyle',
        parent=styles['Normal'],
        fontSize=12,
        textColor=PRIMARY_COLOR,
        alignment=TA_CENTER,
        spaceAfter=20
    )
    
    header_style = ParagraphStyle(
        'HeaderStyle',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=SECONDARY_COLOR,
        spaceBefore=15,
        spaceAfter=10
    )
    
    footer_style = ParagraphStyle(
        'FooterStyle',
        parent=styles['Normal'],
        fontSize=9,
        textColor=HexColor('#666666'),
        alignment=TA_CENTER
    )
    
    content = []
    
    # Extract staff info early
    staff_id = staff_data.get('Staff ID', 'N/A')
    staff_name = staff_data.get('Staff Name', 'UNKNOWN')
    month = staff_data.get('Month', 'N/A')
    
    # Handle NaN values
    import math
    if staff_name is None or (isinstance(staff_name, float) and math.isnan(staff_name)):
        staff_name = 'UNKNOWN'
    staff_name = str(staff_name)
    
    # Debug print
    print(f"DEBUG PDF: staff_name='{staff_name}', staff_id='{staff_id}', month='{month}'")
    
    # Staff name style - large and prominent
    staff_name_style = ParagraphStyle(
        'StaffNameStyle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=SECONDARY_COLOR,
        alignment=TA_CENTER,
        spaceAfter=5,
        fontName='Helvetica-Bold'
    )
    
    # Company Header
    content.append(Paragraph(company_name, title_style))
    content.append(Paragraph("PAY SLIP", subtitle_style))
    content.append(Spacer(1, 5))
    
    # Prominent Staff Name Display
    content.append(Paragraph(f"Employee: {staff_name}", staff_name_style))
    content.append(Paragraph(f"Staff ID: {staff_id} | Period: {month}", subtitle_style))
    content.append(Spacer(1, 10))
    
    # Divider
    divider_data = [[''] * 1]
    divider_table = Table(divider_data, colWidths=[18*cm])
    divider_table.setStyle(TableStyle([
        ('LINEBELOW', (0, 0), (-1, -1), 2, PRIMARY_COLOR),
    ]))
    content.append(divider_table)
    content.append(Spacer(1, 15))
    
    safe_month = str(month).replace(' ', '_')
    
    content.append(Paragraph("PAY PERIOD INFORMATION", header_style))
    
    period_data = [
        ['Pay Period:', str(month)],
        ['Date Generated:', datetime.now().strftime('%B %d, %Y')],
        ['Slip Reference:', f"PS-{staff_id}-{safe_month}"],
    ]
    
    period_table = Table(period_data, colWidths=[6*cm, 12*cm])
    period_table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTNAME', (1, 0), (1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 11),
        ('TEXTCOLOR', (0, 0), (0, -1), SECONDARY_COLOR),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
    ]))
    content.append(period_table)
    content.append(Spacer(1, 10))
    
    # Employee Info
    content.append(Paragraph("EMPLOYEE INFORMATION", header_style))
    
    emp_data = [
        ['Staff Name:', str(staff_name).upper()],
        ['Staff ID:', str(staff_id)],
    ]
    
    emp_table = Table(emp_data, colWidths=[6*cm, 12*cm])
    emp_table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTNAME', (1, 0), (1, 0), 'Helvetica-Bold'),  # Staff name in bold
        ('FONTSIZE', (0, 0), (-1, -1), 12),
        ('FONTSIZE', (1, 0), (1, 0), 14),  # Staff name larger
        ('TEXTCOLOR', (0, 0), (0, -1), SECONDARY_COLOR),
        ('TEXTCOLOR', (1, 0), (1, 0), PRIMARY_COLOR),  # Staff name in primary color
        ('BACKGROUND', (0, 0), (-1, -1), ACCENT_COLOR),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
        ('TOPPADDING', (0, 0), (-1, -1), 12),
        ('BOX', (0, 0), (-1, -1), 1, PRIMARY_COLOR),
        ('LINEBELOW', (0, 0), (-1, 0), 1, HexColor('#E0E0E0')),
    ]))
    content.append(emp_table)
    content.append(Spacer(1, 20))
    
    # Attendance Summary
    content.append(Paragraph("ATTENDANCE SUMMARY", header_style))
    
    attendance_data = [
        ['Description', 'Days/Hours', 'Rate', 'Amount (₦)'],
        ['Standard Working Days', str(staff_data['Standard Days']), '-', '-'],
        ['Days Worked', str(staff_data['Days Worked']), '-', '-'],
        ['Hours Worked', str(staff_data['Hours Worked']), '-', '-'],
        ['Hourly Rate', '-', f"₦{staff_data['Hourly Rate (Naira)']:,.2f}", '-'],
    ]
    
    attendance_table = Table(attendance_data, colWidths=[7*cm, 4*cm, 4*cm, 3*cm])
    attendance_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SECONDARY_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 11),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 10),
        ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
        ('BACKGROUND', (0, 1), (-1, 1), ACCENT_COLOR),
        ('BACKGROUND', (0, 3), (-1, 3), ACCENT_COLOR),
        ('BOX', (0, 0), (-1, -1), 1, PRIMARY_COLOR),
        ('GRID', (0, 0), (-1, -1), 0.5, HexColor('#E0E0E0')),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 10),
        ('TOPPADDING', (0, 0), (-1, -1), 10),
    ]))
    content.append(attendance_table)
    content.append(Spacer(1, 20))
    
    # Earnings
    content.append(Paragraph("EARNINGS SUMMARY", header_style))
    
    total_pay = staff_data['Total Pay (Naira)']
    hours_worked = staff_data['Hours Worked']
    hourly_rate = staff_data['Hourly Rate (Naira)']
    
    earnings_data = [
        ['Description', 'Calculation', 'Amount (₦)'],
        ['Gross Earnings', f"{hours_worked} hours × ₦{hourly_rate:,.2f}", f"₦{total_pay:,.2f}"],
        ['Deductions', '-', '₦0.00'],
    ]
    
    earnings_table = Table(earnings_data, colWidths=[6*cm, 6*cm, 6*cm])
    earnings_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SECONDARY_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 11),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 10),
        ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
        ('BOX', (0, 0), (-1, -1), 1, PRIMARY_COLOR),
        ('GRID', (0, 0), (-1, -1), 0.5, HexColor('#E0E0E0')),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 10),
        ('TOPPADDING', (0, 0), (-1, -1), 10),
    ]))
    content.append(earnings_table)
    content.append(Spacer(1, 15))
    
    # Net Pay
    net_pay_data = [
        ['NET PAY', f"₦{total_pay:,.2f}"],
    ]
    
    net_pay_table = Table(net_pay_data, colWidths=[9*cm, 9*cm])
    net_pay_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), SUCCESS_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, -1), white),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 16),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ('BOX', (0, 0), (-1, -1), 2, SUCCESS_COLOR),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 15),
        ('TOPPADDING', (0, 0), (-1, -1), 15),
        ('LEFTPADDING', (0, 0), (-1, -1), 15),
        ('RIGHTPADDING', (0, 0), (-1, -1), 15),
    ]))
    content.append(net_pay_table)
    content.append(Spacer(1, 30))
    
    # Footer
    content.append(Paragraph("_" * 80, footer_style))
    content.append(Spacer(1, 10))
    content.append(Paragraph(
        "This is a computer-generated pay slip and does not require a signature.",
        footer_style
    ))
    content.append(Paragraph(
        f"Generated on {datetime.now().strftime('%B %d, %Y at %I:%M %p')}",
        footer_style
    ))
    
    doc.build(content)
    buffer.seek(0)
    return buffer.getvalue()


def generate_all_payslips_zip(df, company_name, only_with_pay=True):
    """
    Generate all pay slips and return as a ZIP file
    """
    zip_buffer = io.BytesIO()
    
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        for idx, row in df.iterrows():
            if only_with_pay and row['Total Pay (Naira)'] == 0:
                continue
            
            staff_data = row.to_dict()
            pdf_bytes = create_payslip_pdf_bytes(staff_data, company_name)
            
            month = str(staff_data['Month']).replace(' ', '_')
            staff_name = str(staff_data['Staff Name']).replace(' ', '_')
            filename = f"{month}/PaySlip_{staff_name}_{month}.pdf"
            
            zip_file.writestr(filename, pdf_bytes)
    
    zip_buffer.seek(0)
    return zip_buffer.getvalue()


def main():
    # Header
    st.markdown('<h1 class="main-header">🏢 ASTROBSM ACCOUNT DEPARTMENT</h1>', unsafe_allow_html=True)
    st.markdown('<p class="sub-header">Staff Pay Slip Management System | Upload attendance files to generate professional pay slips</p>', unsafe_allow_html=True)
    
    # Sidebar configuration
    st.sidebar.header("⚙️ Configuration")
    
    company_name = st.sidebar.text_input(
        "Company Name",
        value="ASTROBSM ACCOUNT DEPARTMENT",
        help="This will appear on the pay slips"
    )
    
    hourly_rate = st.sidebar.number_input(
        "Hourly Rate (₦)",
        min_value=100,
        max_value=10000,
        value=425,
        step=25,
        help="Default hourly rate for pay calculation"
    )
    
    hours_per_day = st.sidebar.number_input(
        "Hours per Day",
        min_value=1,
        max_value=24,
        value=7,
        help="Standard working hours per day"
    )
    
    only_with_pay = st.sidebar.checkbox(
        "Only generate for staff with pay > 0",
        value=True,
        help="Skip generating pay slips for staff with zero pay"
    )
    
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 📋 Instructions")
    st.sidebar.markdown("""
    1. Upload attendance Excel files
    2. Review the calculated pay summary
    3. Click to generate pay slips
    4. Download individual PDFs or all as ZIP
    """)
    
    # Main content
    tab1, tab2, tab3 = st.tabs(["📤 Upload Files", "📊 Pay Summary", "📄 Generate Pay Slips"])
    
    with tab1:
        st.header("Upload Attendance Files")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("Option 1: Upload Processed Report")
            st.info("Upload the Staff_Attendance_Pay_Report.xlsx file if you already have it")
            
            processed_file = st.file_uploader(
                "Upload Processed Report",
                type=['xlsx', 'xls'],
                key="processed",
                help="This should contain columns: Month, Staff ID, Staff Name, Days Worked, Hours Worked, Total Pay"
            )
        
        with col2:
            st.subheader("Option 2: Upload Raw Attendance Files")
            st.info("Upload individual monthly attendance files to calculate pay automatically")
            
            raw_files = st.file_uploader(
                "Upload Attendance Files",
                type=['xlsx', 'xls'],
                accept_multiple_files=True,
                key="raw",
                help="Upload one or more monthly attendance Excel files"
            )
    
    # Process files
    all_data = None
    
    if processed_file is not None:
        df, error = process_attendance_file(processed_file)
        if error:
            st.error(f"Error reading file: {error}")
        else:
            all_data = df
            st.session_state['pay_data'] = all_data
            st.success(f"✅ Loaded {len(df)} records from processed report")
    
    elif raw_files:
        all_dfs = []
        for file in raw_files:
            df, error = process_attendance_file(file)
            if error:
                st.error(f"Error reading {file.name}: {error}")
            else:
                # Extract month from filename
                month_name = file.name.replace('.xlsx', '').replace('.xls', '')
                month_name = month_name.replace('All Report ', '').replace('_', ' ')
                
                # Map abbreviations to full month names
                month_map = {
                    'JAN': 'January', 'FEB': 'February', 'MAR': 'March',
                    'APR': 'April', 'MAY': 'May', 'JUN': 'June',
                    'JUL': 'July', 'AUG': 'August', 'SEPT': 'September',
                    'OCT': 'October', 'NOV': 'November', 'DEC': 'December'
                }
                
                for abbr, full in month_map.items():
                    if abbr in month_name.upper():
                        month_name = f"{full} 2025"
                        break
                
                calculated_df = calculate_pay_from_attendance(
                    df, month_name, hourly_rate, hours_per_day
                )
                all_dfs.append(calculated_df)
                st.success(f"✅ Processed {file.name}: {len(calculated_df)} staff records")
        
        if all_dfs:
            all_data = pd.concat(all_dfs, ignore_index=True)
            st.session_state['pay_data'] = all_data
    
    # Use session state data if available
    if all_data is None and 'pay_data' in st.session_state:
        all_data = st.session_state['pay_data']
    
    with tab2:
        st.header("Pay Summary")
        
        if all_data is not None:
            # Summary metrics
            col1, col2, col3, col4 = st.columns(4)
            
            total_staff = all_data['Staff ID'].nunique()
            total_pay = all_data['Total Pay (Naira)'].sum()
            staff_with_pay = len(all_data[all_data['Total Pay (Naira)'] > 0])
            total_hours = all_data['Hours Worked'].sum()
            
            col1.metric("👥 Total Staff", total_staff)
            col2.metric("💰 Total Pay", f"₦{total_pay:,.2f}")
            col3.metric("✅ Staff with Pay", staff_with_pay)
            col4.metric("⏱️ Total Hours", f"{total_hours:,}")
            
            st.markdown("---")
            
            # Monthly breakdown
            st.subheader("📅 Monthly Breakdown")
            monthly_summary = all_data.groupby('Month').agg({
                'Staff ID': 'count',
                'Days Worked': 'sum',
                'Hours Worked': 'sum',
                'Total Pay (Naira)': 'sum'
            }).rename(columns={
                'Staff ID': 'Records',
                'Days Worked': 'Total Days',
                'Hours Worked': 'Total Hours',
                'Total Pay (Naira)': 'Total Pay (₦)'
            })
            
            st.dataframe(monthly_summary, use_container_width=True)
            
            # Staff breakdown
            st.subheader("👤 Staff Earnings Summary")
            staff_with_earnings = all_data[all_data['Total Pay (Naira)'] > 0]
            
            if len(staff_with_earnings) > 0:
                staff_summary = staff_with_earnings.groupby('Staff Name').agg({
                    'Days Worked': 'sum',
                    'Hours Worked': 'sum',
                    'Total Pay (Naira)': 'sum'
                }).sort_values('Total Pay (Naira)', ascending=False)
                
                staff_summary.columns = ['Total Days', 'Total Hours', 'Total Pay (₦)']
                st.dataframe(staff_summary, use_container_width=True)
            
            # Full data view
            with st.expander("📋 View All Data"):
                st.dataframe(all_data, use_container_width=True)
        else:
            st.info("📤 Please upload attendance files in the 'Upload Files' tab to see the summary")
    
    with tab3:
        st.header("Generate Pay Slips")
        
        if all_data is not None:
            # Filter options
            col1, col2 = st.columns(2)
            
            with col1:
                months = ['All Months'] + list(all_data['Month'].unique())
                selected_month = st.selectbox("Select Month", months)
            
            with col2:
                staff_list = ['All Staff'] + list(all_data['Staff Name'].unique())
                selected_staff = st.selectbox("Select Staff", staff_list)
            
            # Filter data
            filtered_data = all_data.copy()
            if selected_month != 'All Months':
                filtered_data = filtered_data[filtered_data['Month'] == selected_month]
            if selected_staff != 'All Staff':
                filtered_data = filtered_data[filtered_data['Staff Name'] == selected_staff]
            if only_with_pay:
                filtered_data = filtered_data[filtered_data['Total Pay (Naira)'] > 0]
            
            st.info(f"📄 {len(filtered_data)} pay slips will be generated")
            
            st.markdown("---")
            
            # Generate buttons
            col1, col2 = st.columns(2)
            
            with col1:
                st.subheader("📦 Download All Pay Slips")
                if st.button("🔄 Generate All Pay Slips", type="primary", use_container_width=True):
                    with st.spinner("Generating pay slips..."):
                        zip_data = generate_all_payslips_zip(filtered_data, company_name, only_with_pay=False)
                        st.session_state['zip_data'] = zip_data
                        st.success("✅ Pay slips generated successfully!")
                
                if 'zip_data' in st.session_state:
                    st.download_button(
                        label="⬇️ Download All Pay Slips (ZIP)",
                        data=st.session_state['zip_data'],
                        file_name=f"PaySlips_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
                        mime="application/zip",
                        use_container_width=True
                    )
            
            with col2:
                st.subheader("📄 Individual Pay Slip Preview")
                
                if len(filtered_data) > 0:
                    preview_options = [
                        f"{row['Staff Name']} - {row['Month']}" 
                        for _, row in filtered_data.iterrows()
                    ]
                    selected_preview = st.selectbox("Select to Preview", preview_options)
                    
                    if st.button("👁️ Preview & Download", use_container_width=True):
                        idx = preview_options.index(selected_preview)
                        staff_data = filtered_data.iloc[idx].to_dict()
                        
                        pdf_bytes = create_payslip_pdf_bytes(staff_data, company_name)
                        
                        month = str(staff_data['Month']).replace(' ', '_')
                        staff_name = str(staff_data['Staff Name']).replace(' ', '_')
                        
                        st.download_button(
                            label=f"⬇️ Download Pay Slip - {staff_data['Staff Name']}",
                            data=pdf_bytes,
                            file_name=f"PaySlip_{staff_name}_{month}.pdf",
                            mime="application/pdf",
                            use_container_width=True
                        )
                        
                        # Show preview info
                        st.markdown("#### Pay Slip Details")
                        preview_cols = st.columns(2)
                        with preview_cols[0]:
                            st.write(f"**Staff Name:** {staff_data['Staff Name']}")
                            st.write(f"**Staff ID:** {staff_data['Staff ID']}")
                            st.write(f"**Month:** {staff_data['Month']}")
                        with preview_cols[1]:
                            st.write(f"**Days Worked:** {staff_data['Days Worked']}")
                            st.write(f"**Hours Worked:** {staff_data['Hours Worked']}")
                            st.write(f"**Total Pay:** ₦{staff_data['Total Pay (Naira)']:,.2f}")
        else:
            st.info("📤 Please upload attendance files in the 'Upload Files' tab first")
    
    # Footer
    st.markdown("---")
    st.markdown(
        "<p style='text-align: center; color: #001F3F;'>ASTROBSM Account Department v1.0 | "
        f"Generated on {datetime.now().strftime('%B %d, %Y')}</p>",
        unsafe_allow_html=True
    )


if __name__ == "__main__":
    main()
