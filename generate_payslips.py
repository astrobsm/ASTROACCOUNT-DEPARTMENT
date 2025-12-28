"""
Pay Slip Generator for Staff Attendance Pay Report
Generates professional PDF pay slips for each staff member
"""

import pandas as pd
import os
from datetime import datetime
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import inch, cm
from reportlab.lib.colors import HexColor, black, white
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT


# Configuration
COMPANY_NAME = "ASTROBSM ACCOUNT DEPARTMENT"
COMPANY_ADDRESS = "Company Address Line 1\nCity, State, Country"
COMPANY_PHONE = "Phone: +234 XXX XXX XXXX"
COMPANY_EMAIL = "Email: accounts@astrobsm.com"

# Colors - Navy Blue Theme with Yellow/Gold Accents
PRIMARY_COLOR = HexColor('#FFD700')  # Yellow/Gold
SECONDARY_COLOR = HexColor('#001F3F')  # Navy Blue
ACCENT_COLOR = HexColor('#002B5C')  # Dark Navy Blue
SUCCESS_COLOR = HexColor('#FFD700')  # Yellow/Gold


def create_payslip_pdf(staff_data, output_folder):
    """
    Create a professional PDF pay slip for a staff member
    
    Args:
        staff_data: Dictionary containing staff payment info for a specific month
        output_folder: Folder to save the PDF
    """
    staff_id = staff_data['Staff ID']
    staff_name = staff_data['Staff Name']
    month = staff_data['Month']
    
    # Create filename
    safe_month = month.replace(' ', '_')
    filename = f"PaySlip_{staff_name}_{safe_month}.pdf"
    filepath = os.path.join(output_folder, filename)
    
    # Create PDF document
    doc = SimpleDocTemplate(
        filepath,
        pagesize=A4,
        rightMargin=1*cm,
        leftMargin=1*cm,
        topMargin=1*cm,
        bottomMargin=1*cm
    )
    
    # Styles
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
    
    normal_style = ParagraphStyle(
        'NormalStyle',
        parent=styles['Normal'],
        fontSize=11,
        textColor=black
    )
    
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
    
    # Build the content
    content = []
    
    # Company Header
    content.append(Paragraph(COMPANY_NAME, title_style))
    content.append(Paragraph("PAY SLIP", subtitle_style))
    content.append(Spacer(1, 5))
    
    # Prominent Staff Name Display at top
    content.append(Paragraph(f"Employee: {staff_name}", staff_name_style))
    content.append(Paragraph(f"Staff ID: {staff_id} | Period: {month}", subtitle_style))
    content.append(Spacer(1, 10))
    
    # Divider line
    divider_data = [[''] * 1]
    divider_table = Table(divider_data, colWidths=[18*cm])
    divider_table.setStyle(TableStyle([
        ('LINEBELOW', (0, 0), (-1, -1), 2, PRIMARY_COLOR),
    ]))
    content.append(divider_table)
    content.append(Spacer(1, 15))
    
    # Pay Period Information
    content.append(Paragraph("PAY PERIOD INFORMATION", header_style))
    
    period_data = [
        ['Pay Period:', month],
        ['Date Generated:', datetime.now().strftime('%B %d, %Y')],
        ['Slip Reference:', f"PS-{staff_id}-{safe_month}"],
    ]
    
    period_table = Table(period_data, colWidths=[6*cm, 12*cm])
    period_table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTNAME', (1, 0), (1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 11),
        ('TEXTCOLOR', (0, 0), (0, -1), SECONDARY_COLOR),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
    ]))
    content.append(period_table)
    content.append(Spacer(1, 10))
    
    # Employee Information
    content.append(Paragraph("EMPLOYEE INFORMATION", header_style))
    
    emp_data = [
        ['Staff Name:', staff_name.upper()],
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
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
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
        # Header row
        ('BACKGROUND', (0, 0), (-1, 0), SECONDARY_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 11),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        
        # Data rows
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 10),
        ('ALIGN', (0, 1), (0, -1), 'LEFT'),
        ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
        
        # Alternating row colors
        ('BACKGROUND', (0, 1), (-1, 1), ACCENT_COLOR),
        ('BACKGROUND', (0, 3), (-1, 3), ACCENT_COLOR),
        
        # Borders
        ('BOX', (0, 0), (-1, -1), 1, PRIMARY_COLOR),
        ('LINEBELOW', (0, 0), (-1, 0), 2, PRIMARY_COLOR),
        ('GRID', (0, 0), (-1, -1), 0.5, HexColor('#E0E0E0')),
        
        # Padding
        ('BOTTOMPADDING', (0, 0), (-1, -1), 10),
        ('TOPPADDING', (0, 0), (-1, -1), 10),
    ]))
    content.append(attendance_table)
    content.append(Spacer(1, 20))
    
    # Earnings Summary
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
        # Header row
        ('BACKGROUND', (0, 0), (-1, 0), SECONDARY_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 11),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        
        # Data rows
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 10),
        ('ALIGN', (0, 1), (0, -1), 'LEFT'),
        ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
        
        # Borders
        ('BOX', (0, 0), (-1, -1), 1, PRIMARY_COLOR),
        ('LINEBELOW', (0, 0), (-1, 0), 2, PRIMARY_COLOR),
        ('GRID', (0, 0), (-1, -1), 0.5, HexColor('#E0E0E0')),
        
        # Padding
        ('BOTTOMPADDING', (0, 0), (-1, -1), 10),
        ('TOPPADDING', (0, 0), (-1, -1), 10),
    ]))
    content.append(earnings_table)
    content.append(Spacer(1, 15))
    
    # Net Pay Box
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
    footer_style = ParagraphStyle(
        'FooterStyle',
        parent=styles['Normal'],
        fontSize=9,
        textColor=HexColor('#666666'),
        alignment=TA_CENTER
    )
    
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
    
    # Build the PDF
    doc.build(content)
    return filepath


def generate_all_payslips(excel_file, output_folder="PaySlips", filter_month=None, only_with_pay=True):
    """
    Generate pay slips for all staff members from the Excel report
    
    Args:
        excel_file: Path to the Staff_Attendance_Pay_Report.xlsx
        output_folder: Folder to save all PDFs
        filter_month: Optional - filter by specific month (e.g., "December 2025")
        only_with_pay: If True, only generate slips for staff with pay > 0
    
    Returns:
        List of generated file paths
    """
    # Read the Excel file
    df = pd.read_excel(excel_file)
    
    # Create output folder
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
    
    # Filter by month if specified
    if filter_month:
        df = df[df['Month'] == filter_month]
        print(f"Filtering for month: {filter_month}")
    
    # Filter for staff with pay > 0 if specified
    if only_with_pay:
        df = df[df['Total Pay (Naira)'] > 0]
        print(f"Filtering for staff with pay > 0")
    
    print(f"\nGenerating {len(df)} pay slips...")
    print("-" * 50)
    
    generated_files = []
    
    for idx, row in df.iterrows():
        staff_data = row.to_dict()
        
        # Create month-specific subfolder
        month_folder = os.path.join(output_folder, staff_data['Month'].replace(' ', '_'))
        if not os.path.exists(month_folder):
            os.makedirs(month_folder)
        
        # Generate the pay slip
        filepath = create_payslip_pdf(staff_data, month_folder)
        generated_files.append(filepath)
        
        print(f"✓ Generated: {os.path.basename(filepath)}")
    
    print("-" * 50)
    print(f"\n✅ Successfully generated {len(generated_files)} pay slips!")
    print(f"📁 Saved to: {os.path.abspath(output_folder)}")
    
    return generated_files


def generate_summary_report(excel_file, output_folder="PaySlips"):
    """
    Generate a summary report of all payments by month
    """
    df = pd.read_excel(excel_file)
    
    # Create output folder
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
    
    # Summary by month
    summary = df.groupby('Month').agg({
        'Staff ID': 'count',
        'Days Worked': 'sum',
        'Hours Worked': 'sum',
        'Total Pay (Naira)': 'sum'
    }).rename(columns={
        'Staff ID': 'Staff Count',
        'Days Worked': 'Total Days Worked',
        'Hours Worked': 'Total Hours Worked',
        'Total Pay (Naira)': 'Total Pay (₦)'
    })
    
    print("\n" + "=" * 60)
    print("MONTHLY PAYMENT SUMMARY")
    print("=" * 60)
    print(summary.to_string())
    print("=" * 60)
    
    # Staff with earnings
    earners = df[df['Total Pay (Naira)'] > 0]
    print(f"\nStaff members with earnings: {len(earners)}")
    print("\nBreakdown by staff (only those with pay):")
    
    staff_summary = earners.groupby('Staff Name').agg({
        'Days Worked': 'sum',
        'Hours Worked': 'sum',
        'Total Pay (Naira)': 'sum'
    }).sort_values('Total Pay (Naira)', ascending=False)
    
    print(staff_summary.to_string())
    
    # Grand total
    grand_total = df['Total Pay (Naira)'].sum()
    print(f"\n💰 GRAND TOTAL: ₦{grand_total:,.2f}")
    
    return summary


if __name__ == "__main__":
    # File path
    excel_file = r"e:\ATTENDANCE ASSESSMENT\Staff_Attendance_Pay_Report.xlsx"
    output_folder = r"e:\ATTENDANCE ASSESSMENT\PaySlips_Generated"
    
    print("=" * 60)
    print("    STAFF PAY SLIP GENERATOR")
    print("=" * 60)
    
    # Generate summary report first
    generate_summary_report(excel_file, output_folder)
    
    print("\n" + "=" * 60)
    print("    GENERATING PAY SLIPS")
    print("=" * 60)
    
    # Generate pay slips (only for staff with pay > 0)
    # Set only_with_pay=False to generate for all staff
    generated_files = generate_all_payslips(
        excel_file, 
        output_folder,
        filter_month=None,  # Set to specific month like "December 2025" to filter
        only_with_pay=True  # Only generate for staff who earned money
    )
    
    print("\n✅ Pay slip generation complete!")
