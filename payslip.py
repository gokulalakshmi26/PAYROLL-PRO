from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Spacer
from reportlab.lib.units import inch
import io

def generate_payslip_pdf(data):
    """
    Generates a payslip PDF from a dictionary of data.
    Returns an in-memory BytesIO buffer containing the PDF.
    """
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    elements = []

    # Define the custom colors from the image
    header_green = colors.HexColor("#e89994")  # Dark green for the header
    section_pink = colors.HexColor("#e89994")  # Light pink/peach for section headers

    # 1. Company Name & Logo Header
    header_data = [[data.get('orgName', 'Company Name'), 'Logo']]
    header_table = Table(header_data, colWidths=[4.5 * inch, 1.5 * inch])
    header_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), header_green),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.white),
        ('ALIGN', (0, 0), (0, 0), 'CENTER'),
        ('ALIGN', (1, 0), (1, 0), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 14),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
        ('TOPPADDING', (0, 0), (-1, -1), 12),
    ]))
    elements.append(header_table)

    # 2. Salary Slip Title Row
    slip_title_data = [['Salary Slip', 'Month', data.get('payrollMonth', '####')]]
    slip_title_table = Table(slip_title_data, colWidths=[4.5 * inch, 0.75 * inch, 0.75 * inch])
    slip_title_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), section_pink),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('ALIGN', (0, 0), (0, 0), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 12),
    ]))
    elements.append(slip_title_table)

    # 3. Employee Information Table
    emp_details = [
        ['Employee Name', data.get('Employee Name', ''), 'Date of Joining', data.get('Date of Joining', '')],
        ['Employee ID', data.get('Employee ID', ''), 'Total Working Days', data.get('working_days', 'N/A')],
        ['Designation', data.get('Designation', ''), 'Number of Working Days Attended', data.get('attended_days', 'N/A')],
        ['PAN', data.get('PAN', ''), 'Leaves', 'P              S'],
        ['Bank Account Number', data.get('Bank Account Number', ''), 'Leaves Taken', '0              0'],
        ['Bank Name', data.get('Bank Name', ''), 'Balance Leaves', '']
    ]
    emp_table = Table(emp_details, colWidths=[1.5 * inch, 1.5 * inch, 2 * inch, 1 * inch])
    emp_table.setStyle(TableStyle([
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('FONTNAME', (0, 0), (0, 5), 'Helvetica-Bold'), # Left column bold
        ('FONTNAME', (2, 0), (2, 5), 'Helvetica-Bold'),
    ]))
    elements.append(emp_table)
    elements.append(Spacer(1, 15))

    # 4. Income and Deductions Headers
    inc_ded_header = [['Income', 'Deductions']]
    inc_ded_h_table = Table(inc_ded_header, colWidths=[3 * inch, 3 * inch])
    inc_ded_h_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), section_pink),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
    ]))
    elements.append(inc_ded_h_table)

    # 5. Earnings and Deductions Content
    # Helper to format numbers
    def f(n):
        return f"{n:,.2f}" if isinstance(n, (int, float)) else ''

    total_income = data.get('Basic Salary', 0) + data.get('Dearness Allowance', 0) + data.get('HRA', 0) + data.get('Special Allowance', 0)
    total_deductions = data.get('PF Amount', 0) + data.get('ESI', 0) + data.get('Professional Tax', 0) + data.get('TDS', 0)

    content_data = [
        ['Particulars', 'Amount', 'Particulars', 'Amount'],
        ['Basic Salary', f(data.get('Basic Salary')), 'PF', f(data.get('PF Amount'))],
        ['Dearness Allowance', f(data.get('Dearness Allowance')), 'ESI', f(data.get('ESI'))],
        ['HRA', f(data.get('HRA')), 'Professional Tax', f(data.get('Professional Tax'))],
        ['Special Allowance', f(data.get('Special Allowance')), 'Food / Meals recovery', ''],
        ['Other Inclusions', '', 'Advance recovery', ''],
        ['', '', 'Loan instalment', ''],
        ['', '', 'TDS', f(data.get('TDS'))],
        ['', '', '', ''],
        ['Total', f(total_income), 'Total', f(total_deductions)]
    ]
    
    content_table = Table(content_data, colWidths=[2 * inch, 1 * inch, 2 * inch, 1 * inch])
    content_table.setStyle(TableStyle([
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (1, 1), (1, -1), 'RIGHT'),
        ('ALIGN', (3, 1), (3, -1), 'RIGHT'),
        ('FONTNAME', (0, 0), (3, 0), 'Helvetica-Bold'), # Table Header
        ('FONTNAME', (0, -1), (0, -1), 'Helvetica-Bold'), # Total Income label
        ('FONTNAME', (2, -1), (2, -1), 'Helvetica-Bold'), # Total Deduction label
    ]))
    elements.append(content_table)
    elements.append(Spacer(1, 15))

    # 6. Net Salary Row
    net_salary_data = [['Net Salary', f(data.get('Net Salary', '*****'))]]
    net_salary_table = Table(net_salary_data, colWidths=[4.9 * inch, 1.1 * inch])
    net_salary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (0, 0), section_pink),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('ALIGN', (0, 0), (0, 0), 'CENTER'),
        ('ALIGN', (1, 0), (1, 0), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
    ]))
    elements.append(net_salary_table)

    # Build the PDF
    doc.build(elements)
    
    buffer.seek(0)
    return buffer