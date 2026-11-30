"""
ReportLab PDF Generators for HSC Academic Management System
Moinuddin Adarsha Mohila College, Sylhet
"""
import io
from datetime import datetime
from xml.sax.saxutils import escape as _xml_escape

from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer,
    HRFlowable, PageBreak
)
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT

NAVY  = colors.HexColor('#0d2b45')
GOLD  = colors.HexColor('#a97c28')
RED   = colors.HexColor('#b91c1c')
GREEN = colors.HexColor('#166534')
DARK  = colors.HexColor('#333333')
SLATE = colors.HexColor('#f1f4f8')


def _esc(val):
    if val is None:
        return ''
    return _xml_escape(str(val))


def _ord_suf(n):
    try:
        n = int(n)
    except (TypeError, ValueError):
        return str(n)
    if 11 <= (n % 100) <= 13:
        return f"{n}th"
    return f"{n}{ {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th') }"


def _make_styles():
    styles = getSampleStyleSheet()
    return {
        'h1': ParagraphStyle('rl_h1', parent=styles['Normal'], fontSize=13,
                             textColor=NAVY, fontName='Helvetica-Bold',
                             alignment=TA_CENTER, spaceAfter=2),
        'h2': ParagraphStyle('rl_h2', parent=styles['Normal'], fontSize=10,
                             textColor=NAVY, fontName='Helvetica-Bold',
                             alignment=TA_CENTER, spaceAfter=2),
        'sub': ParagraphStyle('rl_sub', parent=styles['Normal'], fontSize=8,
                              textColor=colors.HexColor('#555555'), alignment=TA_CENTER),
        'lbl': ParagraphStyle('rl_lbl', parent=styles['Normal'], fontSize=8.5,
                              textColor=DARK, fontName='Helvetica-Bold'),
        'val': ParagraphStyle('rl_val', parent=styles['Normal'], fontSize=8.5,
                              textColor=DARK),
        'tbl_hdr': ParagraphStyle('rl_th', parent=styles['Normal'], fontSize=7.5,
                                  textColor=colors.white, fontName='Helvetica-Bold',
                                  alignment=TA_CENTER),
        'tbl_cell': ParagraphStyle('rl_tc', parent=styles['Normal'], fontSize=8,
                                   alignment=TA_CENTER),
        'tbl_lft': ParagraphStyle('rl_tl', parent=styles['Normal'], fontSize=8,
                                  alignment=TA_LEFT),
        'footer': ParagraphStyle('rl_ftr', parent=styles['Normal'], fontSize=7,
                                 textColor=colors.grey, alignment=TA_CENTER),
    }


def _append_result_story(story, st, item, ts):
    """Append one student's Academic Result Transcript flowables to `story`."""
    stu            = item['student']
    subject_rows   = item['subject_rows']
    exam_type      = item['exam_type']
    exam_year      = item.get('exam_year', '')
    total_mark     = item['total_mark']
    max_mark       = item['max_mark']
    gpa            = item['gpa']
    passed         = item['passed']
    merit_pos      = item.get('merit_position')
    merit_total    = item.get('merit_total')
    optional_label = item.get('optional_label', 'N/A')

    story.append(Paragraph('MOINUDDIN ADARSHA MOHILA COLLEGE', st['h1']))
    story.append(Paragraph('Shamimabad, Bagbari, Sylhet', st['sub']))
    story.append(Spacer(1, 2 * mm))
    story.append(HRFlowable(width='100%', thickness=2, color=NAVY))
    story.append(Spacer(1, 2 * mm))
    story.append(Paragraph('ACADEMIC RESULT TRANSCRIPT', st['h2']))
    story.append(HRFlowable(width='100%', thickness=1, color=GOLD))
    story.append(Spacer(1, 3 * mm))

    grp = stu.get('group', '') if isinstance(stu, dict) else (stu.group or '')
    grp_label = 'Business Studies' if grp == 'Business' else grp
    name   = stu.get('name', '') if isinstance(stu, dict) else (stu.name or '')
    father = (stu.get('father', '') if isinstance(stu, dict) else stu.father) or 'N/A'
    mother = (stu.get('mother', '') if isinstance(stu, dict) else stu.mother) or 'N/A'
    cls    = stu.get('cls', '') if isinstance(stu, dict) else (stu.cls or '')
    roll   = stu.get('roll', '') if isinstance(stu, dict) else (stu.roll or '')
    reg    = (stu.get('reg', '') if isinstance(stu, dict) else getattr(stu, 'reg', '')) or 'N/A'

    info_data = [
        [Paragraph('<b>Student Name</b>', st['lbl']), Paragraph(f': {_esc(name)}', st['val']),
         Paragraph('<b>Class</b>', st['lbl']),        Paragraph(f': {_esc(cls)}', st['val'])],
        [Paragraph("<b>Father's Name</b>", st['lbl']), Paragraph(f': {_esc(father)}', st['val']),
         Paragraph('<b>Roll Number</b>', st['lbl']),   Paragraph(f': {_esc(roll)}', st['val'])],
        [Paragraph("<b>Mother's Name</b>", st['lbl']), Paragraph(f': {_esc(mother)}', st['val']),
         Paragraph('<b>Registration</b>', st['lbl']),  Paragraph(f': {_esc(reg)}', st['val'])],
        [Paragraph('<b>Group</b>', st['lbl']),         Paragraph(f': {_esc(grp_label)}', st['val']),
         Paragraph('<b>Examination</b>', st['lbl']),   Paragraph(f': {_esc(exam_type)} {_esc(exam_year)}', st['val'])],
    ]
    info_tbl = Table(info_data, colWidths=[33*mm, 57*mm, 33*mm, 57*mm])
    info_tbl.setStyle(TableStyle([
        ('BACKGROUND',    (0, 0), (-1, -1), colors.HexColor('#f8faff')),
        ('BOX',           (0, 0), (-1, -1), 0.5, colors.HexColor('#cccccc')),
        ('GRID',          (0, 0), (-1, -1), 0.3, colors.HexColor('#dddddd')),
        ('VALIGN',        (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING',    (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING',   (0, 0), (-1, -1), 4),
    ]))
    story.append(info_tbl)
    story.append(Spacer(1, 3 * mm))

    eh_style = ParagraphStyle('rl_eh', parent=st['sub'], fontSize=9,
                              textColor=colors.white, fontName='Helvetica-Bold')
    exam_hdr_tbl = Table([[Paragraph(f'{_esc(exam_type)} Examination — {_esc(exam_year)}', eh_style)]],
                         colWidths=[180 * mm])
    exam_hdr_tbl.setStyle(TableStyle([
        ('BACKGROUND',    (0, 0), (-1, -1), DARK),
        ('TOPPADDING',    (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
    ]))
    story.append(exam_hdr_tbl)

    tbl_data = [[
        Paragraph('<b>Subject</b>', st['tbl_hdr']),
        Paragraph('<b>Full</b>', st['tbl_hdr']),
        Paragraph('<b>CQ</b>', st['tbl_hdr']),
        Paragraph('<b>MCQ</b>', st['tbl_hdr']),
        Paragraph('<b>Prac.</b>', st['tbl_hdr']),
        Paragraph('<b>Total</b>', st['tbl_hdr']),
        Paragraph('<b>Highest</b>', st['tbl_hdr']),
        Paragraph('<b>GPA</b>', st['tbl_hdr']),
        Paragraph('<b>LG</b>', st['tbl_hdr']),
    ]]
    marks_style = [
        ('BACKGROUND',    (0, 0), (-1, 0), DARK),
        ('TEXTCOLOR',     (0, 0), (-1, 0), colors.white),
        ('GRID',          (0, 0), (-1, -1), 0.3, colors.HexColor('#bbbbbb')),
        ('VALIGN',        (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING',    (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('LEFTPADDING',   (0, 0), (-1, -1), 3),
        ('RIGHTPADDING',  (0, 0), (-1, -1), 3),
    ]

    row_idx = 1
    group_shown = False
    COMPULSORY_CODES = {'101', '102', '107', '108', '275'}
    for row in subject_rows:
        is_group = row.get('code', '') not in COMPULSORY_CODES
        if is_group and not group_shown:
            gs_style = ParagraphStyle('rl_gs', parent=st['sub'], fontSize=7.5,
                                      textColor=DARK, fontName='Helvetica-Bold')
            tbl_data.append([Paragraph('<b>Group Subjects</b>', gs_style), '', '', '', '', '', '', '', ''])
            marks_style.append(('BACKGROUND', (0, row_idx), (-1, row_idx), colors.HexColor('#e8e8e8')))
            marks_style.append(('SPAN', (0, row_idx), (-1, row_idx)))
            row_idx += 1
            group_shown = True

        absent = row.get('absent', False)
        lg = row.get('lg', '')
        sub_failed = not absent and (lg == 'F' or row.get('sub_passed') is False)
        is_opt = row.get('is_optional', False)
        opt_badge = ' (Opt)' if is_opt else ''
        prac_cell = (str(row['prac']) if row.get('has_prac') and not absent
                     else ('A' if absent and row.get('has_prac') else '—'))

        nc_style = ParagraphStyle('rl_nc', parent=st['tbl_lft'], fontSize=8)
        name_cell = Paragraph(
            f"{_esc(row['name'])}{opt_badge} <font size='6' color='#888888'>[{_esc(row['code'])}]</font>",
            nc_style
        )
        tbl_data.append([
            name_cell,
            Paragraph('100', st['tbl_cell']),
            Paragraph('A' if absent else str(row.get('cq') if row.get('cq') != '' else '0'), st['tbl_cell']),
            Paragraph('A' if absent else str(row.get('mcq') if row.get('mcq') != '' else '0'), st['tbl_cell']),
            Paragraph(prac_cell, st['tbl_cell']),
            Paragraph('0' if absent else str(row.get('total') if row.get('total') != '' else '0'), st['tbl_cell']),
            Paragraph('—' if (absent or not row.get('highest')) else str(row['highest']), st['tbl_cell']),
            Paragraph('0.00' if absent else f"{row.get('gpa', 0):.2f}", st['tbl_cell']),
            Paragraph(_esc(lg), st['tbl_cell']),
        ])
        if sub_failed and not is_opt:
            marks_style.append(('BACKGROUND', (0, row_idx), (-1, row_idx), colors.HexColor('#fff3f3')))
            marks_style.append(('TEXTCOLOR',  (8, row_idx), (8, row_idx),  RED))
        elif row_idx % 2 == 0:
            marks_style.append(('BACKGROUND', (0, row_idx), (-1, row_idx), colors.HexColor('#f7f7f7')))
        row_idx += 1

    avg_str = f"{gpa:.2f}" if isinstance(gpa, (int, float)) else str(gpa)
    res_p_style = ParagraphStyle('rl_rp', parent=st['tbl_cell'], fontSize=8,
                                 textColor=colors.HexColor('#a7f3d0') if passed else colors.HexColor('#fecaca'),
                                 fontName='Helvetica-Bold')
    ftr_lft = ParagraphStyle('rl_fl', parent=st['tbl_lft'], fontSize=8, textColor=colors.white, fontName='Helvetica-Bold')
    ftr_cnt = ParagraphStyle('rl_fc', parent=st['tbl_cell'], fontSize=8, textColor=colors.white, fontName='Helvetica-Bold')
    tbl_data.append([
        Paragraph('Total GPA &amp; Result', ftr_lft),
        '', '', '', '',
        Paragraph(f'{total_mark}/{max_mark}', ftr_cnt),
        '',
        Paragraph(avg_str, ftr_cnt),
        Paragraph('PASS' if passed else 'FAIL', res_p_style),
    ])
    marks_style += [
        ('BACKGROUND',  (0, row_idx), (-1, row_idx), DARK),
        ('TEXTCOLOR',   (0, row_idx), (-1, row_idx), colors.white),
        ('SPAN',        (0, row_idx), (4, row_idx)),
        ('LEFTPADDING', (0, row_idx), (0, row_idx), 5),
    ]

    marks_tbl = Table(tbl_data, colWidths=[69*mm, 12*mm, 11*mm, 11*mm, 13*mm, 15*mm, 17*mm, 14*mm, 18*mm])
    marks_tbl.setStyle(TableStyle(marks_style))
    story.append(marks_tbl)
    story.append(Spacer(1, 4 * mm))

    merit_str = f"{_ord_suf(merit_pos)} out of {merit_total}" if merit_pos else 'N/A'
    sum_data = [
        ['Total Marks Obtained', f'{total_mark} out of {max_mark}'],
        ['Grade Point Average (GPA)', avg_str],
        ['Overall Result Status', 'PASSED' if passed else 'FAILED'],
        ['Optional Subject', optional_label or 'N/A'],
        ['Group Merit Position', merit_str],
    ]
    sum_tbl = Table(sum_data, colWidths=[85*mm, 95*mm])
    sum_style = [
        ('BOX',           (0, 0), (-1, -1), 0.5, colors.HexColor('#bbbbbb')),
        ('GRID',          (0, 0), (-1, -1), 0.3, colors.HexColor('#dddddd')),
        ('BACKGROUND',    (0, 0), (-1, -1), colors.HexColor('#f8f8f8')),
        ('FONTNAME',      (0, 0), (0, -1),  'Helvetica-Bold'),
        ('FONTSIZE',      (0, 0), (-1, -1), 8.5),
        ('TOPPADDING',    (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING',   (0, 0), (-1, -1), 5),
        ('TEXTCOLOR',     (1, 2), (1, 2),   GREEN if passed else RED),
        ('FONTNAME',      (1, 2), (1, 2),   'Helvetica-Bold'),
    ]
    sum_tbl.setStyle(TableStyle(sum_style))
    story.append(sum_tbl)
    story.append(Spacer(1, 8 * mm))

    sign_tbl = Table([['Class Teacher', 'Guardian', 'Principal']], colWidths=[60*mm, 60*mm, 60*mm])
    sign_tbl.setStyle(TableStyle([
        ('LINEABOVE',  (0, 0), (-1, 0), 0.5, DARK),
        ('ALIGN',      (0, 0), (-1, -1), 'CENTER'),
        ('FONTSIZE',   (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
    ]))
    story.append(sign_tbl)
    story.append(Spacer(1, 3 * mm))
    story.append(HRFlowable(width='100%', thickness=0.5, color=colors.HexColor('#cccccc')))
    story.append(Spacer(1, 2 * mm))
    story.append(Paragraph(
        'Result Generated by AMS Portal — Moinuddin Adarsha Mohila College, Shamimabad, Bagbari, Sylhet.',
        st['footer']
    ))
    story.append(Paragraph(f'Date &amp; Time of Printing: {ts}', st['footer']))


def build_batch_results_pdf(items):
    """Build a multi-page ReportLab PDF for a list of result-summary dicts."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=15*mm, rightMargin=15*mm,
                            topMargin=12*mm, bottomMargin=10*mm)
    st = _make_styles()
    ts = datetime.now().strftime('%d %b %Y, %I:%M:%S %p')
    story = []
    for idx, item in enumerate(items):
        if idx > 0:
            story.append(PageBreak())
        _append_result_story(story, st, item, ts)
    doc.build(story)
    buf.seek(0)
    return buf.read()


def build_batch_admit_cards_pdf(students, exam, session):
    """Build a multi-page ReportLab PDF of Admit Cards (1 per page)."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=15*mm, rightMargin=15*mm,
                            topMargin=14*mm, bottomMargin=12*mm)
    st = _make_styles()
    ts = datetime.now().strftime('%d %b %Y, %I:%M:%S %p')
    story = []

    for idx, student in enumerate(students):
        if idx > 0:
            story.append(PageBreak())
        story.append(Paragraph('MOINUDDIN ADARSHA MOHILA COLLEGE', st['h1']))
        story.append(Paragraph('Shamimabad, Bagbari, Sylhet', st['sub']))
        story.append(Spacer(1, 2 * mm))
        story.append(HRFlowable(width='100%', thickness=2, color=NAVY))
        story.append(Spacer(1, 2 * mm))
        story.append(Paragraph('ADMIT CARD', st['h2']))
        story.append(Paragraph(f'{_esc(exam)}  |  Session: {_esc(session)}', st['sub']))
        story.append(HRFlowable(width='100%', thickness=1, color=GOLD))
        story.append(Spacer(1, 5 * mm))

        grp = getattr(student, 'group', '') or ''
        grp_label = 'Business Studies' if grp == 'Business' else grp
        info = [
            ['Student Name', student.name or ''],
            ["Father's Name", student.father or 'N/A'],
            ["Mother's Name", student.mother or 'N/A'],
            ['Roll Number',   student.roll or ''],
            ['Registration',  getattr(student, 'reg', '') or 'N/A'],
            ['Class',         student.cls or ''],
            ['Group',         grp_label],
            ['Examination',   f'{exam}  |  Session: {session}'],
        ]
        tbl_data = [[Paragraph(f'<b>{_esc(r[0])}</b>', st['lbl']), Paragraph(_esc(r[1]), st['val'])] for r in info]
        info_tbl = Table(tbl_data, colWidths=[55*mm, 125*mm])
        info_tbl.setStyle(TableStyle([
            ('BACKGROUND',    (0, 0), (-1, -1), colors.HexColor('#f8faff')),
            ('BOX',           (0, 0), (-1, -1), 0.5, colors.HexColor('#aaaaaa')),
            ('GRID',          (0, 0), (-1, -1), 0.3, colors.HexColor('#cccccc')),
            ('TOPPADDING',    (0, 0), (-1, -1), 5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ('LEFTPADDING',   (0, 0), (-1, -1), 6),
        ]))
        story.append(info_tbl)
        story.append(Spacer(1, 14 * mm))

        sign_tbl = Table([['Class Teacher / Invigilator', 'Principal']], colWidths=[90*mm, 90*mm])
        sign_tbl.setStyle(TableStyle([
            ('LINEABOVE',  (0, 0), (-1, 0), 0.5, DARK),
            ('ALIGN',      (0, 0), (-1, -1), 'CENTER'),
            ('FONTSIZE',   (0, 0), (-1, -1), 8.5),
            ('TOPPADDING', (0, 0), (-1, -1), 3),
        ]))
        story.append(sign_tbl)
        story.append(Spacer(1, 5 * mm))
        story.append(HRFlowable(width='100%', thickness=0.5, color=colors.HexColor('#cccccc')))
        story.append(Spacer(1, 2 * mm))
        story.append(Paragraph(f'Generated: {ts} — Moinuddin Adarsha Mohila College AMS', st['footer']))

    doc.build(story)
    buf.seek(0)
    return buf.read()


def build_application_copy_pdf(app_obj):
    """Build a ReportLab PDF for an Admission Application Copy."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=15*mm, rightMargin=15*mm,
                            topMargin=12*mm, bottomMargin=12*mm)
    st = _make_styles()
    ts = datetime.now().strftime('%d %b %Y, %I:%M:%S %p')

    d = app_obj.to_dict() if hasattr(app_obj, 'to_dict') else dict(app_obj)
    story = [
        Paragraph('MOINUDDIN ADARSHA MOHILA COLLEGE', st['h1']),
        Paragraph('Shamimabad, Bagbari, Sylhet', st['sub']),
        Spacer(1, 2 * mm),
        HRFlowable(width='100%', thickness=2, color=NAVY),
        Spacer(1, 2 * mm),
        Paragraph('ADMISSION APPLICATION COPY', st['h2']),
        HRFlowable(width='100%', thickness=1, color=GOLD),
        Spacer(1, 4 * mm),
    ]

    fields = [
        ('Application No', d.get('applicationNo') or d.get('application_no') or ''),
        ('Applicant Name', d.get('name') or ''),
        ("Father's Name",  d.get('fatherName') or d.get('father_name') or ''),
        ("Mother's Name",  d.get('motherName') or d.get('mother_name') or ''),
        ('Date of Birth',  d.get('dob') or ''),
        ('Phone',          d.get('phone') or ''),
        ('Religion',       d.get('religion') or ''),
        ('Applied Class',  d.get('cls') or 'Class-XI'),
        ('Applied Group',  d.get('group') or ''),
        ('Session',        d.get('session') or ''),
        ('SSC Board',      d.get('sscBoard') or d.get('ssc_board') or ''),
        ('SSC Roll',       d.get('sscRoll') or d.get('ssc_roll') or ''),
        ('SSC GPA',        d.get('sscGpa') or d.get('ssc_gpa') or ''),
        ('Status',         d.get('status') or 'Pending'),
    ]
    tbl_data = [[Paragraph(f'<b>{_esc(k)}</b>', st['lbl']), Paragraph(_esc(v), st['val'])] for k, v in fields]
    tbl = Table(tbl_data, colWidths=[55*mm, 125*mm])
    tbl.setStyle(TableStyle([
        ('BACKGROUND',    (0, 0), (-1, -1), colors.HexColor('#f8faff')),
        ('BOX',           (0, 0), (-1, -1), 0.5, colors.HexColor('#aaaaaa')),
        ('GRID',          (0, 0), (-1, -1), 0.3, colors.HexColor('#dddddd')),
        ('TOPPADDING',    (0, 0), (-1, -1), 4),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
        ('LEFTPADDING',   (0, 0), (-1, -1), 6),
    ]))
    story.append(tbl)
    story.append(Spacer(1, 14 * mm))
    sign_tbl = Table([['Applicant Signature', 'Admission Officer', 'Principal']], colWidths=[60*mm, 60*mm, 60*mm])
    sign_tbl.setStyle(TableStyle([
        ('LINEABOVE',  (0, 0), (-1, 0), 0.5, DARK),
        ('ALIGN',      (0, 0), (-1, -1), 'CENTER'),
        ('FONTSIZE',   (0, 0), (-1, -1), 8),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
    ]))
    story.append(sign_tbl)
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph(f'Printed: {ts} — Moinuddin Adarsha Mohila College', st['footer']))

    doc.build(story)
    buf.seek(0)
    return buf.read()


def build_generic_printable_pdf(payload):
    """
    Build a clean ReportLab PDF from structured printable-area data sent by any page.
    payload = {
        'title': str,
        'subtitle': str,
        'orientation': 'portrait' | 'landscape',
        'tables': [
            {
                'heading': str (optional),
                'headers': [str, ...],
                'rows': [[str, ...], ...],
            }, ...
        ],
        'notes': [str, ...] (optional),
        'signatures': [str, ...] (optional),
    }
    """
    orient = (payload.get('orientation') or 'portrait').lower()
    page_size = landscape(A4) if orient == 'landscape' else A4
    page_w, _ = page_size
    margin = 12 * mm
    usable_w = page_w - 2 * margin

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=page_size,
                            leftMargin=margin, rightMargin=margin,
                            topMargin=12*mm, bottomMargin=12*mm)
    st = _make_styles()
    ts = datetime.now().strftime('%d %b %Y, %I:%M:%S %p')

    title    = payload.get('title') or 'Academic Report'
    subtitle = payload.get('subtitle') or ''

    story = [
        Paragraph('MOINUDDIN ADARSHA MOHILA COLLEGE', st['h1']),
        Paragraph('Shamimabad, Bagbari, Sylhet', st['sub']),
        Spacer(1, 1.5 * mm),
        HRFlowable(width='100%', thickness=2, color=NAVY),
        Spacer(1, 2 * mm),
        Paragraph(_esc(title), st['h2']),
    ]
    if subtitle:
        story.append(Paragraph(_esc(subtitle), st['sub']))
    story.append(HRFlowable(width='100%', thickness=1, color=GOLD))
    story.append(Spacer(1, 3 * mm))

    cell_style = ParagraphStyle('rl_gc', parent=st['tbl_cell'], fontSize=7.2, leading=9)
    hdr_style  = ParagraphStyle('rl_gh', parent=st['tbl_hdr'],  fontSize=7.2, leading=9)

    for tbl_spec in (payload.get('tables') or []):
        heading = tbl_spec.get('heading')
        if heading:
            story.append(Paragraph(_esc(heading), st['lbl']))
            story.append(Spacer(1, 1.5 * mm))

        headers = tbl_spec.get('headers') or []
        rows    = tbl_spec.get('rows') or []
        ncols   = len(headers) if headers else (len(rows[0]) if rows else 0)
        if ncols == 0:
            continue

        tbl_data = []
        if headers:
            tbl_data.append([Paragraph(f'<b>{_esc(h)}</b>', hdr_style) for h in headers])
        for r in rows:
            padded = list(r) + [''] * max(0, ncols - len(r))
            tbl_data.append([Paragraph(_esc(c), cell_style) for c in padded[:ncols]])

        col_w = [usable_w / ncols] * ncols
        t = Table(tbl_data, colWidths=col_w, repeatRows=1 if headers else 0)
        t_style = [
            ('GRID',          (0, 0), (-1, -1), 0.3, colors.HexColor('#bbbbbb')),
            ('VALIGN',        (0, 0), (-1, -1), 'MIDDLE'),
            ('TOPPADDING',    (0, 0), (-1, -1), 2.5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 2.5),
            ('LEFTPADDING',   (0, 0), (-1, -1), 3),
            ('RIGHTPADDING',  (0, 0), (-1, -1), 3),
        ]
        if headers:
            t_style += [
                ('BACKGROUND', (0, 0), (-1, 0), NAVY),
                ('TEXTCOLOR',  (0, 0), (-1, 0), colors.white),
            ]
        for idx in range(1 if headers else 0, len(tbl_data)):
            if idx % 2 == 0:
                t_style.append(('BACKGROUND', (0, idx), (-1, idx), colors.HexColor('#f8fafc')))
        t.setStyle(TableStyle(t_style))
        story.append(t)
        story.append(Spacer(1, 4 * mm))

    for note in (payload.get('notes') or []):
        story.append(Paragraph(_esc(note), st['val']))
        story.append(Spacer(1, 1.5 * mm))

    sigs = payload.get('signatures') or []
    if sigs:
        story.append(Spacer(1, 8 * mm))
        sw = usable_w / len(sigs)
        sign_tbl = Table([[_esc(s) for s in sigs]], colWidths=[sw] * len(sigs))
        sign_tbl.setStyle(TableStyle([
            ('LINEABOVE',  (0, 0), (-1, 0), 0.5, DARK),
            ('ALIGN',      (0, 0), (-1, -1), 'CENTER'),
            ('FONTSIZE',   (0, 0), (-1, -1), 8),
            ('TOPPADDING', (0, 0), (-1, -1), 3),
        ]))
        story.append(sign_tbl)

    story.append(Spacer(1, 4 * mm))
    story.append(HRFlowable(width='100%', thickness=0.5, color=colors.HexColor('#cccccc')))
    story.append(Spacer(1, 1.5 * mm))
    story.append(Paragraph(f'Generated: {ts} — Moinuddin Adarsha Mohila College AMS', st['footer']))

    doc.build(story)
    buf.seek(0)
    return buf.read()
