from flask import Flask, render_template, request, send_file
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_JUSTIFY
import io

app = Flask(__name__)

LABELS = {
    'en': {
        'profile': 'Profile',
        'experience': 'Professional Experience',
        'education': 'Education',
        'skills': 'Skills',
        'projects': 'Projects',
        'certifications': 'Certifications',
        'languages': 'Languages',
    },
    'fr': {
        'profile': 'Profil',
        'experience': 'Expérience Professionnelle',
        'education': 'Formation',
        'skills': 'Compétences',
        'projects': 'Projets',
        'certifications': 'Certifications',
        'languages': 'Langues',
    }
}


# ── DOCX HELPERS ─────────────────────────────────────────────────────

def add_section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text.upper())
    run.bold = True
    run.font.size = Pt(11)
    run.font.name = 'Calibri'
    run.font.color.rgb = RGBColor(0, 0, 0)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_skill_line(doc, bold_part, rest):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(1)
    r1 = p.add_run(f"{bold_part}: ")
    r1.bold = True
    r1.font.size = Pt(10)
    r1.font.name = 'Calibri'
    r2 = p.add_run(rest)
    r2.font.size = Pt(10)
    r2.font.name = 'Calibri'


def build_cv_docx(data):
    doc = Document()
    lang = data.get('lang', 'en')
    labels = LABELS.get(lang, LABELS['en'])

    section = doc.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10)

    try:
        bullet_style = doc.styles['List Bullet']
        bullet_style.font.name = 'Calibri'
        bullet_style.font.size = Pt(10)
        bullet_style.paragraph_format.space_before = Pt(0)
        bullet_style.paragraph_format.space_after = Pt(1)
        bullet_style.paragraph_format.left_indent = Inches(0.25)
    except Exception:
        pass

    # NAME
    name_para = doc.add_paragraph()
    name_para.paragraph_format.space_before = Pt(0)
    name_para.paragraph_format.space_after = Pt(2)
    nr = name_para.add_run(data.get('name', ''))
    nr.bold = True
    nr.font.size = Pt(20)
    nr.font.name = 'Calibri'

    # CONTACT
    contact_para = doc.add_paragraph()
    contact_para.paragraph_format.space_before = Pt(0)
    contact_para.paragraph_format.space_after = Pt(4)
    contact_text = "  |  ".join(filter(None, [
        data.get('email'), data.get('phone'), data.get('location'),
        data.get('portfolio'), data.get('github'), data.get('linkedin')
    ]))
    cr = contact_para.add_run(contact_text)
    cr.font.size = Pt(9)
    cr.font.name = 'Calibri'
    cr.font.color.rgb = RGBColor(60, 60, 60)

    # PROFILE
    if data.get('profile'):
        add_section_heading(doc, labels['profile'])
        p = doc.add_paragraph(data['profile'])
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.runs[0].font.size = Pt(10)
        p.runs[0].font.name = 'Calibri'

    # EXPERIENCE
    if data.get('experiences'):
        add_section_heading(doc, labels['experience'])
        for idx, exp in enumerate(data['experiences']):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4) if idx > 0 else Pt(2)
            p.paragraph_format.space_after = Pt(1)
            r1 = p.add_run(exp.get('title', ''))
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.name = 'Calibri'
            if exp.get('company'):
                r2 = p.add_run(f", {exp['company']}")
                r2.font.size = Pt(10.5)
                r2.font.name = 'Calibri'
            date_loc = "  |  ".join(filter(None, [exp.get('dates'), exp.get('location')]))
            if date_loc:
                tr = p.add_run(f"    {date_loc}")
                tr.font.size = Pt(9)
                tr.font.name = 'Calibri'
                tr.font.color.rgb = RGBColor(80, 80, 80)
            for bullet in exp.get('bullets', []):
                if bullet.strip():
                    bp = doc.add_paragraph(style='List Bullet')
                    bp.paragraph_format.space_before = Pt(0)
                    bp.paragraph_format.space_after = Pt(1)
                    bp.paragraph_format.left_indent = Inches(0.25)
                    br = bp.add_run(bullet.strip())
                    br.font.size = Pt(10)
                    br.font.name = 'Calibri'
            if idx < len(data['experiences']) - 1:
                sp = doc.add_paragraph('')
                sp.paragraph_format.space_before = Pt(0)
                sp.paragraph_format.space_after = Pt(0)

    # EDUCATION
    if data.get('education'):
        add_section_heading(doc, labels['education'])
        for idx, edu in enumerate(data['education']):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3) if idx > 0 else Pt(2)
            p.paragraph_format.space_after = Pt(0)
            r1 = p.add_run(edu.get('degree', ''))
            r1.bold = True
            r1.font.size = Pt(10.5)
            r1.font.name = 'Calibri'
            if edu.get('school'):
                sp = doc.add_paragraph(edu['school'])
                sp.paragraph_format.space_before = Pt(0)
                sp.paragraph_format.space_after = Pt(0)
                sp.runs[0].font.size = Pt(10)
                sp.runs[0].font.name = 'Calibri'
            date_loc = "  |  ".join(filter(None, [edu.get('dates'), edu.get('location')]))
            if date_loc:
                p2 = doc.add_paragraph(date_loc)
                p2.paragraph_format.space_before = Pt(0)
                p2.paragraph_format.space_after = Pt(2)
                p2.runs[0].font.size = Pt(9)
                p2.runs[0].font.name = 'Calibri'
                p2.runs[0].font.color.rgb = RGBColor(80, 80, 80)

    # SKILLS
    if data.get('skills'):
        add_section_heading(doc, labels['skills'])
        for sg in data['skills']:
            if sg.get('category') and sg.get('items'):
                add_skill_line(doc, sg['category'], sg['items'])

    # PROJECTS
    if data.get('projects'):
        add_section_heading(doc, labels['projects'])
        for idx, proj in enumerate(data['projects']):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3) if idx > 0 else Pt(2)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(proj.get('name', ''))
            r.bold = True
            r.font.size = Pt(10.5)
            r.font.name = 'Calibri'
            if proj.get('description'):
                dp = doc.add_paragraph(proj['description'])
                dp.paragraph_format.space_before = Pt(1)
                dp.paragraph_format.space_after = Pt(2)
                dp.runs[0].font.size = Pt(10)
                dp.runs[0].font.name = 'Calibri'

    # CERTIFICATIONS — same format as skills, no bullets
    if data.get('certifications'):
        add_section_heading(doc, labels['certifications'])
        for cert in data['certifications']:
            if cert.strip():
                # Try to split "Name: Source" for bold formatting
                if ':' in cert:
                    parts = cert.split(':', 1)
                    add_skill_line(doc, parts[0].strip(), parts[1].strip())
                else:
                    p = doc.add_paragraph()
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(1)
                    r = p.add_run(cert.strip())
                    r.bold = True
                    r.font.size = Pt(10)
                    r.font.name = 'Calibri'

    # LANGUAGES
    if data.get('languages'):
        add_section_heading(doc, labels['languages'])
        p = doc.add_paragraph(data['languages'])
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.runs[0].font.size = Pt(10)
        p.runs[0].font.name = 'Calibri'

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ── MOTIVATION LETTER DOCX ────────────────────────────────────────────

def build_letter_docx(data):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)

    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(10.5)

    # NAME
    name_p = doc.add_paragraph()
    name_p.paragraph_format.space_before = Pt(0)
    name_p.paragraph_format.space_after = Pt(0)
    nr = name_p.add_run(data.get('name', '').upper())
    nr.bold = True
    nr.font.size = Pt(22)
    nr.font.name = 'Calibri'
    nr.font.color.rgb = RGBColor(0, 84, 166)

    # Blue horizontal line
    hr_p = doc.add_paragraph()
    hr_p.paragraph_format.space_before = Pt(2)
    hr_p.paragraph_format.space_after = Pt(2)
    pPr = hr_p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '8')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '0054A6')
    pBdr.append(bottom)
    pPr.append(pBdr)

    # Date
    date_p = doc.add_paragraph()
    date_p.paragraph_format.space_before = Pt(0)
    date_p.paragraph_format.space_after = Pt(6)
    dr = date_p.add_run(data.get('letter_date', ''))
    dr.font.size = Pt(9)
    dr.font.name = 'Calibri'
    dr.font.color.rgb = RGBColor(100, 100, 100)

    # Contact lines — tight spacing
    for line in filter(None, [data.get('phone'), data.get('location'),
                               data.get('email'), data.get('linkedin')]):
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(0)
        cr = cp.add_run(line)
        cr.bold = True
        cr.font.size = Pt(9)
        cr.font.name = 'Calibri'

    # Greeting
    greet_p = doc.add_paragraph()
    greet_p.paragraph_format.space_before = Pt(10)
    greet_p.paragraph_format.space_after = Pt(8)
    gr = greet_p.add_run(data.get('letter_greeting', 'Dear Hiring Manager,'))
    gr.bold = True
    gr.font.size = Pt(11)
    gr.font.name = 'Calibri'

    # Body — split on double newline, fallback to single newline
    body = data.get('letter_body', '')
    paragraphs = [p.strip() for p in body.split('\n\n') if p.strip()]
    if len(paragraphs) <= 1 and '\n' in body:
        paragraphs = [p.strip() for p in body.split('\n') if p.strip()]
    for para_text in paragraphs:
        p = doc.add_paragraph(para_text)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)   # tight spacing between paras
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.runs[0].font.size = Pt(10.5)
        p.runs[0].font.name = 'Calibri'

    # Closing
    close_p = doc.add_paragraph()
    close_p.paragraph_format.space_before = Pt(4)
    close_p.paragraph_format.space_after = Pt(0)
    close_r = close_p.add_run(data.get('letter_closing', 'Sincerely,'))
    close_r.font.size = Pt(10.5)
    close_r.font.name = 'Calibri'

    # Signature
    sig_p = doc.add_paragraph()
    sig_p.paragraph_format.space_before = Pt(20)
    sig_p.paragraph_format.space_after = Pt(0)
    sr = sig_p.add_run(data.get('name', ''))
    sr.bold = True
    sr.font.size = Pt(11)
    sr.font.name = 'Calibri'
    sr.font.color.rgb = RGBColor(0, 84, 166)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ── PDF GENERATION (CV) ───────────────────────────────────────────────

def build_cv_pdf(data):
    buf = io.BytesIO()
    lang = data.get('lang', 'en')
    labels = LABELS.get(lang, LABELS['en'])

    doc = SimpleDocTemplate(buf, pagesize=A4,
                            topMargin=1.5*cm, bottomMargin=1.5*cm,
                            leftMargin=1.9*cm, rightMargin=1.9*cm)
    styles = getSampleStyleSheet()
    story = []

    name_style    = ParagraphStyle('Name',    fontName='Helvetica-Bold', fontSize=18,
                                   spaceAfter=3, textColor=colors.black, leading=22)
    contact_style = ParagraphStyle('Contact', fontName='Helvetica', fontSize=8,
                                   spaceAfter=6, textColor=colors.Color(0.23,0.23,0.23), leading=11)
    heading_style = ParagraphStyle('Heading', fontName='Helvetica-Bold', fontSize=10,
                                   spaceBefore=8, spaceAfter=2, textColor=colors.black)
    body_style    = ParagraphStyle('Body',    fontName='Helvetica', fontSize=9.5,
                                   spaceAfter=3, leading=13)
    sub_style     = ParagraphStyle('Sub',     fontName='Helvetica', fontSize=8.5,
                                   textColor=colors.Color(0.31,0.31,0.31), spaceAfter=3)
    bullet_style  = ParagraphStyle('Bullet',  fontName='Helvetica', fontSize=9.5,
                                   spaceAfter=1, leading=13, leftIndent=12)

    def escape_pdf(text):
        """Escape special XML chars and strip mailto: auto-linking."""
        text = str(text)
        text = text.replace('&', '&amp;')
        text = text.replace('<', '&lt;')
        text = text.replace('>', '&gt;')
        return text

    def section_heading(text):
        story.append(Paragraph(escape_pdf(text.upper()), heading_style))
        story.append(HRFlowable(width="100%", thickness=0.5, color=colors.black, spaceAfter=3))

    # NAME — plain text, no hyperlink risk
    story.append(Paragraph(escape_pdf(data.get('name', '')), name_style))

    # CONTACT — escape each field so emails don't become mailto: links
    contact_parts = [escape_pdf(x) for x in filter(None, [
        data.get('email'), data.get('phone'), data.get('location'),
        data.get('portfolio'), data.get('github'), data.get('linkedin')
    ])]
    contact_text = "  |  ".join(contact_parts)
    story.append(Paragraph(contact_text, contact_style))

    # PROFILE
    if data.get('profile'):
        section_heading(labels['profile'])
        story.append(Paragraph(escape_pdf(data['profile']), body_style))

    # EXPERIENCE
    if data.get('experiences'):
        section_heading(labels['experience'])
        for exp in data['experiences']:
            title_line = f"<b>{escape_pdf(exp.get('title',''))}</b>"
            if exp.get('company'):
                title_line += f", {escape_pdf(exp['company'])}"
            date_loc = "  |  ".join(filter(None, [exp.get('dates'), exp.get('location')]))
            if date_loc:
                title_line += f"<font size='8' color='grey'>    {escape_pdf(date_loc)}</font>"
            story.append(Paragraph(title_line, body_style))
            for bullet in exp.get('bullets', []):
                if bullet.strip():
                    story.append(Paragraph(f"• {escape_pdf(bullet.strip())}", bullet_style))
            story.append(Spacer(1, 3))

    # EDUCATION
    if data.get('education'):
        section_heading(labels['education'])
        for edu in data['education']:
            story.append(Paragraph(f"<b>{escape_pdf(edu.get('degree',''))}</b>", body_style))
            if edu.get('school'):
                story.append(Paragraph(escape_pdf(edu['school']), body_style))
            date_loc = "  |  ".join(filter(None, [edu.get('dates'), edu.get('location')]))
            if date_loc:
                story.append(Paragraph(escape_pdf(date_loc), sub_style))

    # SKILLS
    if data.get('skills'):
        section_heading(labels['skills'])
        for sg in data['skills']:
            if sg.get('category') and sg.get('items'):
                story.append(Paragraph(
                    f"<b>{escape_pdf(sg['category'])}:</b> {escape_pdf(sg['items'])}",
                    body_style))

    # PROJECTS
    if data.get('projects'):
        section_heading(labels['projects'])
        for proj in data['projects']:
            story.append(Paragraph(f"<b>{escape_pdf(proj.get('name',''))}</b>", body_style))
            if proj.get('description'):
                story.append(Paragraph(escape_pdf(proj['description']), body_style))
            story.append(Spacer(1, 2))

    # CERTIFICATIONS
    if data.get('certifications'):
        section_heading(labels['certifications'])
        for cert in data['certifications']:
            if cert.strip():
                if ':' in cert:
                    parts = cert.split(':', 1)
                    story.append(Paragraph(
                        f"<b>{escape_pdf(parts[0].strip())}:</b> {escape_pdf(parts[1].strip())}",
                        body_style))
                else:
                    story.append(Paragraph(f"<b>{escape_pdf(cert.strip())}</b>", body_style))

    # LANGUAGES
    if data.get('languages'):
        section_heading(labels['languages'])
        story.append(Paragraph(escape_pdf(data['languages']), body_style))

    doc.build(story)
    buf.seek(0)
    return buf

# ── PDF GENERATION (LETTER) ───────────────────────────────────────────

def build_letter_pdf(data):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            topMargin=2*cm, bottomMargin=2*cm,
                            leftMargin=2.5*cm, rightMargin=2.5*cm)
    story = []

    blue = colors.Color(0, 0.33, 0.65)

    def esc(text):
        return str(text).replace('&','&amp;').replace('<','&lt;').replace('>','&gt;')

    name_style = ParagraphStyle('LName', fontName='Helvetica-Bold', fontSize=20,
                                textColor=blue, spaceAfter=0, leading=24)
    date_style = ParagraphStyle('LDate', fontName='Helvetica', fontSize=9,
                                textColor=colors.grey, spaceBefore=4, spaceAfter=8)
    contact_style = ParagraphStyle('LContact', fontName='Helvetica-Bold', fontSize=9,
                                   textColor=colors.black, spaceAfter=2, leading=13)
    greeting_style = ParagraphStyle('LGreet', fontName='Helvetica-Bold', fontSize=11,
                                    spaceBefore=14, spaceAfter=10)
    body_style = ParagraphStyle('LBody', fontName='Helvetica', fontSize=10.5,
                                spaceAfter=10, leading=16, alignment=TA_JUSTIFY)
    closing_style = ParagraphStyle('LClose', fontName='Helvetica', fontSize=10.5,
                                   spaceBefore=8, spaceAfter=0)
    sig_style = ParagraphStyle('LSig', fontName='Helvetica-Bold', fontSize=11,
                               textColor=blue, spaceBefore=28, spaceAfter=0)

    # Name
    story.append(Paragraph(esc(data.get('name', '').upper()), name_style))
    story.append(HRFlowable(width="100%", thickness=1.5, color=blue, spaceAfter=4))

    # Date
    story.append(Paragraph(esc(data.get('letter_date', '')), date_style))

    # Contact block — each on its own line
    for line in filter(None, [data.get('phone'), data.get('location'),
                               data.get('email'), data.get('linkedin')]):
        story.append(Paragraph(esc(line), contact_style))

    # Greeting
    story.append(Paragraph(esc(data.get('letter_greeting', 'Dear Hiring Manager,')), greeting_style))

    # Body — split on double newline into separate paragraphs
    body = data.get('letter_body', '')
    paragraphs = [p.strip() for p in body.split('\n\n') if p.strip()]
    # If no double newlines found, try single newlines as fallback
    if len(paragraphs) <= 1 and '\n' in body:
        paragraphs = [p.strip() for p in body.split('\n') if p.strip()]
    for para_text in paragraphs:
        story.append(Paragraph(esc(para_text), body_style))

    # Closing
    story.append(Paragraph(esc(data.get('letter_closing', 'Sincerely,')), closing_style))

    # Signature
    story.append(Paragraph(esc(data.get('name', '')), sig_style))

    doc.build(story)
    buf.seek(0)
    return buf
# ── ROUTES ────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('cv.html')

@app.route('/letter')
def letter():
    return render_template('letter.html')

@app.route('/generate_cv_docx', methods=['POST'])
def generate_cv_docx():
    data = extract_cv_data(request.form)
    buf = build_cv_docx(data)
    name = data['name'].replace(' ', '_') or 'CV'
    lang_suffix = 'FR' if data['lang'] == 'fr' else 'EN'
    return send_file(buf, as_attachment=True, download_name=f"{name}_CV_{lang_suffix}.docx",
                     mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

@app.route('/generate_cv_pdf', methods=['POST'])
def generate_cv_pdf():
    data = extract_cv_data(request.form)
    buf = build_cv_pdf(data)
    name = data['name'].replace(' ', '_') or 'CV'
    lang_suffix = 'FR' if data['lang'] == 'fr' else 'EN'
    return send_file(buf, as_attachment=True, download_name=f"{name}_CV_{lang_suffix}.pdf",
                     mimetype='application/pdf')

@app.route('/generate_letter_docx', methods=['POST'])
def generate_letter_docx():
    data = extract_letter_data(request.form)
    buf = build_letter_docx(data)
    name = data['name'].replace(' ', '_') or 'Letter'
    return send_file(buf, as_attachment=True, download_name=f"{name}_CoverLetter.docx",
                     mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

@app.route('/generate_letter_pdf', methods=['POST'])
def generate_letter_pdf():
    data = extract_letter_data(request.form)
    buf = build_letter_pdf(data)
    name = data['name'].replace(' ', '_') or 'Letter'
    return send_file(buf, as_attachment=True, download_name=f"{name}_CoverLetter.pdf",
                     mimetype='application/pdf')


def extract_cv_data(form):
    experiences = []
    for i in range(int(form.get('exp_count', 0))):
        bullets = [b for b in form.get(f'exp_bullets_{i}', '').split('\n') if b.strip()]
        experiences.append({
            'title': form.get(f'exp_title_{i}', ''),
            'company': form.get(f'exp_company_{i}', ''),
            'dates': form.get(f'exp_dates_{i}', ''),
            'location': form.get(f'exp_location_{i}', ''),
            'bullets': bullets
        })
    education = []
    for i in range(int(form.get('edu_count', 0))):
        education.append({
            'degree': form.get(f'edu_degree_{i}', ''),
            'school': form.get(f'edu_school_{i}', ''),
            'dates': form.get(f'edu_dates_{i}', ''),
            'location': form.get(f'edu_location_{i}', '')
        })
    skills = []
    for i in range(int(form.get('skill_count', 0))):
        skills.append({'category': form.get(f'skill_cat_{i}', ''), 'items': form.get(f'skill_items_{i}', '')})
    projects = []
    for i in range(int(form.get('proj_count', 0))):
        projects.append({'name': form.get(f'proj_name_{i}', ''), 'description': form.get(f'proj_desc_{i}', '')})

    return {
        'name': form.get('name', ''), 'email': form.get('email', ''),
        'phone': form.get('phone', ''), 'location': form.get('location', ''),
        'portfolio': form.get('portfolio', ''), 'github': form.get('github', ''),
        'linkedin': form.get('linkedin', ''), 'profile': form.get('profile', ''),
        'languages': form.get('languages', ''), 'lang': form.get('lang', 'en'),
        'certifications': [c for c in form.get('certifications', '').split('\n') if c.strip()],
        'experiences': experiences, 'education': education,
        'skills': skills, 'projects': projects,
    }


def extract_letter_data(form):
    return {
        'name': form.get('name', ''), 'email': form.get('email', ''),
        'phone': form.get('phone', ''), 'location': form.get('location', ''),
        'linkedin': form.get('linkedin', ''),
        'letter_date': form.get('letter_date', ''),
        'letter_greeting': form.get('letter_greeting', ''),
        'letter_body': form.get('letter_body', ''),
        'letter_closing': form.get('letter_closing', 'Sincerely,'),
    }


if __name__ == '__main__':
    app.run(debug=True)