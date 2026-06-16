
"""
Telecom Inmen — Document Automation System
Fills DOCX templates based on consultation data and uploaded files.
"""

import os
import re
import json
import shutil
from datetime import datetime
from flask import Flask, request, jsonify, send_from_directory, render_template
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Pt
import copy

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app = Flask(
    __name__,
    template_folder=os.path.join(BASE_DIR, 'page à naviger'),
    static_folder=os.path.join(BASE_DIR, 'static')
)
app.config['UPLOAD_FOLDER'] = os.path.join(BASE_DIR, 'fichiers originales')
app.config['OUTPUT_FOLDER'] = os.path.join(BASE_DIR, 'fichiés générés')
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB

ALLOWED_EXTENSIONS = {'docx', 'doc'}

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def extract_text_from_docx(filepath):
    """Extract all text from a docx file."""
    try:
        doc = Document(filepath)
        return '\n'.join([p.text for p in doc.paragraphs if p.text.strip()])
    except Exception as e:
        return f"[Erreur lecture: {e}]"


def fill_placeholders_in_docx(template_path, output_path, replacements):
    """
    Opens a .docx template, replaces all {{KEY}} placeholders with values,
    and saves to output_path.
    """
    doc = Document(template_path)
    placeholder_pattern = re.compile(r'{{\s*([^}]+?)\s*}}')

    def fallback_replace_text(text):
        new_text = text
        objet = str(replacements.get('OBJET_CONSULTATION', '')).strip()
        consultation = str(replacements.get('N_CONSULTATION', '')).strip()
        budget = str(replacements.get('BUDGET_ALLOUE', '')).strip()
        date = str(replacements.get('DATE', '')).strip()
        date_lim = str(replacements.get('DATE_LIMITE', '')).strip()
        date_ouv = str(replacements.get('DATE_OUVERTURE', '')).strip()

        # Replace consultation number if found
        if consultation:
            new_text = re.sub(
                r'(?i)CONSULTATION\s*N°\s*[\w\/\-\s]+',
                f'CONSULTATION N°{consultation}',
                new_text
            )

        # Replace objet lines and paragraphs
        if objet:
            new_text = re.sub(
                r'(?im)^(.*OBJET(?: DE LA CONSULTATION)?\s*[:\-]?\s*).*$',
                lambda m: m.group(1) + objet,
                new_text
            )
            new_text = re.sub(
                r'(?is)^([\s\S]*?)\r?\n\s*(CONSULTATION\s*N°[\w\/\-\s]+)',
                lambda m: objet + '\n' + m.group(2),
                new_text,
                count=1
            )
            new_text = re.sub(
                r'(?i)(^|\n)(?!.*CONSULTATION)(.+?OBJET.*$)',
                lambda m: m.group(1) + objet,
                new_text
            )

        # Replace budget lines (labelled or inline)
        if budget:
            new_text = re.sub(
                r'(?im)^(.*Budget(?:\s+Allou(?:e|é))?\s*[:\-]?\s*).*$',
                lambda m: m.group(1) + budget,
                new_text,
            )
            new_text = re.sub(
                r'(?i)Budget\s*[:\-]?\s*[\d\s\.,]+(?:\s*DT)?',
                f'Budget : {budget}',
                new_text
            )

        # Replace labelled dates and common date formats
        if date:
            new_text = re.sub(
                r"(?im)^(.*Date(?: du document)?\s*[:\-]?\s*).*$",
                lambda m: m.group(1) + date,
                new_text,
            )
            new_text = re.sub(r'(?<!\d)\d{1,2}/\d{1,2}/\d{2,4}(?!\d)', date, new_text)

        if date_lim:
            new_text = re.sub(
                r'(?im)^(.*Date limite\s*[:\-]?\s*).*$',
                lambda m: m.group(1) + date_lim,
                new_text,
            )

        if date_ouv:
            new_text = re.sub(
                r"(?im)^(.*Date d\'ouverture.*[:\-]?\s*).*$",
                lambda m: m.group(1) + date_ouv,
                new_text,
            )

        return new_text

    def replace_text(text):
        def replacer(match):
            key = match.group(1).strip()
            return str(replacements.get(key, replacements.get(key.upper(), match.group(0))))

        new_text = placeholder_pattern.sub(replacer, text)
        if new_text == text:
            return fallback_replace_text(text)
        return new_text

    def replace_in_paragraph(para):
        full_text = ''.join(run.text for run in para.runs)
        new_text = replace_text(full_text)
        if new_text != full_text and para.runs:
            para.runs[0].text = new_text
            for run in para.runs[1:]:
                run.text = ''

    def replace_in_table(table):
        for row in table.rows:
            for cell in row.cells:
                # Replace inside each paragraph of the cell to preserve structure
                for para in cell.paragraphs:
                    replace_in_paragraph(para)

                # Still recurse into nested tables (if any)
                for tbl in cell.tables:
                    replace_in_table(tbl)

    def replace_in_header_footer(container):
        if not container:
            return
        for para in container.paragraphs:
            replace_in_paragraph(para)
        for table in container.tables:
            replace_in_table(table)

    for para in doc.paragraphs:
        replace_in_paragraph(para)
    for table in doc.tables:
        replace_in_table(table)
    for section in doc.sections:
        replace_in_header_footer(section.header)
        replace_in_header_footer(section.footer)

    doc.save(output_path)


def build_replacements(form_data, lettres_info):
    """Build the replacements dict from form data + parsed lettres."""
    today = datetime.now().strftime('%d/%m/%Y')
    base_replacements = {
        'OBJET_N': form_data.get('objet_n', ''),
        'NOM_FOURNISSEUR': form_data.get('nom_fournisseur', ''),
        'N_CONSULTATION': form_data.get('n_consultation', ''),
        'DATE': form_data.get('date', today),
        'DATE_LIMITE': form_data.get('date_limite', ''),
        'DATE_OUVERTURE': form_data.get('date_ouverture', ''),
        'OBJET_CONSULTATION': form_data.get('objet_consultation', ''),
        'BUDGET_ALLOUE': form_data.get('budget_alloue', ''),
        # Common alias keys used in some templates
        'OBJET': form_data.get('objet_consultation', '') or form_data.get('objet_n', ''),
        'BUDGET': form_data.get('budget_alloue', ''),
        'RUBRIQUE_BUDGETAIRE': form_data.get('rubrique_budgetaire', ''),
        'TITULAIRE': form_data.get('nom_fournisseur', ''),
        'NB_LETTRES': str(len(lettres_info)),
        'LETTRES_TABLE': build_lettres_table_text(lettres_info),
        'COMMISSION_PRESIDENT': form_data.get('commission_president', 'Mr Abdelkhalek MANSOUR'),
        'DIRECTEUR_REGIONAL': form_data.get('directeur_regional', 'Ahmed ACHOUR'),
        'TODAY': today,
    }

    replacements = {}
    for key, value in base_replacements.items():
        replacements[key] = value
        replacements[key.lower()] = value
    return replacements


def build_lettres_table_text(lettres_info):
    """Build a simple text representation of lettres table."""
    if not lettres_info:
        return "Aucune lettre"
    lines = []
    for i, l in enumerate(lettres_info, 1):
        lines.append(f"Lettre {i}: {l.get('destinataire','?')} — {l.get('observation','')}")
    return ' | '.join(lines)


def parse_lettres_from_docx(filepath):
    """
    Extract destinataire and key info from a lettres docx.
    Returns list of dicts.
    """
    lettres = []
    try:
        doc = Document(filepath)
        full_text = '\n'.join(p.text for p in doc.paragraphs)
        
        # Find agency names after "Gérant de l'Agence" or "Le Gérant de"
        agencies = re.findall(r"(?:Gérant de (?:l[''])?[Aa]gence|AGENCE)\s*([A-Z][A-Z\s]+?)(?:\n|Tél|$)", full_text)
        agencies = [a.strip() for a in agencies if a.strip()]
        
        # Find phone numbers
        tels = re.findall(r"Tél\s*:\s*([\d\s]+)", full_text)
        
        for i, agency in enumerate(agencies):
            lettres.append({
                'destinataire': agency,
                'tel': tels[i].strip() if i < len(tels) else '',
                'observation': ''
            })
    except Exception as e:
        print(f"Error parsing lettres from docx: {e}")
        pass
    
    return lettres


def parse_n_consultation_from_ccap(filepath):
    """Extract N° consultation from CCAP."""
    try:
        doc = Document(filepath)
        for para in doc.paragraphs:
            m = re.search(r'N°\s*(\d+/[A-Z/]+/\d{4})', para.text)
            if m:
                return m.group(1)
    except:
        pass
    return ''


def parse_objet_from_ccap(filepath):
    """Extract objet de la consultation from CCAP."""
    try:
        doc = Document(filepath)
        full = ' '.join(p.text for p in doc.paragraphs)
        m = re.search(r'OBJET DE LA CONSULTATION\s*:(.+?)(?:Article \d|$)', full, re.DOTALL)
        if m:
            return m.group(1).strip()[:200]
    except:
        pass
    return ''


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/parse-files', methods=['POST'])
def parse_files():
    """
    Accepts uploaded files + form inputs.
    Auto-extracts N° consultation and fournisseur names from documents.
    """
    result = {
        'n_consultation': '',
        'objet_consultation': '',
        'lettres': [],
        'success': True
    }

    # Save uploaded files temporarily
    saved = {}
    for field_name in request.files:
        f = request.files[field_name]
        if f and f.filename and allowed_file(f.filename):
            safe_name = f.filename.replace(' ', '_')
            save_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_name)
            f.save(save_path)
            saved[field_name] = save_path

    # Parse any uploaded document for consultation metadata
    for save_path in saved.values():
        if not result['n_consultation']:
            value = parse_n_consultation_from_ccap(save_path)
            if value:
                result['n_consultation'] = value
        if not result['objet_consultation']:
            value = parse_objet_from_ccap(save_path)
            if value:
                result['objet_consultation'] = value
        parsed_lettres = parse_lettres_from_docx(save_path)
        if parsed_lettres:
            result['lettres'].extend(parsed_lettres)

    if not result['lettres']:
        result['lettres'] = [{'destinataire': 'Fournisseur 1', 'tel': '', 'observation': ''}]

    result['saved_files'] = saved
    return jsonify(result)


@app.route('/api/generate', methods=['POST'])
def generate():
    """
    Main generation endpoint.
    Accepts: form data + uploaded template files.
    Produces: ZIP with all filled documents.
    """
    # Save all uploaded template files safely
    saved_templates = {}
    for field_name in request.files:
        f = request.files[field_name]
        if f and f.filename and allowed_file(f.filename):
            safe_name = f.filename.replace(' ', '_')
            save_path = os.path.join(app.config['UPLOAD_FOLDER'], safe_name)
            f.save(save_path)
            saved_templates[field_name] = save_path

    form = request.form.to_dict()

    # Parse lettres from any uploaded document file
    lettres_info = []
    for save_path in saved_templates.values():
        parsed_lettres = parse_lettres_from_docx(save_path)
        if parsed_lettres:
            lettres_info.extend(parsed_lettres)

    if not lettres_info:
        lettres_info = [{'destinataire': 'Fournisseur 1', 'tel': '', 'observation': ''}]

    # Override with form-provided lettres observations if any
    observations_raw = form.get('observations', '[]')
    try:
        obs_list = json.loads(observations_raw)
        for i, obs in enumerate(obs_list):
            if i < len(lettres_info):
                lettres_info[i]['observation'] = obs
    except:
        pass

    replacements = build_replacements(form, lettres_info)

    # Load custom file names from form data
    custom_names = {}
    custom_names_raw = form.get('custom_names', '{}')
    try:
        custom_names = json.loads(custom_names_raw)
    except Exception:
        custom_names = {}

    def build_output_name(original_name, ext, custom_name):
        if not custom_name:
            return f"{original_name}_filled{ext}"
        name = secure_filename(custom_name)
        base, provided_ext = os.path.splitext(name)
        if not base:
            base = original_name
        if provided_ext.lower() not in ['.docx', '.doc']:
            provided_ext = ext
        return f"{base}{provided_ext}"

    # Generate output files
    output_files = []
    errors = []
    os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

    for field_name, save_path in saved_templates.items():
        base_name, ext = os.path.splitext(os.path.basename(save_path))
        custom_name = custom_names.get(field_name, '')

        # If this is the lettres template, generate one filled file per destinataire
        if field_name == 'lettres' and lettres_info:
            for idx, lettre in enumerate(lettres_info, 1):
                # per-letter replacements
                letter_repl = dict(replacements)
                letter_repl['DESTINATAIRE'] = lettre.get('destinataire', '')
                letter_repl['TEL'] = lettre.get('tel', '')
                letter_repl['OBSERVATION'] = lettre.get('observation', '')
                letter_repl['INDEX'] = str(idx)

                # support simple formatting in custom names: {i} and {destinataire}
                if custom_name:
                    formatted = custom_name.replace('{i}', str(idx)).replace('{destinataire}', lettre.get('destinataire',''))
                else:
                    formatted = ''

                out_name = build_output_name(base_name, ext, formatted)
                out_path = os.path.join(app.config['OUTPUT_FOLDER'], out_name)
                try:
                    # If template is a legacy .doc we cannot process with python-docx
                    if ext.lower() == '.doc':
                        raise RuntimeError('.doc binary format not supported; please convert to .docx')
                    fill_placeholders_in_docx(save_path, out_path, letter_repl)
                    output_files.append(out_path)
                except Exception as e:
                    errors.append({'field': field_name, 'template': os.path.basename(save_path), 'output': os.path.basename(out_path), 'error': str(e)})
                    try:
                        shutil.copy(save_path, out_path)
                        output_files.append(out_path)
                    except Exception as e2:
                        errors.append({'field': field_name, 'template': os.path.basename(save_path), 'error_copy': str(e2)})
        else:
            out_name = build_output_name(base_name, ext, custom_name)
            out_path = os.path.join(app.config['OUTPUT_FOLDER'], out_name)
            try:
                if ext.lower() == '.doc':
                    raise RuntimeError('.doc binary format not supported; please convert to .docx')
                fill_placeholders_in_docx(save_path, out_path, replacements)
                output_files.append(out_path)
            except Exception as e:
                errors.append({'field': field_name, 'template': os.path.basename(save_path), 'output': os.path.basename(out_path), 'error': str(e)})
                try:
                    shutil.copy(save_path, out_path)
                    output_files.append(out_path)
                except Exception as e2:
                    errors.append({'field': field_name, 'template': os.path.basename(save_path), 'error_copy': str(e2)})

    if not output_files:
        return jsonify({'error': 'Aucun fichier template fourni'}), 400

    return jsonify({
        'files': [os.path.basename(fp) for fp in output_files],
        'errors': errors,
        'success': True
    })


@app.route('/download/<filename>')
def download_file(filename):
    safe_name = secure_filename(filename)
    return send_from_directory(app.config['OUTPUT_FOLDER'], safe_name, as_attachment=True)


@app.route('/api/get-lettres-info', methods=['POST'])
def get_lettres_info():
    """Parse lettres file and return list of destinataires."""
    if 'lettres' not in request.files:
        return jsonify({'lettres': []})
    f = request.files['lettres']
    if not f or f.filename == '':
        return jsonify({'lettres': []})
    
    save_path = os.path.join(app.config['UPLOAD_FOLDER'], 'temp_lettres.docx')
    f.save(save_path)
    lettres = parse_lettres_from_docx(save_path)
    return jsonify({'lettres': lettres})


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5050))
    app.run(host='0.0.0.0', debug=False, port=port)

