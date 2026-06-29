import json
import pandas as pd
from flask import Flask, render_template_string, request, url_for, redirect, session, send_file
from flask_sqlalchemy import SQLAlchemy
import random
import re
import os
import pdfplumber  
import io
import docx
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = Flask(__name__)
app.secret_key = 'your_super_secret_key_here'

# --- SQLALCHEMY DATABASE CONFIGURATION ---
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///questions.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
db = SQLAlchemy(app)

class QuestionBank(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    question = db.Column(db.Text, nullable=False)
    co = db.Column(db.String(10), nullable=False)
    btl = db.Column(db.String(10), nullable=False)
    marks = db.Column(db.Integer, nullable=False)
    unit = db.Column(db.String(5), nullable=False)
    is_mcq = db.Column(db.Boolean, default=False)

# --- STEP 1: UPLOAD PAGE ---
UPLOAD_HTML = """
<!DOCTYPE html>
<html>
<head>
    <title>Question Generator</title>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css">
</head>
<body class="container py-5">
    <div class="card p-4 shadow-sm mx-auto" style="max-width: 500px;">
        <h2 class="text-center mb-4">Upload Question Bank</h2>
        <form action="/setup" method="post" enctype="multipart/form-data">
            <input type="file" name="file" class="form-control mb-3" required>
            <button type="submit" class="btn btn-primary w-100">Load Bank</button>
        </form>
    </div>
</body>
</html>
"""

# --- STEP 2: DYNAMIC CONFIGURATION ---
CONFIG_HTML = """
<!DOCTYPE html>
<html>
<head>
    <title>Step 2: Configuration</title>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css">
    <style>
        .section-header { background: #e9ecef; padding: 10px; font-weight: bold; margin: 20px 0; border-radius: 5px; }
        .table-primary { --bs-table-bg: #0d6efd; --bs-table-color: white; }
        .sticky-bottom-btn { position: sticky; bottom: 0; background: white; padding: 20px 0; border-top: 1px solid #ddd; z-index: 100; }
    </style>
</head>
<body class="container py-5">
    <div class="card p-4 shadow-sm mb-5">
        <h3 class="mb-4 text-primary text-center">Question Paper Configuration</h3>
        <form action="/generate" method="post">
           
            <div class="section-header">1. Select Units for Exam</div>
            <div class="d-flex justify-content-between mb-4 px-2">
                {% for i in range(1, 6) %}
                <div class="form-check form-check-inline">
                    <input class="form-check-input unit-check" type="checkbox" name="selected_units"
                           value="{{ i }}" id="u{{ i }}" checked onchange="filterCOs()">
                    <label class="form-check-label fw-bold" for="u{{ i }}">Unit {{ i }}</label>
                </div>
                {% endfor %}
            </div>

            <div class="section-header">PART A (5 Questions)</div>
            <div class="table-responsive mb-4">
                <table class="table table-bordered align-middle text-center">
                    <thead class="table-primary">
                        <tr><th>Q.No</th><th>CO</th><th>K-Level</th><th>Type</th></tr>
                    </thead>
                    <tbody>
                        {% for i in range(1, 6) %}
                        <tr>
                            <td class="fw-bold">Q{{ i }}</td>
                            <td><select name="pa_co{{ i }}" class="form-select co-dropdown"></select></td>
                            <td>
                                <select name="pa_k{{ i }}" class="form-select">
                                    {% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}
                                </select>
                            </td>
                            <td>
                                {% if i == 2 or i == 4 %}<span class="badge bg-danger">MCQ</span>
                                {% else %}<span class="badge bg-secondary">Theory</span>{% endif %}
                            </td>
                        </tr>
                        {% endfor %}
                    </tbody>
                </table>
            </div>

            <div class="section-header">PART B (6a & 6b Separate)</div>
            <div class="row g-3 mb-4 text-center">
                <div class="col-md-3"><label class="fw-bold">6(a) CO</label><select name="pb_co_a" id="pb_co_a" class="form-select co-dropdown" onchange="syncPartB()"></select></div>
                <div class="col-md-3"><label class="fw-bold">6(a) K</label><select name="pb_k_a" id="pb_k_a" class="form-select" onchange="syncPartB()">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select></div>
                <div class="col-md-3"><label class="fw-bold">6(b) CO</label><select name="pb_co_b" id="pb_co_b" class="form-select co-dropdown"></select></div>
                <div class="col-md-3"><label class="fw-bold">6(b) K</label><select name="pb_k_b" id="pb_k_b" class="form-select">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select></div>
            </div>

            <div class="section-header">PART C (Q7 & Q8 Mutually Exclusive Config)</div>
            <div class="row mb-4">
                <div class="col-md-6 border-end">
                    <div class="d-flex justify-content-between align-items-center mb-2">
                        <h5 class="text-secondary mb-0">Question 7</h5>
                        <div class="form-check form-switch">
                            <input class="form-check-input q-master-toggle" type="checkbox" id="toggle7" checked onchange="handleMasterToggle('7')">
                            <label class="form-check-label fw-bold" for="toggle7">Enable Direct 16</label>
                        </div>
                    </div>
                    <label class="fw-bold">Pattern Choice:</label>
                    <select name="q7_pattern" id="q7_pattern" class="form-select mb-3" onchange="toggleInputs('7')">
                        <option value="16">Single 16 Marks</option>
                        <option value="8+8">Split 8 + 8</option>
                        <option value="10+6">Split 10 + 6</option>
                    </select>
                    <div class="card p-2 mb-2 bg-light">
                        <h6 class="fw-bold">7 (a) Subdivision</h6>
                        <div class="row g-2">
                            <div class="col-6">
                                <label class="small">i) Unit/CO</label>
                                <select name="pc_co7ai" class="form-select co-dropdown" onchange="syncSub('pc_co7ai', 'pc_co7aii')"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k7ai" class="form-select" onchange="syncSub('pc_k7ai', 'pc_k7aii')">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                            <div id="div_7a_ii" class="col-6 d-none">
                                <label class="small">ii) Unit/CO</label>
                                <select name="pc_co7aii" class="form-select co-dropdown"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k7aii" class="form-select">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                        </div>
                    </div>
                    <div class="card p-2 bg-light">
                        <h6 class="fw-bold">7 (b) Subdivision</h6>
                        <div class="row g-2">
                            <div class="col-6">
                                <label class="small">i) Unit/CO</label>
                                <select name="pc_co7bi" class="form-select co-dropdown" onchange="syncSub('pc_co7bi', 'pc_co7bii')"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k7bi" class="form-select" onchange="syncSub('pc_k7bi', 'pc_k7bii')">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                            <div id="div_7b_ii" class="col-6 d-none">
                                <label class="small">ii) Unit/CO</label>
                                <select name="pc_co7bii" class="form-select co-dropdown"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k7bii" class="form-select">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                        </div>
                    </div>
                </div>

                <div class="col-md-6">
                    <div class="d-flex justify-content-between align-items-center mb-2">
                        <h5 class="text-secondary mb-0">Question 8</h5>
                        <div class="form-check form-switch">
                            <input class="form-check-input q-master-toggle" type="checkbox" id="toggle8" onchange="handleMasterToggle('8')">
                            <label class="form-check-label fw-bold" for="toggle8">Enable Direct 16</label>
                        </div>
                    </div>
                    <label class="fw-bold">Pattern Choice:</label>
                    <select name="q8_pattern" id="q8_pattern" class="form-select mb-3" onchange="toggleInputs('8')">
                        <option value="16">Single 16 Marks</option>
                        <option value="8+8">Split 8 + 8</option>
                        <option value="10+6">Split 10 + 6</option>
                    </select>
                    <div class="card p-2 mb-2 bg-light">
                        <h6 class="fw-bold">8 (a) Subdivision</h6>
                        <div class="row g-2">
                            <div class="col-6">
                                <label class="small">i) Unit/CO</label>
                                <select name="pc_co8ai" class="form-select co-dropdown" onchange="syncSub('pc_co8ai', 'pc_co8aii')"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k8ai" class="form-select" onchange="syncSub('pc_k8ai', 'pc_k8aii')">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                            <div id="div_8a_ii" class="col-6 d-none">
                                <label class="small">ii) Unit/CO</label>
                                <select name="pc_co8aii" class="form-select co-dropdown"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k8aii" class="form-select">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                        </div>
                    </div>
                    <div class="card p-2 bg-light">
                        <h6 class="fw-bold">8 (b) Subdivision</h6>
                        <div class="row g-2">
                            <div class="col-6">
                                <label class="small">i) Unit/CO</label>
                                <select name="pc_co8bi" class="form-select co-dropdown" onchange="syncSub('pc_co8bi', 'pc_co8bii')"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k8bi" class="form-select" onchange="syncSub('pc_k8bi', 'pc_k8bii')">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                            <div id="div_8b_ii" class="col-6 d-none">
                                <label class="small">ii) Unit/CO</label>
                                <select name="pc_co8bii" class="form-select co-dropdown"></select>
                                <label class="small">K-Level</label>
                                <select name="pc_k8bii" class="form-select">{% for k in k_levels %}<option value="{{ k }}">{{ k }}</option>{% endfor %}</select>
                            </div>
                        </div>
                    </div>
                </div>
            </div>

            <div class="sticky-bottom-btn">
                <button type="submit" class="btn btn-success btn-lg w-100 shadow fw-bold">GENERATE QUESTION PAPER</button>
            </div>
        </form>
    </div>

    <script>
        const mapping = {{ mapping|tojson }};
        function filterCOs() {
            const selectedUnits = Array.from(document.querySelectorAll('.unit-check:checked')).map(cb => cb.value);
            const dropdowns = document.querySelectorAll('.co-dropdown');
            dropdowns.forEach(dropdown => {
                const prev = dropdown.value;
                dropdown.innerHTML = '';
                selectedUnits.forEach(unit => {
                    if (mapping[unit]) {
                        mapping[unit].forEach(co => {
                            const opt = document.createElement('option');
                            opt.value = co; opt.innerHTML = co + " (Unit " + unit + ")";
                            if (co === prev) opt.selected = true;
                            dropdown.appendChild(opt);
                        });
                    }
                });
            });
        }

        function handleMasterToggle(qNum) {
            const otherQ = (qNum === '7') ? '8' : '7';
            const currentToggle = document.getElementById(`toggle${qNum}`);
            const otherToggle = document.getElementById(`toggle${otherQ}`);
            const currentSelect = document.getElementById(`q${qNum}_pattern`);
            const otherSelect = document.getElementById(`q${otherQ}_pattern`);

            if (currentToggle.checked) {
                otherToggle.checked = false;
                currentSelect.value = "16";
                if (otherSelect.value === "16") { otherSelect.value = "8+8"; }
            } else {
                currentSelect.value = "8+8";
                otherToggle.checked = true;
                otherSelect.value = "16";
            }
            toggleInputs('7');
            toggleInputs('8');
        }

        function toggleInputs(qNum) {
            const pattern = document.getElementById(`q${qNum}_pattern`).value;
            const toggle = document.getElementById(`toggle${qNum}`);
            const divA = document.getElementById(`div_${qNum}a_ii`);
            const divB = document.getElementById(`div_${qNum}b_ii`);

            if (pattern === "16") {
                toggle.checked = true;
                const otherQ = (qNum === '7') ? '8' : '7';
                document.getElementById(`toggle${otherQ}`).checked = false;
                divA.classList.add('d-none'); divB.classList.add('d-none');
            } else {
                toggle.checked = false;
                divA.classList.remove('d-none'); divB.classList.remove('d-none');
            }
        }

        function syncSub(sourceName, targetName) {
            const source = document.getElementsByName(sourceName)[0];
            const target = document.getElementsByName(targetName)[0];
            if (source && target) { target.value = source.value; }
        }

        function syncPartB() {
            document.getElementById('pb_co_b').value = document.getElementById('pb_co_a').value;
            document.getElementById('pb_k_b').value = document.getElementById('pb_k_a').value;
        }

        window.onload = function() {
            filterCOs(); toggleInputs('7'); toggleInputs('8');
        };
    </script>
</body>
</html>
"""

# --- STEP 3: DISPLAY PAPER TEMPLATE ---
PAPER_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
    <style>
        body, table, td, th, div, p, span {
            font-family: "Times New Roman", Times, serif !important;
            font-size: 12pt !important;
            color: black;
            line-height: 1.2;
        }
        [contenteditable="true"]:hover { background-color: #fff9c4; outline: 1px dashed #ccc; }
        .inst-header { width: 100%; text-align: center; margin-bottom: 5px; display: block; }
        .inst-logo { display: inline-block; max-width: 450px; height: auto; }
        .header-text {
            display: block !important;
            width: 100% !important;
            text-align: center !important;
            margin: 15px 0 !important;
            font-weight: bold;
            font-size: 14pt !important;
            line-height: 1.5;
            clear: both !important;
        }
        .id-section {
            display: flex;
            justify-content: space-between;
            align-items: center;
            width: 100%;
            margin: 10px 0 5px 0;
        }
        .roll-no-box { font-weight: bold; }
        .reg-no-container { display: flex; align-items: center; }
        .reg-label { font-weight: bold; margin-right: 5px; }
        .reg-grid { border-collapse: collapse; display: inline-table; }
        .reg-grid td {
            border: 1px solid black !important;
            width: 22px; height: 28px;
            text-align: center; font-weight: bold;
            padding: 0 !important;
        }
        table { width: 100% !important; border-collapse: collapse; margin-top: -1px; }
        th, td { border: 1px solid black !important; padding: 5px; vertical-align: middle; }
        .meta-table td { text-align: center; padding: 8px; }
        .meta-table b { font-weight: bold; }
        .section-header-row {
            background-color: #eeeeee !important;
            font-weight: bold;
            text-align: center;
            -webkit-print-color-adjust: exact;
            print-color-adjust: exact;
        }
        .table-bg-gray {
            background-color: #f2f2f2 !important;
            -webkit-print-color-adjust: exact;
            print-color-adjust: exact;
        }
        .clear { clear: both; }
        @media print {
            .no-print { display: none; }
            [contenteditable="true"]:hover { background-color: transparent; outline: none; }
        }
    </style>
</head>
<body>
    <div class="inst-header">
        <img src="{{ url_for('static', filename='logo.jpg') }}" class="inst-logo" onerror="this.style.display='none';">
    </div>

    <div class="header-text" contenteditable="true">
        B.E. / B.TECH. DEGREE EXAMINATIONS <br>
        (JANUARY to MAY 2026) <br>
        DEPARTMENT OF {{ session.get('course_metadata', {}).get('dept', '________________') }}
    </div>

    <div class="id-section">
        <div class="roll-no-box">Roll No. ____________________________</div>
        <div class="reg-no-container">
            <span class="reg-label">Reg.No.</span>
            <table class="reg-grid">
                <tr>
                    <td>9</td><td>2</td><td>0</td><td>4</td>
                    {% for i in range(8) %}<td></td>{% endfor %}
                </tr>
            </table>
        </div>
    </div>
   
    <div class="clear"></div>

    <table class="meta-table">
        <tr>
            <td colspan="2" style="width: 50%;"><b>Internal Assessment:</b> I</td>
            <td colspan="2" style="width: 50%;"><b>Semester:</b> Fourth / Sixth {{ session.get('course_metadata', {}).get('sem', '') }}</td>
        </tr>
        <tr>
            <td colspan="4">
                <b>Course Code - Course Name:</b> 
                <div contenteditable="true" style="font-weight: bold; display: inline-block; min-width: 300px; border-bottom: 1px dashed #ccc;">
                    {{ session.get('course_metadata', {}).get('code_name', '__________________________________') }}
                </div>
                <br>
                <small>(Common to 
                    <span contenteditable="true" style="display: inline-block; min-width: 100px; border-bottom: 1px dashed #ccc;">
                        {{ session.get('course_metadata', {}).get('common', '_______') }}
                    </span>)
                </small>
            </td>
        </tr>
        <tr>
            <td colspan="2"><b>Regulation:</b> KCET 2021</td>
            <td colspan="2" style="padding: 0;">
                <table style="width: 100%; border: none !important; border-collapse: collapse;">
                    <tr><td style="border: none !important; border-bottom: 1px solid black !important; padding: 5px; text-align: left;"><b>Max. Marks :</b> 50 Marks</td></tr>
                    <tr><td style="border: none !important; padding: 5px; text-align: left;"><b>Duration &nbsp;&nbsp;&nbsp; :</b> 1 hour 30 minutes</td></tr>
                </table>
            </td>
        </tr>
    </table>

    <table style="margin-top: 10px;">
        <thead>
            <tr style="background-color: #f2f2f2;">
                <th style="width: 15%; text-align: center;">CO Index</th>
                <th style="text-align: center;">Course Outcomes</th>
            </tr>
        </thead>
        <tbody>
            {% if co_descriptions %}
                {% for co_code, description in co_descriptions.items() %}
                <tr>
                    <td style="text-align: center; font-weight: bold;">{{ co_code }}</td>
                    <td contenteditable="true" style="text-align: justify;">{{ description }}</td>
                </tr>
                {% endfor %}
            {% else %}
                <tr><td style="text-align: center; font-weight: bold;">CO1</td><td></td></tr>
                <tr><td style="text-align: center; font-weight: bold;">CO2</td><td></td></tr>
            {% endif %}
        </tbody>
    </table>

    <table style="margin-top: 15px; text-align: center;">
        <tr style="background:#eee;"><th colspan="5">Marks distribution based on Bloom’s Taxonomy Level </th></tr>
        <tr><td>Remember (K-1)</td><td>Understand (K-2)</td><td>Apply (K-3)</td><td>Analyze (K-4)</td><td>Total</td></tr>
        <tr>
            <td>{{ k_stats.get('K1', 0) }}</td>
            <td>{{ k_stats.get('K2', 0) }}</td>
            <td>{{ k_stats.get('K3', 0) }}</td>
            <td>{{ k_stats.get('K4', 0) }}</td>
            <td>90</td>
        </tr>
    </table>

    <div class="section-header-row" style="border: 1px solid black; border-bottom: none; padding: 5px;">
        Answer all the Questions
    </div>

    <table>
        <tr style="background:#eee;">
            <th width="12%">CO, BTL</th> <th width="8%">Q. No.</th>
            <th width="68%">Part A (5 x 2 = 10 Marks)</th>
            <th width="12%">Marks</th>
        </tr>
        {% for q in part_a %}
        <tr>
            <td align="center">{{ q['CO'] }}, {{ q['BTL'] }}</td>
            <td align="center">{{ loop.index }}</td>
            <td contenteditable="true">
                <div>{{ q['Question_Text'] }}</div>
                {% if loop.index == 2 or loop.index == 4 %}
                <div class="options-list">
                    <span class="option-item">a) {{ q['options'][0] }}</span>
                    <span class="option-item">b) {{ q['options'][1] }}</span>
                    <span class="option-item">c) {{ q['options'][2] }}</span>
                    <span class="option-item">d) {{ q['options'][3] }}</span>
                </div>
                <div class="justify-text">Justify your answer.</div>
                {% endif %}
            </td>
            <td align="center">2</td>
        </tr>
        {% endfor %}
        
        <tr style="background:#eee;"><th colspan="4">Part B (1 x 8 = 8 Marks) </th></tr>
        <tr>
            <td align="center">{{ p_b[0]['CO'] }}, {{ p_b[0]['BTL'] }}</td>
            <td align="center">6 (a)</td>
            <td contenteditable="true">{{ p_b[0]['Question'] }}</td>
            <td align="center">8</td>
        </tr>
        <tr><td colspan="4" align="center"><b>(OR) </b></td></tr>
        <tr>
            <td align="center">{{ p_b[1]['CO'] }}, {{ p_b[1]['BTL'] }}</td>
            <td align="center">6 (b)</td>
            <td contenteditable="true">{{ p_b[1]['Question'] }}</td>
            <td align="center">8</td>
        </tr>

        <tr style="background:#eee;"><th colspan="4">Part C (2 x 16 = 32 Marks) </th></tr>
        {% for qnum, data in [('7', p_c7), ('8', p_c8)] %}
            {% for sq in data['a'] %}
            <tr>
                <td align="center">{{ sq['CO'] }}, {{ sq['BTL'] }}</td>
                <td align="center">{{ qnum }} (a)</td>
                <td contenteditable="true">{{ sq['Question'] }}</td>
                <td align="center">{{ sq['Marks'] }}</td>
            </tr>
            {% endfor %}
            <tr><td colspan="4" align="center"><b>(OR) </b></td></tr>
            {% for sq in data['b'] %}
            <tr>
                <td align="center">{{ sq['CO'] }}, {{ sq['BTL'] }}</td>
                <td align="center">{{ qnum }} (b)</td>
                <td contenteditable="true">{{ sq['Question'] }}</td>
                <td align="center">{{ sq['Marks'] }}</td>
            </tr>
            {% endfor %}
        {% endfor %}
    </table>

    <div class="no-print" style="text-align:center; padding: 20px; background: #f8f9fa; margin-top: 20px; border: 2px dashed #007bff;">
        <h4>Download Options</h4>
        <form action="/download/word" method="post" enctype="multipart/form-data">
            <input type="hidden" name="paper_json" id="paper_json">
            <input type="file" name="template_file" accept=".docx" required style="width: 300px;">
            <button type="submit" onclick="prepareData()" class="btn btn-success">Download Word</button>
            <button type="button" onclick="window.print()" class="btn btn-secondary">Print PDF</button>
        </form>
    </div>

<script>
    function prepareData() {
        const data = {
            part_a: {{ part_a|tojson }},
            p_b: {{ p_b|tojson }},
            p_c7: {{ p_c7|tojson }},
            p_c8: {{ p_c8|tojson }},
            k_stats: {{ k_stats|tojson }}
        };
        document.getElementById('paper_json').value = JSON.stringify(data);
    }
</script>
</body>
</html>
"""

def process_pdf(file_storage):
    extracted = []
    current_q = None 
    STOP_PATTERNS = [r'Syllabus', r'Unit\s*-?\d+', r'PART\s*-\s*[ABC]', r'Marks\s*\(']

    with pdfplumber.open(file_storage) as pdf:
        for page in pdf.pages:
            table = page.extract_table()
            if not table: continue
            
            for row in table:
                clean_row = [str(c).strip() if c else "" for c in row]
                blob = " ".join(clean_row)
                
                co_match = re.search(r'(CO\d)', blob, re.I)
                btl_match = re.search(r'(K\d)', blob, re.I)
                marks_match = re.search(r'\b(2|4|6|8|10|12|14|16)\b', blob)
                text_segment = max(clean_row, key=len).strip()

                if co_match and btl_match:
                    if current_q:
                        extracted.append(current_q)
                    current_q = {
                        'Question': text_segment,
                        'CO': co_match.group(1).upper(),
                        'BTL': btl_match.group(1).upper(),
                        'Marks': int(marks_match.group(1)) if marks_match else 0
                    }
                elif current_q and len(text_segment) > 5:
                    current_q['Question'] += " " + text_segment

    if current_q:
        extracted.append(current_q)
    
    for q in extracted:
        for pattern in STOP_PATTERNS:
            q['Question'] = re.split(pattern, q['Question'], flags=re.I)[0].strip()
        q['Question'] = " ".join(q['Question'].split())

    return pd.DataFrame(extracted)

@app.route('/')
def index():
    return render_template_string(UPLOAD_HTML)

@app.route('/setup', methods=['POST'])
def setup_bank():
    file = request.files['file']
    try:
        if file.filename.lower().endswith('.pdf'):
            df = process_pdf(file)
        elif file.filename.lower().endswith('.xlsx'):
            df = pd.read_excel(file, dtype=str)
        else:
            df = pd.read_csv(file, encoding='latin1', dtype=str)

        # --- METADATA EXTRACTION ---
        metadata = {'dept': "", 'code_name': ""}
        for index, row in df.head(30).iterrows():
            row_str = " ".join([str(val) for val in row if val and str(val).lower() != 'nan']).strip()
            if "DEPARTMENT OF" in row_str.upper():
                parts = re.split(r'DEPARTMENT OF', row_str, flags=re.IGNORECASE)
                if len(parts) > 1:
                    metadata['dept'] = parts[1].strip().replace(":", "")
            if "COURSE CODE" in row_str.upper() or "COURSE NAME" in row_str.upper():
                info = row_str.upper().replace("COURSE CODE", "").replace("COURSE NAME", "").strip("- :")
                metadata['code_name'] = info
        session['course_metadata'] = metadata

        df.columns = df.columns.astype(str).str.strip().str.upper()

        # Extract CO mappings (CO1 & CO2 only)
        co_map = {}
        for index, row in df.iterrows():
            first_col_val = str(row.iloc[0]).strip().upper().replace(" ", "")
            if re.match(r'^CO[1-2]$', first_col_val):
                description = str(row.iloc[1]).strip()
                if description:
                    co_map[first_col_val] = description
        session['co_descriptions'] = dict(sorted(co_map.items()))
       
        rename_map = {'MARK': 'Marks', 'QUESTION': 'Question', 'CO': 'CO', 'BTL': 'BTL'}
        df = df.rename(columns=lambda x: next((v for k, v in rename_map.items() if k in x), x))

        df['CO'] = df['CO'].astype(str).str.replace(' ', '').str.upper()
        df['BTL'] = df['BTL'].astype(str).str.replace(' ', '').str.upper()
        df['Marks'] = pd.to_numeric(df['Marks'], errors='coerce')
        df['Unit'] = df['CO'].apply(lambda x: re.search(r'\d+', x).group() if re.search(r'\d+', x) else "1")
       
        cleaned_df = df.dropna(subset=['Question', 'Marks'])

        # --- PERSISTENT DB MIGRATION ENGINE ---
        with app.app_context():
            db.create_all()
            QuestionBank.query.delete()  
            
            for _, r in cleaned_df.iterrows():
                q_text = str(r['Question'])
                
                # REVISION 1: Flexible Case-Insensitive option matching for variants like 'a)', 'A)'
                is_mcq_flag = bool(re.search(r'\b[A-Da-d]\)', q_text))
                
                record = QuestionBank(
                    question=q_text,
                    co=str(r['CO']),
                    btl=str(r['BTL']),
                    marks=int(r['Marks']),
                    unit=str(r['Unit']),
                    is_mcq=is_mcq_flag
                )
                db.session.add(record)
            db.session.commit()

        distinct_units = [u[0] for u in db.session.query(QuestionBank.unit).distinct().all()]
        unit_to_cos = {}
        for u in distinct_units:
            cos = db.session.query(QuestionBank.co).filter(QuestionBank.unit == u).distinct().all()
            unit_to_cos[u] = sorted([c[0] for c in cos])
            
        unique_k = sorted([k[0] for k in db.session.query(QuestionBank.btl).distinct().all()])
       
        return render_template_string(CONFIG_HTML, mapping=unit_to_cos, k_levels=unique_k)
   
    except Exception as e:
        return f"Setup Error: {str(e)}"

@app.route('/generate', methods=['POST'])
def generate_paper():
    used_indices = set()
    k_stats = {'K1': 0, 'K2': 0, 'K3': 0, 'K4': 0}

    # --- SQL TRANSACT PICK QUESTION ENGINE ---
    def pick_q(co, k, marks, count, force_mcq=False):
        nonlocal used_indices, k_stats
        
        query = QuestionBank.query.filter(
            QuestionBank.co == co,
            QuestionBank.btl == k,
            QuestionBank.is_mcq == force_mcq
        )
        
        # REVISION 2: Loosened mark alignment rules for fallbacks across Parts A, B & C
        if marks == 2:
            query = query.filter(QuestionBank.marks == 2)
        else:
            query = query.filter(QuestionBank.marks > 2)
        
        if used_indices:
            query = query.filter(~QuestionBank.id.in_(used_indices))
            
        records = query.order_by(db.func.random()).limit(count).all()
        if not records:
            return []
            
        data_list = []
        for q in records:
            used_indices.add(q.id)
            raw_q = q.question
            clean_q = re.split(r'(PART\s*-\s*[ABC]|Marks\s*\(|Syllabus|Unit\s*-?\d+)', raw_q, flags=re.I)[0].strip()
            
            r = {
                'Question': raw_q,
                'CO': q.co,
                'BTL': q.btl,
                'Marks': marks # Maintain original template required target structure marks
            }
            
            if force_mcq:
                # Standardize parsing split execution for clean variable assignments
                stem_parts = re.split(r'\s*\b[A-Da-d]\)', clean_q, flags=re.I, maxsplit=1)
                r['Question_Text'] = stem_parts[0].strip()
                options_found = re.findall(r'[A-Da-d]\)\s*(.*?)(?=[A-Da-d]\)|Justify|$)', clean_q, flags=re.I)
                r['options'] = [opt.strip() for opt in options_found if opt.strip()][:4]
                while len(r['options']) < 4:
                    r['options'].append("")
            else:
                r['Question_Text'] = clean_q
                r['options'] = ["", "", "", ""]
                
            if q.btl in k_stats:
                k_stats[q.btl] += marks
                
            data_list.append(r)
        return data_list

    try:
        # --- PART A: 5 Questions (2 Marks each) ---
        p_a = []
        for i in range(1, 6):
            co_val = request.form.get(f'pa_co{i}')
            k_val = request.form.get(f'pa_k{i}')
            is_mcq_target = (i == 2 or i == 4)
            
            q_list = pick_q(co_val, k_val, 2, 1, force_mcq=is_mcq_target)
            p_a.append(q_list[0] if q_list else {
                'Question_Text': f"⚠️ Not enough questions in {co_val} - {k_val}",
                'CO': co_val, 'BTL': k_val, 'options': ["","","",""]
            })

        # --- PART B: 6(a) OR 6(b) (8 Marks each) ---
        co_a_val = request.form.get('pb_co_a')
        k_a_val = request.form.get('pb_k_a')
        co_b_val = request.form.get('pb_co_b')
        k_b_val = request.form.get('pb_k_b')
        
        def get_pb_with_fallback(c_val, k_val):
            q = pick_q(c_val, k_val, 8, 1)
            if q:
                return q[0]
            return {'Question': f"Not enough questions with {k_val} level for 8M", 'CO': c_val, 'BTL': k_val, 'Marks': 8}

        p_b = [get_pb_with_fallback(co_a_val, k_a_val), get_pb_with_fallback(co_b_val, k_b_val)]

        # --- PART C: Questions 7 & 8 ---
        def get_pc(q_num):
            pattern = request.form.get(f'q{q_num}_pattern') 
            
            def fetch_choice(choice_letter):
                co_i = request.form.get(f'pc_co{q_num}{choice_letter}i')
                k_i = request.form.get(f'pc_k{q_num}{choice_letter}i')
                
                if pattern == "16":
                    q = pick_q(co_i, k_i, 16, 1)
                    if q: return q 
                    return [{'Question': f"Not enough question with {k_i} level for 16M", 'CO': co_i, 'BTL': k_i, 'Marks': 16}]

                primary_marks = [10, 6] if pattern == "10+6" else [8, 8]
                co_ii = request.form.get(f'pc_co{q_num}{choice_letter}ii')
                k_ii = request.form.get(f'pc_k{q_num}{choice_letter}ii')
                
                results = []
                sub_configs = [(primary_marks[0], co_i, k_i), (primary_marks[1], co_ii, k_ii)]
                
                for m_target, c_val, k_val in sub_configs:
                    q_found = pick_q(c_val, k_val, m_target, 1)
                    results.append(q_found[0] if q_found else {
                        'Question': f"Not enough question with {k_val} level", 
                        'CO': c_val, 'BTL': k_val, 'Marks': m_target
                    })
                return results

            return {"a": fetch_choice("a"), "b": fetch_choice("b")}

        paper_results = {
            'part_a': p_a,
            'p_b': p_b,
            'p_c7': get_pc("7"),
            'p_c8': get_pc("8"),
            'k_stats': k_stats
        }
        
        session['last_paper'] = paper_results
        co_descriptions = session.get('co_descriptions', {})
        
        return render_template_string(PAPER_TEMPLATE, co_descriptions=co_descriptions, **paper_results)

    except Exception as e:
        return f"<h1>Logic Error</h1><p>{str(e)}</p>"

@app.route('/download/word', methods=['POST'])
def download_word_file():
    raw_data = request.form.get('paper_json')
    if not raw_data: return "No data", 400
    paper_data = json.loads(raw_data)
    template_file = request.files.get('template_file')
    if not template_file: return "Upload template", 400
   
    try:
        doc = Document(template_file)

        def fill(tag, val):
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        if tag in cell.text:
                            cell.text = cell.text.replace(tag, str(val))

        meta = session.get('course_metadata', {})
        fill("{{DEPT}}", meta.get('dept', ""))
        fill("{{COURSE_INFO}}", meta.get('code_name', ""))

        co_data = session.get('co_descriptions', {})
        fill("{{CO1_DESC}}", co_data.get('CO1', ""))
        fill("{{CO2_DESC}}", co_data.get('CO2', ""))

        stats = paper_data.get('k_stats', {})
        total_marks = 0
        for k_level in ['K1', 'K2', 'K3', 'K4']:
            m = stats.get(k_level, 0)
            fill(f"{{{{{k_level}_M}}}}", m)
            total_marks += m
        fill("{{TOTAL_M}}", total_marks)

        for i, q in enumerate(paper_data['part_a']):
            n = i + 1
            text = q.get('Question_Text', q.get('Question', ''))
            if n in [2, 4] and q.get('options'):
                opts = q['options']
                text += f"\na) {opts[0]} b) {opts[1]} c) {opts[2]} d) {opts[3]}\nJustify your answer."
            fill(f"{{{{Q{n}_T}}}}", text)
            fill(f"{{{{Q{n}_C}}}}", f"{q.get('CO', '-')}, {q.get('BTL', '-')}")

        p_b = paper_data.get('p_b', [])
        for idx, sub in enumerate(['A', 'B']):
            if idx < len(p_b):
                fill(f"{{{{Q6{sub}_T}}}}", p_b[idx].get('Question', ''))
                fill(f"{{{{Q6{sub}_C}}}}", f"{p_b[idx].get('CO', '-')}, {p_b[idx].get('BTL', '-')}")

        def fill_part_c(q_data, q_num):
            for choice in ['a', 'b']:
                subs = q_data.get(choice, [])
                if subs:
                    main_c = f"{subs[0].get('CO', '-')}, {subs[0].get('BTL', '-')}"
                    fill(f"{{{{Q{q_num}{choice.upper()}_C}}}}", main_c)

                for i, sub in enumerate(subs):
                    suffix = "i" if i == 0 else "ii"
                    tag_prefix = f"Q{q_num}{choice.upper()}{suffix}"
                    fill(f"{{{{{tag_prefix}_T}}}}", sub.get('Question', ''))
                    fill(f"{{{{{tag_prefix}_C}}}}", f"{sub.get('CO', '-')}, {sub.get('BTL', '-')}")

        fill_part_c(paper_data.get('p_c7', {}), 7)
        fill_part_c(paper_data.get('p_c8', {}), 8)

        fill("{{DEPT}}", ""); fill("{{SEM}}", ""); fill("{{COURSE_INFO}}", "")

        target_file = io.BytesIO()
        doc.save(target_file)
        target_file.seek(0)
        return send_file(target_file, as_attachment=True, download_name="Official_Paper.docx")

    except Exception as e:
        return f"Download Error: {str(e)}"

if __name__ == '__main__':
    with app.app_context():
        db.create_all()
    app.run(debug=True)