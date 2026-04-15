"""
Lender Feedback Form Generator — Web Application
Deploy to any server. Users access via browser. No Python needed on user PCs.
Uses the exact same pdf_extractor.py extraction logic.
"""

import os, json, uuid, logging, tempfile
from pathlib import Path
from flask import Flask, request, jsonify, send_file
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pdf_extractor import extract_all_data

logging.basicConfig(level=logging.INFO)
app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024


def generate_docx(data: dict, output_path: str):
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(11)
    style.font.bold = True

    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("Lender\u2019s Feedback Form for Credit Rating of Clients")
    r.bold = True; r.underline = True

    def add_section(title):
        p = doc.add_paragraph(title)
        p.runs[0].bold = True

    def make_2col_table(fields):
        tbl = doc.add_table(rows=len(fields), cols=2)
        tbl.style = 'Table Grid'
        for i, (label, value) in enumerate(fields):
            tbl.cell(i, 0).text = label
            tbl.cell(i, 1).text = value or ""
            for c in tbl.rows[i].cells:
                for p in c.paragraphs:
                    for r in p.runs:
                        r.bold = True
        return tbl

    def bold_all(tbl):
        for row in tbl.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    for r in p.runs:
                        r.bold = True

    add_section("General Information")
    make_2col_table([
        ("Business Name", data.get("business_name", "")),
        ("Address", data.get("address", "")),
        ("Name of Key Person", data.get("key_person", "")),
        ("Contact Number", data.get("contact_number", "")),
        ("Ownership type", data.get("ownership_type", "")),
        ("Relationship Manager Name", data.get("rm_name", "")),
        ("RM Contact Number", data.get("rm_contact", "")),
    ])

    add_section("Business Dynamics")
    biz = doc.add_table(rows=3, cols=2)
    biz.style = 'Table Grid'
    biz.cell(0, 0).text = "Background"
    bg = data.get("background", "") or ""
    cell = biz.cell(0, 1)
    cell.text = ""
    for idx, para in enumerate(bg.split("\n\n") if "\n\n" in bg else [bg]):
        c = para.replace("\n", " ").strip()
        if not c: continue
        if idx == 0:
            cell.paragraphs[0].text = c
        else:
            cell.add_paragraph(c)
    biz.cell(1, 0).text = "Major Suppliers"
    biz.cell(1, 1).text = (data.get("major_suppliers", "") or "").replace("\n", " ")
    biz.cell(2, 0).text = "Major Clients"
    biz.cell(2, 1).text = (data.get("major_clients", "") or "").replace("\n", " ")
    bold_all(biz)

    doc.add_page_break()
    add_section("Financial Information")
    make_2col_table([
        ("Sales revenue", data.get("sales_revenue", "")),
        ("Inventory", data.get("inventory", "")),
        ("A/R", data.get("ar", "")),
        ("A/P", data.get("ap", "")),
        ("GP (%)", data.get("gp_pct", "")),
        ("NP (%)", data.get("np_pct", "")),
    ])

    dt = data.get("date", "")

    def make_7col_table(title, headers, rows_data):
        add_section(title)
        tbl = doc.add_table(rows=1 + len(rows_data), cols=7)
        tbl.style = 'Table Grid'
        for j, h in enumerate(headers):
            tbl.cell(0, j).text = h
        for i, row in enumerate(rows_data):
            for j, val in enumerate(row):
                tbl.cell(i + 1, j).text = val or ""
        bold_all(tbl)

    make_7col_table("Long Term Liability position at Banks/FIs",
        ["Bank Name", "Facility type", "Limit", f"Outstanding (as of {dt})", "EMI", "Tenure", "Repayment Status"],
        [[e.get("bank_name",""), e.get("facility_type",""), e.get("limit",""),
          e.get("outstanding",""), e.get("emi",""), e.get("tenure",""),
          e.get("repayment_status","Regular")] for e in data.get("long_term_liabilities", [])])

    make_7col_table("Short Term liability Position at Banks/FIs",
        ["Bank Name", "Facility type", "Limit", f"Outstanding (as of {dt})", "Recycle times", "Expiry Date", "Repayment Status"],
        [[e.get("bank_name",""), e.get("facility_type",""), e.get("limit",""),
          e.get("outstanding",""), e.get("recycle_times",""), e.get("expiry_date",""),
          e.get("repayment_status","Regular")] for e in data.get("short_term_liabilities", [])])

    p = doc.add_paragraph()
    p.add_run(f"Export & Import performance for the last 1 year (if any): {data.get('import_export','N/A')}").bold = True
    p = doc.add_paragraph()
    p.add_run("Total Credit Summation at Current account of borrower: (Only current accounts)").bold = True
    p = doc.add_paragraph()
    p.add_run(f"BDT {data.get('credit_summation','')}").bold = True

    doc.save(output_path)


@app.route("/")
def index():
    return HTML

@app.route("/api/extract", methods=["POST"])
def api_extract():
    if "appraisal" not in request.files or "isbs" not in request.files:
        return jsonify({"error": "Both PDF files required"}), 400
    sid = str(uuid.uuid4())[:8]
    tmp = tempfile.mkdtemp()
    ap = os.path.join(tmp, f"{sid}_ap.pdf")
    ib = os.path.join(tmp, f"{sid}_is.pdf")
    request.files["appraisal"].save(ap)
    request.files["isbs"].save(ib)
    try:
        data = extract_all_data(ap, ib)
        data["_sid"] = sid
        return jsonify(data)
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        for f in [ap, ib]:
            try: os.remove(f)
            except: pass
        try: os.rmdir(tmp)
        except: pass

@app.route("/api/generate", methods=["POST"])
def api_generate():
    data = request.json
    if not data:
        return jsonify({"error": "No data"}), 400
    tmp = tempfile.mkdtemp()
    name = (data.get("business_name","") or "output").replace(" ","_")[:40]
    fn = f"Feedback_Form_{name}.docx"
    path = os.path.join(tmp, fn)
    try:
        generate_docx(data, path)
        return send_file(path, as_attachment=True, download_name=fn)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


HTML = r'''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Lender's Feedback Form Generator</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Sans:opsz,wght@9..40,300;9..40,400;9..40,500;9..40,600;9..40,700&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet">
<style>
:root{--bg:#0B0E13;--c1:#12161E;--c2:#181D28;--bd:#252C3A;--t1:#E2E8F2;--t2:#8A95AB;--dm:#555F75;--bl:#4A7BF7;--gn:#34C77B;--am:#F5A623;--rd:#E84855;--r:12px;--rs:8px}
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:'DM Sans',sans-serif;background:var(--bg);color:var(--t1);min-height:100vh}
.H{padding:28px 36px 22px;border-bottom:1px solid var(--bd);background:linear-gradient(180deg,rgba(74,123,247,.05),transparent)}
.H .r{display:flex;align-items:center;gap:14px;margin-bottom:6px}
.H .i{width:42px;height:42px;background:linear-gradient(135deg,var(--bl),#7C4DFF);border-radius:11px;display:flex;align-items:center;justify-content:center;font-size:20px;box-shadow:0 4px 18px rgba(74,123,247,.3)}
.H h1{font-size:20px;font-weight:700;letter-spacing:-.02em}
.H .s{color:var(--t2);font-size:13px;padding-left:56px;margin-top:2px}
.bg{display:inline-block;background:rgba(52,199,123,.12);color:var(--gn);font-size:10px;font-weight:700;padding:3px 10px;border-radius:20px;margin-left:8px;letter-spacing:.05em;text-transform:uppercase;vertical-align:middle}

.S{display:flex;padding:16px 36px;border-bottom:1px solid var(--bd)}
.S>div{flex:1;display:flex;align-items:center;gap:10px;padding:8px 12px;position:relative}
.S>div:not(:last-child)::after{content:"";position:absolute;right:0;top:50%;transform:translateY(-50%);width:28px;height:1px;background:var(--bd)}
.sn{width:28px;height:28px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:12px;font-weight:600;border:2px solid var(--bd);color:var(--dm);flex-shrink:0;transition:.3s}
.on .sn{background:var(--bl);border-color:var(--bl);color:#fff;box-shadow:0 0 14px rgba(74,123,247,.4)}
.ok .sn{background:var(--gn);border-color:var(--gn);color:#fff}
.st{font-size:12px;color:var(--dm);font-weight:500}.on .st{color:var(--t1)}.ok .st{color:var(--gn)}

.C{padding:28px 36px;max-width:1100px}
.ug{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:28px}
.dz{border:2px dashed var(--bd);border-radius:var(--r);padding:32px 20px;text-align:center;cursor:pointer;transition:.25s;background:var(--c1)}
.dz:hover{border-color:var(--bl);background:rgba(74,123,247,.06)}
.dz.ok{border-color:var(--gn);border-style:solid;background:rgba(52,199,123,.06)}
.dz .ic{font-size:32px;margin-bottom:10px;opacity:.7}
.dz .lb{font-size:14px;font-weight:600;margin-bottom:6px}
.dz .ht{font-size:11px;color:var(--dm)}
.dz .fn{font-family:'JetBrains Mono',monospace;font-size:12px;color:var(--gn);word-break:break-all;margin-top:4px}

.b{border:none;padding:13px 32px;border-radius:var(--rs);font-size:14px;font-weight:600;cursor:pointer;font-family:inherit;transition:.2s}
.bp{background:linear-gradient(135deg,var(--bl),#6C5CE7);color:#fff;box-shadow:0 4px 18px rgba(74,123,247,.3)}
.bp:hover:not(:disabled){transform:translateY(-1px);box-shadow:0 6px 24px rgba(74,123,247,.4)}
.bp:disabled{opacity:.35;cursor:not-allowed}
.bg2{background:linear-gradient(135deg,var(--gn),#20B2AA);color:#fff;box-shadow:0 4px 18px rgba(52,199,123,.3)}
.bg2:hover:not(:disabled){transform:translateY(-1px)}.bg2:disabled{opacity:.35;cursor:not-allowed}
.bs{background:var(--c1);color:var(--t1);border:1px solid var(--bd)!important;padding:11px 24px;border-radius:var(--rs);font-size:13px;font-weight:500;cursor:pointer;font-family:inherit}.bs:hover{background:var(--c2);border-color:var(--dm)!important}
.ac{display:flex;gap:14px;margin-top:24px;flex-wrap:wrap}

.pr{display:flex;align-items:center;gap:12px;padding:16px 20px;background:var(--c1);border:1px solid var(--bd);border-radius:var(--rs);margin-bottom:16px}
.sp{width:20px;height:20px;border:3px solid var(--bd);border-top-color:var(--bl);border-radius:50%;animation:k .8s linear infinite}
@keyframes k{to{transform:rotate(360deg)}}
.pr span{font-size:13px;color:var(--t2)}

.er{padding:14px 18px;background:rgba(232,72,85,.08);border:1px solid rgba(232,72,85,.25);border-radius:var(--rs);color:var(--rd);font-size:12px;margin-bottom:16px}

.sh{font-size:15px;font-weight:700;margin:24px 0 14px;padding-bottom:8px;border-bottom:1px solid var(--bd);display:flex;align-items:center;gap:10px}
.si{width:26px;height:26px;border-radius:7px;display:flex;align-items:center;justify-content:center;font-size:13px}

.fg{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.fd{background:var(--c1);border:1px solid var(--bd);border-radius:var(--rs);padding:12px 14px;transition:.2s}
.fd:focus-within{border-color:var(--bl)}.fd.fw{grid-column:1/-1}
.fh{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px}
.fh label{font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.05em;color:var(--t2)}
.fs{font-size:9px;padding:2px 7px;border-radius:3px;color:#fff;font-weight:700;text-transform:uppercase}
.fd input,.fd textarea{width:100%;background:var(--bg);border:1px solid var(--bd);color:var(--t1);padding:9px 11px;border-radius:6px;font-size:13px;font-family:'DM Sans',sans-serif;resize:vertical}
.fd input:focus,.fd textarea:focus{outline:none;border-color:var(--bl);box-shadow:0 0 0 3px rgba(74,123,247,.1)}

.ls{margin:18px 0}.ls h3{font-size:13px;font-weight:600;margin-bottom:10px}
.lw{overflow-x:auto;border:1px solid var(--bd);border-radius:var(--rs)}
.lt{width:100%;border-collapse:collapse;font-size:12px}
.lt th{background:var(--c1);padding:9px 6px;text-align:left;font-weight:600;color:var(--t2);font-size:10px;text-transform:uppercase;letter-spacing:.04em;border-bottom:1px solid var(--bd);white-space:nowrap}
.lt td{padding:3px;border-bottom:1px solid var(--bd)}
.lt td input{width:100%;background:var(--bg);border:1px solid transparent;color:var(--t1);padding:7px 6px;border-radius:4px;font-size:12px;font-family:'JetBrains Mono',monospace}
.lt td input:focus{outline:none;border-color:var(--bl)}
.bx{background:none;border:none;color:var(--rd);font-size:16px;cursor:pointer;opacity:.4}.bx:hover{opacity:1}
.ba{background:none;border:1px dashed var(--bd);color:var(--dm);padding:7px 18px;border-radius:5px;font-size:12px;cursor:pointer;margin-top:6px;font-family:inherit}.ba:hover{border-color:var(--bl);color:var(--bl)}

.dn{text-align:center;padding:50px 36px;background:var(--c1);border:1px solid var(--bd);border-radius:var(--r)}
.dn .di{font-size:48px;margin-bottom:16px}
.dn h2{font-size:22px;font-weight:700;margin-bottom:8px}
.dn p{color:var(--t2);font-size:14px;margin-bottom:28px;line-height:1.6}

.nt{background:rgba(74,123,247,.06);border:1px solid rgba(74,123,247,.15);border-radius:var(--rs);padding:12px 16px;font-size:12px;color:var(--t2);margin-top:16px;line-height:1.5}

.cf{background:var(--c1);border:1px solid var(--bd);border-radius:var(--r);padding:18px 20px;margin-top:24px}
.cf h3{font-size:13px;font-weight:600;margin-bottom:12px;color:var(--t2)}
.cg{display:grid;grid-template-columns:1fr 1fr;gap:6px 18px}
.cr{display:flex;align-items:center;gap:8px}
.cl{font-size:11px;color:var(--dm);width:120px;flex-shrink:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.cb{flex:1;height:6px;background:var(--bd);border-radius:3px;overflow:hidden}
.cv{height:100%;border-radius:3px;transition:width .5s}
.cp{font-size:10px;color:var(--dm);width:28px;text-align:right;font-family:'JetBrains Mono',monospace}

[hidden]{display:none!important}
@media(max-width:700px){.ug,.fg,.cg{grid-template-columns:1fr}.C{padding:18px 14px}.H{padding:18px 14px 14px}.S{padding:10px 14px}.H .s{padding-left:0}}
</style>
</head>
<body>
<div class="H"><div class="r"><div class="i">📋</div><h1>Lender's Feedback Form Generator<span class="bg">Server-Side Processing</span></h1></div><div class="s">Upload Appraisal & ISBS PDFs → Review extracted data → Download completed DOCX. Processing runs on the server using pdfplumber.</div></div>

<div class="S" id="SB"></div>
<div class="C">
<div id="E" class="er" hidden></div>
<div id="V1"></div>
<div id="V2" hidden></div>
<div id="V3" hidden></div>
</div>

<script>
const FM={business_name:{l:"Business Name",s:"Appraisal",g:"general"},address:{l:"Address",s:"Appraisal",g:"general"},key_person:{l:"Name of Key Person",s:"Appraisal",g:"general"},contact_number:{l:"Contact Number",s:"Appraisal",g:"general"},ownership_type:{l:"Ownership Type",s:"Appraisal",g:"general"},rm_name:{l:"RM Name",s:"Appraisal",g:"general"},rm_contact:{l:"RM Contact Number",s:"Manual",g:"general"},background:{l:"Background",s:"Appraisal",g:"business"},major_suppliers:{l:"Major Suppliers",s:"Appraisal",g:"business"},major_clients:{l:"Major Clients",s:"Appraisal",g:"business"},sales_revenue:{l:"Sales Revenue",s:"ISBS",g:"financial"},inventory:{l:"Inventory",s:"ISBS",g:"financial"},ar:{l:"A/R",s:"ISBS",g:"financial"},ap:{l:"A/P",s:"ISBS",g:"financial"},gp_pct:{l:"GP (%)",s:"ISBS",g:"financial"},np_pct:{l:"NP (%)",s:"ISBS",g:"financial"},import_export:{l:"Export & Import Performance",s:"Appraisal",g:"other"},credit_summation:{l:"Total Credit Summation",s:"Appraisal",g:"other"}};
let D=null,step=1;
const $=id=>document.getElementById(id);
const sc=s=>s==='Appraisal'?'#4A7BF7':s==='ISBS'?'#34C77B':'#F5A623';

function setStep(n){step=n;['V1','V2','V3'].forEach((v,i)=>$(v).hidden=i+1!==n);renderSteps();}
function renderSteps(){
  $('SB').innerHTML=[{n:1,t:'Upload PDFs'},{n:2,t:'Review & Edit'},{n:3,t:'Download'}].map(s=>`<div class="${step===s.n?'on':step>s.n?'ok':''}"><div class="sn">${step>s.n?'✓':s.n}</div><div class="st">${s.t}</div></div>`).join('');
}
function err(m){if(m){$('E').textContent=m;$('E').hidden=false}else $('E').hidden=true}

function initStep1(){
  $('V1').innerHTML=`
  <div class="ug">
    <div class="dz" id="d1" onclick="$('f1').click()"><input type="file" id="f1" accept=".pdf" hidden><div class="ic">🏦</div><div class="lb">Appraisal PDF</div><div class="ht" id="h1">Drop PDF here or click to browse</div></div>
    <div class="dz" id="d2" onclick="$('f2').click()"><input type="file" id="f2" accept=".pdf" hidden><div class="ic">📊</div><div class="lb">ISBS PDF</div><div class="ht" id="h2">Drop PDF here or click to browse</div></div>
  </div>
  <div id="PB" class="pr" hidden><div class="sp"></div><span id="PT"></span></div>
  <div class="ac"><button class="b bp" id="BE" disabled onclick="doExtract()">Extract Data from PDFs</button></div>
  <div class="nt"><strong>How it works:</strong> Your PDFs are uploaded to the server and processed using pdfplumber (Python) — the exact same extraction engine as the desktop tool. The extracted data is sent back for your review before generating the DOCX.</div>`;

  ['f1','f2'].forEach((id,i)=>{
    $(id).addEventListener('change',function(){
      const f=this.files[0];if(!f)return;
      const d=$('d'+(i+1));d.classList.add('ok');
      $('h'+(i+1)).innerHTML=`<div class="fn">${f.name} (${(f.size/1024).toFixed(0)} KB)</div>`;
      $('BE').disabled=!($('f1').files[0]&&$('f2').files[0]);
    });
  });

  ['d1','d2'].forEach((id,i)=>{
    const dz=$(id);
    dz.addEventListener('dragover',e=>{e.preventDefault();dz.style.borderColor='var(--bl)'});
    dz.addEventListener('dragleave',()=>dz.style.borderColor='');
    dz.addEventListener('drop',e=>{
      e.preventDefault();dz.style.borderColor='';
      const dt=new DataTransfer();dt.items.add(e.dataTransfer.files[0]);
      $('f'+(i+1)).files=dt.files;$('f'+(i+1)).dispatchEvent(new Event('change'));
    });
  });
}

async function doExtract(){
  $('BE').disabled=true;$('BE').textContent='Extracting...';err(null);
  $('PB').hidden=false;$('PT').textContent='Uploading and processing PDFs...';
  const fd=new FormData();
  fd.append('appraisal',$('f1').files[0]);fd.append('isbs',$('f2').files[0]);
  try{
    const r=await fetch('/api/extract',{method:'POST',body:fd});
    const j=await r.json();if(j.error)throw new Error(j.error);
    D=j;setStep(2);renderStep2();
  }catch(e){err(e.message)}
  finally{$('BE').disabled=false;$('BE').textContent='Extract Data from PDFs';$('PB').hidden=true}
}

async function doGen(){
  err(null);
  try{
    const r=await fetch('/api/generate',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(D)});
    if(!r.ok){const e=await r.json();throw new Error(e.error||'Failed')}
    const b=await r.blob(),u=URL.createObjectURL(b),a=document.createElement('a');
    a.href=u;a.download=`Feedback_Form_${(D.business_name||'output').replace(/[^a-zA-Z0-9]/g,'_')}.docx`;
    document.body.appendChild(a);a.click();document.body.removeChild(a);URL.revokeObjectURL(u);
    setStep(3);renderStep3();
  }catch(e){err(e.message)}
}

function resetAll(){D=null;setStep(1);initStep1();err(null)}

function renderStep2(){
  const secs=[
    {k:'general',i:'🏢',t:'General Information',c:'rgba(74,123,247,.1)',tc:'var(--bl)'},
    {k:'business',i:'📝',t:'Business Dynamics',c:'rgba(52,199,123,.1)',tc:'var(--gn)'},
    {k:'financial',i:'💰',t:'Financial Information',c:'rgba(245,166,35,.1)',tc:'var(--am)'},
    {k:'other',i:'📌',t:'Other Information',c:'rgba(74,123,247,.1)',tc:'var(--bl)'}
  ];
  let h='';
  secs.forEach(s=>{
    h+=`<div class="sh"><span class="si" style="background:${s.c};color:${s.tc}">${s.i}</span>${s.t}</div><div class="fg">`;
    Object.entries(FM).filter(([,m])=>m.g===s.k).forEach(([k,m])=>{
      const long=['background','major_suppliers','major_clients'].includes(k);
      const v=(D[k]||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/"/g,'&quot;');
      h+=`<div class="fd${long?' fw':''}"><div class="fh"><label>${m.l}</label><span class="fs" style="background:${sc(m.s)}">${m.s}</span></div>`;
      if(long)h+=`<textarea data-k="${k}" rows="${k==='background'?6:3}">${D[k]||''}</textarea>`;
      else h+=`<input data-k="${k}" value="${v}">`;
      h+=`</div>`;
    });
    h+=`</div>`;
  });

  h+=`<div class="sh"><span class="si" style="background:rgba(232,72,85,.08);color:var(--rd)">🏛️</span>Liability Performance</div>`;
  h+=ltHTML('Long Term Liability position at Banks/FIs','long_term_liabilities',['bank_name','facility_type','limit','outstanding','emi','tenure','repayment_status'],['Bank','Facility','Limit','Outstanding','EMI','Tenure','Status']);
  h+=ltHTML('Short Term liability Position at Banks/FIs','short_term_liabilities',['bank_name','facility_type','limit','outstanding','recycle_times','expiry_date','repayment_status'],['Bank','Facility','Limit','Outstanding','Recycle','Expiry','Status']);

  if(D.confidence){
    h+=`<div class="cf"><h3>Extraction Confidence</h3><div class="cg">`;
    Object.entries(D.confidence).sort((a,b)=>b[1]-a[1]).forEach(([k,v])=>{
      const c=v>=.8?'var(--gn)':v>=.5?'var(--am)':'var(--rd)';
      h+=`<div class="cr"><span class="cl">${FM[k]?.l||k}</span><div class="cb"><div class="cv" style="width:${v*100}%;background:${c}"></div></div><span class="cp">${(v*100).toFixed(0)}%</span></div>`;
    });
    h+=`</div></div>`;
  }
  h+=`<div class="ac"><button class="b bg2" onclick="doGen()">Generate DOCX</button><button class="b bs" onclick="setStep(1);initStep1()">← Back</button></div>`;
  $('V2').innerHTML=h;

  $('V2').querySelectorAll('[data-k]').forEach(el=>el.addEventListener('input',()=>D[el.dataset.k]=el.value));
  $('V2').querySelectorAll('.lt [data-a]').forEach(el=>el.addEventListener('input',()=>D[el.dataset.a][+el.dataset.r][el.dataset.c]=el.value));
}

function ltHTML(title,ak,cols,hdrs){
  const d=D[ak]||[];
  let h=`<div class="ls"><h3>${title}</h3><div class="lw"><table class="lt"><thead><tr>${hdrs.map(x=>`<th>${x}</th>`).join('')}<th></th></tr></thead><tbody>`;
  d.forEach((row,ri)=>{
    h+=`<tr>${cols.map(c=>`<td><input data-a="${ak}" data-r="${ri}" data-c="${c}" value="${(row[c]||'').replace(/"/g,'&quot;')}"></td>`).join('')}<td><button class="bx" onclick="D['${ak}'].splice(${ri},1);renderStep2()">×</button></td></tr>`;
  });
  h+=`</tbody></table></div><button class="ba" onclick="addLR('${ak}','${cols.join(',')}')">+ Add Row</button></div>`;
  return h;
}

function addLR(ak,cs){const r={};cs.split(',').forEach(c=>r[c]=c==='repayment_status'?'Regular':'');if(!D[ak])D[ak]=[];D[ak].push(r);renderStep2()}

function renderStep3(){
  $('V3').innerHTML=`<div class="dn"><div class="di">✅</div><h2>Feedback Form Generated!</h2><p>Your completed DOCX has been downloaded.<br>Please review and fill any remaining blanks (RM Contact Number, Expiry Dates).</p><div class="ac" style="justify-content:center"><button class="b bg2" onclick="doGen()">Download Again</button><button class="b bs" onclick="resetAll()">Process Another Set</button></div></div>`;
}

renderSteps();initStep1();
</script>
</body>
</html>'''


if __name__ == "__main__":
    print("\n" + "=" * 56)
    print("  LENDER FEEDBACK FORM GENERATOR")
    print("=" * 56)
    print(f"\n  Open: http://localhost:5000\n")
    app.run(host="0.0.0.0", port=5000, debug=False)
