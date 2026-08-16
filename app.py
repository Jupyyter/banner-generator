import os
import re
import time
import threading
import webbrowser
import base64
import io
import requests
from datetime import datetime
from urllib.parse import urljoin, urlparse
from bs4 import BeautifulSoup
from flask import Flask, request, render_template_string, send_from_directory, jsonify
import openpyxl
from curl_cffi import requests as curl_req
from PIL import Image, ImageOps

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ==========================================
# Initialize the session GLOBALLY so cookies 
# and progression carry over across multiple links and retries!
# ==========================================
scraper_session = curl_req.Session(impersonate="chrome120")

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Banner Generator</title>
    <style>
        :root {
            --bg-main: #1e1e1e;
            --bg-panel: #252526;
            --bg-light: #2d2d2d;
            --border: #454545;
            --text-main: #cccccc;
            --text-muted: #858585;
            --accent: #0e639c;
            --accent-hover: #1177bb;
            --success: #89d185;
            --warning: #cca700;
            --error: #f14c4c;
            --purple: #9b59b6;
            --link: #3794ff;
        }

        body { font-family: 'Segoe UI', Consolas, Tahoma, sans-serif; background: var(--bg-main); color: var(--text-main); margin: 0; padding: 20px; }
        .container { max-width: 1200px; margin: 20px auto; }
        
        h2 { text-align: center; color: #ffffff; font-weight: 400; letter-spacing: 1px; margin-bottom: 5px;}
        .subtitle { text-align: center; color: var(--text-muted); font-size: 14px; margin-bottom: 30px; }
        
        /* API Keys Section Styles */
        .api-keys-section { background: var(--bg-panel); border: 1px solid var(--border); border-radius: 6px; padding: 20px; margin-bottom: 20px; }
        .input-group { margin-bottom: 10px; text-align: left; }
        .input-group label { display: block; font-size: 13px; color: var(--text-muted); margin-bottom: 5px; font-weight: 600;}
        .input-group input { width: 100%; padding: 10px; background: var(--bg-main); border: 1px solid var(--border); color: #fff; border-radius: 4px; box-sizing: border-box; font-family: monospace;}
        .input-group input:focus { border-color: var(--accent); outline: none; }

        .upload-section { background: var(--bg-panel); border: 1px solid var(--border); border-radius: 6px; padding: 30px; text-align: center; box-shadow: 0 4px 6px rgba(0,0,0,0.3); margin-bottom: 20px; }
        
        .file-drop-area { 
            position: relative; display: flex; align-items: center; justify-content: center; 
            width: 100%; height: 120px; border: 2px dashed var(--border); border-radius: 6px; 
            background: var(--bg-main); cursor: pointer; margin-bottom: 20px; margin-top: 10px;
        }
        
        .file-drop-area.selected { background: var(--purple); border: 2px solid var(--purple); }
        .file-msg { font-size: 16px; color: var(--text-muted); pointer-events: none; }
        .file-msg.selected { color: #ffffff; font-weight: bold; font-size: 17px; }
        .file-input { position: absolute; left: 0; top: 0; height: 100%; width: 100%; cursor: pointer; opacity: 0; }
        
        button.start-btn { width: 100%; padding: 14px; background: var(--accent); color: white; border: none; font-size: 16px; border-radius: 4px; cursor: pointer; font-weight: 600; transition: background 0.2s; letter-spacing: 0.5px;}
        button.start-btn:hover:not(:disabled) { background: var(--accent-hover); }
        button.start-btn:disabled { opacity: 0.6; cursor: not-allowed; }
        
        .error-banner { color: var(--error); background: rgba(241, 76, 76, 0.1); padding: 15px; border-radius: 4px; border: 1px solid var(--error); margin-bottom: 20px; text-align: center; }
        
        .company-section { background: var(--bg-panel); border-radius: 8px; padding: 20px; margin-bottom: 30px; box-shadow: 0 4px 8px rgba(0,0,0,0.2); border: 1px solid var(--border);}
        .company-section h3 { margin-top: 0; color: #ffffff; border-bottom: 2px solid var(--accent); padding-bottom: 10px; font-size: 22px;}
        
        .brand-section { background: var(--bg-light); border-radius: 6px; padding: 15px; margin-bottom: 20px; border: 1px solid var(--border); }
        .brand-header { font-size: 18px; color: var(--text-main); margin-top: 0; margin-bottom: 15px; border-bottom: 1px solid var(--border); padding-bottom: 10px; }

        .banner-section { background: var(--bg-main); border-radius: 6px; padding: 15px; margin-bottom: 15px; border: 1px solid var(--border);}
        .banner-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 15px; padding-bottom: 10px; border-bottom: 1px dashed var(--border);}
        .banner-header h4 { margin: 0; color: #d7ba7d; font-size: 16px; }
        
        .btn-generate { background: var(--purple); color: white; border: none; padding: 8px 16px; border-radius: 4px; cursor: pointer; font-weight: bold; font-size: 14px; transition: 0.2s;}
        .btn-generate:hover:not(:disabled) { background: #af73c9; }
        .btn-generate:disabled { opacity: 0.6; cursor: not-allowed; }
        
        .results-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(200px, 1fr)); gap: 15px; }
        .result-card { background: var(--bg-panel); border: 1px solid var(--border); padding: 10px; border-radius: 6px; text-align: center; display: flex; flex-direction: column; justify-content: space-between; }
        .result-card img { max-width: 100%; height: auto; max-height: 150px; border-radius: 4px; object-fit: contain; margin-bottom: 10px; background: #ffffff; padding: 5px; box-sizing: border-box;}
        
        .link-text { font-size: 12px; margin-top: 5px; }
        .link-text a { color: var(--link); text-decoration: none; }
        .link-text a:hover { text-decoration: underline; }
        
        .error-text { font-size: 13px; color: var(--error); font-weight: bold; }
        .warning-text { font-size: 13px; color: var(--warning); font-weight: bold; }
        .status-indicator { font-size: 12px; color: var(--text-muted); margin: 10px 0; }
        
        .progress-container { margin-bottom: 20px; background: var(--bg-panel); padding: 20px; border-radius: 6px; border: 1px solid var(--border); }
        .progress-bar { width: 100%; background-color: var(--bg-main); border-radius: 4px; overflow: hidden; margin-top: 15px; height: 8px; }
        .progress-fill { height: 100%; background-color: var(--accent); width: 0%; transition: width 0.3s ease; }
        
        .header-flex { display: flex; justify-content: space-between; align-items: center; margin-bottom: 5px; }
        .status-text { font-weight: bold; font-size: 15px; color: var(--text-main); margin-right: 20px; }
        
        .btn-stop { background: transparent; color: var(--error); border: 2px solid var(--error); border-radius: 4px; padding: 8px 24px; font-size: 13px; font-weight: bold; cursor: pointer; transition: 0.2s;}
        .btn-stop:hover { background: var(--error); color: white; }
        .loading-spinner { color: var(--accent); font-weight: bold; margin: 15px 0; display: block;}

        .banner-results-container {
            display: flex;
            flex-direction: column;
            gap: 20px;
            margin: 15px 0 25px 0;
            background: #000;
            padding: 20px;
            border-radius: 6px;
            border: 1px dashed var(--border);
        }
        .banner-res-item { text-align: center; }
        .banner-res-item h5 { margin: 0 0 8px 0; color: #d7ba7d; font-size: 14px; text-transform: uppercase; letter-spacing: 1px;}
        .banner-res-item img { max-width: 100%; border-radius: 4px; }
    </style>
</head>
<body>
    <div class="container">
        <h2>Banner Generator</h2>
        <div class="subtitle">OpenAI Generation + AI Bound-Box + Stability AI Native Outpainting</div>
        
        <!-- API KEYS SECTION -->
        <div class="api-keys-section">
            <div style="display: flex; gap: 15px; flex-wrap: wrap;">
                <div class="input-group" style="flex: 1; min-width: 250px;">
                    <label>OpenAI API Key</label>
                    <input type="password" id="openai-key" placeholder="sk-proj-...">
                </div>
                <div class="input-group" style="flex: 1; min-width: 250px;">
                    <label>Stability API Key</label>
                    <input type="password" id="stability-key" placeholder="sk-...">
                </div>
            </div>
            <div style="text-align: right; margin-top: 10px;">
                <span id="keys-status" style="margin-right: 15px; font-size: 13px; font-weight: bold;"></span>
                <button class="btn-generate" onclick="saveKeys()" type="button" style="background: var(--accent);">Save Keys to Browser</button>
            </div>
        </div>

        <script>
            // Load keys from local storage on page load
            document.addEventListener("DOMContentLoaded", () => {
                if(localStorage.getItem('openai_key')) {
                    document.getElementById('openai-key').value = localStorage.getItem('openai_key');
                }
                if(localStorage.getItem('stability_key')) {
                    document.getElementById('stability-key').value = localStorage.getItem('stability_key');
                }
            });

            function saveKeys() {
                localStorage.setItem('openai_key', document.getElementById('openai-key').value.trim());
                localStorage.setItem('stability_key', document.getElementById('stability-key').value.trim());
                const status = document.getElementById('keys-status');
                status.innerText = "Keys saved securely.";
                status.style.color = "var(--success)";
                setTimeout(() => status.innerText = "", 3000);
            }
        </script>

        {% if error_msg %}
            <div class="error-banner">{{ error_msg }}</div>
        {% endif %}

        {% if not tasks %}
            <div class="upload-section">
                <form method="POST" enctype="multipart/form-data">
                    <div class="file-drop-area" id="file-drop-area">
                        <span class="file-msg" id="file-msg">Click to browse or drag .xlsx file here</span>
                        <input class="file-input" type="file" name="excel_file" id="excel-file" accept=".xlsx" required>
                    </div>
                    <button class="start-btn" type="submit">Start Processing</button>
                </form>
            </div>
            <script>
                const fileInput = document.getElementById('excel-file');
                const fileMsg = document.getElementById('file-msg');
                const dropArea = document.getElementById('file-drop-area');
                fileInput.addEventListener('change', () => {
                    if(fileInput.files.length > 0) {
                        fileMsg.textContent = fileInput.files[0].name;
                        fileMsg.classList.add('selected');
                        dropArea.classList.add('selected');
                    } else {
                        fileMsg.textContent = "Click to browse or drag .xlsx file here";
                        fileMsg.classList.remove('selected');
                        dropArea.classList.remove('selected');
                    }
                });
            </script>
        {% else %}
            <div class="progress-container">
                <div class="header-flex">
                    <div class="status-text" id="status-text">Warming up worker...</div>
                    <button id="stop-btn" class="btn-stop">STOP</button>
                </div>
                <div class="progress-bar"><div class="progress-fill" id="progress-fill"></div></div>
            </div>

            <div id="hierarchy-container"></div>

            <script>
                const tasks = {{ tasks|tojson }};
                const PROMPT_TEXT = `Creează un vizual de produs foarte clean, premium, tip reclamă de cosmetice / beauty editorial, folosind EXACT produsele încărcate de mine ca referință. IMPORTANT: nu modifica sub nicio formă ambalajele produselor. Păstrează exact forma, proporțiile, capacele, culorile, logo-urile, fonturile, textele, liniile grafice, ilustrațiile și toate detaliile de pe etichetă. Nu recrea și nu redesena produsele — doar integrează-le în scenă. Aranjează produsele creativ și elegant, nu neapărat perfect aliniate, dar păstrează o compoziție aerisită și echilibrată. Produsele trebuie să fie clar vizibile și să rămână elementul principal al imaginii. Fundal curat, minimalist, în nuanțe care se potrivesc cromatic cu ambalajele. Aspect luminos, glossy, foarte premium, cu reflexii fine, highlights de studio și umbre naturale, corecte. Fără elemente decorative inutile. Dacă adaugi props, acestea trebuie să fie foarte puține, discrete și integrate natural, fără să aglomereze vizualul și fără să acopere produsele. Lasă suficient spațiu negativ în jurul produselor pentru text. Nu adăuga text suplimentar în imagine. Stil: luxury cosmetic campaign, editorial beauty photography, glossy magazine ad, sophisticated studio lighting, realistic product photography, premium commercial finish.

SARCINĂ CRITICĂ PENTRU COMPUNERE: La final, desenează OBLIGATORIU un chenar dreptunghiular subțire (un bounding box / border doar din contur) de culoare VERDE NEON STRĂLUCITOR care să înconjoare perfect întregul grup de produse. Nu acoperi produsele, doar trage acest contur verde neon în jurul lor. Acesta ne este necesar pentru a decupa imaginea.`;

                const hierarchy = {};
                tasks.forEach((task, index) => {
                    if (!hierarchy[task.retailer]) hierarchy[task.retailer] = {};
                    if (!hierarchy[task.retailer][task.brand]) hierarchy[task.retailer][task.brand] = {};
                    if (!hierarchy[task.retailer][task.brand][task.banner]) hierarchy[task.retailer][task.brand][task.banner] = [];
                    hierarchy[task.retailer][task.brand][task.banner].push(index);
                });

                const container = document.getElementById('hierarchy-container');
                function safeId(str) { return btoa(encodeURIComponent(str)).replace(/[^a-zA-Z0-9]/g, ''); }

                for (const ret in hierarchy) {
                    let html = `<div class="company-section"><h3>Retailer: ${ret}</h3>`;
                    
                    for (const br in hierarchy[ret]) {
                        html += `<div class="brand-section">
                                    <h4 class="brand-header">Brand: ${br}</h4>`;
                                    
                        for (const ban in hierarchy[ret][br]) {
                            const firstTaskIdx = hierarchy[ret][br][ban][0];
                            const sessionDir = tasks[firstTaskIdx].session_dir;
                            const uniqueId = safeId(ret + br + ban);
                            
                            html += `
                            <div class="banner-section">
                                <div class="banner-header">
                                    <h4>Banner: ${ban}</h4>
                                    <button class="btn-generate" id="btn-gen-${uniqueId}" onclick="generateBanner('${ret.replace(/'/g, "\\'")}', '${br.replace(/'/g, "\\'")}', '${ban.replace(/'/g, "\\'")}', '${sessionDir}', 'img-gen-${uniqueId}', 'btn-gen-${uniqueId}')">Generate AI Banner</button>
                                </div>
                                <div id="img-gen-${uniqueId}" style="display:none;"></div>
                                <div class="results-grid">`;
                                
                            hierarchy[ret][br][ban].forEach(idx => {
                                html += `
                                    <div class="result-card" id="card-${idx}">
                                        <div class="status-indicator">Waiting in queue...</div>
                                        <div class="link-text"><a href="${tasks[idx].url}" target="_blank">Original Link</a></div>
                                    </div>
                                `;
                            });
                            html += `</div></div>`;
                        }
                        html += `</div>`;
                    }
                    html += `</div>`;
                    container.innerHTML += html;
                }

                async function generateBanner(retailer, brand, banner, session_dir, imgContainerId, btnId) {
                    const btn = document.getElementById(btnId);
                    const imgContainer = document.getElementById(imgContainerId);
                    
                    // Fetch keys directly from inputs (which were loaded from localStorage)
                    const openaiKey = document.getElementById('openai-key').value.trim();
                    const stabilityKey = document.getElementById('stability-key').value.trim();

                    if (!openaiKey || !stabilityKey) {
                        alert("Please enter both OpenAI and Stability API keys at the top of the page first.");
                        return;
                    }
                    
                    btn.disabled = true;
                    btn.innerText = "Generating...";
                    imgContainer.style.display = 'block';
                    imgContainer.innerHTML = "<span class='loading-spinner'>Calling OpenAI & Stability APIs... this takes ~40s</span>";

                    let formData = new FormData();
                    formData.append('retailer', retailer);
                    formData.append('brand', brand);
                    formData.append('banner', banner);
                    formData.append('session_dir', session_dir);
                    formData.append('prompt', PROMPT_TEXT);
                    formData.append('openai_key', openaiKey);
                    formData.append('stability_key', stabilityKey);

                    try {
                        let res = await fetch('/generate_banner', { method: 'POST', body: formData });
                        let result = await res.json();
                        
                        if (result.success) {
                            let t = new Date().getTime();
                            imgContainer.innerHTML = `
                                <div class="banner-results-container">
                                    <div class="banner-res-item">
                                        <h5>1024 x 1024 (Original)</h5>
                                        <img src="/downloads/${result.images['1024x1024']}?t=${t}" style="max-height: 250px; object-fit: contain;">
                                    </div>
                                    <hr style="border-color: #333; width: 100%; margin: 10px 0;">
                                    <div class="banner-res-item">
                                        <h5>1300 x 300</h5>
                                        <img src="/downloads/${result.images['1300x300']}?t=${t}">
                                    </div>
                                    <hr style="border-color: #333; width: 100%; margin: 10px 0;">
                                    <div class="banner-res-item">
                                        <h5>418 x 567</h5>
                                        <img src="/downloads/${result.images['418x567']}?t=${t}" style="max-height: 400px; object-fit: contain;">
                                    </div>
                                </div>
                            `;
                            btn.innerText = "Generated Successfully";
                        } else {
                            imgContainer.innerHTML = `<span class="error-text">API Error: ${result.error}</span>`;
                            btn.disabled = false;
                            btn.innerText = "Try Again";
                        }
                    } catch (e) {
                        imgContainer.innerHTML = `<span class="error-text">Request failed to reach server.</span>`;
                        btn.disabled = false;
                        btn.innerText = "Try Again";
                    }
                }

                let currentIndex = 0;
                let completedCount = 0;
                let isStopped = false; 
                const MAX_RETRIES = 5; 

                document.getElementById('stop-btn').addEventListener('click', () => {
                    isStopped = true;
                    document.getElementById('status-text').innerHTML = "<span style='color: var(--error);'>Processing Stopped by User.</span>";
                    document.getElementById('stop-btn').style.display = 'none';
                });

                async function startWorkers() {
                    processNext();
                }

                async function processNext() {
                    if (isStopped || currentIndex >= tasks.length) return; 

                    const index = currentIndex++;
                    const task = tasks[index];
                    const indicator = document.querySelector(`#card-${index} .status-indicator`);

                    for (let attempt = 1; attempt <= MAX_RETRIES; attempt++) {
                        if (isStopped) {
                            indicator.outerHTML = `<div class="error-text">Stopped</div>`;
                            return;
                        }

                        indicator.innerHTML = `<span class='loading-spinner'>Downloading... ${attempt > 1 ? '(Retry '+attempt+')' : ''}</span>`;
                        
                        try {
                            let formData = new FormData();
                            formData.append('url', task.url);
                            formData.append('retailer', task.retailer);
                            formData.append('brand', task.brand);
                            formData.append('banner', task.banner);
                            formData.append('session_dir', task.session_dir);
                            formData.append('index', index);

                            let response = await fetch('/download_single', { method: 'POST', body: formData });
                            let result = await response.json();

                            if (result.success) {
                                indicator.outerHTML = `<img src="/downloads/${result.image_path}" alt="Product">`;
                                break; 
                            } else if (result.error.includes("Rate Limited") || result.error.includes("Bot Blocked")) {
                                if (attempt === MAX_RETRIES) {
                                    indicator.outerHTML = `<div class="error-text">Failed: Protected (Session Failed)</div>`;
                                    break;
                                }
                                let waitTime = attempt * 8000; 
                                indicator.innerHTML = `<span class='warning-text'>Security check! Retrying in ${waitTime/1000}s...</span>`;
                                await new Promise(r => setTimeout(r, waitTime));
                            } else {
                                indicator.outerHTML = `<div class="error-text">Failed: ${result.error}</div>`;
                                break; 
                            }
                        } catch (e) {
                            indicator.outerHTML = `<div class="error-text">Connection issue.</div>`;
                            break;
                        }
                    }

                    completedCount++;
                    updateUI();

                    if (completedCount >= tasks.length && !isStopped) {
                        document.getElementById('status-text').innerHTML = "<span style='color: var(--success);'>Complete! Check your folders.</span>";
                        document.getElementById('stop-btn').style.display = 'none';
                    } else if (currentIndex < tasks.length && !isStopped) {
                        let baseDelay = Math.floor(Math.random() * (6000 - 3000 + 1)) + 3000;
                        setTimeout(processNext, baseDelay);
                    }
                }

                function updateUI() {
                    if(isStopped) return;
                    let percentage = (completedCount / tasks.length) * 100;
                    document.getElementById('progress-fill').style.width = percentage + '%';
                    if (completedCount < tasks.length) {
                        document.getElementById('status-text').innerText = `Processed ${completedCount} of ${tasks.length}...`;
                    }
                }

                window.onload = () => { setTimeout(startWorkers, 1500); };
            </script>
        {% endif %}
    </div>
</body>
</html>
"""

def sanitize_filename(name):
    if not name: return "Unknown"
    name = str(name).strip()
    name = re.sub(r'[\\/*?:"<>|]', "", name)
    return name[:100]

def find_main_image_url(soup, base_url):
    main_area = soup.find('main') or soup.find(id=lambda x: x and 'main' in x.lower()) or soup.find(class_=lambda x: x and 'main' in x.lower()) or soup
    for img in main_area.find_all('img'):
        src = img.get('src')
        srcset = img.get('srcset') or img.get('data-srcset')
        if srcset:
            parts = srcset.split(',')
            last_part = parts[-1].strip().split(' ')[0]
            if last_part and not last_part.startswith('data:image'): src = last_part
        data_src = img.get('data-src') or img.get('data-original')
        if data_src and not data_src.startswith('data:image'): src = data_src
        if not src or src.startswith('data:image'): continue
        if any(keyword in src.lower() for keyword in ['.svg', '.gif', 'logo', 'icon', 'spinner', 'badge']): continue
        if src.startswith('//'): return 'https:' + src
        elif src.startswith('/'): return urljoin(base_url, src)
        return src
    og_img = soup.find('meta', property='og:image')
    if og_img and og_img.get('content'):
        src = og_img['content']
        return 'https:' + src if src.startswith('//') else src
    return None

@app.route('/', methods=['GET', 'POST'])
def index():
    error_msg = None
    tasks = []
    
    if request.method == 'POST':
        if 'excel_file' not in request.files:
            error_msg = "No file uploaded."
        else:
            file = request.files['excel_file']
            if file and file.filename.endswith('.xlsx'):
                try:
                    wb = openpyxl.load_workbook(file, data_only=True)
                    ws = wb.active
                    session_dir = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
                    
                    current_retailer = "Unknown_Retailer"
                    current_brand = "Unknown_Brand"
                    current_banner_folder = "1. Unknown_Banner"
                    box_counter = 0
                    
                    # Read columns up to H (index 8)
                    for row in ws.iter_rows(min_col=1, max_col=8):
                        cell_retailer = row[1] # Column B
                        cell_brand = row[2]    # Column C
                        cell_banner = row[3]   # Column D
                        cell_link = row[7]     # Column H
                        
                        if cell_retailer and cell_retailer.value and str(cell_retailer.value).strip():
                            current_retailer = sanitize_filename(str(cell_retailer.value).strip())
                            
                        if cell_brand and cell_brand.value and str(cell_brand.value).strip():
                            current_brand = sanitize_filename(str(cell_brand.value).strip())
                            
                        if cell_banner and cell_banner.value and str(cell_banner.value).strip():
                            box_counter += 1
                            raw_banner = str(cell_banner.value).strip()
                            if '\n' in raw_banner: raw_banner = raw_banner.split('\n')[0]
                            if ':' in raw_banner:
                                parts = raw_banner.split(':', 1)
                                if len(parts[0]) < 60: raw_banner = parts[0]
                            current_banner_folder = f"{box_counter}. {sanitize_filename(raw_banner.strip())}"
                            
                        urls = []
                        # Look for embedded hyperlink first
                        if cell_link and cell_link.hyperlink and cell_link.hyperlink.target:
                            target = str(cell_link.hyperlink.target).strip()
                            if target.startswith('http'): 
                                urls.append(target)
                        
                        # Look for raw text strings (split by any whitespace or newline to get ALL links in the cell)
                        if cell_link and cell_link.value:
                            val = str(cell_link.value)
                            for chunk in val.split():
                                chunk = chunk.strip()
                                if chunk.startswith('http') and chunk not in urls:
                                    urls.append(chunk)
                                
                        for u in urls:
                            tasks.append({
                                'url': u, 
                                'retailer': current_retailer, 
                                'brand': current_brand, 
                                'banner': current_banner_folder, 
                                'session_dir': session_dir
                            })
                            
                    if not tasks: error_msg = "No valid links found in Column H."
                except Exception as e: error_msg = f"Error reading Excel file: {str(e)}"
            else: error_msg = "Invalid file format. Please upload an .xlsx file."
                
    return render_template_string(HTML_TEMPLATE, tasks=tasks, error_msg=error_msg)

@app.route('/download_single', methods=['POST'])
def download_single():
    url = request.form.get('url')
    retailer = request.form.get('retailer')
    brand = request.form.get('brand')
    banner = request.form.get('banner')
    session_dir = request.form.get('session_dir')
    index = request.form.get('index', '0')
    
    try:
        headers = {
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
            "Accept-Language": "en-US,en;q=0.5",
            "Upgrade-Insecure-Requests": "1",
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "none",
            "Sec-Fetch-User": "?1",
        }
        
        response = scraper_session.get(url, headers=headers, timeout=20)
        
        if response.status_code == 429: 
            return jsonify({"success": False, "error": "Rate Limited!"})
        elif response.status_code in [403, 401]: 
            return jsonify({"success": False, "error": "Bot Blocked (403)."})
    except: 
        return jsonify({"success": False, "error": "Connection refused."})

    soup = BeautifulSoup(response.text, 'html.parser')
    img_url = find_main_image_url(soup, url)
    if not img_url: 
        return jsonify({"success": False, "error": "No image found."})

    try:
        img_headers = {
            "Referer": url,
            "Accept": "image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8"
        }
        
        img_response = scraper_session.get(img_url, headers=img_headers, timeout=20)
        
        if img_response.status_code == 429: 
            return jsonify({"success": False, "error": "Rate Limited!"})
        elif img_response.status_code in [403, 401]: 
            return jsonify({"success": False, "error": "Bot Blocked (403) on Image."})
        
        parsed_url = urlparse(img_url)
        ext = os.path.splitext(parsed_url.path)[1]
        if not ext or len(ext) > 5: ext = '.jpg'
        
        target_dir = os.path.join(BASE_DIR, session_dir, retailer, brand, banner)
        os.makedirs(target_dir, exist_ok=True)
        
        filename = f"product_{index}{ext}"
        filepath = os.path.join(target_dir, filename)
        
        with open(filepath, 'wb') as f: 
            f.write(img_response.content)
            
        return jsonify({"success": True, "image_path": f"{session_dir}/{retailer}/{brand}/{banner}/{filename}"})
    except: 
        return jsonify({"success": False, "error": "Failed to save file."})

@app.route('/generate_banner', methods=['POST'])
def generate_banner():
    api_key = request.form.get('openai_key')
    stability_key = request.form.get('stability_key')
    
    retailer = request.form.get('retailer')
    brand = request.form.get('brand')
    banner = request.form.get('banner')
    session_dir = request.form.get('session_dir')
    prompt = request.form.get('prompt')

    if not api_key: 
        return jsonify({"success": False, "error": "OpenAI API Key is missing. Please enter it at the top of the page."})
    
    if not stability_key: 
        return jsonify({"success": False, "error": "Stability AI API Key is missing. Please enter it at the top of the page."})

    try:
        from openai import OpenAI
        client = OpenAI(api_key=api_key)
        
        target_dir = os.path.join(BASE_DIR, session_dir, retailer, brand, banner)
        os.makedirs(target_dir, exist_ok=True)
        
        # Include extra formats like .webp and .avif just in case the server saved them
        product_files = [f for f in os.listdir(target_dir) if f.startswith("product_") and f.lower().endswith(('.png', '.jpg', '.jpeg', '.webp', '.avif', '.heic'))]
        if not product_files:
            return jsonify({"success": False, "error": "No product images found to use as reference."})

        # ==========================================
        # STEP 1: GENERATE ORIGINAL 1024x1024
        # ==========================================
        ref_img = Image.new('RGBA', (1024, 1024), (255, 255, 255, 0))
        
        # Dynamically scale thumbnail size and spacing based on up to 6 products
        max_items = len(product_files)
        if max_items > 6: 
            max_items = 6
            
        spacing = 1024 // max_items
        thumb_size = min(240, spacing - 10)
        
        for i, p_file in enumerate(product_files[:6]):
            p = Image.open(os.path.join(target_dir, p_file)).convert("RGBA")
            p.thumbnail((thumb_size, thumb_size))
            x_pos = (i * spacing) + (spacing // 2) - (p.width // 2)
            y_pos = 512 - (p.height // 2)
            ref_img.paste(p, (x_pos, y_pos))
            
        ref_path = os.path.join(target_dir, "api_context_reference.png")
        ref_img.save(ref_path, format="PNG")

        response = client.images.edit(
            model="gpt-image-2", 
            image=open(ref_path, "rb"),
            prompt=prompt,
            n=1,
            size="1024x1024"
        )
        
        img_1024 = Image.open(io.BytesIO(base64.b64decode(response.data[0].b64_json))).convert("RGB")
        file_1024 = "Banner_1024x1024.png"
        img_1024.save(os.path.join(target_dir, file_1024))
        
        # ==========================================
        # STEP 2: DYNAMIC CROP INSIDE THE RECTANGLE
        # ==========================================
        width, height = img_1024.size
        pixels = img_1024.load()
        min_x, max_x = width, 0
        min_y, max_y = height, 0
        
        for y in range(height):
            for x in range(width):
                r, g, b = pixels[x, y]
                # Neon Green condition
                if g > 150 and r < 100 and b < 100:
                    if x < min_x: min_x = x
                    if x > max_x: max_x = x
                    if y < min_y: min_y = y
                    if y > max_y: max_y = y
                    
        if min_x < max_x and min_y < max_y and (max_y - min_y) > 50:
            crop_left = max(0, min_x + 6)
            crop_right = min(width, max_x - 6)
            crop_top = max(0, min_y + 6)
            crop_bottom = min(height, max_y - 6)
        else:
            bbox = ref_img.getbbox()
            if bbox:
                crop_left, crop_top, crop_right, crop_bottom = bbox
            else:
                crop_left, crop_top, crop_right, crop_bottom = 0, 0, 1024, 1024
                
        img_cropped = img_1024.crop((crop_left, crop_top, crop_right, crop_bottom))
        file_cropped = "Banner_Cropped.png"
        img_cropped.save(os.path.join(target_dir, file_cropped))

        # ==========================================
        # STEP 3: PREPARE BASE IMAGE FOR 1300x300
        # ==========================================
        new_w = int(img_cropped.width * (300 / img_cropped.height))
        img_300 = img_cropped.resize((new_w, 300), Image.Resampling.LANCZOS)
        
        file_1300_before = "Banner_1300x300_Before_AI.png"
        file_1300_after = "Banner_1300x300_After_AI.png"

        if new_w >= 1300:
            left = (new_w - 1300) // 2
            final_1300 = img_300.crop((left, 0, left + 1300, 300))
            final_1300.save(os.path.join(target_dir, file_1300_before))
            final_1300.save(os.path.join(target_dir, file_1300_after))
            skip_ai_1300 = True
        else:
            skip_ai_1300 = False
            paste_x = (1300 - new_w) // 2
            right_pad = 1300 - new_w - paste_x

            before_1300 = Image.new("RGB", (1300, 300), (255, 255, 255))
            before_1300.paste(img_300, (paste_x, 0))
            before_1300.save(os.path.join(target_dir, file_1300_before))

            outpaint_input_path = os.path.join(target_dir, "outpaint_input.png")
            img_300.save(outpaint_input_path, format="PNG")

        stability_prompt = "seamless background continuation, exact same colors, soft studio gradient, clean empty background, professional photography"

        # ==========================================
        # STEP 4: STABILITY AI NATIVE OUTPAINTING (1300x300)
        # ==========================================
        if not skip_ai_1300:
            response = requests.post(
                "https://api.stability.ai/v2beta/stable-image/edit/outpaint",
                headers={
                    "authorization": f"Bearer {stability_key}",
                    "accept": "image/*"
                },
                files={
                    "image": open(outpaint_input_path, "rb")
                },
                data={
                    "left": paste_x,
                    "right": right_pad,
                    "prompt": stability_prompt,
                    "output_format": "png"
                },
                timeout=60
            )
            
            os.remove(outpaint_input_path)
            
            if response.status_code == 200:
                result_img = Image.open(io.BytesIO(response.content))
                if result_img.size != (1300, 300):
                    result_img = result_img.resize((1300, 300), Image.Resampling.LANCZOS)
                result_img.save(os.path.join(target_dir, file_1300_after))
            else:
                try:
                    err_info = response.json()
                except:
                    err_info = response.text
                return jsonify({"success": False, "error": f"Stability AI Error (1300x300): {err_info}"})


        # ==========================================
        # STEP 5: 418x567 IMAGE GENERATION
        # ==========================================
        ratio_418 = min(418 / img_cropped.width, 418 / img_cropped.height)
        new_w_418 = int(img_cropped.width * ratio_418)
        new_h_418 = int(img_cropped.height * ratio_418)
        
        img_418_base = img_cropped.resize((new_w_418, new_h_418), Image.Resampling.LANCZOS)
        
        pad_down = 0
        pad_up = 567 - new_h_418
        pad_left = (418 - new_w_418) // 2
        pad_right = 418 - new_w_418 - pad_left
        
        outpaint_input_418_path = os.path.join(target_dir, "outpaint_input_418.png")
        img_418_base.save(outpaint_input_418_path, format="PNG")
        
        data_418 = {
            "prompt": stability_prompt,
            "output_format": "png"
        }
        if pad_left > 0: data_418["left"] = pad_left
        if pad_right > 0: data_418["right"] = pad_right
        if pad_up > 0: data_418["up"] = pad_up
        if pad_down > 0: data_418["down"] = pad_down
        
        response_418 = requests.post(
            "https://api.stability.ai/v2beta/stable-image/edit/outpaint",
            headers={
                "authorization": f"Bearer {stability_key}",
                "accept": "image/*"
            },
            files={
                "image": open(outpaint_input_418_path, "rb")
            },
            data=data_418,
            timeout=60
        )
        
        os.remove(outpaint_input_418_path)
        file_418x567 = "Banner_418x567.png"
        
        if response_418.status_code == 200:
            result_img_418 = Image.open(io.BytesIO(response_418.content))
            
            if result_img_418.size != (418, 567):
                result_img_418 = result_img_418.resize((418, 567), Image.Resampling.LANCZOS)
                
            result_img_418.save(os.path.join(target_dir, file_418x567))
        else:
            try:
                err_info = response_418.json()
            except:
                err_info = response_418.text
            return jsonify({"success": False, "error": f"Stability AI Error (418x567): {err_info}"})

        base_path = f"{session_dir}/{retailer}/{brand}/{banner}"
        
        return jsonify({
            "success": True, 
            "images": {
                "1024x1024": f"{base_path}/{file_1024}",
                "1300x300": f"{base_path}/{file_1300_after}",
                "418x567": f"{base_path}/{file_418x567}"
            }
        })
        
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})

@app.route('/downloads/<path:filepath>')
def serve_image(filepath):
    return send_from_directory(BASE_DIR, filepath)

def open_browser():
    time.sleep(1.5)
    webbrowser.open("http://127.0.0.1:5000")

if __name__ == '__main__':
    threading.Thread(target=open_browser).start()
    app.run(port=5000, debug=False, threaded=True)