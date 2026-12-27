import os
import re
import time
import math
import random
import threading
import webbrowser
import base64
import io
import requests
import json
from datetime import datetime, date
from urllib.parse import urljoin, urlparse
from bs4 import BeautifulSoup
from flask import Flask, request, render_template_string, send_from_directory, jsonify
import openpyxl
from curl_cffi import requests as curl_req
from PIL import Image, ImageFilter, ImageDraw

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECTS_DIR = os.path.join(BASE_DIR, "projects")
os.makedirs(PROJECTS_DIR, exist_ok=True)

scraper_session = curl_req.Session(impersonate="chrome120")

RO_MONTHS = ["Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie", 
             "Iulie", "August", "Septembrie", "Octombrie", "Noiembrie", "Decembrie"]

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
        
        .api-keys-section { background: var(--bg-panel); border: 1px solid var(--border); border-radius: 6px; padding: 20px; margin-bottom: 20px; }
        .input-group { margin-bottom: 10px; text-align: left; }
        .input-group label { display: block; font-size: 13px; color: var(--text-muted); margin-bottom: 5px; font-weight: 600;}
        .input-group input, select { width: 100%; padding: 10px; background: var(--bg-main); border: 1px solid var(--border); color: #fff; border-radius: 4px; box-sizing: border-box; font-family: monospace;}
        .input-group input:focus, select:focus { border-color: var(--accent); outline: none; }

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
        .banner-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; padding-bottom: 10px; border-bottom: 1px dashed var(--border);}
        .banner-header h4 { margin: 0; color: #d7ba7d; font-size: 16px; }
        
        .banner-meta-grid {
            display: grid; grid-template-columns: 0.9fr 1.8fr 1.1fr 1.2fr; gap: 12px;
            background: var(--bg-panel); border: 1px solid var(--border); border-radius: 6px;
            padding: 10px 15px; margin-bottom: 15px; align-items: center;
        }
        .meta-col { display: flex; flex-direction: column; gap: 3px; }
        .meta-label { font-size: 11px; color: var(--text-muted); text-transform: uppercase; font-weight: 700; letter-spacing: 0.5px; user-select: none; pointer-events: none; }
        .meta-value { font-size: 13px; color: #ffffff; font-weight: 600; word-break: break-word; }

        .action-buttons { display: flex; gap: 10px; align-items: center; position: relative;}
        .btn-generate { background: var(--purple); color: white; border: none; padding: 8px 16px; border-radius: 4px; cursor: pointer; font-weight: bold; font-size: 14px; transition: 0.2s; display: inline-flex; align-items: center; gap: 6px;}
        .btn-generate:hover:not(:disabled) { opacity: 0.85; }
        .btn-generate:disabled { opacity: 0.6; cursor: not-allowed; }

        .dropdown { position: relative; display: inline-block; }
        .dropdown-btn { background: var(--bg-light); color: #fff; border: 1px solid var(--border); }
        .dropdown-btn .caret { font-size: 10px; transition: transform 0.2s ease; display: inline-block; margin-left: 4px; }
        .dropdown.open .caret { transform: rotate(180deg); }
        
        .dropdown-menu {
            display: none; position: absolute; right: 0; top: calc(100% + 5px);
            background: var(--bg-panel); border: 1px solid var(--border); border-radius: 5px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.5); z-index: 1000; min-width: 170px; overflow: hidden; flex-direction: column;
        }
        .dropdown-menu.show { display: flex; }
        .dropdown-item {
            background: transparent; color: #ffffff; padding: 10px 14px; border: none; text-align: left;
            cursor: pointer; font-size: 13px; font-weight: 600; width: 100%; transition: background 0.15s; border-bottom: 1px solid rgba(255,255,255,0.05);
        }
        .dropdown-item:last-child { border-bottom: none; }
        .dropdown-item:hover { background: var(--accent); color: #fff; }
        
        .results-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(200px, 1fr)); gap: 15px; }
        .result-card { background: var(--bg-panel); border: 1px solid var(--border); padding: 10px; border-radius: 6px; text-align: center; display: flex; flex-direction: column; justify-content: space-between; }
        .result-card img { max-width: 100%; height: auto; max-height: 150px; border-radius: 4px; object-fit: contain; margin-bottom: 10px; background: #ffffff; padding: 5px; box-sizing: border-box;}
        
        .link-text { font-size: 12px; margin-top: 5px; }
        .link-text a { color: var(--link); text-decoration: none; }
        .link-text a:hover { text-decoration: underline; }
        
        .error-text { font-size: 13px; color: var(--error); font-weight: bold; }
        .warning-text { font-size: 13px; color: var(--warning); font-weight: bold; }
        
        .loading-spinner { color: var(--accent); font-weight: bold; margin: 15px 0; display: block;}
        .queue-status-bar { margin-bottom: 20px; font-weight: bold; color: var(--accent); font-size: 15px; }

        .banner-results-container {
            display: flex; flex-direction: column; gap: 20px; margin: 15px 0 25px 0;
            background: #000; padding: 20px; border-radius: 6px; border: 1px dashed var(--border);
        }
        .banner-res-item { text-align: center; }
        .banner-res-item h5 { margin: 0 0 8px 0; color: #d7ba7d; font-size: 14px; text-transform: uppercase; letter-spacing: 1px;}
        .banner-res-item img { max-width: 100%; border-radius: 4px; }
    </style>
</head>
<body>
    <div class="container">
        <h2>Banner Generator</h2>
        <div class="subtitle">OpenAI Generation + 2D Directional FLUX Studio Expansion</div>
        
        <!-- API KEYS SECTION -->
        <div class="api-keys-section">
            <div style="display: flex; gap: 15px; flex-wrap: wrap;">
                <div class="input-group" style="flex: 1; min-width: 250px;">
                    <label>OpenAI API Key</label>
                    <input type="password" id="openai-key" placeholder="sk-proj-...">
                </div>
                <div class="input-group" style="flex: 1; min-width: 250px;">
                    <label>Fal.ai (FLUX) API Key</label>
                    <input type="password" id="fal-key" placeholder="key_...">
                </div>
            </div>
            <div style="text-align: right; margin-top: 10px;">
                <span id="keys-status" style="margin-right: 15px; font-size: 13px; font-weight: bold;"></span>
                <button class="btn-generate" onclick="saveKeys()" type="button" style="background: var(--accent);">Save Keys to Browser</button>
            </div>
            <hr style="border: 0; border-top: 1px solid var(--border); margin: 15px 0;">
            <div style="display: flex; justify-content: space-between; align-items: center;">
                <span id="rename-status" style="font-size: 13px; font-weight: bold; color: var(--success);"></span>
                <button class="btn-generate" onclick="renameAllImages()" type="button" style="background: var(--warning); color: #000; padding: 6px 12px; font-size: 13px;">Rename Past Images (Sept 2026 Format)</button>
            </div>
        </div>

        <script>
            document.addEventListener("DOMContentLoaded", () => {
                if(localStorage.getItem('openai_key')) {
                    document.getElementById('openai-key').value = localStorage.getItem('openai_key');
                }
                if(localStorage.getItem('fal_key')) {
                    document.getElementById('fal-key').value = localStorage.getItem('fal_key');
                }
            });

            function saveKeys() {
                localStorage.setItem('openai_key', document.getElementById('openai-key').value.trim());
                localStorage.setItem('fal_key', document.getElementById('fal-key').value.trim());
                const status = document.getElementById('keys-status');
                status.innerText = "Keys saved securely.";
                status.style.color = "var(--success)";
                setTimeout(() => status.innerText = "", 3000);
            }

            // Shows the project again with the new file names. A plain reload would send the Excel file
            // a second time and start a new, empty project.
            function reopenProject() {
                const project = {{ (tasks[0].session_dir if tasks else '')|tojson }};
                if (!project) {
                    location.href = '/';
                    return;
                }
                const form = document.createElement('form');
                form.method = 'POST';
                form.action = '/';
                form.innerHTML = '<input type="hidden" name="load_project">';
                form.elements.load_project.value = project;
                document.body.appendChild(form);
                form.submit();
            }

            async function renameAllImages() {
                const status = document.getElementById('rename-status');
                status.innerText = "Processing renaming... Please wait.";
                status.style.color = "var(--text-muted)";
                
                try {
                    let res = await fetch('/rename_all', { method: 'POST' });
                    let result = await res.json();
                    
                    if(result.success) {
                        status.innerText = `Success! Renamed ${result.renamed} images. Reloading UI...`;
                        status.style.color = "var(--success)";
                        setTimeout(reopenProject, 1500);
                    } else {
                        status.innerText = `Error: ${result.error}`;
                        status.style.color = "var(--error)";
                    }
                } catch (e) {
                    status.innerText = "Network error during renaming process.";
                    status.style.color = "var(--error)";
                }
            }

            function toggleDropdown(uniqueId) {
                const menu = document.getElementById(`dropdown-menu-${uniqueId}`);
                const dd = document.getElementById(`dropdown-${uniqueId}`);
                if (menu) {
                    const isShown = menu.classList.contains('show');
                    document.querySelectorAll('.dropdown-menu').forEach(m => m.classList.remove('show'));
                    document.querySelectorAll('.dropdown').forEach(d => d.classList.remove('open'));
                    if (!isShown) {
                        menu.classList.add('show');
                        if (dd) dd.classList.add('open');
                    }
                }
            }

            window.addEventListener('click', (e) => {
                if (!e.target.closest('.dropdown')) {
                    document.querySelectorAll('.dropdown-menu').forEach(m => m.classList.remove('show'));
                    document.querySelectorAll('.dropdown').forEach(d => d.classList.remove('open'));
                }
            });
        </script>

        {% if error_msg %}
            <div class="error-banner">{{ error_msg }}</div>
        {% endif %}

        {% if not tasks %}
            <div style="display: flex; gap: 20px; flex-wrap: wrap;">
                <!-- Create New Project -->
                <div class="upload-section" style="flex: 1; min-width: 300px; margin-bottom: 0;">
                    <h3 style="color: #fff; margin-top: 0; font-size: 18px; border-bottom: 1px solid var(--border); padding-bottom: 10px;">Create New Project</h3>
                    <form method="POST" enctype="multipart/form-data">
                        <div class="file-drop-area" id="file-drop-area">
                            <span class="file-msg" id="file-msg">Click to browse or drag .xlsx file here</span>
                            <input class="file-input" type="file" name="excel_file" id="excel-file" accept=".xlsx" required>
                        </div>
                        <button class="start-btn" type="submit">Start Processing</button>
                    </form>
                </div>

                <!-- Continue Existing Project -->
                {% if existing_projects %}
                <div class="upload-section" style="flex: 1; min-width: 300px; margin-bottom: 0;">
                    <h3 style="color: #fff; margin-top: 0; font-size: 18px; border-bottom: 1px solid var(--border); padding-bottom: 10px;">Continue Existing Project</h3>
                    <form method="POST">
                        <div style="height: 120px; display: flex; align-items: center; justify-content: center; margin-bottom: 20px; margin-top: 10px;">
                            <select name="load_project" style="width: 100%; padding: 12px; background: var(--bg-main); color: #fff; border: 1px solid var(--border); border-radius: 4px; font-size: 14px; cursor: pointer; font-family: inherit;" required>
                                <option value="" disabled selected>Select a past project folder...</option>
                                {% for proj in existing_projects %}
                                    <option value="{{ proj }}">{{ proj }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        <button class="start-btn" type="submit" style="background: var(--purple);">Load Project</button>
                    </form>
                </div>
                {% endif %}
            </div>
            
            <script>
                const fileInput = document.getElementById('excel-file');
                const fileMsg = document.getElementById('file-msg');
                const dropArea = document.getElementById('file-drop-area');
                if (fileInput) {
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
                }
            </script>
        {% else %}
            
            <div class="queue-status-bar" id="queue-status"></div>
            <div id="hierarchy-container"></div>

            <script>
                const tasks = {{ tasks|tojson }};
                const bannerStatus = {{ banner_status|tojson }};
                
                const PROMPT_TEXT = `Creează un vizual de produs foarte clean, premium, tip reclamă de cosmetice / beauty editorial, folosind EXACT produsele încărcate de mine ca referință.

IMPORTANT: nu modifica sub nicio formă ambalajele produselor. Păstrează exact forma, proporțiile, capacele, culorile, logo-urile, fonturile, textele, liniile grafice, ilustrațiile și toate detaliile de pe etichetă. Nu recrea și nu redesena produsele — doar integrează-le în scenă.

Aranjează produsele creativ și elegant, nu neapărat perfect aliniate, dar păstrează o compoziție aerisită și echilibrată. Produsele trebuie să fie clar vizibile și să rămână elementul principal al imaginii.

Fundal curat, minimalist, în nuanțe care se potrivesc cromatic cu ambalajele. Aspect luminos, glossy, foarte premium, cu reflexii fine, highlights de studio și umbre naturale, corecte.

Fără elemente decorative inutile. Dacă adaugi props, acestea trebuie să fie foarte puține, discrete și integrate natural, fără să aglomereze vizualul și fără să acopere produsele.

Lasă suficient spațiu negativ în jurul produselor pentru text.

Nu adăuga text suplimentar în imagine.

Stil: luxury cosmetic campaign, editorial beauty photography, glossy magazine ad, sophisticated studio lighting, realistic product photography, premium commercial finish.`;

                const hierarchy = {};
                tasks.forEach((task, index) => {
                    if (!hierarchy[task.retailer]) hierarchy[task.retailer] = {};
                    if (!hierarchy[task.retailer][task.brand]) hierarchy[task.retailer][task.brand] = {};
                    if (!hierarchy[task.retailer][task.brand][task.banner]) hierarchy[task.retailer][task.brand][task.banner] = [];
                    hierarchy[task.retailer][task.brand][task.banner].push(index);
                });

                const sortedRetailers = Object.keys(hierarchy).sort((a, b) => {
                    const countBanners = (ret) => {
                        let count = 0;
                        for (let br in hierarchy[ret]) {
                            count += Object.keys(hierarchy[ret][br]).length;
                        }
                        return count;
                    };
                    return countBanners(a) - countBanners(b);
                });

                const container = document.getElementById('hierarchy-container');
                function safeId(str) { return btoa(encodeURIComponent(str)).replace(/[^a-zA-Z0-9]/g, ''); }
                
                function getEscapeParams(ret, br, ban, dir, imgId, btnId) {
                    const p_ret = ret.replace(/'/g, "\\'");
                    const p_br = br.replace(/'/g, "\\'");
                    const p_ban = ban.replace(/'/g, "\\'");
                    return `'${p_ret}', '${p_br}', '${p_ban}', '${dir}', '${imgId}', '${btnId}'`;
                }

                function renderCompletedButtons(params, uniqueId) {
                    return `
                        <button class="btn-generate" disabled style="background:var(--bg-light); color:var(--text-muted); cursor:default;">Generated Successfully</button>
                        <div class="dropdown" id="dropdown-${uniqueId}">
                            <button class="btn-generate dropdown-btn" onclick="toggleDropdown('${uniqueId}')" type="button">
                                Retry <span class="caret">▼</span>
                            </button>
                            <div class="dropdown-menu" id="dropdown-menu-${uniqueId}">
                                <button class="dropdown-item" onclick="confirmRetry(${params}, 2)">Retry Banners</button>
                                <button class="dropdown-item" onclick="confirmRetry(${params}, 1)">Retry Helper (From 0)</button>
                            </div>
                        </div>
                    `;
                }

                for (const ret of sortedRetailers) {
                    let html = `<div class="company-section"><h3>Retailer: ${ret}</h3>`;
                    
                    for (const br in hierarchy[ret]) {
                        html += `<div class="brand-section">
                                    <h4 class="brand-header">Brand: ${br}</h4>`;
                                    
                        for (const ban in hierarchy[ret][br]) {
                            const firstTaskIdx = hierarchy[ret][br][ban][0];
                            const firstTask = tasks[firstTaskIdx];
                            const sessionDir = firstTask.session_dir;
                            const uniqueId = safeId(ret + br + ban);
                            
                            const offerType = firstTask.offer_type || "—";
                            const headline = firstTask.headline || "—";
                            const period = firstTask.period || "—";
                            const comments = firstTask.comments || "—";
                            
                            const params = getEscapeParams(ret, br, ban, sessionDir, `img-gen-${uniqueId}`, `action-btn-${uniqueId}`);
                            const indicesArr = `[${hierarchy[ret][br][ban].join(',')}]`;
                            const statusKey = ret + '|' + br + '|' + ban;
                            const bStatus = bannerStatus[statusKey] || {};
                            
                            let btnHtml = '';
                            let imgHtml = '';
                            
                            if (bStatus.step2_imgs && bStatus.step2_imgs.length > 0) {
                                btnHtml = renderCompletedButtons(params, uniqueId);
                                imgHtml = `<div class="banner-results-container" id="res-container-action-btn-${uniqueId}">`;
                                bStatus.step2_imgs.forEach(s2 => {
                                    imgHtml += `
                                        <hr class="step2-item" style="border-color: #333; width: 100%; margin: 15px 0;">
                                        <h4 class="step2-item" style="text-align:center; color:#fff; margin: 0 0 15px 0; font-size: 16px;">${s2.label}</h4>
                                        <div class="step2-item" style="display: flex; gap: 20px; justify-content: center; flex-wrap: wrap;">
                                            <div class="banner-res-item" style="flex: 1; min-width: 45%;">
                                                <h5>FLUX Blended Result</h5>
                                                <img src="/downloads/${s2.res}" style="max-height: 400px; object-fit: contain;">
                                            </div>
                                            <div class="banner-res-item" style="flex: 1; min-width: 45%;">
                                                <h5>Crisp Original Center Overlaid</h5>
                                                <img src="/downloads/${s2.crisp}" style="max-height: 400px; object-fit: contain;">
                                            </div>
                                        </div>
                                    `;
                                });
                                imgHtml += `</div>`;
                            } 
                            else if (bStatus.step1_img) {
                                btnHtml = `
                                    <button class="btn-generate" style="background:#2ea043" onclick="generateBanner(${params}, 2)">Generate AI Banner</button>
                                    <button class="btn-generate" style="background:var(--bg-light); color:#fff; border:1px solid var(--border);" onclick="confirmRetry(${params}, 1)">Retry Helper</button>
                                `;
                                let bboxBlock = '';
                                if (bStatus.step1_bbox) {
                                    bboxBlock = `
                                        <div class="banner-res-item" style="flex: 1; min-width: 300px;">
                                            <h5>1024 x 1024 (Item Bounding Box)</h5>
                                            <img src="/downloads/${bStatus.step1_bbox}" style="max-height: 250px; object-fit: contain;">
                                        </div>
                                    `;
                                }
                                imgHtml = `
                                    <div class="banner-results-container" id="res-container-action-btn-${uniqueId}">
                                        <div style="display: flex; gap: 20px; justify-content: center; flex-wrap: wrap;">
                                            <div class="banner-res-item" style="flex: 1; min-width: 300px;">
                                                <h5>1024 x 1024 (Helper Image)</h5>
                                                <img src="/downloads/${bStatus.step1_img}" style="max-height: 250px; object-fit: contain;">
                                            </div>
                                            ${bboxBlock}
                                        </div>
                                    </div>
                                `;
                            }
                            else if (bStatus.has_downloads) {
                                btnHtml = `<button class="btn-generate" onclick="generateBanner(${params}, 1)">Generate Helper Image</button>`;
                            }
                            else {
                                btnHtml = `<button class="btn-generate" id="btn-dl-${uniqueId}" onclick="queueDownload(${params}, ${indicesArr})">Download Images</button>`;
                            }

                            html += `
                            <div class="banner-section">
                                <div class="banner-header">
                                    <h4>Banner: ${ban}</h4>
                                    <div class="action-buttons" id="action-btn-${uniqueId}">
                                        ${btnHtml}
                                    </div>
                                </div>
                                
                                <div class="banner-meta-grid">
                                    <div class="meta-col"><span class="meta-label">Offer Type</span><span class="meta-value" style="color: var(--success);">${offerType}</span></div>
                                    <div class="meta-col"><span class="meta-label">Headline</span><span class="meta-value" style="color: #ffffff;">${headline}</span></div>
                                    <div class="meta-col"><span class="meta-label">Campaign Period</span><span class="meta-value" style="color: var(--link);">${period}</span></div>
                                    <div class="meta-col"><span class="meta-label">Other Comments</span><span class="meta-value" style="color: #d7ba7d;">${comments}</span></div>
                                </div>

                                <div id="img-gen-${uniqueId}" style="display:${imgHtml ? 'block' : 'none'};">${imgHtml}</div>
                                <div class="results-grid">`;
                                
                            const dImgs = bStatus.downloaded_imgs || [];
                            hierarchy[ret][br][ban].forEach((idx, localIdx) => {
                                let imgPath = null;
                                if (dImgs.length > localIdx) {
                                    imgPath = dImgs[localIdx];
                                } else if (dImgs.length > 0) {
                                    imgPath = dImgs[0];
                                }
                                
                                const url = tasks[idx].url;
                                const linkHtml = (url === 'Local File' || url === '#') 
                                    ? `<span style="color:var(--text-muted)">Local File Loaded</span>` 
                                    : `<a href="${url}" target="_blank">Original Link</a>`;
                                
                                html += `
                                    <div class="result-card" id="card-${idx}">
                                        <div id="indicator-${idx}" data-success="${!!imgPath}">
                                            ${imgPath 
                                                ? `<img src="/downloads/${imgPath}" alt="Product">` 
                                                : `<span style="font-size: 12px; color: var(--text-muted);">Waiting to download...</span>`
                                            }
                                        </div>
                                        <div class="link-text">${linkHtml}</div>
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

                const downloadQueue = [];
                let isDownloading = false;
                const MAX_RETRIES = 5;

                function updateQueueStatus() {
                    const qs = document.getElementById('queue-status');
                    if (downloadQueue.length > 0 || isDownloading) {
                        qs.innerHTML = `Queue Active: Processing downloads. ${downloadQueue.length} banner(s) in waiting list...`;
                    } else {
                        qs.innerHTML = ``;
                    }
                }

                function queueDownload(retailer, brand, banner, sessionDir, imgContainerId, btnContainerId, taskIndices) {
                    const btnContainer = document.getElementById(btnContainerId);
                    if (btnContainer) {
                        const buttons = btnContainer.querySelectorAll('button');
                        if (buttons.length > 0) {
                            buttons[0].innerText = "downloading images...";
                            buttons.forEach(b => {
                                b.disabled = true;
                                b.style.cursor = "not-allowed";
                            });
                        }
                    }
                    
                    downloadQueue.push({ retailer, brand, banner, sessionDir, imgContainerId, btnContainerId, taskIndices });
                    updateQueueStatus();
                    processDownloadQueue();
                }

                async function processDownloadQueue() {
                    if (isDownloading || downloadQueue.length === 0) return;
                    isDownloading = true;
                    updateQueueStatus();
                    
                    const job = downloadQueue.shift();
                    let allSuccess = true;
                    
                    for (let i = 0; i < job.taskIndices.length; i++) {
                        const idx = job.taskIndices[i];
                        const success = await downloadSingleWithRetry(idx);
                        if (!success) allSuccess = false;
                        if (i < job.taskIndices.length - 1) {
                            await new Promise(r => setTimeout(r, Math.floor(Math.random() * 2000) + 2000));
                        }
                    }
                    
                    const btnContainer = document.getElementById(job.btnContainerId);
                    const params = getEscapeParams(job.retailer, job.brand, job.banner, job.sessionDir, job.imgContainerId, job.btnContainerId);
                    
                    if (allSuccess) {
                        btnContainer.innerHTML = `<button class="btn-generate" onclick="generateBanner(${params}, 1)">Generate Helper Image</button>`;
                    } else {
                        btnContainer.innerHTML = `
                            <button class="btn-generate" id="btn-dl-${job.btnContainerId}" style="background:var(--warning)" onclick="queueDownload(${params}, [${job.taskIndices.join(',')}])">Retry Downloads</button>
                            <button class="btn-generate" onclick="generateBanner(${params}, 1)">Generate Anyway</button>
                        `;
                    }
                    
                    isDownloading = false;
                    updateQueueStatus();
                    await new Promise(r => setTimeout(r, Math.floor(Math.random() * 3000) + 2000));
                    processDownloadQueue();
                }

                async function downloadSingleWithRetry(index) {
                    const task = tasks[index];
                    let indicator = document.getElementById(`indicator-${index}`);
                    
                    if (indicator.dataset.success === "true") return true;

                    for (let attempt = 1; attempt <= MAX_RETRIES; attempt++) {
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
                                indicator.innerHTML = `<img src="/downloads/${result.image_path}" alt="Product">`;
                                indicator.dataset.success = "true";
                                return true;
                            } else if (result.error.includes("Rate Limited") || result.error.includes("Bot Blocked") || result.error.includes("Timeout")) {
                                if (attempt === MAX_RETRIES) {
                                    indicator.innerHTML = `<div class="error-text" style="font-size:12px;">Failed: Protected/Timeout</div>`;
                                    return false;
                                }
                                let waitTime = attempt * 8000; 
                                indicator.innerHTML = `<span class='warning-text' style="font-size:12px;">Network check! Retrying in ${waitTime/1000}s...</span>`;
                                await new Promise(r => setTimeout(r, waitTime));
                            } else {
                                indicator.innerHTML = `<div class="error-text" style="font-size:11px;">${result.error}</div>`;
                                return false; 
                            }
                        } catch (e) {
                            indicator.innerHTML = `<div class="error-text" style="font-size:12px;">Connection issue.</div>`;
                            return false;
                        }
                    }
                    return false;
                }

                function confirmRetry(retailer, brand, banner, session_dir, imgContainerId, btnContainerId, step) {
                    const btnContainer = document.getElementById(btnContainerId);
                    const params = getEscapeParams(retailer, brand, banner, session_dir, imgContainerId, btnContainerId);
                    const label = (step === 1) ? "Retry Helper (From 0)?" : "Retry Banners?";
                    
                    btnContainer.innerHTML = `
                        <span style="font-size:12px; font-weight:bold; color:#d7ba7d; margin-right:4px;">${label}</span>
                        <button class="btn-generate" style="background:#2ea043; padding: 6px 12px;" onclick="generateBanner(${params}, ${step})">Yes</button>
                        <button class="btn-generate" style="background:#f14c4c; padding: 6px 12px;" onclick="cancelRetry(${params}, ${step})">No</button>
                    `;
                }

                function cancelRetry(retailer, brand, banner, session_dir, imgContainerId, btnContainerId, step) {
                    const btnContainer = document.getElementById(btnContainerId);
                    const params = getEscapeParams(retailer, brand, banner, session_dir, imgContainerId, btnContainerId);
                    const uniqueId = safeId(retailer + brand + banner);
                    
                    let bannerContainer = document.getElementById(`res-container-${btnContainerId}`);
                    let hasStep2 = bannerContainer && bannerContainer.querySelector('.step2-item');

                    if (hasStep2) {
                        btnContainer.innerHTML = renderCompletedButtons(params, uniqueId);
                    } else {
                        btnContainer.innerHTML = `
                            <button class="btn-generate" style="background:#2ea043" onclick="generateBanner(${params}, 2)">Generate AI Banner</button>
                            <button class="btn-generate" style="background:var(--bg-light); color:#fff; border:1px solid var(--border);" onclick="confirmRetry(${params}, 1)">Retry Helper</button>
                        `;
                    }
                }

                async function generateBanner(retailer, brand, banner, session_dir, imgContainerId, btnContainerId, step) {
                    const btnContainer = document.getElementById(btnContainerId);
                    const imgContainer = document.getElementById(imgContainerId);
                    const params = getEscapeParams(retailer, brand, banner, session_dir, imgContainerId, btnContainerId);
                    const uniqueId = safeId(retailer + brand + banner);
                    
                    const openaiKey = document.getElementById('openai-key').value.trim();
                    const falKey = document.getElementById('fal-key').value.trim();

                    if (!openaiKey || !falKey) {
                        alert("Please enter both OpenAI and Fal.ai (FLUX) API keys at the top of the page first.");
                        if (step === 1) {
                            btnContainer.innerHTML = `<button class="btn-generate" onclick="generateBanner(${params}, 1)">Generate Helper Image</button>`;
                        }
                        return;
                    }
                    
                    if (step === 1) {
                        btnContainer.innerHTML = `<button class="btn-generate" disabled>Generating Helper Image...</button>`;
                        imgContainer.style.display = 'block';
                        imgContainer.innerHTML = "<span class='loading-spinner'>Calling OpenAI API... this takes ~20-30s</span>";
                    } else {
                        btnContainer.innerHTML = `<button class="btn-generate" disabled>Expanding Banners with FLUX...</button>`;
                        
                        let bannerContainer = document.getElementById(`res-container-${btnContainerId}`);
                        if (bannerContainer) {
                            let oldItems = bannerContainer.querySelectorAll('.step2-item');
                            oldItems.forEach(item => item.remove());
                            
                            let loadingDiv = document.createElement('div');
                            loadingDiv.id = 'loading-step2-' + btnContainerId;
                            loadingDiv.innerHTML = "<span class='loading-spinner' style='display:block; margin-top:15px;'>Blending with FLUX.1 Fill... this takes ~25s</span>";
                            bannerContainer.appendChild(loadingDiv);
                        }
                    }

                    let formData = new FormData();
                    formData.append('retailer', retailer);
                    formData.append('brand', brand);
                    formData.append('banner', banner);
                    formData.append('session_dir', session_dir);
                    formData.append('prompt', PROMPT_TEXT);
                    formData.append('openai_key', openaiKey);
                    formData.append('fal_key', falKey);
                    formData.append('step', step);

                    try {
                        let res = await fetch('/generate_banner', { method: 'POST', body: formData });
                        let result = await res.json();
                        
                        if (result.success) {
                            let t = new Date().getTime();
                            
                            if (result.step === 1) {
                                let bboxBlock = '';
                                if (result.images['1024x1024_bbox']) {
                                    bboxBlock = `
                                        <div class="banner-res-item" style="flex: 1; min-width: 300px;">
                                            <h5>1024 x 1024 (Item Bounding Box)</h5>
                                            <img src="/downloads/${result.images['1024x1024_bbox']}?t=${t}" style="max-height: 250px; object-fit: contain;">
                                        </div>
                                    `;
                                } else if (result.bbox_error) {
                                    bboxBlock = `
                                        <div class="banner-res-item" style="flex: 1; min-width: 300px;">
                                            <h5>Item Bounding Box</h5>
                                            <span class="error-text" style="font-size:12px;">Detection failed: ${result.bbox_error}</span>
                                        </div>
                                    `;
                                }
                                imgContainer.innerHTML = `
                                    <div class="banner-results-container" id="res-container-${btnContainerId}">
                                        <div style="display: flex; gap: 20px; justify-content: center; flex-wrap: wrap;">
                                            <div class="banner-res-item" style="flex: 1; min-width: 300px;">
                                                <h5>1024 x 1024 (Helper Image)</h5>
                                                <img src="/downloads/${result.images['1024x1024']}?t=${t}" style="max-height: 250px; object-fit: contain;">
                                            </div>
                                            ${bboxBlock}
                                        </div>
                                    </div>
                                `;
                                
                                btnContainer.innerHTML = `
                                    <button class="btn-generate" style="background:#2ea043" onclick="generateBanner(${params}, 2)">Generate AI Banner</button>
                                    <button class="btn-generate" style="background:var(--bg-light); color:#fff; border:1px solid var(--border);" onclick="confirmRetry(${params}, 1)">Retry Helper</button>
                                `;
                            } 
                            else if (result.step === 2) {
                                let loadingDiv = document.getElementById('loading-step2-' + btnContainerId);
                                if(loadingDiv) loadingDiv.remove();
                                
                                let bannerContainer = document.getElementById(`res-container-${btnContainerId}`);
                                bannerContainer.innerHTML += `
                                    <hr class="step2-item" style="border-color: #333; width: 100%; margin: 15px 0;">
                                    <h4 class="step2-item" style="text-align:center; color:#fff; margin: 0 0 15px 0; font-size: 16px;">${result.res1_label}</h4>
                                    <div class="step2-item" style="display: flex; gap: 20px; justify-content: center; flex-wrap: wrap;">
                                        <div class="banner-res-item" style="flex: 1; min-width: 45%;">
                                            <h5>FLUX Blended Result</h5>
                                            <img src="/downloads/${result.images['res1']}?t=${t}" style="max-width: 100%;">
                                        </div>
                                        <div class="banner-res-item" style="flex: 1; min-width: 45%;">
                                            <h5>Crisp Original Center Overlaid</h5>
                                            <img src="/downloads/${result.images['res1_crisp']}?t=${t}" style="max-width: 100%;">
                                        </div>
                                    </div>
                                    
                                    <hr class="step2-item" style="border-color: #333; width: 100%; margin: 15px 0;">
                                    <h4 class="step2-item" style="text-align:center; color:#fff; margin: 0 0 15px 0; font-size: 16px;">${result.res2_label}</h4>
                                    <div class="step2-item" style="display: flex; gap: 20px; justify-content: center; flex-wrap: wrap;">
                                        <div class="banner-res-item" style="flex: 1; min-width: 45%;">
                                            <h5>FLUX Blended Result</h5>
                                            <img src="/downloads/${result.images['res2']}?t=${t}" style="max-height: 400px; object-fit: contain;">
                                        </div>
                                        <div class="banner-res-item" style="flex: 1; min-width: 45%;">
                                            <h5>Crisp Original Center Overlaid</h5>
                                            <img src="/downloads/${result.images['res2_crisp']}?t=${t}" style="max-height: 400px; object-fit: contain;">
                                        </div>
                                    </div>
                                `;
                                
                                btnContainer.innerHTML = renderCompletedButtons(params, uniqueId);
                            }
                        } else {
                            let errHtml = `<span class="error-text" style="display:block; margin-top:10px;">API Error: ${result.error}</span>`;
                            
                            if (step === 1) {
                                imgContainer.innerHTML = errHtml;
                                btnContainer.innerHTML = `<button class="btn-generate" style="background:#f14c4c" onclick="generateBanner(${params}, 1)">Try Helper Again</button>`;
                            } else {
                                let loadingDiv = document.getElementById('loading-step2-' + btnContainerId);
                                if(loadingDiv) loadingDiv.remove();
                                
                                let bannerContainer = document.getElementById(`res-container-${btnContainerId}`);
                                if(bannerContainer) bannerContainer.innerHTML += `<div class="step2-item">${errHtml}</div>`;
                                
                                btnContainer.innerHTML = `
                                    <button class="btn-generate" style="background:#f14c4c" onclick="generateBanner(${params}, 2)">Try Banners Again</button>
                                    <button class="btn-generate" style="background:var(--bg-light); color:#fff; border:1px solid var(--border);" onclick="confirmRetry(${params}, 1)">Retry Helper Instead</button>
                                `;
                            }
                        }
                    } catch (e) {
                        if (step === 1) {
                            imgContainer.innerHTML = `<span class="error-text" style="display:block; margin-top:10px;">Request failed to reach server.</span>`;
                            btnContainer.innerHTML = `<button class="btn-generate" style="background:#f14c4c" onclick="generateBanner(${params}, 1)">Try Helper Again</button>`;
                        } else {
                            btnContainer.innerHTML = `<button class="btn-generate" style="background:#f14c4c" onclick="generateBanner(${params}, 2)">Try Banners Again</button>`;
                        }
                    }
                }
            </script>
        {% endif %}
    </div>
</body>
</html>
"""

def sanitize_filename(name):
    if not name: return "Unknown"
    name = str(name).strip()
    name = re.sub(r'[\\/*?:"<>|\n\r\t]', "", name)
    name = name.rstrip('. ')
    return name[:100]

def format_offer_value(val):
    if val is None:
        return "—"
    if isinstance(val, (int, float)):
        if 0 < val <= 1:
            pct = round(val * 100, 2)
            return f"{int(pct)}%" if pct.is_integer() else f"{pct}%"
        return str(val)
    val_str = str(val).strip()
    if not val_str:
        return "—"
    try:
        f_val = float(val_str)
        if 0 < f_val <= 1:
            pct = round(f_val * 100, 2)
            return f"{int(pct)}%" if pct.is_integer() else f"{pct}%"
    except ValueError:
        pass
    return val_str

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

def img_to_data_uri(img, fmt="PNG"):
    buf = io.BytesIO()
    img.save(buf, format=fmt)
    return f"data:image/{fmt.lower()};base64," + base64.b64encode(buf.getvalue()).decode('utf-8')

def create_smooth_studio_canvas(img_resized, target_w, target_h, paste_x, paste_y):
    new_w, new_h = img_resized.size
    canvas = Image.new("RGB", (target_w, target_h))
    
    if paste_x > 0:
        left_strip = img_resized.crop((0, 0, min(16, new_w), new_h))
        left_stretched = left_strip.resize((paste_x, new_h), Image.Resampling.BILINEAR)
        left_blurred = left_stretched.filter(ImageFilter.GaussianBlur(radius=2))
        canvas.paste(left_blurred, (0, paste_y))
        
    right_pad = target_w - (paste_x + new_w)
    if right_pad > 0:
        right_strip = img_resized.crop((max(0, new_w - 16), 0, new_w, new_h))
        right_stretched = right_strip.resize((right_pad, new_h), Image.Resampling.BILINEAR)
        right_blurred = right_stretched.filter(ImageFilter.GaussianBlur(radius=2))
        canvas.paste(right_blurred, (paste_x + new_w, paste_y))
        
    if paste_y > 0:
        top_strip = img_resized.crop((0, 0, new_w, min(16, new_h)))
        top_stretched = top_strip.resize((new_w, paste_y), Image.Resampling.BILINEAR)
        top_blurred = top_stretched.filter(ImageFilter.GaussianBlur(radius=2))
        canvas.paste(top_blurred, (paste_x, 0))
        
    bottom_pad = target_h - (paste_y + new_h)
    if bottom_pad > 0:
        bottom_strip = img_resized.crop((0, max(0, new_h - 16), new_w, new_h))
        bottom_stretched = bottom_strip.resize((new_w, bottom_pad), Image.Resampling.BILINEAR)
        bottom_blurred = bottom_stretched.filter(ImageFilter.GaussianBlur(radius=2))
        canvas.paste(bottom_blurred, (paste_x, paste_y + new_h))
        
    canvas.paste(img_resized, (paste_x, paste_y))
    return canvas

def generate_universal_wave_mask(target_w, target_h, paste_x, paste_y, new_w, new_h, max_offset=32, frequency=4):
    mask = Image.new("L", (target_w, target_h), 255)
    
    is_horizontal = (paste_x > 0 or (target_w - (paste_x + new_w)) > 0)
    is_vertical = (paste_y > 0 or (target_h - (paste_y + new_h)) > 0)
    
    if not is_horizontal and not is_vertical:
        return Image.new("L", (target_w, target_h), 0)

    if is_horizontal and not is_vertical:
        left_points = []
        for y_rel in range(new_h + 1):
            y_abs = paste_y + y_rel
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * y_rel / new_h)) if new_h > 0 else 0
            offset = min(max_offset * wave, new_w // 4)
            left_points.append((paste_x + offset, y_abs))
            
        right_points = []
        for y_rel in range(new_h, -1, -1):
            y_abs = paste_y + y_rel
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * y_rel / new_h)) if new_h > 0 else 0
            offset = min(max_offset * wave, new_w // 4)
            right_points.append((paste_x + new_w - offset, y_abs))
            
        polygon = left_points + right_points

    elif is_vertical and not is_horizontal:
        top_points = []
        for x_rel in range(new_w + 1):
            x_abs = paste_x + x_rel
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * x_rel / new_w)) if new_w > 0 else 0
            offset = min(max_offset * wave, new_h // 4)
            top_points.append((x_abs, paste_y + offset))
            
        bottom_points = []
        for x_rel in range(new_w, -1, -1):
            x_abs = paste_x + x_rel
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * x_rel / new_w)) if new_w > 0 else 0
            offset = min(max_offset * wave, new_h // 4)
            bottom_points.append((x_abs, paste_y + new_h - offset))
            
        polygon = top_points + bottom_points

    else:
        top_points = []
        for x_rel in range(new_w + 1):
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * x_rel / new_w)) if new_w > 0 else 0
            offset_y = min(max_offset * wave, new_h // 4)
            top_points.append((paste_x + x_rel, paste_y + offset_y))
            
        right_points = []
        for y_rel in range(new_h + 1):
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * y_rel / new_h)) if new_h > 0 else 0
            offset_x = min(max_offset * wave, new_w // 4)
            right_points.append((paste_x + new_w - offset_x, paste_y + y_rel))
            
        bottom_points = []
        for x_rel in range(new_w, -1, -1):
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * x_rel / new_w)) if new_w > 0 else 0
            offset_y = min(max_offset * wave, new_h // 4)
            bottom_points.append((paste_x + x_rel, paste_y + new_h - offset_y))
            
        left_points = []
        for y_rel in range(new_h, -1, -1):
            wave = 0.5 * (1 - math.cos(2 * math.pi * frequency * y_rel / new_h)) if new_h > 0 else 0
            offset_x = min(max_offset * wave, new_w // 4)
            left_points.append((paste_x + offset_x, paste_y + y_rel))
            
        polygon = top_points + right_points + bottom_points + left_points

    draw = ImageDraw.Draw(mask)
    draw.polygon(polygon, fill=0)
    mask = mask.filter(ImageFilter.GaussianBlur(radius=2))
    return mask

def detect_item_bbox_api(img, fal_key):
    auth_header = fal_key.strip()
    if not auth_header.startswith("Key ") and not auth_header.startswith("Bearer "):
        auth_header = f"Key {auth_header}"

    headers = {
        "Authorization": auth_header,
        "Content-Type": "application/json"
    }

    payload = {
        "image_url": img_to_data_uri(img, "PNG")
    }

    response = requests.post(
        "https://fal.run/fal-ai/birefnet/v2",
        headers=headers,
        json=payload,
        timeout=60
    )
    
    if response.status_code != 200:
        raise Exception(f"Fal API Error {response.status_code}: {response.text}")
    
    res_data = response.json()
    result_url = res_data.get("image", {}).get("url")
    if not result_url:
        raise Exception(f"Failed to get segmented image. Response: {res_data}")

    if result_url.startswith("data:"):
        header, encoded = result_url.split(",", 1)
        img_bytes = base64.b64decode(encoded)
    else:
        img_resp = requests.get(result_url, timeout=30)
        img_bytes = img_resp.content

    transparent_img = Image.open(io.BytesIO(img_bytes)).convert("RGBA")
    
    alpha_channel = transparent_img.split()[-1]
    bbox = alpha_channel.getbbox()
    
    if not bbox:
        raise Exception("No product detected (API returned an empty mask).")
        
    return bbox

def draw_bbox_on_image(img, bbox, color=(255, 40, 40), width=6):
    img_copy = img.convert("RGB").copy()
    draw = ImageDraw.Draw(img_copy)
    x_min, y_min, x_max, y_max = bbox
    half = width // 2
    x_min = max(half, x_min)
    y_min = max(half, y_min)
    x_max = min(img_copy.width - half - 1, x_max)
    y_max = min(img_copy.height - half - 1, y_max)
    draw.rectangle([x_min, y_min, x_max, y_max], outline=color, width=width)
    return img_copy

def run_flux_fill(img_base, target_w, target_h, fal_key, prompt, paste_x, paste_y, new_w, new_h):
    
    img_resized = img_base.resize((new_w, new_h), Image.Resampling.LANCZOS)
    
    canvas = create_smooth_studio_canvas(img_resized, target_w, target_h, paste_x, paste_y)
    mask = generate_universal_wave_mask(target_w, target_h, paste_x, paste_y, new_w, new_h, max_offset=32, frequency=4)
    
    auth_header = fal_key.strip()
    if not auth_header.startswith("Key ") and not auth_header.startswith("Bearer "):
        auth_header = f"Key {auth_header}"

    headers = {
        "Authorization": auth_header,
        "Content-Type": "application/json"
    }

    payload = {
        "image_url": img_to_data_uri(canvas, "PNG"),
        "mask_url": img_to_data_uri(mask, "PNG"),
        "prompt": prompt,
        "guidance_scale": 2.5,
        "output_format": "png"
    }

    response = requests.post(
        "https://fal.run/fal-ai/flux-pro/v1/fill",
        headers=headers,
        json=payload,
        timeout=120
    )
    
    if response.status_code != 200:
        raise Exception(f"Fal.ai HTTP {response.status_code}: {response.text}")
    
    res_data = response.json()
    if "images" not in res_data or len(res_data["images"]) == 0:
        raise Exception(f"Unexpected Fal.ai response structure: {res_data}")

    result_url = res_data["images"][0]["url"]
    
    if result_url.startswith("data:"):
        header, encoded = result_url.split(",", 1)
        img_bytes = base64.b64decode(encoded)
    else:
        img_resp = requests.get(result_url, timeout=30)
        img_bytes = img_resp.content

    ai_generated_img = Image.open(io.BytesIO(img_bytes)).convert("RGB")
    if ai_generated_img.size != (target_w, target_h):
        ai_generated_img = ai_generated_img.resize((target_w, target_h), Image.Resampling.LANCZOS)

    blended_final = Image.composite(ai_generated_img, canvas, mask)
    
    return canvas, blended_final, img_resized


def rebuild_tasks_from_dir(session_dir):
    """Fallback handler to read an existing project purely from disk (if JSON missing)."""
    tasks = []
    session_path = os.path.join(PROJECTS_DIR, session_dir)
    if not os.path.isdir(session_path): return tasks
    
    for retailer in os.listdir(session_path):
        ret_path = os.path.join(session_path, retailer)
        if not os.path.isdir(ret_path): continue
        
        for brand in os.listdir(ret_path):
            brand_path = os.path.join(ret_path, brand)
            if not os.path.isdir(brand_path): continue
            
            for banner in os.listdir(brand_path):
                banner_path = os.path.join(brand_path, banner)
                if not os.path.isdir(banner_path): continue
                
                unimp_path = os.path.join(banner_path, "unimportant")
                search_path = unimp_path if os.path.isdir(unimp_path) else banner_path
                
                product_files = [f for f in os.listdir(search_path) if f.startswith("product_")]
                
                base_task = {
                    'url': 'Local File',
                    'retailer': retailer,
                    'brand': brand,
                    'banner': banner,
                    'session_dir': session_dir,
                    'offer_type': '—',
                    'period': '—',
                    'headline': '—',
                    'comments': '—'
                }
                
                if not product_files:
                    tasks.append(base_task.copy())
                else:
                    for _ in range(len(product_files)):
                        tasks.append(base_task.copy())
    return tasks


@app.route('/', methods=['GET', 'POST'])
def index():
    error_msg = None
    tasks = []
    
    existing_projects = []
    if os.path.exists(PROJECTS_DIR):
        for d in os.listdir(PROJECTS_DIR):
            if os.path.isdir(os.path.join(PROJECTS_DIR, d)):
                if re.match(r"^\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$", d):
                    existing_projects.append(d)
    existing_projects.sort(reverse=True)
    
    if request.method == 'POST':
        # 1. LOAD PROJECT SCENARIO
        if 'load_project' in request.form:
            session_dir = request.form['load_project']
            json_path = os.path.join(PROJECTS_DIR, session_dir, "project_data.json")
            
            if os.path.exists(json_path):
                try:
                    with open(json_path, "r", encoding="utf-8") as f:
                        tasks = json.load(f)
                except Exception as e:
                    error_msg = f"Failed to load project JSON: {str(e)}"
                    tasks = rebuild_tasks_from_dir(session_dir)
            else:
                tasks = rebuild_tasks_from_dir(session_dir)
            
            if not tasks:
                error_msg = "Project loaded, but no valid data found inside."

        # 2. CREATE NEW PROJECT SCENARIO (Excel Upload)
        elif 'excel_file' in request.files:
            file = request.files['excel_file']
            if file and file.filename.endswith('.xlsx'):
                try:
                    wb = openpyxl.load_workbook(file, data_only=True)
                    ws = wb.active
                    session_dir = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
                    
                    current_retailer = "UNKNOWN_RETAILER"
                    current_brand = "UNKNOWN_BRAND"
                    current_banner_folder = "1. Unknown_Banner"
                    current_offer_type = "—"
                    current_period = "—"
                    current_headline = "—"
                    current_comments = "—"
                    box_counter = 0
                    
                    for row in ws.iter_rows(min_col=1, max_col=9):
                        cell_retailer = row[1]
                        cell_brand = row[2]
                        cell_banner = row[3]
                        cell_offer = row[4]      
                        cell_period = row[5]     
                        cell_headline = row[6]   
                        cell_link = row[7]       
                        cell_comments = row[8]   
                        
                        if cell_retailer and cell_retailer.value and str(cell_retailer.value).strip():
                            current_retailer = sanitize_filename(str(cell_retailer.value).strip().upper())
                            
                        if cell_brand and cell_brand.value and str(cell_brand.value).strip():
                            current_brand = sanitize_filename(str(cell_brand.value).strip().upper())
                            
                        if cell_banner and cell_banner.value and str(cell_banner.value).strip():
                            box_counter += 1
                            raw_banner = str(cell_banner.value).strip()
                            if '\n' in raw_banner: raw_banner = raw_banner.split('\n')[0]
                            if ':' in raw_banner:
                                parts = raw_banner.split(':', 1)
                                if len(parts[0]) < 60: raw_banner = parts[0]
                            current_banner_folder = f"{box_counter}. {sanitize_filename(raw_banner.strip())}"
                            current_offer_type = "—"
                            current_period = "—"
                            current_headline = "—"
                            current_comments = "—"

                        if cell_offer and cell_offer.value is not None:
                            current_offer_type = format_offer_value(cell_offer.value)

                        if cell_period and cell_period.value:
                            if isinstance(cell_period.value, (datetime, date)):
                                current_period = cell_period.value.strftime("%d/%m/%y")
                            else:
                                current_period = str(cell_period.value).strip()

                        if cell_headline and cell_headline.value and str(cell_headline.value).strip():
                            current_headline = str(cell_headline.value).strip()

                        if cell_comments and cell_comments.value and str(cell_comments.value).strip():
                            current_comments = str(cell_comments.value).strip()
                            
                        urls = []
                        if cell_link and cell_link.hyperlink and cell_link.hyperlink.target:
                            target = str(cell_link.hyperlink.target).strip()
                            if target.startswith('http'): 
                                urls.append(target)
                        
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
                                'session_dir': session_dir,
                                'offer_type': current_offer_type,
                                'period': current_period,
                                'headline': current_headline,
                                'comments': current_comments
                            })
                            
                    if tasks: 
                        os.makedirs(os.path.join(PROJECTS_DIR, session_dir), exist_ok=True)
                        with open(os.path.join(PROJECTS_DIR, session_dir, "project_data.json"), "w", encoding="utf-8") as f:
                            json.dump(tasks, f, indent=2, ensure_ascii=False)
                    else:
                        error_msg = "No valid links found in Column H."
                        
                except Exception as e: error_msg = f"Error reading Excel file: {str(e)}"
            else: error_msg = "Invalid file format. Please upload an .xlsx file."
                
    # 3. VERIFY FILES ON DISK TO RESTORE UI STATE
    banner_status = {}
    for t in tasks:
        key = f"{t['retailer']}|{t['brand']}|{t['banner']}"
        if key not in banner_status:
            banner_dir = os.path.join(PROJECTS_DIR, t['session_dir'], t['retailer'], t['brand'], t['banner'])
            base_path = f"{t['session_dir']}/{t['retailer']}/{t['brand']}/{t['banner']}"
            
            unimportant_dir = os.path.join(banner_dir, "unimportant")
            unimportant_base_path = f"{base_path}/unimportant"
            
            status = {
                "has_downloads": False,
                "step1_img": None,
                "step1_bbox": None,
                "step2_imgs": [],
                "downloaded_imgs": []
            }
            if os.path.exists(banner_dir):
                files = os.listdir(banner_dir)
                
                # Support older structures where everything is in root folder
                if os.path.exists(unimportant_dir):
                    unimportant_files = os.listdir(unimportant_dir)
                    unimp_search_path = unimportant_base_path
                else:
                    unimportant_files = files
                    unimp_search_path = base_path
                
                product_files = [f for f in unimportant_files if f.startswith("product_")]
                if product_files:
                    status["has_downloads"] = True
                    def extract_idx(name):
                        m = re.search(r"product_(\d+)", name)
                        return int(m.group(1)) if m else 999
                    product_files.sort(key=extract_idx)
                    status["downloaded_imgs"] = [f"{unimp_search_path}/{pf}" for pf in product_files]

                if "Banner_1024x1024.png" in unimportant_files:
                    status["step1_img"] = f"{unimp_search_path}/Banner_1024x1024.png"
                if "Banner_1024x1024_BBox.png" in unimportant_files:
                    status["step1_bbox"] = f"{unimp_search_path}/Banner_1024x1024_BBox.png"
                
                # Search for final step 2 files dynamically based on Resolution signature avoiding unwanted files
                step2_files = []
                for f in files:
                    if os.path.isdir(os.path.join(banner_dir, f)): continue
                    if "1024x1024" in f or "Before_AI" in f or "CrispCenter" in f or not f.endswith('.png'): continue
                    
                    if re.search(r'\d+[xX]\d+', f):
                        step2_files.append(f)

                if step2_files:
                    step2_files.sort()
                    for s2 in step2_files:
                        res_match = re.search(r'(\d+)[xX](\d+)', s2)
                        res_str = res_match.group(0) if res_match else ""
                        
                        # Derive Crisp file variations accurately handling Old/New names
                        possible_crisps = [
                            s2.replace("_After_AI.png", "_CrispCenter.png"),
                            s2.replace(".png", "_CrispCenter.png"),
                        ]
                        if res_str:
                            possible_crisps.append(f"Banner_{res_str}_CrispCenter.png")
                            possible_crisps.append(f"Banner_{res_str.lower()}_CrispCenter.png")
                            possible_crisps.append(f"Banner_{res_str.upper()}_CrispCenter.png")
                        
                        crisp_path = f"{base_path}/{s2}"
                        for pc in possible_crisps:
                            if pc in unimportant_files:
                                crisp_path = f"{unimp_search_path}/{pc}"
                                break
                            elif pc in files:
                                crisp_path = f"{base_path}/{pc}"
                                break
                                
                        # Use the actual filename (without .png) for a clean, accurate label in the UI
                        label = s2.replace('.png', '')
                        
                        status["step2_imgs"].append({
                            "res": f"{base_path}/{s2}",
                            "crisp": crisp_path,
                            "label": label
                        })
            banner_status[key] = status
            
    return render_template_string(HTML_TEMPLATE, tasks=tasks, error_msg=error_msg, existing_projects=existing_projects, banner_status=banner_status)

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
    except Exception as e: 
        print(f"Connection Error for {url}: {str(e)}")
        return jsonify({"success": False, "error": "Connection refused / Timeout."})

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
        
        target_dir = os.path.join(PROJECTS_DIR, session_dir, retailer, brand, banner)
        unimportant_dir = os.path.join(target_dir, "unimportant")
        os.makedirs(unimportant_dir, exist_ok=True)
        
        filename = f"product_{index}{ext}"
        filepath = os.path.join(unimportant_dir, filename)
        
        with open(filepath, 'wb') as f: 
            f.write(img_response.content)
            
        return jsonify({"success": True, "image_path": f"{session_dir}/{retailer}/{brand}/{banner}/unimportant/{filename}"})
    except Exception as e: 
        print(f"Download/Save Error for {url}: {str(e)}")
        return jsonify({"success": False, "error": f"Save Error: {str(e)[:50]}"})

@app.route('/generate_banner', methods=['POST'])
def generate_banner():
    api_key = request.form.get('openai_key')
    fal_key = request.form.get('fal_key')
    
    retailer = request.form.get('retailer')
    brand = request.form.get('brand')
    banner = request.form.get('banner')
    session_dir = request.form.get('session_dir')
    prompt = request.form.get('prompt')
    step = int(request.form.get('step', 1))

    if not api_key: return jsonify({"success": False, "error": "OpenAI API Key is missing."})
    if not fal_key: return jsonify({"success": False, "error": "Fal.ai (FLUX) API Key is missing."})

    target_dir = os.path.join(PROJECTS_DIR, session_dir, retailer, brand, banner)
    unimportant_dir = os.path.join(target_dir, "unimportant")
    os.makedirs(unimportant_dir, exist_ok=True)
    
    base_path = f"{session_dir}/{retailer}/{brand}/{banner}"
    unimp_base_path = f"{base_path}/unimportant"

    if step == 1:
        try:
            from openai import OpenAI
            client = OpenAI(api_key=api_key)
            
            # Fetch products from unimportant folder (or target dir fallback for old setups)
            product_files = [f for f in os.listdir(unimportant_dir) if f.startswith("product_") and f.lower().endswith(('.png', '.jpg', '.jpeg', '.webp', '.avif', '.heic'))]
            read_dir = unimportant_dir
            if not product_files:
                product_files = [f for f in os.listdir(target_dir) if f.startswith("product_") and f.lower().endswith(('.png', '.jpg', '.jpeg', '.webp', '.avif', '.heic'))]
                read_dir = target_dir
            
            if not product_files:
                return jsonify({"success": False, "error": "No product images found to use as reference."})

            image_files = []
            for i, p_file in enumerate(product_files[:16]):
                p_path = os.path.join(read_dir, p_file)
                p = Image.open(p_path)
                
                if p.mode not in ('RGB', 'RGBA'):
                    p = p.convert('RGBA')
                
                ref_path = os.path.join(unimportant_dir, f"api_context_reference_{i}.png")
                p.save(ref_path, format="PNG")
                
                image_files.append(open(ref_path, "rb"))

            response = client.images.edit(
                model="gpt-image-2", 
                image=image_files,
                prompt=prompt,
                n=1,
                size="1024x1024"
            )
            
            img_1024 = Image.open(io.BytesIO(base64.b64decode(response.data[0].b64_json))).convert("RGB")
            file_1024 = "Banner_1024x1024.png"
            img_1024.save(os.path.join(unimportant_dir, file_1024))

            # --- AI-based item detection: draw a rectangle around the product ---
            result_images = {"1024x1024": f"{unimp_base_path}/{file_1024}"}
            bbox_error = None
            try:
                bbox = detect_item_bbox_api(img_1024, fal_key)
                img_bbox = draw_bbox_on_image(img_1024, bbox)
                file_1024_bbox = "Banner_1024x1024_BBox.png"
                img_bbox.save(os.path.join(unimportant_dir, file_1024_bbox))
                result_images["1024x1024_bbox"] = f"{unimp_base_path}/{file_1024_bbox}"
                
                with open(os.path.join(unimportant_dir, "bbox.txt"), "w") as bf:
                    bf.write(f"{bbox[0]},{bbox[1]},{bbox[2]},{bbox[3]}")
                    
            except Exception as bbox_err:
                import traceback
                traceback.print_exc()
                bbox_error = str(bbox_err)
                print(f"Bounding box detection failed for {base_path}: {bbox_error}")

            payload = {
                "success": True,
                "step": 1,
                "images": result_images
            }
            if bbox_error:
                payload["bbox_error"] = bbox_error

            return jsonify(payload)
        except Exception as e:
            return jsonify({"success": False, "error": str(e)})

    elif step == 2:
        try:
            file_1024 = "Banner_1024x1024.png"
            img_1024_path = os.path.join(unimportant_dir, file_1024)
            if not os.path.exists(img_1024_path):
                img_1024_path = os.path.join(target_dir, file_1024) # fallback
                
            if not os.path.exists(img_1024_path):
                return jsonify({"success": False, "error": "Helper image missing. Please try Step 1 again."})

            img_1024 = Image.open(img_1024_path).convert("RGB")
            
            bbox = None
            bbox_path = os.path.join(unimportant_dir, "bbox.txt")
            if not os.path.exists(bbox_path):
                bbox_path = os.path.join(target_dir, "bbox.txt")
                
            if os.path.exists(bbox_path):
                try:
                    with open(bbox_path, "r") as bf:
                        parts = bf.read().split(',')
                        if len(parts) == 4:
                            bbox = (int(parts[0]), int(parts[1]), int(parts[2]), int(parts[3]))
                except Exception as e:
                    print("Error reading bbox cache:", str(e))
                    
            if bbox is None:
                bbox = (256, 256, 768, 768)
                
            box_w = max(1, bbox[2] - bbox[0])
            box_h = max(1, bbox[3] - bbox[1])

            retailer_clean = retailer.replace(" ", "").upper()
            if "DR.MAX" in retailer_clean:
                res1_w, res1_h = 2280, 660
                res2_w, res2_h = 1080, 990
            else:
                res1_w, res1_h = 1300, 300
                res2_w, res2_h = 418, 567

            flux_prompt = (
                "solid empty blank studio wall, smooth empty studio floor, clean continuous gradient backdrop, "
                "soft studio lighting, uniform empty copy space for text, seamless minimal background, ultra high resolution"
            )

            # Establish standardized filename configuration (E.g. "Septembrie 2026 - BRAND_bannername_1300X300.png")
            dt = datetime.now()
            month = RO_MONTHS[dt.month - 1]
            year = dt.year
            clean_banner = re.sub(r'^\d+\.\s*', '', banner)
            brand_clean = brand.strip()

            # --- BANNER 1 (Wide: 1300x300 or 2280x660) ---
            scale_ratio1 = res1_h / float(box_h)
            new_w1 = max(1, int(img_1024.width * scale_ratio1))
            new_h1 = max(1, int(img_1024.height * scale_ratio1))
            
            paste_y1 = int(-(bbox[1] * scale_ratio1))
            
            if random.random() < 0.85:
                min_x = int(res1_w * 0.25)
                max_x = int(res1_w * 0.75) - new_w1
                
                if min_x > max_x:
                    paste_x1 = (res1_w - new_w1) // 2
                else:
                    paste_x1 = random.randint(min_x, max_x)
            else:
                if random.random() < 0.5:
                    paste_x1 = 70
                else:
                    paste_x1 = res1_w - 70 - new_w1

            canvas1, final_res1, img_res1_resized = run_flux_fill(
                img_1024, res1_w, res1_h, fal_key, flux_prompt, 
                paste_x1, paste_y1, new_w1, new_h1
            )
            
            # Formulate filenames
            file_res1_before = f"Banner_{res1_w}x{res1_h}_Before_AI.png"
            file_res1_after = f"{month} {year} - {brand_clean}_{clean_banner}_{res1_w}X{res1_h}.png"
            file_res1_crisp = f"{month} {year} - {brand_clean}_{clean_banner}_{res1_w}X{res1_h}_CrispCenter.png"
            
            # Save Before_AI & CrispCenter to unimportant
            canvas1.save(os.path.join(unimportant_dir, file_res1_before))
            final_res1_crisp = final_res1.copy()
            final_res1_crisp.paste(img_res1_resized, (paste_x1, paste_y1))
            final_res1_crisp.save(os.path.join(unimportant_dir, file_res1_crisp))
            
            # Save Final Banner to target_dir
            final_res1.save(os.path.join(target_dir, file_res1_after))


            # --- BANNER 2 (Small: 418x567 or 1080x990) ---
            if res2_w == 418:
                bottom_pad = 40 if box_w > box_h else 35
                
                # Constraint 1: 35px padding left/right
                max_box_w = res2_w - (35 * 2)
                # Constraint 2: max height 65% (and minimum 35px top + bottom_pad)
                max_box_h = min(res2_h - (35 + bottom_pad), res2_h * 0.65)
                
                # Calculate scale ratio to make bbox as big as possible within constraints
                scale_w2 = max_box_w / float(box_w)
                scale_h2 = max_box_h / float(box_h)
                scale_ratio2 = min(scale_w2, scale_h2)
                
                scaled_box_w = box_w * scale_ratio2
                scaled_box_h = box_h * scale_ratio2
                
                # MIDDLE BOTTOM placement:
                box_paste_x = (res2_w - scaled_box_w) / 2.0
                box_paste_y = res2_h - bottom_pad - scaled_box_h
                
                new_w2 = max(1, int(img_1024.width * scale_ratio2))
                new_h2 = max(1, int(img_1024.height * scale_ratio2))
                
                paste_x2 = int(box_paste_x - (bbox[0] * scale_ratio2))
                paste_y2 = int(box_paste_y - (bbox[1] * scale_ratio2))
                
            else: 
                # 1080x990 Logic
                pad = 45
                
                max_box_w = res2_w - (pad * 2)
                max_box_h = min(res2_h - (pad * 2), res2_h * 0.72)
                
                scale_w2 = max_box_w / float(box_w)
                scale_h2 = max_box_h / float(box_h)
                scale_ratio2 = min(scale_w2, scale_h2)
                
                scaled_box_w = box_w * scale_ratio2
                scaled_box_h = box_h * scale_ratio2
                
                if box_h > box_w:
                    if random.random() < 0.5:
                        box_paste_x = pad
                    else:
                        box_paste_x = res2_w - pad - scaled_box_w
                else:
                    box_paste_x = (res2_w - scaled_box_w) / 2.0
                    
                box_paste_y = res2_h - pad - scaled_box_h
                
                new_w2 = max(1, int(img_1024.width * scale_ratio2))
                new_h2 = max(1, int(img_1024.height * scale_ratio2))
                
                paste_x2 = int(box_paste_x - (bbox[0] * scale_ratio2))
                paste_y2 = int(box_paste_y - (bbox[1] * scale_ratio2))

            canvas2, final_res2, img_res2_resized = run_flux_fill(
                img_1024, res2_w, res2_h, fal_key, flux_prompt, 
                paste_x2, paste_y2, new_w2, new_h2
            )
            
            # Formulate filenames
            file_res2_before = f"Banner_{res2_w}x{res2_h}_Before_AI.png"
            file_res2_after = f"{month} {year} - {brand_clean}_{clean_banner}_{res2_w}X{res2_h}.png"
            file_res2_crisp = f"{month} {year} - {brand_clean}_{clean_banner}_{res2_w}X{res2_h}_CrispCenter.png"
            
            # Save Before_AI & CrispCenter to unimportant
            canvas2.save(os.path.join(unimportant_dir, file_res2_before))
            final_res2_crisp = final_res2.copy()
            final_res2_crisp.paste(img_res2_resized, (paste_x2, paste_y2))
            final_res2_crisp.save(os.path.join(unimportant_dir, file_res2_crisp))
            
            # Save Final Banner to target_dir
            final_res2.save(os.path.join(target_dir, file_res2_after))

            return jsonify({
                "success": True, 
                "step": 2,
                "res1_label": file_res1_after.replace('.png', ''),
                "res2_label": file_res2_after.replace('.png', ''),
                "images": {
                    "res1": f"{base_path}/{file_res1_after}",
                    "res1_crisp": f"{unimp_base_path}/{file_res1_crisp}",
                    "res2": f"{base_path}/{file_res2_after}",
                    "res2_crisp": f"{unimp_base_path}/{file_res2_crisp}"
                }
            })
            
        except Exception as e:
            return jsonify({"success": False, "error": str(e)})


def rename_banner_images(banner_path, prefix):
    """Gives the finished images of one banner their current names: prefix_1300X300.png, or ..._1.png if that is taken.
    Never overwrites an image, and running it again changes nothing. Returns how many images got a new name."""
    unimp_path = os.path.join(banner_path, "unimportant")
    finished, hidden = [], []
    for f in sorted(os.listdir(banner_path)):
        path = os.path.join(banner_path, f)
        if os.path.isdir(path) or not f.endswith('.png'): continue
        if "1024x1024" in f or "Before_AI" in f or not re.search(r'\d+[xX]\d+', f): continue

        if "CrispCenter" not in f:
            finished.append(f)
        elif re.search(r'_\d+X\d+_\d+_CrispCenter\.png$', f) and (
                os.path.exists(os.path.join(unimp_path, f)) or not os.path.exists(path.replace("_CrispCenter", ""))):
            # Also a finished image: pressing the button twice used to give "..._1.png" this name,
            # which hid it from the page
            hidden.append(f)

    renamed = 0
    for f in hidden + finished:
        old_file = os.path.join(banner_path, f)

        # The size comes from the image itself, because a banner's name can contain one too ("Gel 2x200ml")
        try:
            with Image.open(old_file) as img:
                w, h = img.size
        except OSError:
            continue  # not a readable image: leave it alone
        new_name = f"{prefix}_{w}X{h}"

        # Already has the right name, with or without the number that a second version gets
        if re.fullmatch(re.escape(new_name) + r'(_\d+)?\.png', f): continue

        # Its CrispCenter version gets the same new name
        crisp = f.replace("_After_AI", "").replace("_CrispCenter", "").replace(".png", "_CrispCenter.png")
        old_crisp = None
        for folder in (unimp_path, banner_path):
            path = os.path.join(folder, crisp)
            if path != old_file and os.path.exists(path):
                old_crisp = path
                break

        # If the name is taken, add a number: _1, _2, ...
        name, counter = new_name, 0
        while True:
            new_file = os.path.join(banner_path, f"{name}.png")
            new_crisp = os.path.join(os.path.dirname(old_crisp), f"{name}_CrispCenter.png") if old_crisp else None
            if not os.path.exists(new_file) and (new_crisp == old_crisp or not os.path.exists(new_crisp)): break
            counter += 1
            name = f"{new_name}_{counter}"

        if new_crisp != old_crisp:
            os.rename(old_crisp, new_crisp)
        os.rename(old_file, new_file)
        renamed += 1
    return renamed


@app.route('/rename_all', methods=['POST'])
def rename_all_images():
    """Loops through all past generated images and enforces the Sept 2026 custom naming format."""
    renamed_count = 0
    problems = []
    if not os.path.exists(PROJECTS_DIR):
        return jsonify({"success": True, "renamed": 0})
        
    for session_dir in os.listdir(PROJECTS_DIR):
        session_path = os.path.join(PROJECTS_DIR, session_dir)
        if not os.path.isdir(session_path): continue
        
        # Extrapolate date properly from the project session_dir if possible
        try:
            dt = datetime.strptime(session_dir[:10], "%Y-%m-%d")
            year = dt.year
            month = RO_MONTHS[dt.month - 1]
        except Exception:
            now = datetime.now()
            year = now.year
            month = RO_MONTHS[now.month - 1]
            
        for retailer in os.listdir(session_path):
            ret_path = os.path.join(session_path, retailer)
            if not os.path.isdir(ret_path): continue
            
            for brand in os.listdir(ret_path):
                brand_path = os.path.join(ret_path, brand)
                if not os.path.isdir(brand_path): continue
                
                for banner in os.listdir(brand_path):
                    banner_path = os.path.join(brand_path, banner)
                    if not os.path.isdir(banner_path): continue
                    
                    clean_banner = re.sub(r'^\d+\.\s*', '', banner)
                    brand_clean = brand.strip()
                    
                    try:
                        renamed_count += rename_banner_images(banner_path, f"{month} {year} - {brand_clean}_{clean_banner}")
                    except OSError as e:
                        # e.g. an image that is open in another program: go on with the other banners
                        problems.append(f"{banner} ({e.strerror or e})")

    if problems:
        return jsonify({"success": False, "error": f"Renamed {renamed_count} images, but not all images of: {'; '.join(problems)}"})
    return jsonify({"success": True, "renamed": renamed_count})


@app.route('/downloads/<path:filepath>')
def serve_image(filepath):
    return send_from_directory(PROJECTS_DIR, filepath)

def open_browser():
    time.sleep(1.5)
    webbrowser.open("http://127.0.0.1:5000")

if __name__ == '__main__':
    threading.Thread(target=open_browser).start()
    app.run(port=5000, debug=False, threaded=True)