import base64
import colorsys
import datetime
import io
import json
import os
import re
import threading
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
import webview

try:
    import openpyxl
    from openpyxl.styles.colors import COLOR_INDEX
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False
    COLOR_INDEX = ()

try:
    import win32com.client
    import pythoncom
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

PROFILE_DIR = Path.home() / ".outlook_email_automator"
PROFILE_FILE = PROFILE_DIR / "profile.json"
COM_LOCK = threading.Lock()
PARSE_LOCK = threading.Lock()

# Keep window and job state outside DesktopApi to avoid pywebview js_api circular-reference hangs
_WINDOW = None
_CURRENT_EXCEL_PATH = None
_PARSE_STATE = {"status": "idle", "result": None, "job_id": 0}


def _get_dialog_mode(kind):
    """Compatible with both pywebview 5.x (OPEN_DIALOG/SAVE_DIALOG) and 6.x+ (FileDialog enum)."""
    fd = getattr(webview, "FileDialog", None)
    if fd is not None:
        return fd.OPEN if kind == "OPEN" else fd.SAVE
    return webview.OPEN_DIALOG if kind == "OPEN" else webview.SAVE_DIALOG


# ==============================================================================
# EMBEDDED OFFLINE-FIRST MODERN DESKTOP UI (ZERO EXTERNAL CDN BLOCKERS)
# ==============================================================================
HTML_UI = r"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Outlook Email Automator - Desktop Edition</title>
    <style>
        *, *::before, *::after { box-sizing: border-box; }
        body {
            margin: 0;
            padding: 0 0 48px 0;
            background: #f8fafc;
            color: #1e293b;
            font-family: 'Segoe UI', system-ui, -apple-system, Arial, sans-serif;
            -webkit-font-smoothing: antialiased;
        }
        button, input, select { font-family: inherit; }
        .hidden { display: none !important; }

        /* Top Sticky Header */
        .app-header {
            position: sticky;
            top: 0;
            z-index: 20;
            background: #ffffff;
            border-bottom: 1px solid #e2e8f0;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        }
        .header-inner {
            max-width: 1320px;
            margin: 0 auto;
            padding: 12px 24px;
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 12px;
        }
        .brand-wrap { display: flex; align-items: center; gap: 12px; }
        .brand-icon {
            width: 38px;
            height: 38px;
            border-radius: 10px;
            background: #4f46e5;
            color: #ffffff;
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
            box-shadow: 0 1px 3px rgba(79, 70, 229, 0.35);
        }
        .brand-title-row { display: flex; align-items: center; gap: 8px; }
        .brand-title { margin: 0; font-size: 17px; font-weight: 700; color: #0f172a; letter-spacing: -0.01em; }
        .brand-sub { margin: 2px 0 0 0; font-size: 11.5px; color: #64748b; }
        .status-pill {
            font-size: 10px;
            font-weight: 600;
            padding: 2px 8px;
            border-radius: 999px;
            background: #fef3c7;
            color: #92400e;
            border: 1px solid #fde68a;
        }
        .status-pill.ready {
            background: #ecfdf5;
            color: #047857;
            border-color: #a7f3d0;
        }
        .header-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
        .copy-pill {
            font-size: 11.5px;
            font-weight: 600;
            padding: 4px 10px;
            border-radius: 999px;
            background: #ecfdf5;
            color: #059669;
            border: 1px solid #a7f3d0;
            opacity: 0;
            transition: opacity 0.2s ease;
        }
        .btn {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            padding: 7px 12px;
            border-radius: 8px;
            font-size: 12px;
            font-weight: 600;
            cursor: pointer;
            border: 1px solid transparent;
            transition: background 0.15s ease, border-color 0.15s ease;
        }
        .btn-outline { background: #ffffff; border-color: #cbd5e1; color: #334155; }
        .btn-outline:hover { background: #f8fafc; }
        .btn-primary { background: #4f46e5; color: #ffffff; }
        .btn-primary:hover { background: #4338ca; }
        .btn-emerald { background: #059669; color: #ffffff; }
        .btn-emerald:hover { background: #047857; }
        .btn-dark { background: #1e293b; color: #ffffff; }
        .btn-dark:hover { background: #0f172a; }
        .btn-slate { background: #334155; color: #ffffff; }
        .btn-slate:hover { background: #1e293b; }

        /* Main Grid Layout */
        .app-main {
            max-width: 1320px;
            margin: 22px auto 0 auto;
            padding: 0 24px;
            display: grid;
            grid-template-columns: minmax(380px, 5fr) minmax(460px, 7fr);
            gap: 22px;
            align-items: start;
        }
        @media (max-width: 1000px) {
            .app-main { grid-template-columns: 1fr; }
        }
        .left-col { display: flex; flex-direction: column; gap: 14px; }

        /* Cards & Section Headers */
        .card {
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 12px;
            padding: 16px;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        }
        .card-stack { display: flex; flex-direction: column; gap: 12px; }
        .sec-row { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 8px; }
        .sec-title {
            margin: 0;
            font-size: 11.5px;
            font-weight: 700;
            color: #0f172a;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            display: inline-flex;
            align-items: center;
            gap: 7px;
        }
        .dot-indigo { width: 8px; height: 8px; border-radius: 50%; background: #6366f1; display: inline-block; }
        .muted-hint { font-size: 10.5px; color: #94a3b8; }
        .divider { border: 0; border-top: 1px solid #f1f5f9; margin: 2px 0; }

        /* Toast Banner */
        .toast {
            border-radius: 8px;
            padding: 10px 12px;
            font-size: 12px;
            font-weight: 500;
            border: 1px solid #a7f3d0;
            background: #ecfdf5;
            color: #047857;
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
        }
        .toast.error {
            background: #fff1f2;
            color: #be123c;
            border-color: #fecdd3;
        }
        .toast-close {
            border: 0;
            background: transparent;
            color: inherit;
            font-weight: 700;
            cursor: pointer;
            font-size: 13px;
        }

        /* Data Source Pill Tabs & Drawers */
        .pill-group { display: flex; align-items: center; gap: 6px; }
        .pill-btn {
            padding: 4px 12px;
            border-radius: 999px;
            font-size: 11.5px;
            font-weight: 600;
            cursor: pointer;
            border: 1px solid #e2e8f0;
            background: #f1f5f9;
            color: #334155;
        }
        .pill-btn.active {
            background: #eef2ff;
            color: #4338ca;
            border-color: #c7d2fe;
        }
        .drawer-indigo {
            padding: 12px;
            border-radius: 10px;
            background: #eef2ff;
            border: 1px solid #e0e7ff;
            display: flex;
            flex-direction: column;
            gap: 8px;
        }
        .drawer-slate {
            padding: 12px;
            border-radius: 10px;
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            display: flex;
            flex-direction: column;
            gap: 8px;
        }
        .btn-pill-indigo {
            padding: 6px 14px;
            border-radius: 999px;
            border: 0;
            background: #4f46e5;
            color: #ffffff;
            font-size: 11.5px;
            font-weight: 600;
            cursor: pointer;
        }
        .btn-pill-indigo:hover { background: #4338ca; }
        .btn-pill-slate {
            padding: 6px 14px;
            border-radius: 999px;
            border: 0;
            background: #334155;
            color: #ffffff;
            font-size: 11.5px;
            font-weight: 600;
            cursor: pointer;
        }
        .btn-pill-slate:hover { background: #1e293b; }
        .btn-mini-link {
            padding: 3px 9px;
            border-radius: 999px;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            color: #4f46e5;
            font-size: 10.5px;
            font-weight: 600;
            cursor: pointer;
        }
        .file-status {
            font-size: 11.5px;
            color: #475569;
            overflow: hidden;
            text-overflow: ellipsis;
            white-space: nowrap;
        }

        /* Form Inputs & Grids */
        .grid-3 { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 8px; }
        .grid-2 { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 6px 12px; }
        .field-label {
            display: block;
            font-size: 10px;
            font-weight: 700;
            color: #64748b;
            text-transform: uppercase;
            margin-bottom: 3px;
        }
        .ctrl {
            width: 100%;
            padding: 6px 8px;
            font-size: 12px;
            color: #1e293b;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 6px;
            outline: none;
        }
        .ctrl:focus { border-color: #6366f1; box-shadow: 0 0 0 2px rgba(99, 102, 241, 0.2); }
        .ctrl-bold { font-weight: 600; }
        .chk-label {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            font-size: 11.5px;
            color: #334155;
            cursor: pointer;
        }
        .chk-label.accent { color: #4338ca; font-weight: 600; }
        .chk-label input[type="checkbox"] { width: 14px; height: 14px; accent-color: #4f46e5; cursor: pointer; }

        /* Variables & Rich Text Toolbars */
        .var-bar {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 6px;
            padding: 6px 8px;
            background: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 8px;
        }
        .var-pill {
            font-family: Consolas, monospace;
            font-size: 11px;
            padding: 2px 8px;
            border-radius: 999px;
            background: #ffffff;
            color: #4338ca;
            border: 1px solid #c7d2fe;
            cursor: pointer;
            user-select: none;
        }
        .var-pill:hover { background: #eef2ff; }
        .rte-toolbar {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 4px;
            padding: 5px 8px;
            background: #f1f5f9;
            border: 1px solid #cbd5e1;
            border-bottom: 0;
            border-radius: 8px 8px 0 0;
        }
        .rte-btn {
            border: 0;
            background: transparent;
            padding: 2px 7px;
            border-radius: 4px;
            font-size: 11.5px;
            color: #1e293b;
            cursor: pointer;
        }
        .rte-btn:hover { background: #ffffff; }
        .rte-sep { width: 1px; height: 14px; background: #cbd5e1; margin: 0 2px; }
        .rte-select {
            font-size: 11px;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 4px;
            padding: 2px 4px;
            color: #334155;
            cursor: pointer;
        }
        .swatch {
            width: 14px;
            height: 14px;
            border-radius: 50%;
            border: 1px solid #cbd5e1;
            cursor: pointer;
            padding: 0;
        }
        .rte-box {
            width: 100%;
            min-height: 88px;
            max-height: 200px;
            overflow-y: auto;
            padding: 8px 10px;
            font-size: 12px;
            line-height: 1.5;
            color: #1e293b;
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 0 0 8px 8px;
            outline: none;
        }
        .rte-box:focus { border-color: #6366f1; box-shadow: 0 0 0 2px rgba(99, 102, 241, 0.2); }

        /* Preview Window */
        .preview-card {
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 12px;
            overflow: hidden;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
        }
        .preview-topbar {
            background: #1e293b;
            color: #e2e8f0;
            padding: 10px 16px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            font-size: 12px;
        }
        .traffic-dots { display: flex; align-items: center; gap: 7px; }
        .dot-r { width: 10px; height: 10px; border-radius: 50%; background: #f43f5e; display: inline-block; }
        .dot-y { width: 10px; height: 10px; border-radius: 50%; background: #fbbf24; display: inline-block; }
        .dot-g { width: 10px; height: 10px; border-radius: 50%; background: #10b981; display: inline-block; }
        .preview-headers {
            background: #f8fafc;
            border-bottom: 1px solid #e2e8f0;
            padding: 14px 16px;
            display: flex;
            flex-direction: column;
            gap: 8px;
            font-size: 12px;
        }
        .hdr-row {
            display: grid;
            grid-template-columns: 56px 1fr;
            align-items: center;
            gap: 6px;
        }
        .hdr-lbl { color: #94a3b8; font-weight: 600; }
        .hdr-subj {
            padding-top: 8px;
            border-top: 1px solid #e2e8f0;
        }
        .subj-val { font-size: 13.5px; font-weight: 700; color: #0f172a; padding: 2px 6px; }
        .preview-body-wrap { padding: 24px 28px; background: #ffffff; overflow-x: auto; }

        /* Email Body & Table Styles */
        .email-body {
            font-family: Calibri, Arial, sans-serif;
            font-size: 11pt;
            color: #000000;
        }
        .email-table {
            border-collapse: collapse;
            width: auto;
            border: 1px solid #000000;
            font-size: 10.5pt;
        }
        .email-table th {
            background-color: #e6005c;
            color: #ffffff;
            border: 1px solid #000000;
            padding: 5px 12px;
            text-align: center;
            font-weight: bold;
            white-space: nowrap;
        }
        .email-table td {
            border: 1px solid #000000;
            padding: 4px 10px;
            text-align: center;
            background-color: #fdf6e3;
            vertical-align: middle;
            white-space: nowrap;
        }
        .email-table td.remarks-cell {
            white-space: normal;
            max-width: 280px;
        }
        .email-table.excel-retained { border: 1px solid #000000; }
        .email-table.excel-retained th,
        .email-table.excel-retained td { border: 1px solid #000000; }
        .email-table .totals-row td { background-color: #ffff00; font-weight: bold; }
        .email-table .note-row td { background-color: #ffff00; font-weight: bold; }
        .email-table .note-row td.note-value {
            background-color: #ffffff;
            color: #1f4e79;
            font-weight: normal;
            text-align: left;
            padding-left: 10px;
        }
        .text-green { color: #00b050 !important; font-weight: bold; }
        .text-red { color: #ff0000 !important; font-weight: bold; }
        .bg-red-row td { background-color: #ff0000 !important; color: #ffffff !important; font-weight: bold; }
        .bg-red-row td.text-green, .bg-red-row td.text-red { color: #ffffff !important; }
    </style>
</head>
<body>

    <header class="app-header">
        <div class="header-inner">
            <div class="brand-wrap">
                <div class="brand-icon">
                    <svg width="22" height="22" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M3 8l7.89 5.26a2 2 0 002.22 0L21 8M5 19h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v10a2 2 0 002 2z"></path>
                    </svg>
                </div>
                <div>
                    <div class="brand-title-row">
                        <h1 class="brand-title">Outlook Email Automator</h1>
                        <span id="memoryBadge" class="status-pill">Connecting...</span>
                    </div>
                    <p class="brand-sub">Offline-ready desktop app &bull; auto-saving routing, templates, fonts &amp; native Excel formatting</p>
                </div>
            </div>

            <div class="header-actions">
                <span id="copyFeedback" class="copy-pill">Copied</span>
                <button type="button" onclick="copyText('emailSubject')" class="btn btn-outline">Copy Subject</button>
                <button type="button" onclick="copyRichText('emailBodyContent')" class="btn btn-outline">Copy Body</button>
                <button type="button" onclick="openOutlookDraft()" class="btn btn-primary">Open in Outlook</button>
                <button type="button" onclick="batchOutlookDrafts()" class="btn btn-emerald">Batch Outlook Drafts</button>
                <button type="button" onclick="exportEML()" class="btn btn-dark">.EML</button>
                <button type="button" onclick="batchExportZip()" class="btn btn-slate">.ZIP</button>
            </div>
        </div>
    </header>

    <main class="app-main">
        <div class="left-col">
            <div id="statusToast" class="toast hidden">
                <span id="statusToastMsg"></span>
                <button type="button" onclick="document.getElementById('statusToast').classList.add('hidden')" class="toast-close">x</button>
            </div>

            <!-- Card 1 & 2: Data Sources + Parameters & Layout -->
            <div class="card card-stack">
                <div class="sec-row">
                    <span class="sec-title"><span class="dot-indigo"></span>1. Data Sources</span>
                    <div class="pill-group">
                        <button type="button" onclick="toggleBubble('tableUploadBubble')" id="btnTableBubble" class="pill-btn active">
                            <span id="tableBubbleText">Table (.xlsx)</span>
                        </button>
                        <button type="button" onclick="toggleBubble('routingUploadBubble')" id="btnRoutingBubble" class="pill-btn">
                            <span id="routingBubbleText">Routing (To/CC)</span>
                        </button>
                    </div>
                </div>

                <div id="tableUploadBubble" class="drawer-indigo">
                    <div class="sec-row">
                        <span style="font-size:11.5px; font-weight:700; color:#1e1b4b;">Select Table Excel (.xlsx)</span>
                        <span style="font-size:10px; font-weight:600; color:#4f46e5;">Native Excel DisplayFormat engine</span>
                    </div>
                    <div style="display:flex; align-items:center; gap:8px;">
                        <button type="button" id="btnPickExcel" onclick="pickExcelFile()" class="btn-pill-indigo">Choose Excel File</button>
                        <span id="excelFileLabel" class="file-status">Using sample data</span>
                    </div>
                    <div id="sheetSelectorRow" class="hidden sec-row" style="padding-top:4px;">
                        <label for="sheetSelect" style="font-size:10px; font-weight:700; color:#312e81; text-transform:uppercase;">Active Sheet:</label>
                        <select id="sheetSelect" onchange="handleSheetChange()" class="ctrl ctrl-bold" style="width:auto; min-width:140px; padding:3px 8px;"></select>
                    </div>
                </div>

                <div id="routingUploadBubble" class="drawer-slate hidden">
                    <div class="sec-row">
                        <span style="font-size:11.5px; font-weight:700; color:#334155;">Select Routing (.xlsx)</span>
                        <button type="button" onclick="downloadDemoRouting()" class="btn-mini-link">Get Demo File</button>
                    </div>
                    <div style="display:flex; align-items:center; gap:8px;">
                        <button type="button" onclick="pickRoutingFile()" class="btn-pill-slate">Choose Routing File</button>
                        <span style="font-size:10.5px; color:#64748b;">Auto-remembered on Windows</span>
                    </div>
                </div>

                <hr class="divider">

                <div class="card-stack" style="gap:10px;">
                    <h2 class="sec-title"><span class="dot-indigo"></span>2. Parameters &amp; Layout</h2>

                    <div class="grid-3">
                        <div>
                            <label for="regionSelect" class="field-label">Region (RSE)</label>
                            <select id="regionSelect" class="ctrl ctrl-bold" onchange="renderEmail()">
                                <option value="R4">R4</option>
                                <option value="A2">A2</option>
                                <option value="N4">N4</option>
                            </select>
                        </div>
                        <div>
                            <label for="shortDate" class="field-label">Short Date</label>
                            <input type="text" id="shortDate" class="ctrl" oninput="scheduleTextRender()">
                        </div>
                        <div>
                            <label for="longDate" class="field-label">Long Date</label>
                            <input type="text" id="longDate" class="ctrl" oninput="scheduleTextRender()">
                        </div>
                    </div>

                    <div class="grid-2" style="padding-top:2px;">
                        <label class="chk-label">
                            <input type="checkbox" id="mergeGroupCells" checked onchange="onSettingChange()">
                            <span>Respect Excel merged cells</span>
                        </label>
                        <label class="chk-label">
                            <input type="checkbox" id="showTotalRow" checked onchange="onSettingChange()">
                            <span>Show Total row</span>
                        </label>
                        <label class="chk-label">
                            <input type="checkbox" id="includeNoteRows" checked onchange="onSettingChange()">
                            <span>Include bottom notes</span>
                        </label>
                        <label class="chk-label accent">
                            <input type="checkbox" id="retainExcelDesign" checked onchange="onSettingChange()">
                            <span>Retain Excel table design</span>
                        </label>
                    </div>

                    <div class="grid-3" style="padding-top:8px; border-top:1px solid #f1f5f9;">
                        <div>
                            <label for="globalFontFamily" class="field-label">Email Font</label>
                            <select id="globalFontFamily" onchange="onSettingChange()" class="ctrl">
                                <option value="Calibri, Arial, sans-serif" selected>Calibri</option>
                                <option value="Segoe UI, Arial, sans-serif">Segoe UI</option>
                                <option value="Arial, Helvetica, sans-serif">Arial</option>
                                <option value="Aptos, Calibri, sans-serif">Aptos</option>
                                <option value="Verdana, Geneva, sans-serif">Verdana</option>
                                <option value="Tahoma, Geneva, sans-serif">Tahoma</option>
                                <option value="Times New Roman, Times, serif">Times New Roman</option>
                            </select>
                        </div>
                        <div>
                            <label for="bodyFontSize" class="field-label">Body &amp; Sig Size</label>
                            <select id="bodyFontSize" onchange="onSettingChange()" class="ctrl">
                                <option value="9pt">9 pt</option>
                                <option value="10pt">10 pt</option>
                                <option value="10.5pt">10.5 pt</option>
                                <option value="11pt" selected>11 pt</option>
                                <option value="12pt">12 pt</option>
                                <option value="13pt">13 pt</option>
                                <option value="14pt">14 pt</option>
                            </select>
                        </div>
                        <div>
                            <label for="tableFontSize" class="field-label">Table Font Size</label>
                            <select id="tableFontSize" onchange="onSettingChange()" class="ctrl">
                                <option value="8.5pt">8.5 pt</option>
                                <option value="9pt">9 pt</option>
                                <option value="9.5pt">9.5 pt</option>
                                <option value="10pt">10 pt</option>
                                <option value="10.5pt" selected>10.5 pt</option>
                                <option value="11pt">11 pt</option>
                                <option value="12pt">12 pt</option>
                            </select>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Card 3: Customize Template -->
            <div class="card card-stack" style="gap:10px;">
                <div class="sec-row">
                    <h2 class="sec-title"><span class="dot-indigo"></span>3. Customize Template</h2>
                    <span class="muted-hint">Auto-saved to disk</span>
                </div>

                <div class="var-bar">
                    <span style="font-size:10px; font-weight:700; color:#64748b; text-transform:uppercase; padding:0 4px;">Variables:</span>
                    <span draggable="true" ondragstart="handleDragStart(event, '{region}')" onclick="insertVariable('{region}')" class="var-pill">{region}</span>
                    <span draggable="true" ondragstart="handleDragStart(event, '{shortDate}')" onclick="insertVariable('{shortDate}')" class="var-pill">{shortDate}</span>
                    <span draggable="true" ondragstart="handleDragStart(event, '{longDate}')" onclick="insertVariable('{longDate}')" class="var-pill">{longDate}</span>
                </div>

                <div>
                    <label for="subjectTemplate" class="field-label">Subject Line</label>
                    <input type="text" id="subjectTemplate" onfocus="lastFocusedTarget = this" onblur="saveMemoryToDisk()" ondragover="allowDrop(event)" ondrop="handleDrop(event)" class="ctrl" value="RE: Shelving Status of Ventrax HFA Inhaler {shortDate} of {region}" oninput="scheduleTextRender(true)">
                </div>

                <div>
                    <label class="field-label">Opening Body Text</label>
                    <div class="rte-toolbar">
                        <button type="button" onmousedown="event.preventDefault(); execBodyCmd('bold')" class="rte-btn" style="font-weight:700;">B</button>
                        <button type="button" onmousedown="event.preventDefault(); execBodyCmd('italic')" class="rte-btn" style="font-style:italic; font-family:Georgia, serif;">I</button>
                        <button type="button" onmousedown="event.preventDefault(); execBodyCmd('underline')" class="rte-btn" style="text-decoration:underline;">U</button>
                        <span class="rte-sep"></span>
                        <button type="button" onmousedown="event.preventDefault(); changeRichFontSize('bodyEditor', -1)" class="rte-btn" style="font-weight:600;">A-</button>
                        <button type="button" onmousedown="event.preventDefault(); changeRichFontSize('bodyEditor', 1)" class="rte-btn" style="font-weight:600;">A+</button>
                        <select onchange="applyExactFontSize('bodyEditor', this.value); this.selectedIndex=0;" class="rte-select">
                            <option value="">Size</option>
                            <option value="9pt">9 pt</option>
                            <option value="10pt">10 pt</option>
                            <option value="11pt">11 pt</option>
                            <option value="12pt">12 pt</option>
                            <option value="14pt">14 pt</option>
                            <option value="16pt">16 pt</option>
                        </select>
                        <span class="rte-sep"></span>
                        <label style="display:inline-flex; align-items:center; gap:3px; padding:2px 5px; cursor:pointer; font-size:11px; font-weight:700;">
                            <span id="colorIndicator" style="text-decoration:underline; text-decoration-thickness:2px;">A</span>
                            <input type="color" value="#e6005c" onchange="applyBodyColor(this.value)" style="width:14px; height:14px; padding:0; border:0; background:transparent; cursor:pointer;">
                        </label>
                        <button type="button" onmousedown="event.preventDefault(); applyBodyColor('#000000')" class="swatch" style="background:#000000;"></button>
                        <button type="button" onmousedown="event.preventDefault(); applyBodyColor('#1f4e79')" class="swatch" style="background:#1f4e79;"></button>
                        <button type="button" onmousedown="event.preventDefault(); applyBodyColor('#dc2626')" class="swatch" style="background:#dc2626;"></button>
                        <button type="button" onmousedown="event.preventDefault(); applyBodyColor('#16a34a')" class="swatch" style="background:#16a34a;"></button>
                        <button type="button" onmousedown="event.preventDefault(); execBodyCmd('hiliteColor', '#fef08a')" class="rte-btn" style="background:#fef08a; font-weight:700; font-size:10.5px;">H</button>
                        <button type="button" onmousedown="event.preventDefault(); execBodyCmd('removeFormat'); onSettingChange();" class="rte-btn" style="margin-left:auto; color:#64748b; font-size:10.5px;">Clear</button>
                    </div>
                    <div id="bodyEditor" contenteditable="true" onfocus="lastFocusedTarget = this" onblur="saveMemoryToDisk()" ondragover="allowDrop(event)" ondrop="handleDrop(event)" oninput="scheduleTextRender(true)" class="rte-box">Dear Vai,<br><br>Please find below the MPE-wise shelving status of Ventrax HFA Inhaler (VHI) as of {longDate}</div>
                </div>
            </div>

            <!-- Card 4: Append Signature -->
            <div class="card">
                <div class="sec-row">
                    <label class="chk-label" style="font-weight:700; text-transform:uppercase; letter-spacing:0.05em; color:#0f172a;">
                        <input type="checkbox" id="includeSignature" checked onchange="onSettingChange()">
                        <span>4. Append Signature</span>
                    </label>
                    <button type="button" onclick="toggleBubble('signatureEditorDrawer')" class="btn-mini-link" style="border:0;">Edit Details</button>
                </div>

                <div id="signatureEditorDrawer" class="card-stack" style="margin-top:12px; padding-top:10px; border-top:1px solid #f1f5f9; gap:8px;">
                    <div class="sec-row">
                        <span style="font-size:10px; font-weight:700; color:#64748b; text-transform:uppercase;">Signature Editor (Auto-Saved)</span>
                        <div style="display:flex; align-items:center; gap:10px;">
                            <label style="font-size:10.5px; color:#4f46e5; font-weight:600; cursor:pointer;">
                                + Custom Logo
                                <input type="file" accept="image/*" class="hidden" onchange="handleSigLogoUpload(event)">
                            </label>
                            <button type="button" onclick="resetDefaultSignature()" style="border:0; background:transparent; font-size:10.5px; color:#94a3b8; cursor:pointer;">Reset</button>
                        </div>
                    </div>

                    <div>
                        <div class="rte-toolbar">
                            <button type="button" onmousedown="event.preventDefault(); execSigCmd('bold')" class="rte-btn" style="font-weight:700;">B</button>
                            <button type="button" onmousedown="event.preventDefault(); execSigCmd('italic')" class="rte-btn" style="font-style:italic; font-family:Georgia, serif;">I</button>
                            <button type="button" onmousedown="event.preventDefault(); execSigCmd('underline')" class="rte-btn" style="text-decoration:underline;">U</button>
                            <span class="rte-sep"></span>
                            <button type="button" onmousedown="event.preventDefault(); changeRichFontSize('sigPasteBox', -1)" class="rte-btn" style="font-weight:600;">A-</button>
                            <button type="button" onmousedown="event.preventDefault(); changeRichFontSize('sigPasteBox', 1)" class="rte-btn" style="font-weight:600;">A+</button>
                            <select onchange="applyExactFontSize('sigPasteBox', this.value); this.selectedIndex=0;" class="rte-select">
                                <option value="">Size</option>
                                <option value="8pt">8 pt</option>
                                <option value="9pt">9 pt</option>
                                <option value="10pt">10 pt</option>
                                <option value="11pt">11 pt</option>
                                <option value="12pt">12 pt</option>
                                <option value="14pt">14 pt</option>
                            </select>
                            <span class="rte-sep"></span>
                            <input type="color" value="#1f4e79" onchange="applySigColor(this.value)" style="width:14px; height:14px; padding:0; border:0; background:transparent; cursor:pointer;">
                            <button type="button" onmousedown="event.preventDefault(); execSigCmd('removeFormat'); onSettingChange();" class="rte-btn" style="margin-left:auto; color:#64748b; font-size:10.5px;">Clear</button>
                        </div>

                        <div id="sigPasteBox" contenteditable="true" onblur="saveMemoryToDisk()" oninput="scheduleSigRender(true)" class="rte-box" style="background:#f8fafc; font-size:11.5px;">
                            <p style="margin: 0 0 8px 0; color: #1f4e79; font-weight: bold;">Thanks and regards,</p>
                            <p style="margin: 0; color: #595959;">
                                <span style="color: #2e75b6; font-weight: bold;">S.M. Masrakul Islam Medha</span> | Brand Executive, Strategic Brand Management | Beximco Pharmaceuticals PLC. | 19 Dhanmondi R/A, Road #7, Dhaka 1205 | Bangladesh
                            </p>
                            <p style="margin: 3px 0 0 0; color: #595959;">
                                | <strong>Cell</strong> +88 <a href="tel:+8801760021915" style="color: #954f72; text-decoration: underline;">01760021915</a> | <strong>Fax</strong> <a href="tel:+880258613888" style="color: #954f72; text-decoration: underline;">+880 2 58613888</a> | <a href="mailto:mke@bpl.net" style="color: #0563c1; text-decoration: underline;">mke@bpl.net</a> | <a href="http://www.beximcopharma.com" style="color: #0563c1; text-decoration: underline;">www.beximcopharma.com</a>
                            </p>
                        </div>
                    </div>

                    <div class="sec-row" style="background:#f8fafc; padding:6px 10px; border-radius:6px; border:1px solid #e2e8f0; font-size:10.5px;">
                        <label class="chk-label" style="font-size:10.5px; color:#475569;">
                            <input type="checkbox" id="autoDetectLogo" checked onchange="onSettingChange()">
                            <span>Auto-show Beximco Pharma logo</span>
                        </label>
                        <button type="button" id="clearCustomLogoBtn" onclick="clearCustomSigLogo()" class="hidden" style="border:0; background:transparent; color:#e11d48; font-weight:600; font-size:10.5px; cursor:pointer;">Remove Uploaded Logo</button>
                    </div>
                </div>
            </div>
        </div>

        <!-- Right Column: Live Outlook Draft Preview -->
        <div class="preview-card">
            <div class="preview-topbar">
                <div class="traffic-dots">
                    <span class="dot-r"></span>
                    <span class="dot-y"></span>
                    <span class="dot-g"></span>
                    <span style="margin-left:6px; font-weight:600; color:#cbd5e1;">Live Outlook Draft Preview</span>
                </div>
                <span style="font-size:11px; color:#94a3b8;">Edits to To/Cc are remembered per region</span>
            </div>

            <div class="preview-headers">
                <div class="hdr-row">
                    <span class="hdr-lbl">From</span>
                    <span style="color:#334155; font-weight:500; padding:2px 6px;">SBM-(MKE)-S.M. Masrakul Islam Medha</span>
                </div>
                <div class="hdr-row">
                    <span class="hdr-lbl">To</span>
                    <input type="text" id="emailTo" oninput="saveCurrentRoutingEdit()" class="ctrl" value="">
                </div>
                <div class="hdr-row">
                    <span class="hdr-lbl">Cc</span>
                    <input type="text" id="emailCc" oninput="saveCurrentRoutingEdit()" class="ctrl" value="">
                </div>
                <div class="hdr-row hdr-subj">
                    <span class="hdr-lbl">Subject</span>
                    <div class="subj-val" id="emailSubject"></div>
                </div>
            </div>

            <div class="preview-body-wrap">
                <div class="email-body" id="emailBodyContent">
                    <div id="dynamicBodyText"></div>
                    <div id="tableContainer"></div>
                    <div id="signatureContainer"></div>
                </div>
            </div>
        </div>
    </main>

    <script>
        let lastFocusedTarget = null;
        let customSigLogoData = null;
        let regionNotes = {};
        let regionHeaders = {};
        let regionHeaderStyles = {};
        let regionExplicitMerges = {};
        let saveTimer = null;
        let textRenderTimer = null;
        let sigRenderTimer = null;
        let lastSavedJson = "";
        let isBusy = false;
        let desktopMemoryLoaded = false;

        function escapeHtml(str) {
            return String(str ?? '')
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;');
        }

        function encodeMimeHeader(str) {
            const text = String(str ?? '');
            if (/^[\x20-\x7E]*$/.test(text)) return text;
            const bytes = new TextEncoder().encode(text);
            let bin = '';
            for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
            return `=?UTF-8?B?${btoa(bin)}?=`;
        }

        function parseNumericCell(val) {
            if (typeof val === 'number') return Number.isFinite(val) ? val : NaN;
            const cleaned = String(val ?? '').trim().replace(/,/g, '');
            if (cleaned === '') return NaN;
            return Number(cleaned);
        }

        const DEFAULT_LOGO_B64 = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAMgAAAAyCAYAAAC0Z5aCAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAH1SURBVGhD7djbbsIwEAXQvjfpv//puzgldk2J7e7a8gVzTCCK1x7aFv8mXGZmZiY9k05E7X/v/z9cE0wKk70qjQWwZ2YvG1PZqj5r/T53m0r/jJtL7Lq9s6lX0zZtvP1W+1c3/GjX1cZ36Z6c3H3fHq3P+/4rNq2T3m9u78+J11bT80Jq207f2+zU/tA2vN4n3eZ/y0qVwG95O/b2m1695f3/v7uL2eF1+5/hV0451Xo/rZ83t/zL4u3P92f1F8F8M/N3p8r/0M1u34eX/3/Gf1Vj9+P19vN6tq6n7X/1u/v1vP/+T6Hn5t7+Xv72Lq3H2d+bTj8/7l0L/a9t/c+f31P6X//dvdv3f8n1f2n73e/gV2xP8Gk8vj4AAAAASUVORK5CYII=";

        let routingData = {
            "R4": { to: "PSL-(NAL)-Md. Nur-A- Alam", cc: "SBM-(ALM)-Mahabub Alam.; PSL-(KNH)-Kazi Nurul Hoque; PSL-(MDR)-Masud Rana khan; PSL-(ANL)-Ahsanul Kabir;" },
            "A2": { to: "PSL-(MZO)-Md. Zakir Hossain", cc: "SBM-(ALM)-Mahabub Alam.; PSL-(KNH)-Kazi Nurul Hoque; PSL-(MDR)-Masud Rana khan; PSL-(ANL)-Ahsanul Kabir;" },
            "N4": { to: "PSL-(KMO)-Kazi Md. Mostafa", cc: "SBM-(RML)-Noor-Ul Azam Khan Romel; SBM-(ALM)-Mahabub Alam.; PSL-(KNH)-Kazi Nurul Hoque;" }
        };

        let tableData = {
            "R4": [
                { "ASE": "R410", "T.Code": "R411", "Shelving Till 15": 1, "Shelving Till 19": 3, "Shelving Till 25": 14, "Shelving Till 28": 14, "New Shelving": 0, "Remarks": "" },
                { "ASE": "R410", "T.Code": "R412", "Shelving Till 15": 1, "Shelving Till 19": 7, "Shelving Till 25": 7, "Shelving Till 28": 9, "New Shelving": 2, "Remarks": "Increased but still below 10. Need more shelving." },
                { "ASE": "R420", "T.Code": "R421", "Shelving Till 15": 4, "Shelving Till 19": 4, "Shelving Till 25": 12, "Shelving Till 28": 12, "New Shelving": 0, "Remarks": "" },
                { "ASE": "R420", "T.Code": "R423", "Shelving Till 15": 4, "Shelving Till 19": 4, "Shelving Till 25": 5, "Shelving Till 28": 13, "New Shelving": 8, "Remarks": "" }
            ],
            "A2": [
                { "RSE": "A2", "ASE": "A210", "MPE": "A211", "Total PB": 3, "Remaining PB Selection": 2 },
                { "RSE": "A2", "ASE": "A220", "MPE": "A221", "Total PB": "No PB selected", "Remaining PB Selection": "No PB selected" },
                { "RSE": "A2", "ASE": "A220", "MPE": "A222", "Total PB": "No PB selected", "Remaining PB Selection": "No PB selected" },
                { "RSE": "A2", "ASE": "A220", "MPE": "A233", "Total PB": "No PB selected", "Remaining PB Selection": "No PB selected" },
                { "RSE": "A2", "ASE": "A250", "MPE": "A251", "Total PB": 1, "Remaining PB Selection": 4 }
            ],
            "N4": [
                { "ASE": "N410", "T.Code": "N411", "Shelving Till 15": 12, "Shelving Till 19": 18, "Shelving Till 25": 20, "Shelving Till 28": 22, "New Shelving": 2, "Remarks": "" },
                { "ASE": "N420", "T.Code": "N421", "Shelving Till 15": 4, "Shelving Till 19": 10, "Shelving Till 25": 14, "Shelving Till 28": 12, "New Shelving": -2, "Remarks": "" }
            ]
        };

        function showStatus(msg, isError = false) {
            const toast = document.getElementById('statusToast');
            const msgEl = document.getElementById('statusToastMsg');
            if (!toast || !msgEl) return;
            toast.className = isError ? 'toast error' : 'toast';
            msgEl.innerText = msg;
            clearTimeout(toast._hideTimer);
            toast._hideTimer = setTimeout(() => { toast.classList.add('hidden'); }, 5500);
        }

        window.onerror = function(msg, src, line) {
            showStatus(`UI Error (line ${line}): ${msg}`, true);
        };
        window.addEventListener('unhandledrejection', function(e) {
            showStatus(`App Error: ${e.reason}`, true);
        });

        function scheduleSaveMemory() {
            clearTimeout(saveTimer);
            saveTimer = setTimeout(saveMemoryToDisk, 800);
        }

        async function saveMemoryToDisk() {
            const payload = {
                routingData,
                subjectTemplate: document.getElementById('subjectTemplate').value,
                bodyHtml: document.getElementById('bodyEditor').innerHTML,
                sigHtml: document.getElementById('sigPasteBox').innerHTML,
                includeSignature: document.getElementById('includeSignature').checked,
                autoDetectLogo: document.getElementById('autoDetectLogo').checked,
                customSigLogoData,
                globalFontFamily: document.getElementById('globalFontFamily').value,
                bodyFontSize: document.getElementById('bodyFontSize').value,
                tableFontSize: document.getElementById('tableFontSize').value,
                mergeGroupCells: document.getElementById('mergeGroupCells').checked,
                showTotalRow: document.getElementById('showTotalRow').checked,
                includeNoteRows: document.getElementById('includeNoteRows').checked,
                retainExcelDesign: document.getElementById('retainExcelDesign').checked
            };
            const serialized = JSON.stringify(payload);
            if (serialized === lastSavedJson) return;
            lastSavedJson = serialized;
            try {
                if (window.pywebview && window.pywebview.api) {
                    await window.pywebview.api.save_profile(serialized);
                } else {
                    localStorage.setItem('outlook_automator_profile', serialized);
                }
            } catch (e) { console.error("Memory save error:", e); }
        }

        async function loadMemoryFromDisk() {
            let raw = null;
            try {
                if (window.pywebview && window.pywebview.api) {
                    raw = await window.pywebview.api.load_profile();
                } else {
                    raw = localStorage.getItem('outlook_automator_profile');
                }
            } catch (e) { console.error("Memory load error:", e); }

            if (!raw) return;
            lastSavedJson = raw;
            try {
                const p = JSON.parse(raw);
                if (p.routingData && typeof p.routingData === 'object') routingData = p.routingData;
                if (p.subjectTemplate !== undefined && String(p.subjectTemplate).trim() !== "") document.getElementById('subjectTemplate').value = p.subjectTemplate;
                if (p.bodyHtml !== undefined && String(p.bodyHtml).trim() !== "") document.getElementById('bodyEditor').innerHTML = p.bodyHtml;
                if (p.sigHtml !== undefined && String(p.sigHtml).trim() !== "") document.getElementById('sigPasteBox').innerHTML = p.sigHtml;
                if (p.includeSignature !== undefined) document.getElementById('includeSignature').checked = p.includeSignature;
                if (p.autoDetectLogo !== undefined) document.getElementById('autoDetectLogo').checked = p.autoDetectLogo;
                if (p.customSigLogoData) {
                    customSigLogoData = p.customSigLogoData;
                    document.getElementById('clearCustomLogoBtn').classList.remove('hidden');
                }
                if (p.globalFontFamily) {
                    const fontSel = document.getElementById('globalFontFamily');
                    const cleanVal = p.globalFontFamily.replace(/['"]/g, '');
                    const matchOpt = Array.from(fontSel.options).find(o => o.value === p.globalFontFamily || o.value === cleanVal);
                    fontSel.value = matchOpt ? matchOpt.value : fontSel.options[0].value;
                }
                if (p.bodyFontSize) document.getElementById('bodyFontSize').value = p.bodyFontSize;
                if (p.tableFontSize) document.getElementById('tableFontSize').value = p.tableFontSize;
                if (p.mergeGroupCells !== undefined) document.getElementById('mergeGroupCells').checked = p.mergeGroupCells;
                if (p.showTotalRow !== undefined) document.getElementById('showTotalRow').checked = p.showTotalRow;
                if (p.includeNoteRows !== undefined) document.getElementById('includeNoteRows').checked = p.includeNoteRows;
                if (p.retainExcelDesign !== undefined) document.getElementById('retainExcelDesign').checked = p.retainExcelDesign;
                const rCount = Object.keys(routingData).length;
                if (rCount > 0) document.getElementById('routingBubbleText').innerText = `Routing (${rCount})`;
            } catch (e) { console.error("Profile parse error:", e); }
        }

        function onSettingChange() {
            renderEmail();
            scheduleSaveMemory();
        }

        function scheduleTextRender(shouldSave = false) {
            clearTimeout(textRenderTimer);
            textRenderTimer = setTimeout(() => {
                updateSubjectAndBodyOnly();
                if (shouldSave) scheduleSaveMemory();
            }, 100);
        }

        function scheduleSigRender(shouldSave = false) {
            clearTimeout(sigRenderTimer);
            sigRenderTimer = setTimeout(() => {
                const fontFamily = document.getElementById('globalFontFamily')?.value || "Calibri, Arial, sans-serif";
                const bodyFontSize = document.getElementById('bodyFontSize')?.value || "11pt";
                document.getElementById('signatureContainer').innerHTML = generateSignatureHTML(fontFamily, bodyFontSize);
                if (shouldSave) scheduleSaveMemory();
            }, 120);
        }

        function saveCurrentRoutingEdit() {
            const region = document.getElementById('regionSelect').value;
            if (!region) return;
            if (!routingData[region]) routingData[region] = {};
            routingData[region].to = document.getElementById('emailTo').value;
            routingData[region].cc = document.getElementById('emailCc').value;
            scheduleSaveMemory();
        }

        function toggleBubble(drawerId) {
            const drawers = ['tableUploadBubble', 'routingUploadBubble', 'signatureEditorDrawer'];
            drawers.forEach(id => {
                const el = document.getElementById(id);
                if (!el) return;
                if (id === drawerId) el.classList.toggle('hidden');
                else if (drawerId !== 'signatureEditorDrawer' && id !== 'signatureEditorDrawer') el.classList.add('hidden');
            });
            const tblOpen = !document.getElementById('tableUploadBubble').classList.contains('hidden');
            const rtOpen = !document.getElementById('routingUploadBubble').classList.contains('hidden');
            document.getElementById('btnTableBubble').classList.toggle('active', tblOpen);
            document.getElementById('btnRoutingBubble').classList.toggle('active', rtOpen);
        }

        function execBodyCmd(cmd, val = null) {
            const editor = document.getElementById('bodyEditor');
            editor.focus();
            document.execCommand(cmd, false, val);
            scheduleTextRender(true);
        }
        function applyBodyColor(hex) {
            document.getElementById('colorIndicator').style.textDecorationColor = hex;
            execBodyCmd('foreColor', hex);
        }
        function execSigCmd(cmd, val = null) {
            const editor = document.getElementById('sigPasteBox');
            editor.focus();
            document.execCommand(cmd, false, val);
            scheduleSigRender(true);
        }
        function applySigColor(hex) { execSigCmd('foreColor', hex); }

        function applyExactFontSize(editorId, sizeStr) {
            if (!sizeStr) return;
            const editor = document.getElementById(editorId);
            editor.focus();
            const sel = window.getSelection();
            if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return;
            const range = sel.getRangeAt(0);
            const span = document.createElement('span');
            span.style.fontSize = sizeStr;
            span.appendChild(range.extractContents());
            range.insertNode(span);
            sel.removeAllRanges();
            const newRange = document.createRange();
            newRange.selectNodeContents(span);
            sel.addRange(newRange);
            if (editorId === 'bodyEditor') scheduleTextRender(true);
            else scheduleSigRender(true);
        }

        function changeRichFontSize(editorId, delta) {
            const editor = document.getElementById(editorId);
            editor.focus();
            const sel = window.getSelection();
            if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return;
            let currentPt = parseFloat(document.getElementById('bodyFontSize').value) || 11;
            const anchorEl = sel.anchorNode.nodeType === 3 ? sel.anchorNode.parentElement : sel.anchorNode;
            if (anchorEl && editor.contains(anchorEl)) {
                const px = parseFloat(window.getComputedStyle(anchorEl).fontSize);
                if (!isNaN(px)) currentPt = Math.round(px * 0.75);
            }
            const nextPt = Math.max(8, Math.min(28, currentPt + delta));
            applyExactFontSize(editorId, `${nextPt}pt`);
        }

        function handleDragStart(e, variableText) {
            e.dataTransfer.setData('text/plain', variableText);
            e.dataTransfer.effectAllowed = 'copy';
        }
        function allowDrop(e) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; }
        function handleDrop(e) {
            e.preventDefault();
            const variableText = e.dataTransfer.getData('text/plain');
            if (!variableText) return;
            insertIntoTarget(e.currentTarget, variableText);
        }
        function insertVariable(variableText) {
            const target = lastFocusedTarget || document.getElementById('bodyEditor');
            insertIntoTarget(target, variableText);
        }
        function insertIntoTarget(target, textToInsert) {
            target.focus();
            if (target.isContentEditable) {
                document.execCommand('insertText', false, textToInsert);
            } else {
                const start = target.selectionStart || 0;
                const end = target.selectionEnd || 0;
                target.value = target.value.substring(0, start) + textToInsert + target.value.substring(end);
                target.selectionStart = target.selectionEnd = start + textToInsert.length;
            }
            scheduleTextRender(true);
        }

        function handleSigLogoUpload(event) {
            const file = event.target.files[0];
            if (!file) return;
            const reader = new FileReader();
            reader.onload = function(e) {
                const img = new Image();
                img.onload = function() {
                    const maxH = 120;
                    const scale = img.height > maxH ? (maxH / img.height) : 1;
                    const canvas = document.createElement('canvas');
                    canvas.width = Math.max(1, Math.round(img.width * scale));
                    canvas.height = Math.max(1, Math.round(img.height * scale));
                    const ctx = canvas.getContext('2d');
                    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
                    customSigLogoData = canvas.toDataURL('image/png');
                    document.getElementById('clearCustomLogoBtn').classList.remove('hidden');
                    scheduleSigRender(true);
                };
                img.onerror = function() {
                    customSigLogoData = e.target.result;
                    document.getElementById('clearCustomLogoBtn').classList.remove('hidden');
                    scheduleSigRender(true);
                };
                img.src = e.target.result;
            };
            reader.readAsDataURL(file);
        }
        function clearCustomSigLogo() {
            customSigLogoData = null;
            document.getElementById('clearCustomLogoBtn').classList.add('hidden');
            scheduleSigRender(true);
        }
        function resetDefaultSignature() {
            customSigLogoData = null;
            document.getElementById('clearCustomLogoBtn').classList.add('hidden');
            document.getElementById('sigPasteBox').innerHTML = `
                <p style="margin: 0 0 8px 0; color: #1f4e79; font-weight: bold;">Thanks and regards,</p>
                <p style="margin: 0; color: #595959;">
                    <span style="color: #2e75b6; font-weight: bold;">S.M. Masrakul Islam Medha</span> | Brand Executive, Strategic Brand Management | Beximco Pharmaceuticals PLC. | 19 Dhanmondi R/A, Road #7, Dhaka 1205 | Bangladesh
                </p>
                <p style="margin: 3px 0 0 0; color: #595959;">
                    | <strong>Cell</strong> +88 <a href="tel:+8801760021915" style="color: #954f72; text-decoration: underline;">01760021915</a> | <strong>Fax</strong> <a href="tel:+880258613888" style="color: #954f72; text-decoration: underline;">+880 2 58613888</a> | <a href="mailto:mke@bpl.net" style="color: #0563c1; text-decoration: underline;">mke@bpl.net</a> | <a href="http://www.beximcopharma.com" style="color: #0563c1; text-decoration: underline;">www.beximcopharma.com</a>
                </p>
            `;
            scheduleSigRender(true);
        }
        function getAutoLogoHTML(pastedText) {
            if (customSigLogoData) return `<div style="margin-top: 8px;"><img src="${customSigLogoData}" alt="Signature Logo" style="max-height: 38px; width: auto; display: block;"></div>`;
            const autoDetect = document.getElementById('autoDetectLogo');
            if (!autoDetect || !autoDetect.checked) return '';
            const box = document.getElementById('sigPasteBox');
            if (box && box.querySelector('img')) return '';
            const lower = pastedText.toLowerCase();
            if (lower.includes('beximco') || lower.includes('bpl.net') || lower.includes('medha')) {
                return `<div style="margin-top: 8px;"><img src="${DEFAULT_LOGO_B64}" alt="Beximco Pharma Logo" style="height: 38px; width: auto; display: block;"></div>`;
            }
            return '';
        }
        function generateSignatureHTML(fontFamily, fontSize) {
            const include = document.getElementById('includeSignature');
            if (!include || !include.checked) return '';
            const box = document.getElementById('sigPasteBox');
            if (!box) return '';
            const rawHtml = box.innerHTML.trim();
            const plainText = box.innerText.trim();
            if (!plainText && !box.querySelector('img')) return '';
            return `<br><br><div style="font-family: ${fontFamily}; font-size: ${fontSize}; color: #595959; line-height: 1.45;">${rawHtml}${getAutoLogoHTML(plainText)}</div>`;
        }

        async function applyParsedWorkbookResult(res) {
            if (!res || res.cancelled) return;
            if (!res.ok) {
                showStatus(res.error || "Failed to parse Excel file.", true);
                return;
            }
            if (res.fileName) {
                document.getElementById('excelFileLabel').innerText = res.fileName;
            }
            const sheetSelect = document.getElementById('sheetSelect');
            sheetSelect.innerHTML = '';
            (res.sheetNames || []).forEach(name => {
                const opt = document.createElement('option');
                opt.value = name;
                opt.text = name;
                if (name === res.activeSheet) opt.selected = true;
                sheetSelect.appendChild(opt);
            });
            document.getElementById('sheetSelectorRow').classList.toggle('hidden', (res.sheetNames || []).length <= 1);

            tableData = res.tableData || {};
            regionNotes = res.regionNotes || {};
            regionHeaders = res.regionHeaders || {};
            regionHeaderStyles = res.regionHeaderStyles || {};
            regionExplicitMerges = res.regionExplicitMerges || {};

            if (res.extractedRouting) {
                for (const reg in res.extractedRouting) {
                    if (!routingData[reg]) routingData[reg] = {};
                    if (res.extractedRouting[reg].to) routingData[reg].to = res.extractedRouting[reg].to;
                    if (res.extractedRouting[reg].cc) routingData[reg].cc = res.extractedRouting[reg].cc;
                }
            }

            const regions = Object.keys(tableData);
            const select = document.getElementById('regionSelect');
            select.innerHTML = '';
            regions.forEach(region => {
                const option = document.createElement('option');
                option.value = region;
                option.text = region;
                select.appendChild(option);
            });

            if (regions.length > 0) {
                renderEmail();
                scheduleSaveMemory();
                document.getElementById('tableBubbleText').innerText = `Table (${regions.length} RSE)`;
                const eng = res.engineUsed ? ` via ${res.engineUsed}` : "";
                showStatus(`Loaded '${res.activeSheet}' (${regions.length} regions)${eng}!`);
            } else {
                showStatus("No valid region rows found in this sheet.", true);
            }
        }

        async function pollExcelParseJob(btn) {
            const startedAt = Date.now();
            try {
                while (true) {
                    if (Date.now() - startedAt > 90000) {
                        showStatus("Excel parsing timed out after 90s. Try saving a smaller sheet as .xlsx.", true);
                        break;
                    }
                    await new Promise(r => setTimeout(r, 150));
                    const state = await window.pywebview.api.get_parse_status();
                    if (!state || state.status === "running") continue;
                    if (state.status === "done") {
                        await applyParsedWorkbookResult(state.result);
                    } else if (state.status === "error") {
                        showStatus(state.error || "Failed to parse Excel file.", true);
                    }
                    break;
                }
            } catch (err) {
                showStatus("Error checking Excel parse status: " + err, true);
            } finally {
                if (btn) btn.innerText = "Choose Excel File";
                isBusy = false;
            }
        }

        async function pickExcelFile() {
            if (isBusy) return;
            if (!(window.pywebview && window.pywebview.api && window.pywebview.api.pick_and_parse_excel)) {
                showStatus("Desktop bridge is not ready yet. Please wait 1 second and click again.", true);
                return;
            }
            isBusy = true;
            const btn = document.getElementById('btnPickExcel');
            btn.innerText = "Loading...";
            try {
                const startRes = await window.pywebview.api.pick_and_parse_excel();
                if (!startRes || startRes.cancelled) {
                    btn.innerText = "Choose Excel File";
                    isBusy = false;
                    return;
                }
                if (startRes.started) {
                    if (startRes.fileName) {
                        document.getElementById('excelFileLabel').innerText = startRes.fileName;
                    }
                    showStatus(`Reading '${startRes.fileName || "Excel file"}' in background...`);
                    pollExcelParseJob(btn);
                } else {
                    await applyParsedWorkbookResult(startRes);
                    btn.innerText = "Choose Excel File";
                    isBusy = false;
                }
            } catch (err) {
                showStatus("Error reading Excel file: " + err, true);
                btn.innerText = "Choose Excel File";
                isBusy = false;
            }
        }

        async function handleSheetChange() {
            if (isBusy) return;
            const sheetName = document.getElementById('sheetSelect').value;
            if (!(window.pywebview && window.pywebview.api && window.pywebview.api.parse_current_sheet)) return;
            isBusy = true;
            const btn = document.getElementById('btnPickExcel');
            btn.innerText = "Loading...";
            showStatus(`Loading sheet '${sheetName}' in background...`);
            try {
                const startRes = await window.pywebview.api.parse_current_sheet(sheetName);
                if (startRes && startRes.started) {
                    pollExcelParseJob(btn);
                } else {
                    await applyParsedWorkbookResult(startRes);
                    btn.innerText = "Choose Excel File";
                    isBusy = false;
                }
            } catch (err) {
                showStatus("Error switching sheet: " + err, true);
                btn.innerText = "Choose Excel File";
                isBusy = false;
            }
        }

        async function pickRoutingFile() {
            if (isBusy) return;
            if (!(window.pywebview && window.pywebview.api && window.pywebview.api.pick_and_parse_routing)) {
                showStatus("Desktop bridge is not ready yet.", true);
                return;
            }
            isBusy = true;
            try {
                const res = await window.pywebview.api.pick_and_parse_routing();
                if (!res || res.cancelled) return;
                if (!res.ok) { showStatus(res.error || "Routing import failed.", true); return; }
                for (const reg in res.routing) {
                    if (!routingData[reg]) routingData[reg] = {};
                    if (res.routing[reg].to) routingData[reg].to = res.routing[reg].to;
                    if (res.routing[reg].cc) routingData[reg].cc = res.routing[reg].cc;
                }
                renderEmail();
                saveMemoryToDisk();
                if (res.count > 0) {
                    document.getElementById('routingBubbleText').innerText = `Routing (${res.count})`;
                    document.getElementById('routingUploadBubble').classList.add('hidden');
                    showStatus(`Saved routing (To/CC) for ${res.count} regions to Windows memory!`);
                }
            } finally {
                isBusy = false;
            }
        }

        async function downloadDemoRouting() {
            if (window.pywebview && window.pywebview.api && window.pywebview.api.save_demo_routing) {
                const res = await window.pywebview.api.save_demo_routing();
                if (res) showStatus("Saved Demo_Routing_Template.xlsx!");
            }
        }

        function generateTableHTML(region, fontFamily, tableFontSize) {
            const data = tableData[region];
            if (!data || data.length === 0) return "<p style='color:#e11d48; font-style:italic;'>No data available for this region.</p>";

            const excludeKeys = ['to', 'cc', 'isredrow', 'cc: zsi', 'fixed cc', '_styles'];
            const columns = regionHeaders[region] || Object.keys(data[0]).filter(key => !excludeKeys.includes(key.toLowerCase().trim()));
            const mergeEnabled = document.getElementById('mergeGroupCells')?.checked ?? true;
            const showTotalRow = document.getElementById('showTotalRow')?.checked ?? true;
            const includeNotes = document.getElementById('includeNoteRows')?.checked ?? true;
            const retainDesign = document.getElementById('retainExcelDesign')?.checked ?? false;

            const notes = includeNotes ? (regionNotes[region] || []) : [];
            const flaggedCodes = new Set();
            notes.forEach(n => {
                String(n.detail || '').split(/[,;\s]+/).forEach(tok => { if (tok.trim()) flaggedCodes.add(tok.trim().toUpperCase()); });
            });

            let totals = {};
            let isColumnNumeric = {};
            columns.forEach(col => {
                totals[col] = 0;
                const numericValues = data.map(r => parseNumericCell(r[col])).filter(v => !Number.isNaN(v));
                let isNum = numericValues.length > 0;
                if (/code|ase|rse|mpe|territory|specialty|speciality|remarks|%/i.test(col)) isNum = false;
                isColumnNumeric[col] = isNum;
            });

            const cellMap = Array.from({ length: data.length }, () => {
                const obj = {};
                columns.forEach(col => { obj[col] = { rs: 1, cs: 1 }; });
                return obj;
            });

            const explicitMerges = regionExplicitMerges[region] || [];

            if (mergeEnabled) {
                for (let r = 0; r < data.length; r++) {
                    const mRow = explicitMerges[r] || {};
                    for (let cIdx = 0; cIdx < columns.length; cIdx++) {
                        const col = columns[cIdx];
                        if (cellMap[r][col] === null) continue;
                        const m = mRow[col];
                        if (m && !m.covered && (m.rs > 1 || m.cs > 1)) {
                            const maxRs = Math.min(m.rs || 1, data.length - r);
                            const maxCs = Math.min(m.cs || 1, columns.length - cIdx);
                            let safeRs = 1;
                            while (safeRs < maxRs) {
                                const checkRow = explicitMerges[r + safeRs] || {};
                                if (checkRow[col] && checkRow[col].covered) safeRs++;
                                else break;
                            }
                            let safeCs = 1;
                            while (safeCs < maxCs) {
                                const nextCol = columns[cIdx + safeCs];
                                if (mRow[nextCol] && mRow[nextCol].covered) safeCs++;
                                else break;
                            }
                            if (safeRs > 1 || safeCs > 1) {
                                cellMap[r][col] = { rs: safeRs, cs: safeCs };
                                for (let rr = r; rr < r + safeRs; rr++) {
                                    for (let cc = cIdx; cc < cIdx + safeCs; cc++) {
                                        if (rr === r && cc === cIdx) continue;
                                        cellMap[rr][columns[cc]] = null;
                                    }
                                }
                            }
                        }
                    }
                }

            }

            const tableCls = retainDesign ? "email-table excel-retained" : "email-table";
            let html = `<table class="${tableCls}" style="font-family: ${fontFamily}; font-size: ${tableFontSize};"><thead><tr>`;
            columns.forEach(col => {
                let thStyle = "";
                if (retainDesign) {
                    const hs = (regionHeaderStyles[region] && regionHeaderStyles[region][col]) ? regionHeaderStyles[region][col] : {};
                    const bg = hs.bg || "#ffffff";
                    const fg = hs.color || "#000000";
                    const al = hs.align || "center";
                    thStyle = `background-color: ${bg}; color: ${fg}; text-align: ${al};`;
                    if (hs.bold) thStyle += ' font-weight:bold;';
                    if (hs.italic) thStyle += ' font-style:italic;';
                    if (hs.fontName) thStyle += ` font-family:'${String(hs.fontName).replace(/['\\]/g, '')}';`;
                    if (hs.fontSize) thStyle += ` font-size:${hs.fontSize}pt;`;
                    if (hs.widthPx) thStyle += ` width:${hs.widthPx}px; min-width:${hs.widthPx}px;`;
                }
                html += `<th style="${thStyle}">${escapeHtml(col)}</th>`;
            });
            html += `</tr></thead><tbody>`;

            data.forEach((row, rIdx) => {
                let rowClass = (!retainDesign && row.isRedRow) ? "class='bg-red-row'" : "";
                const rowStyleParts = [];
                if (retainDesign && row._rowHeightPx) rowStyleParts.push(`height:${row._rowHeightPx}px`);
                if (retainDesign && row._rowHidden) rowStyleParts.push('display:none');
                const rowHeightStyle = rowStyleParts.length ? ` style="${rowStyleParts.join(';')};"` : "";
                html += `<tr ${rowClass}${rowHeightStyle}>`;
                columns.forEach(col => {
                    const info = cellMap[rIdx][col];
                    if (mergeEnabled && info === null) return;

                    let val = row[col] !== undefined ? row[col] : '';
                    const numParsed = parseNumericCell(val);
                    if (isColumnNumeric[col] && !Number.isNaN(numParsed)) {
                        totals[col] += numParsed;
                    }

                    const rsAttr = (mergeEnabled && info && info.rs > 1) ? ` rowspan="${info.rs}"` : '';
                    const csAttr = (mergeEnabled && info && info.cs > 1) ? ` colspan="${info.cs}"` : '';

                    let cellClasses = [];
                    let inlineStyles = [];
                    const isLongOrRemarks = col.toLowerCase() === 'remarks' || String(val).length > 28;
                    if (isLongOrRemarks) cellClasses.push('remarks-cell');

                    if (retainDesign) {
                        const cs = (row._styles && row._styles[col]) ? row._styles[col] : {};
                        if (cs.bg) inlineStyles.push(`background-color: ${cs.bg}`);
                        if (cs.color) inlineStyles.push(`color: ${cs.color}`);
                        if (cs.bold) inlineStyles.push(`font-weight: bold`);
                        if (cs.italic) inlineStyles.push(`font-style: italic`);
                        if (cs.underline) inlineStyles.push(`text-decoration: underline`);
                        if (cs.strike) inlineStyles.push(`text-decoration: line-through`);
                        if (cs.align) inlineStyles.push(`text-align: ${cs.align}`);
                        if (cs.vertical) inlineStyles.push(`vertical-align: ${cs.vertical}`);
                        if (cs.fontName) inlineStyles.push(`font-family: '${String(cs.fontName).replace(/['\\]/g, '')}'`);
                        if (cs.fontSize) inlineStyles.push(`font-size: ${cs.fontSize}pt`);
                        if (cs.widthPx) inlineStyles.push(`width: ${cs.widthPx}px; min-width:${cs.widthPx}px`);
                        if (cs.wrap === false) inlineStyles.push('white-space: nowrap');
                        else if (cs.wrap === true) inlineStyles.push('white-space: normal; overflow-wrap: break-word');
                        if (cs.indent) inlineStyles.push(`padding-left: ${Math.min(8, Number(cs.indent)) * 8}px`);
                        if (cs.shrinkToFit) inlineStyles.push('font-size: smaller');
                        if (cs.textRotation) inlineStyles.push('writing-mode: vertical-rl');
                        if (cs.borders) {
                            ['top','right','bottom','left'].forEach(side => {
                                const b = cs.borders[side];
                                if (b && b.style) {
                                    const widths = {hair: '1px', thin: '1px', dotted: '1px', dashed: '1px', dashDot: '1px', dashDotDot: '1px', medium: '2px', mediumDashed: '2px', mediumDashDot: '2px', mediumDashDotDot: '2px', slantDashDot: '2px', thick: '3px', double: '3px'};
                                    const line = b.style === 'double' ? 'double' : (b.style.toLowerCase().includes('dot') ? 'dotted' : (b.style.toLowerCase().includes('dash') ? 'dashed' : 'solid'));
                                    inlineStyles.push(`border-${side}: ${widths[b.style] || '1px'} ${line} ${b.color || '#000000'}`);
                                }
                            });
                        }
                    } else {
                        if (col.toLowerCase().includes('new shelving') || col.toLowerCase() === 'new') {
                            if (!Number.isNaN(numParsed)) {
                                if (numParsed > 0) cellClasses.push("text-green");
                                else if (numParsed <= 0) cellClasses.push("text-red");
                            }
                        }
                        if (/no pb selected/i.test(String(val))) {
                            cellClasses.push("text-red");
                        }
                        if (/^(mpe|t\.?code)$/i.test(col) && flaggedCodes.has(String(val).trim().toUpperCase())) {
                            cellClasses.push("text-red");
                        }
                        if (col.toLowerCase() === 'remarks') {
                            inlineStyles.push('text-align: left', 'padding-left: 10px');
                        }
                    }

                    const classStr = cellClasses.length > 0 ? ` class="${cellClasses.join(' ')}"` : '';
                    const styleStr = inlineStyles.length > 0 ? ` style="${inlineStyles.join('; ')};"` : '';
                    html += `<td${rsAttr}${csAttr}${classStr}${styleStr}>${escapeHtml(val)}</td>`;
                });
                html += `</tr>`;
            });

            if (showTotalRow) {
                html += `<tr class="totals-row">`;
                columns.forEach((col, index) => {
                    if (index === 0) {
                        html += `<td>${escapeHtml(region)} Total</td>`;
                    } else if (isColumnNumeric[col]) {
                        const cleanTotal = Number(totals[col].toFixed(2));
                        html += `<td>${cleanTotal}</td>`;
                    } else {
                        html += `<td></td>`;
                    }
                });
                html += `</tr>`;
            }

            if (notes.length > 0) {
                const labelSpan = Math.min(3, Math.max(1, Math.floor(columns.length / 2)));
                const detailSpan = Math.max(1, columns.length - labelSpan);
                notes.forEach(n => {
                    html += `<tr class="note-row"><td colspan="${labelSpan}">${escapeHtml(n.label)}</td><td colspan="${detailSpan}" class="note-value">${escapeHtml(n.detail)}</td></tr>`;
                });
            }

            html += `</tbody></table>`;
            return html;
        }

        function updateSubjectAndBodyOnly() {
            const region = document.getElementById('regionSelect').value || "N/A";
            const dateShort = document.getElementById('shortDate').value || "";
            const dateLong = document.getElementById('longDate').value || "";
            const fontFamily = document.getElementById('globalFontFamily')?.value || "Calibri, Arial, sans-serif";
            const bodyFontSize = document.getElementById('bodyFontSize')?.value || "11pt";

            const subjectTemplate = document.getElementById('subjectTemplate').value || "";
            const bodyTemplateHtml = document.getElementById('bodyEditor').innerHTML || "";

            const finalSubject = subjectTemplate
                .replace(/\{region\}/gi, region)
                .replace(/\{shortDate\}/gi, dateShort)
                .replace(/\{longDate\}/gi, dateLong);

            const finalBody = bodyTemplateHtml
                .replace(/\{region\}/gi, escapeHtml(region))
                .replace(/\{shortDate\}/gi, escapeHtml(dateShort))
                .replace(/\{longDate\}/gi, escapeHtml(dateLong));

            document.getElementById('emailSubject').innerText = finalSubject;

            const emailBodyEl = document.getElementById('emailBodyContent');
            emailBodyEl.style.fontFamily = fontFamily;
            emailBodyEl.style.fontSize = bodyFontSize;

            const dynamicBodyEl = document.getElementById('dynamicBodyText');
            dynamicBodyEl.style.fontFamily = fontFamily;
            dynamicBodyEl.style.fontSize = bodyFontSize;
            dynamicBodyEl.innerHTML = finalBody + '<br><br>';
        }

        function renderEmail() {
            const region = document.getElementById('regionSelect').value || "N/A";
            const fontFamily = document.getElementById('globalFontFamily')?.value || "Calibri, Arial, sans-serif";
            const bodyFontSize = document.getElementById('bodyFontSize')?.value || "11pt";
            const tableFontSize = document.getElementById('tableFontSize')?.value || "10.5pt";

            updateSubjectAndBodyOnly();

            const routing = routingData[region] || { to: "", cc: "" };
            const toEl = document.getElementById('emailTo');
            const ccEl = document.getElementById('emailCc');
            if (document.activeElement !== toEl) toEl.value = routing.to || "";
            if (document.activeElement !== ccEl) ccEl.value = routing.cc || "";

            document.getElementById('tableContainer').innerHTML = generateTableHTML(region, fontFamily, tableFontSize);
            document.getElementById('signatureContainer').innerHTML = generateSignatureHTML(fontFamily, bodyFontSize);
        }

        function buildEmailStyles(fontFamily, bodyFontSize, tableFontSize) {
            return `
                <style>
                    body { font-family: ${fontFamily}; font-size: ${bodyFontSize}; color: #000000; }
                    table { border-collapse: collapse; width: auto; border: 1px solid #000000; font-family: ${fontFamily}; font-size: ${tableFontSize}; }
                    th { background-color: #e6005c; color: #ffffff; border: 1px solid #000000; padding: 5px 12px; text-align: center; font-weight: bold; white-space: nowrap; }
                    td { border: 1px solid #000000; padding: 4px 10px; text-align: center; background-color: #fdf6e3; vertical-align: middle; white-space: nowrap; }
                    td.remarks-cell { white-space: normal; max-width: 280px; }
                    table.excel-retained { border: 1px solid #d1d5db; }
                    table.excel-retained th, table.excel-retained td { border: 1px solid #d1d5db; }
                    .totals-row td { background-color: #ffff00; font-weight: bold; }
                    .note-row td { background-color: #ffff00; font-weight: bold; }
                    .note-row td.note-value { background-color: #ffffff; color: #1f4e79; font-weight: normal; text-align: left; padding-left: 10px; }
                    .text-green { color: #00b050 !important; font-weight: bold; }
                    .text-red { color: #ff0000 !important; font-weight: bold; }
                    .bg-red-row td { background-color: #ff0000 !important; color: #ffffff !important; font-weight: bold; }
                    .bg-red-row td.text-green, .bg-red-row td.text-red { color: #ffffff !important; }
                </style>
            `;
        }

        async function openOutlookDraft() {
            if (isBusy) return;
            const to = document.getElementById('emailTo').value || '';
            const cc = document.getElementById('emailCc').value || '';
            const subject = document.getElementById('emailSubject').innerText || 'Email';
            const fontFamily = document.getElementById('globalFontFamily')?.value || "Calibri, Arial, sans-serif";
            const bodyFontSize = document.getElementById('bodyFontSize')?.value || "11pt";
            const tableFontSize = document.getElementById('tableFontSize')?.value || "10.5pt";
            const bodyContent = document.getElementById('emailBodyContent').innerHTML;
            const fullHtml = `<!DOCTYPE html><html><head><meta charset="utf-8">${buildEmailStyles(fontFamily, bodyFontSize, tableFontSize)}</head><body>${bodyContent}</body></html>`;

            if (window.pywebview && window.pywebview.api) {
                isBusy = true;
                try {
                    const res = await window.pywebview.api.open_outlook_draft(to, cc, subject, fullHtml);
                    if (res === "OK") showStatus("Opened draft directly in Microsoft Outlook!");
                    else showStatus(res, true);
                } finally {
                    isBusy = false;
                }
            } else {
                exportEML();
            }
        }

        async function batchOutlookDrafts() {
            if (isBusy) return;
            if (!window.pywebview || !window.pywebview.api) {
                batchExportZip();
                return;
            }
            const regions = Object.keys(tableData);
            if (regions.length === 0) { showStatus("No data available.", true); return; }
            const dateShort = document.getElementById('shortDate').value || "";
            const dateLong = document.getElementById('longDate').value || "";
            const subjectTemplate = document.getElementById('subjectTemplate').value || "";
            const bodyTemplateHtml = document.getElementById('bodyEditor').innerHTML || "";
            const fontFamily = document.getElementById('globalFontFamily')?.value || "Calibri, Arial, sans-serif";
            const bodyFontSize = document.getElementById('bodyFontSize')?.value || "11pt";
            const tableFontSize = document.getElementById('tableFontSize')?.value || "10.5pt";
            const styles = buildEmailStyles(fontFamily, bodyFontSize, tableFontSize);

            const drafts = [];
            for (const region of regions) {
                if (!tableData[region] || tableData[region].length === 0) continue;
                const routing = routingData[region] || { to: "", cc: "" };
                const finalSubject = subjectTemplate.replace(/\{region\}/gi, region).replace(/\{shortDate\}/gi, dateShort).replace(/\{longDate\}/gi, dateLong);
                const finalBody = bodyTemplateHtml
                    .replace(/\{region\}/gi, escapeHtml(region))
                    .replace(/\{shortDate\}/gi, escapeHtml(dateShort))
                    .replace(/\{longDate\}/gi, escapeHtml(dateLong));
                const tableHtml = generateTableHTML(region, fontFamily, tableFontSize);
                const sigHtml = generateSignatureHTML(fontFamily, bodyFontSize);
                const fullHtml = `<!DOCTYPE html><html><head><meta charset="utf-8">${styles}</head><body><div style="font-family: ${fontFamily}; font-size: ${bodyFontSize};">${finalBody}<br><br>${tableHtml}${sigHtml}</div></body></html>`;
                drafts.push({ to: routing.to || "", cc: routing.cc || "", subject: finalSubject, html: fullHtml });
            }
            isBusy = true;
            showStatus(`Opening ${drafts.length} draft(s) in Microsoft Outlook...`);
            try {
                const res = await window.pywebview.api.batch_outlook_drafts(JSON.stringify(drafts));
                if (res.startsWith("OK:")) showStatus(res.slice(3));
                else showStatus(res, true);
            } finally {
                isBusy = false;
            }
        }

        function showFeedback() {
            const feedback = document.getElementById('copyFeedback');
            feedback.style.opacity = '1';
            setTimeout(() => { feedback.style.opacity = '0'; }, 2000);
        }
        function copyText(elementId) {
            const text = document.getElementById(elementId).innerText;
            const ta = document.createElement("textarea");
            ta.value = text;
            document.body.appendChild(ta);
            ta.select();
            try { document.execCommand('copy'); } catch (e) {}
            document.body.removeChild(ta);
            showFeedback();
        }
        function copyRichText(elementId) {
            const el = document.getElementById(elementId);
            const sel = window.getSelection();
            const range = document.createRange();
            range.selectNodeContents(el);
            sel.removeAllRanges();
            sel.addRange(range);
            try { document.execCommand('copy'); } catch (e) {}
            sel.removeAllRanges();
            showFeedback();
        }

        async function exportEML() {
            const to = document.getElementById('emailTo').value || '';
            const cc = document.getElementById('emailCc').value || '';
            const subject = document.getElementById('emailSubject').innerText || 'Email';
            const fontFamily = document.getElementById('globalFontFamily')?.value || "Calibri, Arial, sans-serif";
            const bodyFontSize = document.getElementById('bodyFontSize')?.value || "11pt";
            const tableFontSize = document.getElementById('tableFontSize')?.value || "10.5pt";
            const bodyContent = document.getElementById('emailBodyContent').innerHTML;
            const fullHtml = `<!DOCTYPE html><html><head><meta charset="utf-8">${buildEmailStyles(fontFamily, bodyFontSize, tableFontSize)}</head><body>${bodyContent}</body></html>`;
            const emlContent = [`To: ${to}`, `Cc: ${cc}`, `Subject: ${encodeMimeHeader(subject)}`, `X-Unsent: 1`, `MIME-Version: 1.0`, `Content-Type: text/html; charset="utf-8"`, ``, fullHtml].join('\r\n');
            const filename = `${subject.replace(/[^a-z0-9]/gi, '_').substring(0, 150)}.eml`;

            if (window.pywebview && window.pywebview.api) {
                const res = await window.pywebview.api.save_text_file(filename, emlContent);
                if (res) showStatus("Saved .EML file!");
            } else {
                const blob = new Blob([emlContent], { type: 'message/rfc822' });
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url; a.download = filename;
                document.body.appendChild(a); a.click(); document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }
        }

        async function batchExportZip() {
            if (Object.keys(tableData).length === 0) {
                showStatus("No data available to export.", true);
                return;
            }
            const dateShort = document.getElementById('shortDate').value || "";
            const dateLong = document.getElementById('longDate').value || "";
            const subjectTemplate = document.getElementById('subjectTemplate').value || "";
            const bodyTemplateHtml = document.getElementById('bodyEditor').innerHTML || "";
            const fontFamily = document.getElementById('globalFontFamily')?.value || "Calibri, Arial, sans-serif";
            const bodyFontSize = document.getElementById('bodyFontSize')?.value || "11pt";
            const tableFontSize = document.getElementById('tableFontSize')?.value || "10.5pt";
            const emailStyles = buildEmailStyles(fontFamily, bodyFontSize, tableFontSize);

            const files = [];
            for (const region in tableData) {
                const data = tableData[region];
                if (!data || data.length === 0) continue;
                const routing = routingData[region] || { to: "", cc: "" };
                const finalSubject = subjectTemplate
                    .replace(/\{region\}/gi, region)
                    .replace(/\{shortDate\}/gi, dateShort)
                    .replace(/\{longDate\}/gi, dateLong);
                const finalBody = bodyTemplateHtml
                    .replace(/\{region\}/gi, escapeHtml(region))
                    .replace(/\{shortDate\}/gi, escapeHtml(dateShort))
                    .replace(/\{longDate\}/gi, escapeHtml(dateLong));
                const tableHtml = generateTableHTML(region, fontFamily, tableFontSize);
                const sigHtml = generateSignatureHTML(fontFamily, bodyFontSize);
                const fullHtml = `<!DOCTYPE html><html><head><meta charset="utf-8">${emailStyles}</head><body><div style="font-family: ${fontFamily}; font-size: ${bodyFontSize};">${finalBody}<br><br>${tableHtml}${sigHtml}</div></body></html>`;
                const emlContent = [
                    `To: ${routing.to || ''}`,
                    `Cc: ${routing.cc || ''}`,
                    `Subject: ${encodeMimeHeader(finalSubject)}`,
                    `X-Unsent: 1`,
                    `MIME-Version: 1.0`,
                    `Content-Type: text/html; charset="utf-8"`,
                    ``,
                    fullHtml
                ].join('\r\n');
                files.push({
                    name: `${finalSubject.replace(/[^a-z0-9]/gi, '_').substring(0, 150)}_${region}.eml`,
                    content: emlContent
                });
            }

            const zipName = `Batch_Emails_${dateShort.replace(/\./g, '_')}.zip`;
            if (window.pywebview && window.pywebview.api && window.pywebview.api.save_batch_zip) {
                const res = await window.pywebview.api.save_batch_zip(zipName, JSON.stringify(files));
                if (res && res.ok) showStatus(`Saved Batch ZIP with ${res.count} email(s)!`);
                else if (res && !res.cancelled) showStatus(res.error || "ZIP export failed.", true);
            } else {
                showStatus("Desktop ZIP export requires the Windows .exe app.", true);
            }
        }

        function initializeDates() {
            const today = new Date();
            const dd = String(today.getDate()).padStart(2, '0');
            const mm = String(today.getMonth() + 1).padStart(2, '0');
            const yy = String(today.getFullYear()).slice(-2);
            document.getElementById('shortDate').value = `${dd}.${mm}.${yy}`;
            const months = [
                "January", "February", "March", "April", "May", "June",
                "July", "August", "September", "October", "November", "December"
            ];
            document.getElementById('longDate').value = `${today.getDate()} ${months[today.getMonth()]} ${today.getFullYear()}`;
        }

        async function syncDesktopMemory() {
            if (desktopMemoryLoaded) return;
            const hasDesktopApi = Boolean(window.pywebview && window.pywebview.api);
            if (!hasDesktopApi) return;
            desktopMemoryLoaded = true;
            const badge = document.getElementById('memoryBadge');
            try {
                if (window.pywebview.api.ping) await window.pywebview.api.ping();
                if (badge) {
                    badge.innerText = "Windows Desktop Ready";
                    badge.classList.add('ready');
                }
            } catch (e) {}
            await loadMemoryFromDisk();
            renderEmail();
        }

        // Boot UI immediately (no waiting for external CDNs or onload events)
        try {
            initializeDates();
            renderEmail();
        } catch (bootErr) {
            showStatus("Startup render error: " + bootErr, true);
        }

        window.addEventListener('pywebviewready', syncDesktopMemory);
        (function waitForBridge(attempt) {
            if (desktopMemoryLoaded) return;
            if (window.pywebview && window.pywebview.api) {
                syncDesktopMemory();
            } else if (attempt < 40) {
                setTimeout(() => waitForBridge(attempt + 1), 150);
            }
        })(0);
    </script>
</body>
</html>
"""


# ==============================================================================
# EXCEL PARSING ENGINE (OPENPYXL + THEME COLORS + SAFE DISPLAYFORMAT COM)
# ==============================================================================
DEFAULT_OFFICE_THEME = [
    "FFFFFF",  # 0: lt1
    "000000",  # 1: dk1
    "E7E6E6",  # 2: lt2
    "44546A",  # 3: dk2
    "4472C4",  # 4: accent1
    "ED7D31",  # 5: accent2
    "A5A5A5",  # 6: accent3
    "FFC000",  # 7: accent4
    "5B9BD5",  # 8: accent5
    "70AD47",  # 9: accent6
    "0563C1",  # 10: hlink
    "954F72",  # 11: folHlink
]


def _extract_theme_colors(xlsx_path):
    """Read xl/theme/theme1.xml from an .xlsx/.xlsm archive for accurate theme colors."""
    colors = list(DEFAULT_OFFICE_THEME)
    slot_order = [
        "lt1", "dk1", "lt2", "dk2",
        "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
        "hlink", "folHlink",
    ]
    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            if "xl/theme/theme1.xml" not in zf.namelist():
                return colors
            root = ET.fromstring(zf.read("xl/theme/theme1.xml"))
            clr_scheme = None
            for elem in root.iter():
                if elem.tag.endswith("clrScheme"):
                    clr_scheme = elem
                    break
            if clr_scheme is None:
                return colors
            for idx, slot in enumerate(slot_order):
                for child in clr_scheme:
                    if child.tag.endswith(slot):
                        for sub in child:
                            val = sub.attrib.get("lastClr") or sub.attrib.get("val")
                            if val and re.match(r"^[0-9A-Fa-f]{6}$", val):
                                colors[idx] = val.upper()
                        break
    except Exception:
        pass
    return colors


def _apply_tint(hex_rgb, tint):
    """Apply OOXML HLS luminance tint (-1.0 to +1.0) to a 6-char hex RGB color."""
    if not hex_rgb or len(hex_rgb) != 6 or not tint:
        return hex_rgb
    try:
        r = int(hex_rgb[0:2], 16) / 255.0
        g = int(hex_rgb[2:4], 16) / 255.0
        b = int(hex_rgb[4:6], 16) / 255.0
        h, l, s = colorsys.rgb_to_hls(r, g, b)
        if tint < 0:
            l = l * (1.0 + tint)
        else:
            l = l * (1.0 - tint) + tint
        l = max(0.0, min(1.0, l))
        nr, ng, nb = colorsys.hls_to_rgb(h, l, s)
        return f"{int(round(nr * 255)):02X}{int(round(ng * 255)):02X}{int(round(nb * 255)):02X}"
    except Exception:
        return hex_rgb


def _resolve_openpyxl_color(color_obj, theme_colors, is_fill=False):
    """Resolve an openpyxl Color object (rgb, theme+tint, or indexed) to #RRGGBB."""
    if color_obj is None:
        return None
    ctype = getattr(color_obj, "type", None)
    hex6 = None

    if ctype == "rgb":
        raw = str(getattr(color_obj, "rgb", "") or "")
        if len(raw) == 8:
            if is_fill and raw.upper() == "00000000":
                return None
            hex6 = raw[2:].upper()
        elif len(raw) == 6:
            hex6 = raw.upper()
    elif ctype == "theme":
        t_idx = getattr(color_obj, "theme", None)
        if isinstance(t_idx, int) and 0 <= t_idx < len(theme_colors):
            base = theme_colors[t_idx]
            tint = getattr(color_obj, "tint", 0.0) or 0.0
            hex6 = _apply_tint(base, tint)
    elif ctype == "indexed":
        idx = getattr(color_obj, "indexed", None)
        if isinstance(idx, int) and 0 <= idx < len(COLOR_INDEX):
            raw = str(COLOR_INDEX[idx] or "")
            if len(raw) == 8:
                if is_fill and raw.upper() == "00000000":
                    return None
                hex6 = raw[2:].upper()
            elif len(raw) == 6:
                hex6 = raw.upper()

    if hex6 and re.match(r"^[0-9A-F]{6}$", hex6):
        return f"#{hex6}"
    return None


def _ole_color_to_hex(ole_val):
    """Convert Windows OLE BGR color integer to #RRGGBB."""
    try:
        v = int(ole_val)
        if v < 0:
            return None
        r = v & 0xFF
        g = (v >> 8) & 0xFF
        b = (v >> 16) & 0xFF
        return f"#{r:02X}{g:02X}{b:02X}"
    except Exception:
        return None


def _percent_tokens_in_number_format(number_format):
    """
    Identify Excel percentage tokens without mistaking literal percent signs
    (for example 0\\% or 0"%") for Excel's percentage-scaling operator.

    Excel scales a value by 100 only when % is an unescaped, unquoted format
    token. Escaped/quoted percent signs are displayed literally.
    """
    fmt = str(number_format or "")
    has_percent = False
    scales_percent = False
    in_quotes = False
    i = 0

    while i < len(fmt):
        ch = fmt[i]

        if ch == '"':
            # Excel escapes a quote inside a quoted literal by doubling it.
            if in_quotes and i + 1 < len(fmt) and fmt[i + 1] == '"':
                i += 2
                continue
            in_quotes = not in_quotes
            i += 1
            continue

        if ch == "\\":
            # Backslash escapes the next character; it is a literal if '%'.
            if i + 1 < len(fmt) and fmt[i + 1] == "%":
                has_percent = True
            i += 2
            continue

        if ch in ("_", "*"):
            # Excel spacing/fill directives consume the following character.
            i += 2
            continue

        if ch == "[" and not in_quotes:
            # Conditions, colors and locale directives are not format tokens.
            end = fmt.find("]", i + 1)
            if end != -1:
                i = end + 1
                continue

        if ch == "%" and not in_quotes:
            has_percent = True
            scales_percent = True
        elif ch == "%" and in_quotes:
            has_percent = True

        i += 1

    return has_percent, scales_percent


def _format_cell_value(val, number_format=""):
    """Format Excel cell values cleanly, respecting scaled and literal % formats."""
    if val is None:
        return ""
    if isinstance(val, datetime.datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%d-%b-%y")
        return val.strftime("%d-%b-%y %H:%M")
    if isinstance(val, datetime.date):
        return val.strftime("%d-%b-%y")
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, (int, float)):
        has_percent, scales_percent = _percent_tokens_in_number_format(number_format)
        if has_percent:
            # A real Excel % token scales 0.63 to 63%; a quoted/escaped %
            # merely appends a percent sign to the stored value (e.g. 63 -> 63%).
            pct = val * 100.0 if scales_percent else val
            return f"{int(round(pct))}%" if abs(pct - round(pct)) < 1e-6 else f"{pct:.1f}%"
        if isinstance(val, float):
            if abs(val - round(val)) < 1e-9:
                return int(round(val))
            return round(val, 2)
        return val
    return str(val).strip()


def _extract_cell_style_openpyxl(cell, theme_colors):
    """Extract the Excel cell appearance needed to reproduce it in HTML email."""
    style = {}
    try:
        fill = cell.fill
        if fill and getattr(fill, "fill_type", None) not in (None, "none"):
            bg = _resolve_openpyxl_color(fill.fgColor, theme_colors, is_fill=True)
            if not bg:
                bg = _resolve_openpyxl_color(fill.start_color, theme_colors, is_fill=True)
            if bg:
                style["bg"] = bg
    except Exception:
        pass

    try:
        font = cell.font
        if font:
            fg = _resolve_openpyxl_color(font.color, theme_colors, is_fill=False)
            if fg:
                style["color"] = fg
            if font.bold: style["bold"] = True
            if font.italic: style["italic"] = True
            if font.underline: style["underline"] = True
            if font.strike: style["strike"] = True
            if font.name: style["fontName"] = font.name
            if font.sz: style["fontSize"] = float(font.sz)
    except Exception:
        pass

    try:
        align = cell.alignment
        if align:
            if align.horizontal in ("left", "center", "right", "justify", "distributed"):
                style["align"] = align.horizontal
            if align.vertical in ("top", "center", "bottom"):
                style["vertical"] = "middle" if align.vertical == "center" else align.vertical
            if align.wrap_text is not None:
                style["wrap"] = bool(align.wrap_text)
            if align.indent:
                style["indent"] = int(align.indent)
    except Exception:
        pass

    try:
        border_data = {}
        for side_name in ("top", "right", "bottom", "left"):
            side = getattr(cell.border, side_name, None)
            if not side or not side.style:
                continue
            color = _resolve_openpyxl_color(side.color, theme_colors, is_fill=False) if side.color else None
            border_data[side_name] = {"style": str(side.style), "color": color or "#000000"}
        if border_data:
            style["borders"] = border_data
    except Exception:
        pass
    return style


def _build_structured_regions(grid, styles_grid, raw_merges, active_sheet):
    """
    Convert a 2D cell grid + styles + merged cell ranges into the region-grouped
    structure expected by the desktop HTML UI.
    """
    num_rows = len(grid)
    num_cols = max((len(r) for r in grid), default=0)
    if num_rows == 0 or num_cols == 0:
        return {}, {}, {}, {}, {}, {}

    # Track explicit merges on the unrolled grid: (r, c) -> {"rs": int, "cs": int} or {"covered": True}
    merge_meta = {}
    for (r0, c0, r1, c1) in raw_merges:
        if r0 < 0 or c0 < 0 or r0 >= num_rows or c0 >= num_cols:
            continue
        r1 = min(r1, num_rows - 1)
        c1 = min(c1, num_cols - 1)
        top_val = grid[r0][c0]
        top_style = styles_grid[r0][c0] if r0 < len(styles_grid) and c0 < len(styles_grid[r0]) else {}
        rs = (r1 - r0) + 1
        cs = (c1 - c0) + 1
        if rs > 1 or cs > 1:
            merge_meta[(r0, c0)] = {"rs": rs, "cs": cs}
        for rr in range(r0, r1 + 1):
            for cc in range(c0, c1 + 1):
                if rr == r0 and cc == c0:
                    continue
                merge_meta[(rr, cc)] = {"covered": True}
                # Unroll vertical merges; avoid overwriting horizontal-only note/total rows
                if not (rr == r0 and r1 == r0):
                    grid[rr][cc] = top_val
                    if top_style and not styles_grid[rr][cc]:
                        styles_grid[rr][cc] = dict(top_style)

    # Locate primary header row containing RSE or Region
    header_row_idx = -1
    for r in range(num_rows):
        lowered = [str(v).strip().lower() for v in grid[r]]
        if "rse" in lowered or "region" in lowered:
            header_row_idx = r
            break

    # Fallback: if no RSE/Region column exists, locate a row with ASE/MPE/T.Code
    if header_row_idx == -1:
        for r in range(num_rows):
            lowered = [str(v).strip().lower() for v in grid[r]]
            if any(k in lowered for k in ("ase", "mpe", "t.code", "territory")):
                header_row_idx = r
                break

    if header_row_idx == -1:
        return {}, {}, {}, {}, {}, {}

    raw_headers = grid[header_row_idx]
    valid_col_indices = []
    headers = []
    seen_headers = {}
    for c_idx, h in enumerate(raw_headers):
        # Hidden worksheet columns should remain hidden in the generated email.
        try:
            if styles_grid[header_row_idx][c_idx].get("columnHidden"):
                continue
        except Exception:
            pass
        clean_h = str(h or "").strip()
        if clean_h != "":
            # Deduplicate identical column headers safely
            if clean_h in seen_headers:
                seen_headers[clean_h] += 1
                unique_h = f"{clean_h} ({seen_headers[clean_h]})"
            else:
                seen_headers[clean_h] = 1
                unique_h = clean_h
            valid_col_indices.append(c_idx)
            headers.append(unique_h)

    if not headers:
        return {}, {}, {}, {}, {}, {}

    rse_idx = next((i for i, h in enumerate(headers) if h.lower() in ("rse", "region")), -1)
    ase_idx = next((i for i, h in enumerate(headers) if h.lower() == "ase"), -1)
    mpe_idx = next((i for i, h in enumerate(headers) if h.lower() in ("mpe", "t.code", "territory")), -1)
    spec_idx = next((i for i, h in enumerate(headers) if "specialt" in h.lower()), -1)

    exclude_display = {"to", "cc", "cc: zsi", "fixed cc"}
    display_cols = [h for h in headers if h.lower().strip() not in exclude_display]

    # Header styles from the primary header row
    base_header_styles = {}
    for i, col_name in enumerate(headers):
        orig_c = valid_col_indices[i]
        st = styles_grid[header_row_idx][orig_c] if orig_c < len(styles_grid[header_row_idx]) else {}
        if st:
            base_header_styles[col_name] = dict(st)

    table_data = {}
    region_notes = {}
    region_headers = {}
    region_header_styles = {}
    region_explicit_merges = {}
    extracted_routing = {}

    last_region = ""
    last_ase = ""
    last_spec = ""

    for r in range(header_row_idx + 1, num_rows):
        row_cells = [grid[r][c] if c < len(grid[r]) else "" for c in valid_col_indices]
        if all(str(v).strip() == "" for v in row_cells):
            continue

        first_str = str(row_cells[0]).strip()
        first_lower = first_str.lower()

        # Skip repeated table header rows in stacked multi-block sheets
        if first_lower in ("rse", "region") or (rse_idx == -1 and first_lower == headers[0].lower()):
            last_region = ""
            last_ase = ""
            last_spec = ""
            continue

        # Skip Excel built-in Total rows
        if first_lower == "total" or first_lower.endswith(" total") or first_lower.startswith("grand total"):
            continue

        # Capture footer/note rows (e.g. "Did not Select any RS PB")
        if (
            "did not select" in first_lower
            or first_lower.startswith("note")
            or (rse_idx == 0 and len(first_str) > 12 and last_region)
        ):
            detail = next((str(v).strip() for v in row_cells[1:] if str(v).strip() != ""), "")
            if last_region:
                region_notes.setdefault(last_region, []).append({
                    "label": first_str,
                    "detail": detail,
                })
            continue

        mpe_val = str(row_cells[mpe_idx]).strip() if mpe_idx != -1 else ""
        ase_val = str(row_cells[ase_idx]).strip() if ase_idx != -1 else ""

        if rse_idx != -1:
            region_val = str(row_cells[rse_idx]).strip()
        else:
            # Infer region from ASE/MPE 2-char code or sheet name
            probe = ase_val or mpe_val
            if probe and re.match(r"^[A-Za-z]\d{2,}", probe):
                region_val = probe[:2].upper()
            else:
                region_val = active_sheet

        # Infer region if top cell of a block was unmerged
        if not region_val and mpe_val and re.match(r"^[A-Za-z]\d{2,}", mpe_val):
            prefix = mpe_val[:2].upper()
            region_val = last_region if (last_region and prefix == last_region.upper()) else prefix

        if not region_val:
            continue

        if region_val != last_region:
            last_ase = ""
            last_spec = ""
        last_region = region_val

        row_obj = {}
        row_styles = {}
        row_merge_map = {}

        for i, h in enumerate(headers):
            val = row_cells[i]
            orig_c = valid_col_indices[i]

            if i == ase_idx:
                if str(val).strip() != "":
                    last_ase = str(val).strip()
                elif last_ase and mpe_val and mpe_val.upper().startswith(last_ase[:3].upper()):
                    val = last_ase
            if i == spec_idx:
                if str(val).strip() != "":
                    last_spec = str(val).strip()
                elif last_spec:
                    val = last_spec

            row_obj[h] = val
            st = styles_grid[r][orig_c] if orig_c < len(styles_grid[r]) else {}
            if st:
                row_styles[h] = dict(st)
            if (r, orig_c) in merge_meta:
                row_merge_map[h] = dict(merge_meta[(r, orig_c)])

        # Extract optional To / CC routing embedded in the sheet
        to_val = row_obj.get("To") or row_obj.get("TO")
        if to_val and str(to_val).strip():
            extracted_routing.setdefault(region_val, {})["to"] = str(to_val).strip()

        cc_parts = []
        if row_obj.get("CC: ZSI") and str(row_obj["CC: ZSI"]).strip():
            cc_parts.append(str(row_obj["CC: ZSI"]).strip())
        if row_obj.get("Fixed CC") and str(row_obj["Fixed CC"]).strip():
            cc_parts.append(str(row_obj["Fixed CC"]).strip())
        if cc_parts:
            extracted_routing.setdefault(region_val, {})["cc"] = "; ".join(cc_parts)
        elif row_obj.get("CC") or row_obj.get("Cc"):
            cc_v = str(row_obj.get("CC") or row_obj.get("Cc")).strip()
            if cc_v:
                extracted_routing.setdefault(region_val, {})["cc"] = cc_v

        remarks_lower = str(row_obj.get("Remarks", "")).lower()
        row_obj["isRedRow"] = ("0 steps" in remarks_lower) or ("immediate attention" in remarks_lower)
        row_obj["_styles"] = row_styles
        if row_styles:
            first_style = next(iter(row_styles.values()), {})
            row_obj["_rowHeightPx"] = first_style.get("rowHeightPx")

        table_data.setdefault(region_val, []).append(row_obj)
        region_explicit_merges.setdefault(region_val, []).append(row_merge_map)
        if region_val not in region_headers:
            region_headers[region_val] = list(display_cols)
            region_header_styles[region_val] = dict(base_header_styles)

    return (
        table_data,
        region_notes,
        region_headers,
        region_header_styles,
        region_explicit_merges,
        extracted_routing,
    )


def _com_border_style(line_style, weight):
    """Map Excel border constants to a descriptive style understood by the HTML renderer."""
    try:
        ls = int(line_style)
        wt = int(weight)
    except Exception:
        return None
    if ls in (-4142, 0):
        return None
    if ls == -4119:
        return "double"
    if ls in (-4115, -4118):
        return "dashed"
    if ls in (-4116,):
        return "dotted"
    if ls in (-4117,):
        return "dashDot"
    if ls in (-4118,):
        return "dashDotDot"
    return "thick" if wt >= 4 else ("medium" if wt == 2 else "thin")


def _read_com_effective_cell_style(cell):
    """Read Excel's effective displayed cell appearance (including conditional formatting)."""
    st = {}
    try:
        df = cell.DisplayFormat
    except Exception:
        df = cell

    # Font: read effective properties, including explicit False values so that
    # conditional formatting can override the base workbook style.
    try:
        f = df.Font
        try: st["color"] = _ole_color_to_hex(f.Color) or "#000000"
        except Exception: pass
        try: st["bold"] = bool(f.Bold)
        except Exception: pass
        try: st["italic"] = bool(f.Italic)
        except Exception: pass
        try: st["underline"] = bool(f.Underline not in (0, -4142, None))
        except Exception: pass
        try: st["strike"] = bool(f.Strikethrough)
        except Exception: pass
        try: st["fontName"] = str(f.Name)
        except Exception: pass
        try: st["fontSize"] = float(f.Size)
        except Exception: pass
    except Exception:
        pass

    # Fill. PatternNone is -4142; preserve no-fill as an explicit transparent state.
    try:
        interior = df.Interior
        pattern = int(interior.Pattern)
        st["fillPattern"] = pattern
        if pattern != -4142:
            st["bg"] = _ole_color_to_hex(interior.Color)
            try:
                st["fillPatternColor"] = _ole_color_to_hex(interior.PatternColor)
            except Exception:
                pass
    except Exception:
        pass

    # Alignment and text layout.
    try:
        a = df
        hmap = {-4131: "left", -4108: "center", -4152: "right", -4130: "justify", -4117: "distributed"}
        vmap = {-4160: "top", -4108: "middle", -4107: "bottom", -4117: "middle"}
        try: st["align"] = hmap.get(int(a.HorizontalAlignment), "center")
        except Exception: pass
        try: st["vertical"] = vmap.get(int(a.VerticalAlignment), "middle")
        except Exception: pass
        try: st["wrap"] = bool(a.WrapText)
        except Exception: pass
        try: st["shrinkToFit"] = bool(a.ShrinkToFit)
        except Exception: pass
        try: st["indent"] = int(a.IndentLevel or 0)
        except Exception: pass
        try: st["textRotation"] = int(a.Orientation or 0)
        except Exception: pass
    except Exception:
        pass

    # Four visible cell edges; HTML cannot represent every Excel diagonal/inside
    # border, but these are the cell-edge borders used by email tables.
    try:
        border_data = {}
        for side_name, edge in (("left", 7), ("top", 8), ("bottom", 9), ("right", 10)):
            try:
                b = df.Borders(edge)
                style = _com_border_style(b.LineStyle, b.Weight)
                if style:
                    border_data[side_name] = {
                        "style": style,
                        "color": _ole_color_to_hex(b.Color) or "#000000",
                    }
            except Exception:
                continue
        st["borders"] = border_data
    except Exception:
        pass

    try:
        st["numberFormat"] = str(cell.NumberFormat)
    except Exception:
        pass
    return st


def _enhance_styles_with_com(file_path, sheet_name, styles_grid, max_r, max_c):
    """Use Excel itself to resolve effective formatting for every cell in the used range."""
    if not HAS_WIN32COM:
        return False
    excel = None
    wb = None
    with COM_LOCK:
        pythoncom.CoInitialize()
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.EnableEvents = False
            try:
                excel.AutomationSecurity = 3
                excel.AskToUpdateLinks = False
                excel.Calculation = -4105  # xlCalculationAutomatic: calculate CF before DisplayFormat
            except Exception:
                pass
            wb = excel.Workbooks.Open(
                os.path.abspath(file_path), UpdateLinks=0, ReadOnly=True,
                IgnoreReadOnlyRecommended=True,
            )
            ws = wb.Worksheets(sheet_name)
            try:
                excel.CalculateFull()
            except Exception:
                pass

            # Worksheet dimensions are stored per source row/column; the renderer
            # uses the per-cell values after structured-region extraction.
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    cell = ws.Cells(r, c)
                    st = styles_grid[r - 1][c - 1]
                    effective = _read_com_effective_cell_style(cell)
                    st.update(effective)
                    try:
                        st["widthPx"] = max(1, round(float(ws.Columns(c).Width) * 96 / 72))
                    except Exception:
                        pass
                    try:
                        st["rowHeightPx"] = max(1, round(float(ws.Rows(r).RowHeight) * 96 / 72))
                        st["rowHidden"] = bool(ws.Rows(r).Hidden)
                    except Exception:
                        pass
                    try:
                        st["columnHidden"] = bool(ws.Columns(c).Hidden)
                    except Exception:
                        pass
            return True
        except Exception:
            return False
        finally:
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()


def _parse_with_com_only(file_path, sheet_name=None):
    """Fallback Excel parser via COM for legacy .xls files."""
    if not HAS_WIN32COM:
        return {"ok": False, "error": "Legacy .xls files require Microsoft Excel (pywin32). Please save as .xlsx."}
    excel = None
    wb = None
    with COM_LOCK:
        pythoncom.CoInitialize()
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.EnableEvents = False
            try:
                excel.AutomationSecurity = 3
            except Exception:
                pass
            wb = excel.Workbooks.Open(
                os.path.abspath(file_path),
                UpdateLinks=0,
                ReadOnly=True,
                IgnoreReadOnlyRecommended=True,
            )
            sheet_names = [ws.Name for ws in wb.Worksheets]
            active_sheet = sheet_name if (sheet_name and sheet_name in sheet_names) else sheet_names[0]
            ws = wb.Worksheets(active_sheet)
            used = ws.UsedRange
            max_r = min(int(used.Rows.Count), 400)
            max_c = min(int(used.Columns.Count), 30)
            start_r = int(used.Row)
            start_c = int(used.Column)

            raw_vals = used.Value
            if not isinstance(raw_vals, tuple):
                raw_vals = ((raw_vals,),)
            elif raw_vals and not isinstance(raw_vals[0], tuple):
                raw_vals = (raw_vals,)

            grid = []
            styles_grid = []
            raw_merges = []
            seen_merge_addrs = set()

            for r_off in range(max_r):
                row_vals = []
                row_styles = []
                src_row = raw_vals[r_off] if r_off < len(raw_vals) else ()
                for c_off in range(max_c):
                    v = src_row[c_off] if c_off < len(src_row) else ""
                    cell = None
                    number_format = ""
                    try:
                        cell = ws.Cells(start_r + r_off, start_c + c_off)
                        number_format = cell.NumberFormat
                    except Exception:
                        pass
                    row_vals.append(_format_cell_value(v, number_format))
                    st = {}
                    if max_r * max_c <= 10000:
                        if cell is None:
                            cell = ws.Cells(start_r + r_off, start_c + c_off)
                        try:
                            if cell.MergeCells:
                                ma = cell.MergeArea
                                addr = ma.Address
                                if addr not in seen_merge_addrs:
                                    seen_merge_addrs.add(addr)
                                    raw_merges.append((
                                        int(ma.Row) - start_r,
                                        int(ma.Column) - start_c,
                                        int(ma.Row) + int(ma.Rows.Count) - 1 - start_r,
                                        int(ma.Column) + int(ma.Columns.Count) - 1 - start_c,
                                    ))
                        except Exception:
                            pass
                        try:
                            st.update(_read_com_effective_cell_style(cell))
                            st["widthPx"] = max(1, round(float(ws.Columns(start_c + c_off).Width) * 96 / 72))
                            st["rowHeightPx"] = max(1, round(float(ws.Rows(start_r + r_off).RowHeight) * 96 / 72))
                            st["rowHidden"] = bool(ws.Rows(start_r + r_off).Hidden)
                            st["columnHidden"] = bool(ws.Columns(start_c + c_off).Hidden)
                        except Exception:
                            pass
                    row_styles.append(st)
                grid.append(row_vals)
                styles_grid.append(row_styles)

            (
                table_data,
                region_notes,
                region_headers,
                region_header_styles,
                region_explicit_merges,
                extracted_routing,
            ) = _build_structured_regions(grid, styles_grid, raw_merges, active_sheet)

            return {
                "ok": True,
                "sheetNames": sheet_names,
                "activeSheet": active_sheet,
                "tableData": table_data,
                "regionNotes": region_notes,
                "regionHeaders": region_headers,
                "regionHeaderStyles": region_header_styles,
                "regionExplicitMerges": region_explicit_merges,
                "extractedRouting": extracted_routing,
                "engineUsed": "Excel DisplayFormat COM",
            }
        except Exception as e:
            return {"ok": False, "error": f"Excel COM parse failed: {e}"}
        finally:
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
            try:
                if excel is not None:
                    excel.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()


def parse_excel_file_smart(file_path, sheet_name=None):
    """
    Fast, crash-proof Excel parser:
    - Uses openpyxl + xl/theme/theme1.xml for instant .xlsx/.xlsm parsing with exact fills/fonts/merges.
    - Enhances with Excel DisplayFormat COM only when conditional formatting is present on compact tables.
    - Falls back to Excel COM for legacy .xls files.
    """
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".xls" or not HAS_OPENPYXL:
        return _parse_with_com_only(file_path, sheet_name)

    theme_colors = _extract_theme_colors(file_path)
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        if not sheet_names:
            return {"ok": False, "error": "Workbook contains no worksheets."}
        active_sheet = sheet_name if (sheet_name and sheet_name in sheet_names) else sheet_names[0]
        ws = wb[active_sheet]

        max_r = min(ws.max_row or 0, 2000)
        max_c = min(ws.max_column or 0, 50)
        if max_r == 0 or max_c == 0:
            return {"ok": False, "error": f"Worksheet '{active_sheet}' is empty."}

        grid = []
        styles_grid = []
        for r in range(1, max_r + 1):
            row_vals = []
            row_styles = []
            for c in range(1, max_c + 1):
                cell = ws.cell(row=r, column=c)
                row_vals.append(_format_cell_value(cell.value, cell.number_format))
                cell_style = _extract_cell_style_openpyxl(cell, theme_colors)
                try:
                    col_width = ws.column_dimensions[cell.column_letter].width
                    if col_width:
                        cell_style["widthPx"] = max(24, round(float(col_width) * 7 + 5))
                except Exception:
                    pass
                row_styles.append(cell_style)
            try:
                row_height = ws.row_dimensions[r].height
                if row_height and row_styles:
                    for style_item in row_styles:
                        style_item["rowHeightPx"] = round(float(row_height) * 4 / 3)
            except Exception:
                pass
            grid.append(row_vals)
            styles_grid.append(row_styles)

        raw_merges = []
        for m_range in ws.merged_cells.ranges:
            min_col, min_row, max_col, max_row = m_range.bounds
            raw_merges.append((min_row - 1, min_col - 1, max_row - 1, max_col - 1))

        has_cf = len(getattr(ws, "conditional_formatting", [])) > 0
    finally:
        try:
            wb.close()
        except Exception:
            pass

    engine_used = "openpyxl fallback (conditional formatting may be incomplete)"
    if HAS_WIN32COM:
        if _enhance_styles_with_com(file_path, active_sheet, styles_grid, max_r, max_c):
            engine_used = "Microsoft Excel COM effective formatting"

    (
        table_data,
        region_notes,
        region_headers,
        region_header_styles,
        region_explicit_merges,
        extracted_routing,
    ) = _build_structured_regions(grid, styles_grid, raw_merges, active_sheet)

    return {
        "ok": True,
        "sheetNames": sheet_names,
        "activeSheet": active_sheet,
        "tableData": table_data,
        "regionNotes": region_notes,
        "regionHeaders": region_headers,
        "regionHeaderStyles": region_header_styles,
        "regionExplicitMerges": region_explicit_merges,
        "extractedRouting": extracted_routing,
        "engineUsed": engine_used,
    }


def parse_routing_excel_file(file_path):
    """Parse a Routing (.xlsx/.xlsm) file containing RSE/Region, To, CC: ZSI, Fixed CC, or CC."""
    if not HAS_OPENPYXL:
        return {"ok": False, "error": "openpyxl is required to read routing files."}

    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        try:
            wb.close()
        except Exception:
            pass

    if not rows:
        return {"ok": False, "error": "Routing file is empty."}

    header_idx = -1
    for idx, row in enumerate(rows[:25]):
        lowered = [str(v or "").strip().lower() for v in row]
        if "rse" in lowered or "region" in lowered:
            header_idx = idx
            break

    if header_idx == -1:
        return {"ok": False, "error": "Routing file must contain an 'RSE' or 'Region' column header."}

    headers = [str(h or "").strip() for h in rows[header_idx]]
    rse_i = next((i for i, h in enumerate(headers) if h.lower() in ("rse", "region")), -1)
    to_i = next((i for i, h in enumerate(headers) if h.lower() == "to"), -1)
    zsi_i = next((i for i, h in enumerate(headers) if "zsi" in h.lower()), -1)
    fix_i = next((i for i, h in enumerate(headers) if "fixed" in h.lower()), -1)
    cc_i = next((i for i, h in enumerate(headers) if h.lower() == "cc"), -1)

    routing = {}
    count = 0
    for row in rows[header_idx + 1:]:
        if rse_i >= len(row):
            continue
        reg = str(row[rse_i] or "").strip()
        if not reg:
            continue
        entry = routing.setdefault(reg, {})
        if to_i != -1 and to_i < len(row) and row[to_i]:
            entry["to"] = str(row[to_i]).strip()
        ccs = []
        if zsi_i != -1 and zsi_i < len(row) and row[zsi_i]:
            ccs.append(str(row[zsi_i]).strip())
        if fix_i != -1 and fix_i < len(row) and row[fix_i]:
            ccs.append(str(row[fix_i]).strip())
        if ccs:
            entry["cc"] = "; ".join(ccs)
        elif cc_i != -1 and cc_i < len(row) and row[cc_i]:
            entry["cc"] = str(row[cc_i]).strip()
        count += 1

    return {"ok": True, "routing": routing, "count": count}


def _run_excel_parse_thread(file_path, sheet_name, job_id):
    """Run Excel parsing off the UI thread with job_id protection against stale writes."""
    try:
        parsed = parse_excel_file_smart(file_path, sheet_name)
        if isinstance(parsed, dict):
            parsed["fileName"] = os.path.basename(file_path)
        with PARSE_LOCK:
            if _PARSE_STATE["job_id"] == job_id:
                _PARSE_STATE["status"] = "done"
                _PARSE_STATE["result"] = parsed
    except Exception as e:
        with PARSE_LOCK:
            if _PARSE_STATE["job_id"] == job_id:
                _PARSE_STATE["status"] = "error"
                _PARSE_STATE["result"] = {"ok": False, "error": f"Excel parse error: {e}"}


# ==============================================================================
# PYWEBVIEW DESKTOP BRIDGE API
# ==============================================================================
class DesktopApi:
    """
    Exposes callable methods to JavaScript.
    IMPORTANT: Do NOT attach webview.Window instances as attributes on this class,
    as pywebview introspects public attributes and circular references hang the bridge.
    """

    def ping(self):
        return {"ok": True, "hasOutlook": HAS_WIN32COM, "hasOpenpyxl": HAS_OPENPYXL}

    def pick_and_parse_excel(self):
        global _CURRENT_EXCEL_PATH
        if _WINDOW is None:
            return {"ok": False, "error": "Window not ready."}
        try:
            result = _WINDOW.create_file_dialog(
                _get_dialog_mode("OPEN"),
                allow_multiple=False,
                file_types=("Excel Files (*.xlsx;*.xlsm;*.xls)", "All files (*.*)"),
            )
        except Exception as e:
            return {"ok": False, "error": f"File dialog error: {e}"}
        if not result:
            return {"cancelled": True}
        file_path = result[0] if isinstance(result, (list, tuple)) else result
        _CURRENT_EXCEL_PATH = file_path
        with PARSE_LOCK:
            _PARSE_STATE["job_id"] += 1
            job_id = _PARSE_STATE["job_id"]
            _PARSE_STATE["status"] = "running"
            _PARSE_STATE["result"] = None
        threading.Thread(
            target=_run_excel_parse_thread,
            args=(file_path, None, job_id),
            daemon=True,
        ).start()
        return {"started": True, "fileName": os.path.basename(file_path)}

    def parse_current_sheet(self, sheet_name=""):
        if not _CURRENT_EXCEL_PATH or not os.path.exists(_CURRENT_EXCEL_PATH):
            return {"ok": False, "error": "Please select an Excel file first."}
        with PARSE_LOCK:
            _PARSE_STATE["job_id"] += 1
            job_id = _PARSE_STATE["job_id"]
            _PARSE_STATE["status"] = "running"
            _PARSE_STATE["result"] = None
        threading.Thread(
            target=_run_excel_parse_thread,
            args=(_CURRENT_EXCEL_PATH, sheet_name or None, job_id),
            daemon=True,
        ).start()
        return {"started": True, "fileName": os.path.basename(_CURRENT_EXCEL_PATH)}

    def get_parse_status(self):
        with PARSE_LOCK:
            status = _PARSE_STATE["status"]
            if status == "running":
                return {"status": "running"}
            res = _PARSE_STATE["result"]
            _PARSE_STATE["status"] = "idle"
            _PARSE_STATE["result"] = None
            if status == "done":
                return {"status": "done", "result": res}
            if status == "error":
                return {"status": "error", "error": (res or {}).get("error", "Unknown error")}
            return {"status": "idle"}

    def pick_and_parse_routing(self):
        if _WINDOW is None:
            return {"ok": False, "error": "Window not ready."}
        result = _WINDOW.create_file_dialog(
            _get_dialog_mode("OPEN"),
            allow_multiple=False,
            file_types=("Excel Files (*.xlsx;*.xlsm)", "All files (*.*)"),
        )
        if not result:
            return {"cancelled": True}
        file_path = result[0] if isinstance(result, (list, tuple)) else result
        try:
            return parse_routing_excel_file(file_path)
        except Exception as e:
            return {"ok": False, "error": f"Routing parse error: {e}"}

    def save_demo_routing(self):
        if _WINDOW is None or not HAS_OPENPYXL:
            return False
        result = _WINDOW.create_file_dialog(
            _get_dialog_mode("SAVE"), save_filename="Demo_Routing_Template.xlsx"
        )
        if not result:
            return False
        target = result[0] if isinstance(result, (list, tuple)) else result
        wb = openpyxl.Workbook()
        try:
            ws = wb.active
            ws.title = "RoutingTemplate"
            ws.append(["RSE", "To", "CC: ZSI", "Fixed CC"])
            ws.append(["R4", "PSL-(NAL)-Md. Nur-A- Alam", "SBM-(ALM)-Mahabub Alam.", "PSL-(KNH)-Kazi Nurul Hoque; PSL-(MDR)-Masud Rana khan"])
            ws.append(["A2", "PSL-(MZO)-Md. Zakir Hossain", "SBM-(ALM)-Mahabub Alam.", "PSL-(KNH)-Kazi Nurul Hoque; PSL-(MDR)-Masud Rana khan"])
            ws.append(["N4", "PSL-(KMO)-Kazi Md. Mostafa", "SBM-(RML)-Noor-Ul Azam Khan Romel", "PSL-(KNH)-Kazi Nurul Hoque"])
            wb.save(target)
        finally:
            try:
                wb.close()
            except Exception:
                pass
        return True

    def load_profile(self):
        try:
            if PROFILE_FILE.exists() and PROFILE_FILE.stat().st_size < 20 * 1024 * 1024:
                return PROFILE_FILE.read_text(encoding="utf-8")
        except Exception:
            pass
        return ""

    def save_profile(self, json_str):
        try:
            PROFILE_DIR.mkdir(parents=True, exist_ok=True)
            tmp_file = PROFILE_FILE.with_suffix(".tmp")
            tmp_file.write_text(json_str, encoding="utf-8")
            os.replace(tmp_file, PROFILE_FILE)
            return True
        except Exception as e:
            return str(e)

    def save_text_file(self, default_name, text_content):
        if _WINDOW is None:
            return False
        result = _WINDOW.create_file_dialog(
            _get_dialog_mode("SAVE"), save_filename=default_name
        )
        if result:
            target = result[0] if isinstance(result, (list, tuple)) else result
            Path(target).write_text(text_content, encoding="utf-8")
            return True
        return False

    def save_base64_file(self, default_name, b64_data):
        if _WINDOW is None:
            return False
        result = _WINDOW.create_file_dialog(
            _get_dialog_mode("SAVE"), save_filename=default_name
        )
        if result:
            target = result[0] if isinstance(result, (list, tuple)) else result
            Path(target).write_bytes(base64.b64decode(b64_data))
            return True
        return False

    def save_batch_zip(self, zip_name, files_json):
        if _WINDOW is None:
            return {"ok": False, "error": "Window not ready."}
        try:
            result = _WINDOW.create_file_dialog(
                _get_dialog_mode("SAVE"), save_filename=zip_name
            )
            if not result:
                return {"ok": False, "cancelled": True}
            target = result[0] if isinstance(result, (list, tuple)) else result
            files = json.loads(files_json)
            with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zf:
                for item in files:
                    zf.writestr(item["name"], item["content"].encode("utf-8"))
            return {"ok": True, "count": len(files)}
        except Exception as e:
            return {"ok": False, "error": f"ZIP export error: {e}"}

    def open_outlook_draft(self, to_addr, cc_addr, subject, html_body):
        if not HAS_WIN32COM:
            return "pywin32 not available; use .EML export instead."
        with COM_LOCK:
            pythoncom.CoInitialize()
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                mail = outlook.CreateItem(0)
                mail.To = to_addr
                mail.CC = cc_addr
                mail.Subject = subject
                mail.HTMLBody = html_body
                mail.Display(False)
                return "OK"
            except Exception as e:
                return f"Outlook error (ensure Microsoft Outlook Desktop is open & no popup is blocking it): {e}"
            finally:
                pythoncom.CoUninitialize()

    def batch_outlook_drafts(self, drafts_json):
        if not HAS_WIN32COM:
            return "pywin32 not available; use .ZIP export instead."
        with COM_LOCK:
            pythoncom.CoInitialize()
            try:
                drafts = json.loads(drafts_json)
                outlook = win32com.client.Dispatch("Outlook.Application")
                count = 0
                failed = 0
                for d in drafts:
                    try:
                        mail = outlook.CreateItem(0)
                        mail.To = d.get("to", "")
                        mail.CC = d.get("cc", "")
                        mail.Subject = d.get("subject", "")
                        mail.HTMLBody = d.get("html", "")
                        mail.Display(False)
                        count += 1
                    except Exception:
                        failed += 1
                if failed:
                    return f"OK:Opened {count} drafts in Microsoft Outlook ({failed} failed)."
                return f"OK:Opened {count} email drafts in Microsoft Outlook!"
            except Exception as e:
                return f"Outlook batch error (ensure Microsoft Outlook Desktop is open): {e}"
            finally:
                pythoncom.CoUninitialize()


def main():
    global _WINDOW
    api = DesktopApi()
    _WINDOW = webview.create_window(
        "Outlook Email Automator - Windows Desktop Edition",
        html=HTML_UI,
        js_api=api,
        width=1380,
        height=880,
        min_size=(1024, 680),
    )
    webview.start()


if __name__ == "__main__":
    main()
