# pip install pandas openpyxl flask

import os
import re
import threading
import tempfile
import time
import webbrowser

import pandas as pd
from flask import Flask, request, jsonify
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ── utilidades ────────────────────────────────────────────────────────────────

def limpiar_nombre(nombre_archivo):
    nombre = os.path.splitext(os.path.basename(nombre_archivo))[0]
    nombre = re.sub(r'[_\-]?\d{4}[\-_]\d{2}[\-_]\d{2}', '', nombre)
    nombre = re.sub(r'[_\-]?\d{8}', '', nombre)
    return nombre.strip('_- ')


def leer_csv(ruta):
    for enc in ('utf-8', 'latin-1'):
        try:
            return pd.read_csv(ruta, encoding=enc)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"No se pudo leer '{os.path.basename(ruta)}' con utf-8 ni latin-1.")


def aplicar_estilo_excel(ruta_excel):
    wb = load_workbook(ruta_excel)
    ws = wb.active
    header_fill = PatternFill(fill_type='solid', fgColor='1F3864')
    header_font = Font(color='FFFFFF', bold=True, name='Calibri', size=11)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for col_idx, col in enumerate(ws.columns, 1):
        max_len = max(
            (len(str(cell.value)) for cell in col if cell.value is not None),
            default=0,
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 60)
    ws.freeze_panes = 'A2'
    wb.save(ruta_excel)


# ── estado global ─────────────────────────────────────────────────────────────

_archivos = []          # list of (nombre, ruta_temp)
_temp_dir = tempfile.mkdtemp()
_resultado = None

# ── Flask ─────────────────────────────────────────────────────────────────────

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024  # 200 MB


@app.route('/')
def index():
    return HTML


@app.route('/upload', methods=['POST'])
def upload():
    global _archivos
    nuevos = 0
    existentes = {a[0] for a in _archivos}
    for f in request.files.getlist('files'):
        if f.filename.lower().endswith('.csv') and f.filename not in existentes:
            ruta = os.path.join(_temp_dir, f.filename)
            f.save(ruta)
            _archivos.append((f.filename, ruta))
            existentes.add(f.filename)
            nuevos += 1
    return jsonify(archivos=[a[0] for a in _archivos], nuevos=nuevos)


@app.route('/remove', methods=['POST'])
def remove():
    global _archivos
    idx = request.json.get('idx')
    if isinstance(idx, int) and 0 <= idx < len(_archivos):
        _, ruta = _archivos.pop(idx)
        try:
            os.remove(ruta)
        except OSError:
            pass
    return jsonify(archivos=[a[0] for a in _archivos])


@app.route('/clear', methods=['POST'])
def clear():
    global _archivos
    for _, ruta in _archivos:
        try:
            os.remove(ruta)
        except OSError:
            pass
    _archivos = []
    return jsonify(archivos=[])


@app.route('/generate', methods=['POST'])
def generate():
    global _resultado
    if not _archivos:
        return jsonify(error="Agrega al menos un archivo CSV antes de generar."), 400
    try:
        dfs, resumen = [], []
        for nombre, ruta in _archivos:
            df = leer_csv(ruta)
            df['origen'] = limpiar_nombre(nombre)
            dfs.append(df)
            resumen.append({'nombre': nombre, 'filas': len(df)})

        combinado = pd.concat(dfs, ignore_index=True, sort=False)
        salida = os.path.join(_temp_dir, 'resultado.xlsx')
        combinado.to_excel(salida, index=False, engine='openpyxl')
        aplicar_estilo_excel(salida)
        _resultado = salida

        return jsonify(
            resumen=resumen,
            total_filas=len(combinado),
            total_cols=len(combinado.columns),
        )
    except Exception as e:
        return jsonify(error=str(e)), 500


@app.route('/abrir', methods=['POST'])
def abrir():
    if _resultado and os.path.exists(_resultado):
        os.startfile(_resultado)
        return jsonify(ok=True)
    return jsonify(error="No hay resultado disponible."), 404


def start_flask():
    app.run(host='127.0.0.1', port=5000, debug=False, use_reloader=False)


# ── HTML ──────────────────────────────────────────────────────────────────────

HTML = """<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<title>Combinador CSV → Excel</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;600&display=swap" rel="stylesheet">
<style>
:root {
  --bg:            oklch(0.985 0.004 255);
  --surface:       #ffffff;
  --surface-2:     oklch(0.975 0.006 255);
  --surface-3:     oklch(0.96 0.008 255);
  --border:        oklch(0.915 0.012 255);
  --border-strong: oklch(0.86 0.02 255);
  --divider:       oklch(0.945 0.01 255);
  --fg:            oklch(0.2 0.02 260);
  --fg-muted:      oklch(0.48 0.02 260);
  --fg-subtle:     oklch(0.62 0.015 260);
  --accent:        oklch(0.48 0.17 260);
  --accent-hover:  oklch(0.42 0.18 260);
  --accent-soft:   oklch(0.94 0.04 260);
  --accent-ring:   oklch(0.48 0.17 260 / 0.25);
  --accent-fg:     #ffffff;
  --success:       oklch(0.58 0.15 155);
  --success-soft:  oklch(0.95 0.04 155);
  --danger:        oklch(0.58 0.2 25);
  --danger-soft:   oklch(0.96 0.04 25);
  --warn-soft:     oklch(0.96 0.05 75);
  --font-sans: 'Inter', ui-sans-serif, system-ui, -apple-system, sans-serif;
  --font-mono: 'JetBrains Mono', ui-monospace, 'SF Mono', Menlo, monospace;
  --r-sm: 4px; --r: 6px; --r-md: 8px; --r-lg: 12px;
  --shadow-sm: 0 1px 2px oklch(0.2 0.02 260 / 0.04);
  --shadow-lg: 0 4px 12px oklch(0.2 0.02 260 / 0.06), 0 24px 48px oklch(0.2 0.02 260 / 0.12);
}
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body { height: 100%; font-family: var(--font-sans); font-size: 14px; color: var(--fg); background: var(--bg); -webkit-font-smoothing: antialiased; }
body { overflow: hidden; }
.mono { font-family: var(--font-mono); }
.app { height: 100vh; display: flex; flex-direction: column; }
.topbar { height: 52px; display: flex; align-items: center; gap: 16px; padding: 0 20px; border-bottom: 1px solid var(--border); background: var(--surface); flex-shrink: 0; }
.brand { display: flex; align-items: center; gap: 10px; }
.brand-mark { width: 26px; height: 26px; border-radius: 6px; background: var(--accent); display: grid; place-items: center; color: white; font-weight: 700; font-size: 11px; letter-spacing: 0.02em; box-shadow: inset 0 1px 0 oklch(1 0 0 / 0.15), 0 1px 2px oklch(0.2 0.02 260 / 0.15); }
.brand-name { font-weight: 600; font-size: 14px; letter-spacing: -0.01em; }
.brand-sub { font-family: var(--font-mono); font-size: 11px; color: var(--fg-subtle); padding: 2px 6px; border: 1px solid var(--border); border-radius: 4px; background: var(--surface-2); }
.topbar-spacer { flex: 1; }
.topbar-meta { display: flex; align-items: center; gap: 14px; font-family: var(--font-mono); font-size: 11px; color: var(--fg-subtle); }
.topbar-meta .sep { width: 1px; height: 14px; background: var(--border); }
.topbar-meta .dot { display: inline-block; width: 6px; height: 6px; border-radius: 50%; background: var(--success); margin-right: 6px; box-shadow: 0 0 0 3px var(--success-soft); }
.workspace { flex: 1; display: grid; overflow: hidden; }
.workspace.stacked { grid-template-rows: auto 1fr auto; }
.workspace.split   { grid-template-columns: minmax(380px, 420px) 1fr; }
.panel-header { display: flex; align-items: center; gap: 10px; padding: 10px 20px; height: 38px; border-bottom: 1px solid var(--border); background: var(--surface); flex-shrink: 0; }
.panel-header h2 { font-size: 12px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.06em; color: var(--fg-muted); }
.panel-header .count { font-family: var(--font-mono); font-size: 11px; color: var(--fg-subtle); padding: 2px 6px; background: var(--surface-3); border-radius: 4px; }
.panel-header-right { margin-left: auto; font-family: var(--font-mono); font-size: 11px; color: var(--fg-subtle); }
.dropzone { border: 1px dashed var(--border-strong); background: repeating-linear-gradient(45deg, transparent 0 10px, oklch(0.48 0.17 260 / 0.015) 10px 20px), var(--surface); border-radius: var(--r-md); padding: 28px 24px; margin: 16px 20px; cursor: pointer; transition: all .15s ease; }
.dropzone:hover { border-color: var(--accent); background: repeating-linear-gradient(45deg, transparent 0 10px, oklch(0.48 0.17 260 / 0.04) 10px 20px), var(--surface); }
.dropzone.active { border-style: solid; border-color: var(--accent); background: var(--accent-soft); box-shadow: 0 0 0 4px var(--accent-ring); }
.dropzone-inner { display: flex; align-items: center; justify-content: center; gap: 14px; }
.dropzone-icon { width: 36px; height: 36px; border-radius: 8px; background: var(--surface-3); border: 1px solid var(--border); display: grid; place-items: center; color: var(--accent); flex-shrink: 0; transition: all .15s; }
.dropzone.active .dropzone-icon { background: var(--accent); color: white; border-color: var(--accent); }
.dropzone-title { font-size: 14px; font-weight: 600; color: var(--fg); letter-spacing: -0.01em; }
.dropzone-sub { font-family: var(--font-mono); font-size: 11px; color: var(--fg-subtle); margin-top: 3px; }
.dropzone-sub kbd { font-size: 10px; padding: 1px 5px; border: 1px solid var(--border); border-radius: 3px; background: var(--surface-3); color: var(--fg-muted); font-family: var(--font-mono); }
.dropzone.dense { margin: 0; border-radius: 0; border: none; border-bottom: 1px solid var(--border); padding: 22px 20px; }
.list-scroll { flex: 1; overflow-y: auto; min-height: 0; }
.list-colhead { display: grid; grid-template-columns: 22px minmax(0,1fr) 90px 70px 110px 34px; gap: 12px; padding: 6px 20px; background: var(--surface-2); border-bottom: 1px solid var(--border); font-family: var(--font-mono); font-size: 10px; letter-spacing: 0.08em; text-transform: uppercase; color: var(--fg-subtle); font-weight: 500; position: sticky; top: 0; z-index: 1; }
.file-row { display: grid; grid-template-columns: 22px minmax(0,1fr) 90px 70px 110px 34px; gap: 12px; align-items: center; padding: 8px 20px; border-bottom: 1px solid var(--divider); font-size: 13px; cursor: pointer; transition: background .1s; position: relative; }
.file-row:hover { background: var(--surface-2); }
.file-row.selected { background: var(--accent-soft); }
.file-row.selected::before { content: ''; position: absolute; left: 0; top: 0; bottom: 0; width: 2px; background: var(--accent); }
.file-row .idx { font-family: var(--font-mono); font-size: 11px; color: var(--fg-subtle); text-align: right; }
.file-row.selected .idx { color: var(--accent); font-weight: 600; }
.file-row .name { display: flex; align-items: center; gap: 10px; min-width: 0; }
.file-row .name-text { font-family: var(--font-mono); font-size: 12.5px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.file-row .file-ico { width: 18px; height: 18px; flex-shrink: 0; color: var(--fg-subtle); }
.file-row.selected .file-ico { color: var(--accent); }
.file-row .rows-col, .file-row .size-col { font-family: var(--font-mono); font-size: 11.5px; color: var(--fg-muted); text-align: right; }
.file-row .status-col { display: flex; align-items: center; }
.status-badge { display: inline-flex; align-items: center; gap: 5px; padding: 2px 7px; border-radius: 3px; font-size: 10.5px; font-weight: 500; border: 1px solid transparent; font-family: var(--font-mono); }
.status-badge.ready   { color: oklch(0.38 0.15 155); background: var(--success-soft); border-color: oklch(0.85 0.08 155); }
.status-badge.parsing { color: oklch(0.42 0.15 75);  background: var(--warn-soft);    border-color: oklch(0.85 0.08 75); }
.status-badge.error   { color: var(--danger);          background: var(--danger-soft);  border-color: oklch(0.85 0.1 25); }
.status-dot { width: 6px; height: 6px; border-radius: 50%; background: currentColor; }
.row-action { background: none; border: none; color: var(--fg-subtle); cursor: pointer; padding: 4px; border-radius: 4px; opacity: 0; transition: opacity .1s, background .1s; display: flex; }
.file-row:hover .row-action, .file-row.selected .row-action { opacity: 1; }
.row-action:hover { background: var(--surface-3); color: var(--danger); }
.empty { flex: 1; display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 48px 24px; text-align: center; color: var(--fg-subtle); gap: 12px; min-height: 200px; }
.empty-icon { width: 48px; height: 48px; border-radius: 10px; background: var(--surface-2); border: 1px dashed var(--border-strong); display: grid; place-items: center; }
.empty-title { font-size: 13px; font-weight: 500; color: var(--fg-muted); }
.empty-hint { font-family: var(--font-mono); font-size: 11px; }
.actionbar { display: flex; align-items: center; gap: 8px; padding: 12px 20px; background: var(--surface); border-top: 1px solid var(--border); flex-shrink: 0; }
.action-meta { display: flex; align-items: center; gap: 10px; font-family: var(--font-mono); font-size: 11px; color: var(--fg-muted); }
.action-meta strong { color: var(--fg); font-weight: 600; }
.action-spacer { flex: 1; }
.btn { appearance: none; font-family: inherit; font-size: 13px; font-weight: 500; height: 32px; padding: 0 14px; border-radius: var(--r); border: 1px solid transparent; display: inline-flex; align-items: center; gap: 7px; cursor: pointer; transition: all .12s ease; background: var(--surface); color: var(--fg); white-space: nowrap; }
.btn:disabled { opacity: 0.4; cursor: not-allowed; }
.btn svg { flex-shrink: 0; }
.btn-ghost { background: transparent; color: var(--fg-muted); border-color: var(--border); }
.btn-ghost:hover:not(:disabled) { background: var(--surface-2); border-color: var(--border-strong); color: var(--fg); }
.btn-primary { background: var(--accent); color: var(--accent-fg); border-color: var(--accent); box-shadow: 0 1px 2px oklch(0.2 0.02 260 / 0.12), inset 0 1px 0 oklch(1 0 0 / 0.12); padding: 0 16px; }
.btn-primary:hover:not(:disabled) { background: var(--accent-hover); border-color: var(--accent-hover); }
.btn-danger { background: transparent; color: var(--danger); border-color: var(--border); }
.btn-danger:hover:not(:disabled) { background: var(--danger-soft); border-color: oklch(0.85 0.1 25); }
.kbd-hint { font-family: var(--font-mono); font-size: 10px; padding: 1px 5px; border: 1px solid oklch(1 0 0 / 0.25); border-radius: 3px; background: oklch(1 0 0 / 0.1); color: oklch(1 0 0 / 0.7); margin-left: 6px; }
.statusbar { height: 30px; display: flex; align-items: center; padding: 0 20px; gap: 14px; background: var(--surface-2); border-top: 1px solid var(--border); font-family: var(--font-mono); font-size: 11px; color: var(--fg-subtle); flex-shrink: 0; position: relative; overflow: hidden; }
.statusbar .ready-dot { width: 6px; height: 6px; border-radius: 50%; background: var(--success); box-shadow: 0 0 0 2px var(--success-soft); flex-shrink: 0; }
.statusbar.busy .ready-dot { background: var(--accent); box-shadow: 0 0 0 2px var(--accent-ring); animation: pulse 1s infinite ease-in-out; }
.statusbar .sep { width: 1px; height: 12px; background: var(--border); }
.statusbar .msg { color: var(--fg-muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.statusbar .progress-line { position: absolute; top: 0; left: 0; height: 2px; background: var(--accent); transition: width .4s ease; box-shadow: 0 0 8px var(--accent-ring); }
@keyframes pulse { 0%,100%{opacity:1} 50%{opacity:0.5} }
.inspector { background: var(--surface-2); display: flex; flex-direction: column; overflow: hidden; border-left: 1px solid var(--border); }
.inspector-header { padding: 14px 20px; border-bottom: 1px solid var(--border); background: var(--surface); display: flex; align-items: center; gap: 10px; flex-shrink: 0; }
.inspector-header h3 { font-size: 13px; font-weight: 600; letter-spacing: -0.01em; }
.inspector-body { flex: 1; overflow-y: auto; padding: 20px; }
.summary-grid { display: grid; grid-template-columns: repeat(3,1fr); gap: 10px; margin-bottom: 20px; }
.stat { background: var(--surface); border: 1px solid var(--border); border-radius: var(--r-md); padding: 12px 14px; }
.stat-label { font-family: var(--font-mono); font-size: 10px; color: var(--fg-subtle); text-transform: uppercase; letter-spacing: 0.08em; margin-bottom: 4px; }
.stat-value { font-family: var(--font-mono); font-size: 20px; font-weight: 600; color: var(--fg); letter-spacing: -0.02em; }
.stat-sub { font-family: var(--font-mono); font-size: 10px; color: var(--fg-muted); margin-top: 2px; }
.section-title { font-family: var(--font-mono); font-size: 10px; color: var(--fg-subtle); text-transform: uppercase; letter-spacing: 0.08em; margin: 20px 0 10px; font-weight: 500; }
.meta-list { background: var(--surface); border: 1px solid var(--border); border-radius: var(--r-md); overflow: hidden; }
.meta-row { display: flex; justify-content: space-between; align-items: center; padding: 9px 14px; font-size: 12px; border-bottom: 1px solid var(--divider); }
.meta-row:last-child { border-bottom: none; }
.meta-row .k { color: var(--fg-muted); font-family: var(--font-mono); font-size: 11px; }
.meta-row .v { font-family: var(--font-mono); font-size: 11.5px; color: var(--fg); max-width: 200px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.overlay { position: fixed; inset: 0; background: oklch(0.2 0.02 260 / 0.45); backdrop-filter: blur(4px); display: none; align-items: center; justify-content: center; z-index: 100; padding: 24px; }
.overlay.show { display: flex; animation: fadeIn .18s ease; }
@keyframes fadeIn { from{opacity:0} to{opacity:1} }
.modal { background: var(--surface); border-radius: var(--r-lg); box-shadow: var(--shadow-lg); width: 100%; max-width: 480px; overflow: hidden; border: 1px solid var(--border); animation: modalIn .22s cubic-bezier(.2,.8,.2,1); }
@keyframes modalIn { from{transform:translateY(8px) scale(.98);opacity:0} to{transform:none;opacity:1} }
.modal-head { padding: 22px 24px 0; display: flex; gap: 14px; align-items: flex-start; }
.modal-icon { width: 36px; height: 36px; border-radius: 8px; background: var(--success-soft); color: var(--success); display: grid; place-items: center; flex-shrink: 0; }
.modal-icon.error { background: var(--danger-soft); color: var(--danger); }
.modal-title { font-size: 16px; font-weight: 600; letter-spacing: -0.01em; margin-bottom: 4px; }
.modal-sub { font-size: 13px; color: var(--fg-muted); line-height: 1.5; }
.modal-body { padding: 16px 24px 0; }
.modal-summary { background: var(--surface-2); border: 1px solid var(--border); border-radius: var(--r-md); padding: 12px 14px; font-family: var(--font-mono); font-size: 12px; line-height: 1.9; }
.modal-summary .row { display: flex; justify-content: space-between; gap: 14px; padding: 2px 0; }
.modal-summary .row .k { color: var(--fg-muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.modal-summary .totals { margin-top: 8px; padding-top: 8px; border-top: 1px solid var(--border); display: flex; justify-content: space-between; font-weight: 600; }
.modal-foot { padding: 20px 24px; display: flex; gap: 8px; justify-content: flex-end; border-top: 1px solid var(--border); margin-top: 16px; background: var(--surface-2); }
.spinner { width: 12px; height: 12px; border-radius: 50%; border: 1.5px solid oklch(1 0 0 / 0.3); border-top-color: white; animation: spin 0.7s linear infinite; display: inline-block; }
@keyframes spin { to{transform:rotate(360deg)} }
::-webkit-scrollbar { width: 10px; height: 10px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: oklch(0.88 0.015 255); border-radius: 10px; border: 2px solid var(--bg); }
::-webkit-scrollbar-thumb:hover { background: oklch(0.78 0.02 255); }
</style>
</head>
<body>
<div id="root"></div>
<script src="https://unpkg.com/react@18.3.1/umd/react.development.js" integrity="sha384-hD6/rw4ppMLGNu3tX5cjIb+uRZ7UkRJ6BPkLpg4hAu/6onKUg4lLsHAs9EBPT82L" crossorigin="anonymous"></script>
<script src="https://unpkg.com/react-dom@18.3.1/umd/react-dom.development.js" integrity="sha384-u6aeetuaXnQ38mYT8rp6sbXaQe3NL9t+IBXmnYxwkUI2Hw4bsp2Wvmx4yRQF1uAm" crossorigin="anonymous"></script>
<script src="https://unpkg.com/@babel/standalone@7.29.0/babel.min.js" integrity="sha384-m08KidiNqLdpJqLq95G/LEi8Qvjl/xUYll3QILypMoQ65QorJ9Lvtp2RXYGBFj1y" crossorigin="anonymous"></script>
<script type="text/babel">
const { useState, useEffect, useRef } = React;

// ── Icons ──────────────────────────────────────────────────────────────────
const Icon = {
  Upload: (p) => (
    <svg width={p.size||18} height={p.size||18} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round">
      <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
    </svg>
  ),
  File: (p) => (
    <svg width={p.size||18} height={p.size||18} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round">
      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>
    </svg>
  ),
  FileCsv: (p) => (
    <svg width={p.size||18} height={p.size||18} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round">
      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>
      <text x="7" y="18" fontFamily="monospace" fontSize="5.5" fontWeight="700" fill="currentColor" stroke="none">CSV</text>
    </svg>
  ),
  X: (p) => (
    <svg width={p.size||14} height={p.size||14} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
    </svg>
  ),
  Trash: (p) => (
    <svg width={p.size||14} height={p.size||14} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round">
      <polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>
      <path d="M10 11v6M14 11v6"/><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>
    </svg>
  ),
  Play: (p) => (<svg width={p.size||14} height={p.size||14} viewBox="0 0 24 24" fill="currentColor"><polygon points="6 4 20 12 6 20"/></svg>),
  Check: (p) => (
    <svg width={p.size||16} height={p.size||16} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round">
      <polyline points="20 6 9 17 4 12"/>
    </svg>
  ),
  Alert: (p) => (
    <svg width={p.size||18} height={p.size||18} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
      <circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="13"/><line x1="12" y1="16" x2="12.01" y2="16"/>
    </svg>
  ),
  External: (p) => (
    <svg width={p.size||14} height={p.size||14} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round">
      <path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/>
      <polyline points="15 3 21 3 21 9"/><line x1="10" y1="14" x2="21" y2="3"/>
    </svg>
  ),
  Table: (p) => (
    <svg width={p.size||14} height={p.size||14} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round">
      <rect x="3" y="3" width="18" height="18" rx="2"/>
      <line x1="3" y1="9" x2="21" y2="9"/><line x1="3" y1="15" x2="21" y2="15"/>
      <line x1="9" y1="3" x2="9" y2="21"/><line x1="15" y1="3" x2="15" y2="21"/>
    </svg>
  ),
};

// ── Helpers ────────────────────────────────────────────────────────────────
function formatSize(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(1) + ' MB';
}

// ── Topbar ─────────────────────────────────────────────────────────────────
function Topbar({ total, totalRows, mode, onMode }) {
  return (
    <div className="topbar">
      <div className="brand">
        <div className="brand-mark">CX</div>
        <div className="brand-name">Combinador CSV</div>
        <span className="brand-sub">csv → xlsx</span>
      </div>
      <div className="topbar-spacer" />
      <div className="topbar-meta">
        <span><span className="dot" />conectado</span>
        <span className="sep" />
        <span>archivos&nbsp;<strong style={{color:'var(--fg)'}}>{String(total).padStart(2,'0')}</strong></span>
        <span className="sep" />
        <span>filas&nbsp;<strong style={{color:'var(--fg)'}}>{totalRows.toLocaleString('es-AR')}</strong></span>
        <span className="sep" />
        <button
          className="btn btn-ghost"
          style={{height:26, padding:'0 10px', fontSize:11}}
          onClick={() => onMode(mode === 'stacked' ? 'split' : 'stacked')}
        >
          <Icon.Table size={12}/>&nbsp;layout: {mode}
        </button>
      </div>
    </div>
  );
}

// ── Dropzone ───────────────────────────────────────────────────────────────
function Dropzone({ dense, onFiles }) {
  const [active, setActive] = useState(false);
  const onDrop = (e) => {
    e.preventDefault(); setActive(false);
    const files = [...e.dataTransfer.files].filter(f => f.name.toLowerCase().endsWith('.csv'));
    if (files.length) onFiles(files);
  };
  const pick = () => {
    const inp = document.createElement('input');
    inp.type = 'file'; inp.accept = '.csv'; inp.multiple = true;
    inp.onchange = () => {
      const files = [...inp.files].filter(f => f.name.toLowerCase().endsWith('.csv'));
      if (files.length) onFiles(files);
    };
    inp.click();
  };
  return (
    <div
      className={`dropzone${dense ? ' dense' : ''}${active ? ' active' : ''}`}
      onDragOver={(e) => { e.preventDefault(); setActive(true); }}
      onDragLeave={() => setActive(false)}
      onDrop={onDrop}
      onClick={pick}
    >
      <div className="dropzone-inner">
        <div className="dropzone-icon"><Icon.Upload size={18}/></div>
        <div>
          <div className="dropzone-title">{active ? 'Suelta los archivos para agregarlos' : 'Arrastra archivos CSV aquí'}</div>
          <div className="dropzone-sub">o haz clic para seleccionar&nbsp;&nbsp;·&nbsp;&nbsp;acepta <kbd>.csv</kbd>&nbsp;&nbsp;·&nbsp;&nbsp;múltiples archivos</div>
        </div>
      </div>
    </div>
  );
}

// ── FileRow ────────────────────────────────────────────────────────────────
function FileRow({ file, idx, selected, onSelect, onRemove }) {
  const statusLabel = { ready: 'listo', parsing: 'leyendo…', error: 'error' }[file.status] || 'listo';
  return (
    <div className={`file-row${selected ? ' selected' : ''}`} onClick={() => onSelect(idx)}>
      <div className="idx">{String(idx + 1).padStart(2, '0')}</div>
      <div className="name">
        <span className="file-ico"><Icon.FileCsv size={16}/></span>
        <span className="name-text">{file.name}</span>
      </div>
      <div className="rows-col">{file.rows != null ? file.rows.toLocaleString('es-AR') : '—'}</div>
      <div className="size-col">{file.size || '—'}</div>
      <div className="status-col">
        <span className={`status-badge ${file.status}`}>
          <span className="status-dot"/>{statusLabel}
        </span>
      </div>
      <button className="row-action" onClick={(e) => { e.stopPropagation(); onRemove(idx); }}>
        <Icon.X size={14}/>
      </button>
    </div>
  );
}

// ── FileList ───────────────────────────────────────────────────────────────
function FileList({ files, selectedIdx, onSelect, onRemove }) {
  if (!files.length) {
    return (
      <div className="empty">
        <div className="empty-icon"><Icon.File size={22}/></div>
        <div className="empty-title">Ningún archivo agregado todavía</div>
        <div className="empty-hint">arrastra archivos .csv al área superior para empezar</div>
      </div>
    );
  }
  return (
    <>
      <div className="list-colhead">
        <div style={{textAlign:'right'}}>#</div>
        <div>nombre</div>
        <div style={{textAlign:'right'}}>filas</div>
        <div style={{textAlign:'right'}}>tamaño</div>
        <div>estado</div>
        <div/>
      </div>
      <div className="list-scroll">
        {files.map((f, i) => (
          <FileRow key={f.name+i} file={f} idx={i} selected={i===selectedIdx} onSelect={onSelect} onRemove={onRemove}/>
        ))}
      </div>
    </>
  );
}

// ── ActionBar ──────────────────────────────────────────────────────────────
function ActionBar({ files, selectedIdx, onRemove, onClear, onGenerate, busy }) {
  const has = files.length > 0;
  const hasSel = selectedIdx !== null && has;
  const totalRows = files.reduce((s, f) => s + (f.rows || 0), 0);
  return (
    <div className="actionbar">
      <div className="action-meta">
        <span>listo para combinar:&nbsp;<strong>{files.length}</strong> archivo(s)</span>
        {has && totalRows > 0 && (
          <>
            <span style={{color:'var(--border-strong)'}}>·</span>
            <span><strong>{totalRows.toLocaleString('es-AR')}</strong> filas</span>
          </>
        )}
      </div>
      <div className="action-spacer"/>
      <button className="btn btn-danger" disabled={!hasSel || busy} onClick={onRemove}>
        <Icon.Trash/> Eliminar selección
      </button>
      <button className="btn btn-ghost" disabled={!has || busy} onClick={onClear}>
        Limpiar todo
      </button>
      <button className="btn btn-primary" disabled={!has || busy} onClick={onGenerate}>
        {busy
          ? <><span className="spinner"/>&nbsp;Generando…</>
          : <><Icon.Play size={12}/> Generar Excel <span className="kbd-hint">⌘↵</span></>}
      </button>
    </div>
  );
}

// ── StatusBar ──────────────────────────────────────────────────────────────
function StatusBar({ busy, message, progress }) {
  return (
    <div className={`statusbar${busy ? ' busy' : ''}`}>
      {busy && <div className="progress-line" style={{width: progress + '%'}} />}
      <span className="ready-dot"/>
      <span>{busy ? 'procesando' : 'listo'}</span>
      <span className="sep"/>
      <span className="msg">{message}</span>
      <span style={{flex:1}}/>
      <span>UTF-8</span>
      <span className="sep"/>
      <span>separador: auto</span>
    </div>
  );
}

// ── Inspector ──────────────────────────────────────────────────────────────
function Inspector({ files, selectedIdx }) {
  const sel = selectedIdx !== null ? files[selectedIdx] : null;
  const totalRows = files.reduce((s, f) => s + (f.rows || 0), 0);
  return (
    <div className="inspector">
      <div className="inspector-header">
        <Icon.Table size={14}/>
        <h3>Inspector</h3>
        <span style={{marginLeft:'auto', fontFamily:'var(--font-mono)', fontSize:11, color:'var(--fg-subtle)'}}>
          {sel ? `archivo ${String(selectedIdx+1).padStart(2,'0')}` : 'resumen general'}
        </span>
      </div>
      <div className="inspector-body">
        <div className="summary-grid">
          <div className="stat">
            <div className="stat-label">Archivos</div>
            <div className="stat-value">{String(files.length).padStart(2,'0')}</div>
            <div className="stat-sub">en la cola</div>
          </div>
          <div className="stat">
            <div className="stat-label">Filas</div>
            <div className="stat-value">{totalRows > 0 ? totalRows.toLocaleString('es-AR') : '—'}</div>
            <div className="stat-sub">total combinado</div>
          </div>
          <div className="stat">
            <div className="stat-label">Estado</div>
            <div className="stat-value" style={{fontSize:13, paddingTop:4}}>{files.length > 0 ? '✓ listo' : '—'}</div>
            <div className="stat-sub">para generar</div>
          </div>
        </div>
        {sel ? (
          <>
            <div className="section-title">Metadatos del archivo</div>
            <div className="meta-list">
              <div className="meta-row"><span className="k">nombre</span><span className="v">{sel.name}</span></div>
              <div className="meta-row"><span className="k">tamaño</span><span className="v">{sel.size || '—'}</span></div>
              <div className="meta-row"><span className="k">filas</span><span className="v">{sel.rows != null ? sel.rows.toLocaleString('es-AR') : 'pendiente'}</span></div>
              <div className="meta-row"><span className="k">encoding</span><span className="v">UTF-8 / latin-1</span></div>
              <div className="meta-row"><span className="k">separador</span><span className="v">auto (,)</span></div>
              <div className="meta-row"><span className="k">estado</span><span className="v">{sel.status === 'ready' ? 'listo' : sel.status}</span></div>
            </div>
          </>
        ) : files.length > 0 ? (
          <>
            <div className="section-title">Salida estimada</div>
            <div className="meta-list">
              <div className="meta-row"><span className="k">archivo</span><span className="v">resultado.xlsx</span></div>
              <div className="meta-row"><span className="k">archivos</span><span className="v">{files.length}</span></div>
              <div className="meta-row"><span className="k">formato</span><span className="v">xlsx · Office Open XML</span></div>
            </div>
            <div className="section-title">Selecciona un archivo</div>
            <div style={{fontSize:12, color:'var(--fg-muted)', lineHeight:1.6, fontFamily:'var(--font-mono)'}}>
              haz clic en un archivo de la lista para ver sus metadatos.
            </div>
          </>
        ) : (
          <div style={{textAlign:'center', padding:'40px 0', color:'var(--fg-subtle)', fontSize:12, fontFamily:'var(--font-mono)'}}>
            sin archivos en cola
          </div>
        )}
      </div>
    </div>
  );
}

// ── Modal ──────────────────────────────────────────────────────────────────
function ResultModal({ open, result, onClose, onOpen }) {
  if (!open || !result) return null;
  const isError = result.type === 'error';
  return (
    <div className="overlay show" onClick={onClose}>
      <div className="modal" onClick={(e) => e.stopPropagation()}>
        <div className="modal-head">
          <div className={`modal-icon${isError ? ' error' : ''}`}>
            {isError ? <Icon.Alert size={18}/> : <Icon.Check size={18}/>}
          </div>
          <div style={{flex:1}}>
            <div className="modal-title">{isError ? 'Error al generar el Excel' : 'Excel generado correctamente'}</div>
            <div className="modal-sub">
              {isError
                ? result.message
                : `Se combinaron ${result.files ? result.files.length : 0} archivos en resultado.xlsx`}
            </div>
          </div>
        </div>
        {!isError && result.files && (
          <div className="modal-body">
            <div className="modal-summary">
              {result.files.map((f, i) => (
                <div className="row" key={i}>
                  <span className="k">{f.name}</span>
                  <span>{f.rows.toLocaleString('es-AR')} filas</span>
                </div>
              ))}
              <div className="totals">
                <span>total</span>
                <span>{result.totalRows.toLocaleString('es-AR')} filas · {result.totalCols} columnas</span>
              </div>
            </div>
          </div>
        )}
        <div className="modal-foot">
          <button className="btn btn-ghost" onClick={onClose}>Cerrar</button>
          {!isError && (
            <button className="btn btn-primary" onClick={onOpen}>
              <Icon.External size={12}/> Abrir archivo
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

// ── Layouts ────────────────────────────────────────────────────────────────
function StackedLayout({ files, selectedIdx, setSelectedIdx, addFiles, removeIdx, clearAll, generate, busy }) {
  return (
    <div className="workspace stacked">
      <Dropzone onFiles={addFiles} />
      <div style={{display:'flex', flexDirection:'column', overflow:'hidden', background:'var(--surface)', borderTop:'1px solid var(--border)', borderBottom:'1px solid var(--border)'}}>
        <div style={{display:'flex', alignItems:'center', gap:10, padding:'6px 20px', borderBottom:'1px solid var(--border)', background:'var(--surface-2)', flexShrink:0}}>
          <h2 style={{fontSize:12, fontWeight:600, textTransform:'uppercase', letterSpacing:'0.06em', color:'var(--fg-muted)'}}>Archivos en cola</h2>
          <span className="mono" style={{fontSize:11, color:'var(--fg-subtle)', padding:'2px 6px', background:'var(--surface-3)', borderRadius:4}}>{files.length}</span>
        </div>
        <FileList files={files} selectedIdx={selectedIdx} onSelect={setSelectedIdx} onRemove={removeIdx}/>
      </div>
      <ActionBar files={files} selectedIdx={selectedIdx} onRemove={() => { if (selectedIdx !== null) removeIdx(selectedIdx); }} onClear={clearAll} onGenerate={generate} busy={busy}/>
    </div>
  );
}

function SplitLayout({ files, selectedIdx, setSelectedIdx, addFiles, removeIdx, clearAll, generate, busy }) {
  return (
    <div className="workspace split">
      <div style={{display:'flex', flexDirection:'column', overflow:'hidden', background:'var(--surface)'}}>
        <div className="panel-header">
          <h2>Entrada</h2>
          <span className="count">{files.length} archivo(s)</span>
          <div className="panel-header-right">arrastra para agregar</div>
        </div>
        <Dropzone dense onFiles={addFiles} />
        <div style={{flex:1, overflow:'hidden', display:'flex', flexDirection:'column', minHeight:0}}>
          <FileList files={files} selectedIdx={selectedIdx} onSelect={setSelectedIdx} onRemove={removeIdx}/>
        </div>
        <ActionBar files={files} selectedIdx={selectedIdx} onRemove={() => { if (selectedIdx !== null) removeIdx(selectedIdx); }} onClear={clearAll} onGenerate={generate} busy={busy}/>
      </div>
      <Inspector files={files} selectedIdx={selectedIdx} />
    </div>
  );
}

// ── App ────────────────────────────────────────────────────────────────────
function App() {
  const [files, setFiles] = useState([]);
  const [selectedIdx, setSelectedIdx] = useState(null);
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState(0);
  const [statusMsg, setStatusMsg] = useState('Agrega archivos CSV arrastrándolos al área superior.');
  const [modal, setModal] = useState(null);
  const [layout, setLayout] = useState('split');

  const totalRows = files.reduce((s, f) => s + (f.rows || 0), 0);

  const addFiles = async (fileObjects) => {
    const fd = new FormData();
    fileObjects.forEach(f => fd.append('files', f));
    try {
      const data = await fetch('/upload', { method: 'POST', body: fd }).then(r => r.json());
      if (data.nuevos > 0) {
        const existing = new Set(files.map(f => f.name));
        const added = fileObjects
          .filter(f => !existing.has(f.name))
          .map(f => ({ name: f.name, rows: null, size: formatSize(f.size), status: 'ready' }));
        setFiles(prev => [...prev, ...added]);
        setStatusMsg(`${data.nuevos} archivo(s) agregado(s). Total: ${data.archivos.length}.`);
      } else {
        setStatusMsg('No se agregaron archivos nuevos (solo .csv sin duplicados).');
      }
    } catch(e) {
      setStatusMsg('Error al subir archivos.');
    }
  };

  const removeIdx = async (idx) => {
    try {
      await fetch('/remove', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({ idx }),
      });
    } catch(e) {}
    const next = files.filter((_, i) => i !== idx);
    setFiles(next);
    if (selectedIdx === idx) setSelectedIdx(null);
    else if (selectedIdx !== null && idx < selectedIdx) setSelectedIdx(selectedIdx - 1);
    setStatusMsg(`Archivo eliminado. Quedan ${next.length}.`);
  };

  const clearAll = async () => {
    try { await fetch('/clear', { method: 'POST' }); } catch(e) {}
    setFiles([]);
    setSelectedIdx(null);
    setStatusMsg('Lista vaciada.');
  };

  const generate = async () => {
    if (!files.length) return;
    setBusy(true);
    setProgress(0);
    setStatusMsg('Leyendo archivos CSV…');
    let p = 0;
    const tick = setInterval(() => {
      p += 4 + Math.random() * 6;
      if (p >= 85) { p = 85; clearInterval(tick); }
      setProgress(p);
      if (p < 35) setStatusMsg('Leyendo archivos CSV…');
      else if (p < 70) setStatusMsg('Unificando columnas y normalizando tipos…');
      else setStatusMsg('Escribiendo workbook xlsx…');
    }, 200);
    try {
      const res = await fetch('/generate', { method: 'POST' });
      const data = await res.json();
      clearInterval(tick);
      if (data.error) {
        setBusy(false); setProgress(0);
        setModal({ type: 'error', message: data.error });
        setStatusMsg('Error: ' + data.error);
      } else {
        setProgress(100);
        setFiles(prev => prev.map(f => {
          const info = data.resumen.find(r => r.nombre === f.name);
          return info ? { ...f, rows: info.filas } : f;
        }));
        setTimeout(() => {
          setBusy(false); setProgress(0);
          setModal({
            type: 'success',
            files: data.resumen.map(r => ({ name: r.nombre, rows: r.filas })),
            totalRows: data.total_filas,
            totalCols: data.total_cols,
          });
          setStatusMsg(`Excel generado. ${data.total_filas.toLocaleString('es-AR')} filas combinadas.`);
        }, 300);
      }
    } catch(e) {
      clearInterval(tick);
      setBusy(false); setProgress(0);
      setStatusMsg('Error inesperado: ' + e.message);
    }
  };

  useEffect(() => {
    const onKey = (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') { e.preventDefault(); generate(); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  });

  const openFile = async () => {
    setModal(null);
    try { await fetch('/abrir', { method: 'POST' }); } catch(e) {}
  };

  const Workspace = layout === 'split' ? SplitLayout : StackedLayout;

  return (
    <div className="app">
      <Topbar total={files.length} totalRows={totalRows} mode={layout} onMode={setLayout}/>
      <Workspace
        files={files} selectedIdx={selectedIdx} setSelectedIdx={setSelectedIdx}
        addFiles={addFiles} removeIdx={removeIdx} clearAll={clearAll} generate={generate} busy={busy}
      />
      <StatusBar busy={busy} message={statusMsg} progress={progress}/>
      <ResultModal open={!!modal} result={modal} onClose={() => setModal(null)} onOpen={openFile}/>
    </div>
  );
}

ReactDOM.createRoot(document.getElementById('root')).render(<App />);
</script>
</body>
</html>"""


# ── entry point ───────────────────────────────────────────────────────────────

if __name__ == '__main__':
    threading.Timer(1.2, lambda: webbrowser.open('http://localhost:5000')).start()
    start_flask()
