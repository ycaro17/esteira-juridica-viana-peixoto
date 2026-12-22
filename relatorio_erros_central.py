# -*- coding: utf-8 -*-
"""
relatorio_erros_central.py
Centraliza todos os erros pendentes do checkpoint semanal (7 dias) em um
relatório único e polido (HTML interativo + TXT consolidado) dentro de
`relatorios_erros/`, removendo automaticamente processos já concluídos e
sistemas desativados.
"""

from __future__ import annotations

import glob
import html
import json
import os
import re
from collections import Counter, defaultdict
from datetime import datetime


def _mapear_evidencias_pasta(pasta_erros: str) -> dict:
    """Indexa as evidências mais recentes (.txt/.png) por (sistema, uf, digitos)."""
    mapa = {}
    if not pasta_erros or not os.path.isdir(pasta_erros):
        return mapa

    padrao_txt = os.path.join(pasta_erros, "*", "*.txt")
    arquivos = sorted(glob.glob(padrao_txt), key=lambda p: os.path.getmtime(p), reverse=True)
    for arq_txt in arquivos:
        tipo_pasta = os.path.basename(os.path.dirname(arq_txt))
        if not re.match(r"^\d{2}_", tipo_pasta):
            continue
        try:
            with open(arq_txt, "r", encoding="utf-8", errors="replace") as f:
                cab = f.read(2500)
        except Exception:
            continue

        def _campo(nome: str) -> str:
            m = re.search(rf"^{re.escape(nome)}\s*:\s*(.+)$", cab, re.MULTILINE)
            return m.group(1).strip() if m else ""

        sis = _campo("Sistema").upper()
        uf = _campo("Estado").upper()
        proc = _campo("Número do processo")
        dig = re.sub(r"\D", "", proc)
        if not (sis and uf and dig):
            continue
        chave = (sis, uf, dig)
        if chave in mapa:
            continue

        base = os.path.splitext(arq_txt)[0]
        pngs = []
        if os.path.exists(base + ".png"):
            pngs.append(base + ".png")
        for sufixo in ("_1G.png", "_2G.png"):
            if os.path.exists(base + sufixo):
                pngs.append(base + sufixo)

        mapa[chave] = {
            "tipo_erro": _campo("Tipo de Erro") or tipo_pasta,
            "motivo": _campo("Motivo"),
            "url": _campo("URL"),
            "data": _campo("Data"),
            "horario": _campo("Horário"),
            "cliente": _campo("Cliente"),
            "grau": _campo("Grau").replace("º", ""),
            "evidencia_txt": arq_txt,
            "evidencia_prints": pngs,
        }
    return mapa


def gerar_relatorio_erros_centralizado(
    pasta_erros: str,
    checkpoint_semanal: set,
    erros_detalhados_atual: list = None,
    sistemas_por_uf: dict = None,
    mapa_sistema_uf: dict = None,
) -> dict:
    """Gera RELATORIO_ERROS_CENTRALIZADO.html e .txt únicos em `pasta_erros`."""
    os.makedirs(pasta_erros, exist_ok=True)
    evidencias = _mapear_evidencias_pasta(pasta_erros)

    # Indexa também erros da execução atual (têm prioridade sobre arquivos antigos)
    atual_por_chave = {}
    for err in (erros_detalhados_atual or []):
        sis = str(err.get("sistema") or "").strip().upper()
        uf = str(err.get("uf") or "").strip().upper()
        proc = str(err.get("numero_processo") or "").strip()
        dig = re.sub(r"\D", "", proc)
        if sis and uf and dig:
            prints = [err["evidencia_print"]] if err.get("evidencia_print") else []
            atual_por_chave[(sis, uf, dig)] = {
                "tipo_erro": err.get("tipo_erro") or "07_erro_interno",
                "motivo": err.get("motivo") or "",
                "url": err.get("url") or "",
                "data": datetime.now().strftime("%d/%m/%Y"),
                "horario": datetime.now().strftime("%H:%M:%S"),
                "cliente": err.get("cliente") or "",
                "grau": str(err.get("grau") or "-").replace("º", ""),
                "evidencia_txt": err.get("evidencia_txt") or "",
                "evidencia_prints": prints,
            }

    concluidos = set()
    concluidos_por_uf = set()
    pendentes_raw = []
    for item in (checkpoint_semanal or set()):
        if not isinstance(item, str) or "|" not in item:
            continue
        tipo_chk, payload_str = item.split("|", 1)
        try:
            dados = json.loads(payload_str)
        except Exception:
            continue
        sis = str(dados.get("sistema") or "").strip().upper()
        uf = str(dados.get("uf") or "").strip().upper()
        proc = str(dados.get("processo") or "").strip()
        dig = re.sub(r"\D", "", proc)
        if tipo_chk == "CONCLUIDO" and dig:
            concluidos.add((sis, uf, dig))
            concluidos_por_uf.add((uf, dig))
        elif tipo_chk == "INDISPONIVEL":
            pendentes_raw.append(dados)

    registros = []
    vistos = set()
    for dados in pendentes_raw:
        sis = str(dados.get("sistema") or "").strip().upper()
        uf = str(dados.get("uf") or "").strip().upper()
        proc = str(dados.get("processo") or "").strip()
        dig = re.sub(r"\D", "", proc)
        cli = str(dados.get("cliente") or "-").strip()
        grau = str(dados.get("grau") or "-").strip()
        status_chk = str(dados.get("status") or "ERRO_CONSULTA").strip()

        if dig and ((sis, uf, dig) in concluidos or (uf, dig) in concluidos_por_uf):
            continue

        # Ignora combinações sistema/UF que foram desativadas (ex.: PROJUDI BA)
        if sistemas_por_uf and uf in sistemas_por_uf:
            if sis not in [s.upper() for s in sistemas_por_uf[uf]]:
                continue
        elif mapa_sistema_uf and uf in mapa_sistema_uf and not (sistemas_por_uf and uf in sistemas_por_uf):
            if sis != str(mapa_sistema_uf[uf]).upper():
                continue

        chave_dup = (sis, uf, dig or cli)
        if chave_dup in vistos:
            continue
        vistos.add(chave_dup)

        det = atual_por_chave.get((sis, uf, dig)) or evidencias.get((sis, uf, dig)) or {}
        motivo = det.get("motivo") or f"Pendente no checkpoint ({status_chk})."
        tipo_erro = det.get("tipo_erro") or ("04_autenticacao_ou_whom" if "WHOM" in status_chk or "INSTAVEL" in status_chk else "05_extracao_ou_pdf")
        data_ev = det.get("data") or "-"
        hora_ev = det.get("horario") or ""
        ev_txt = det.get("evidencia_txt") or ""
        ev_prints = [p for p in (det.get("evidencia_prints") or []) if p and os.path.exists(p)]

        registros.append({
            "sistema": sis,
            "uf": uf,
            "tribunal": f"{sis} {uf}".strip(),
            "grau": det.get("grau") or grau,
            "cliente": det.get("cliente") or cli,
            "processo": proc,
            "tipo_erro": tipo_erro,
            "status_chk": status_chk,
            "motivo": motivo,
            "data": f"{data_ev} {hora_ev}".strip(),
            "url": det.get("url") or "",
            "evidencia_txt": ev_txt,
            "evidencia_prints": ev_prints,
        })

    registros.sort(key=lambda r: (r["tribunal"], r["tipo_erro"], r["cliente"], r["processo"]))

    por_tribunal = Counter(r["tribunal"] for r in registros)
    por_tipo = Counter(r["tipo_erro"] for r in registros)
    agora_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    # 1) Versão TXT consolidada
    caminho_txt = os.path.join(pasta_erros, "RELATORIO_ERROS_CENTRALIZADO.txt")
    linhas_txt = [
        "=" * 88,
        f"RELATÓRIO CENTRALIZADO DE ERROS PENDENTES — Atualizado em {agora_str}",
        f"Total de Pendências Ativas (últimos 7 dias, já removidos concluídos): {len(registros)}",
        "=" * 88,
        "",
        "--- RESUMO POR TRIBUNAL / SISTEMA ---",
    ]
    for trib, q in por_tribunal.most_common():
        linhas_txt.append(f"  {q:03d}x | {trib}")
    linhas_txt.extend(["", "--- RESUMO POR TIPO DE ERRO ---"])
    for tp, q in por_tipo.most_common():
        linhas_txt.append(f"  {q:03d}x | {tp}")
    linhas_txt.extend(["", "--- DETALHAMENTO ---"])
    for idx, r in enumerate(registros, 1):
        linhas_txt.append(
            f"\n[{idx:03d}] {r['tribunal']} ({r['grau']}ºG) | {r['tipo_erro']} | {r['cliente']} | {r['processo']}"
        )
        linhas_txt.append(f"      Motivo : {r['motivo']}")
        if r["data"] and r["data"] != "-":
            linhas_txt.append(f"      Data   : {r['data']}")
        if r["evidencia_txt"]:
            linhas_txt.append(f"      TXT    : {r['evidencia_txt']}")
        for p_img in r["evidencia_prints"]:
            linhas_txt.append(f"      Print  : {p_img}")
    with open(caminho_txt, "w", encoding="utf-8") as f:
        f.write("\n".join(linhas_txt) + "\n")

    # 2) Versão HTML interativa e polida
    caminho_html = os.path.join(pasta_erros, "RELATORIO_ERROS_CENTRALIZADO.html")
    dados_json = json.dumps(registros, ensure_ascii=False)
    resumo_trib_json = json.dumps(por_tribunal.most_common(), ensure_ascii=False)

    html_doc = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Relatório Centralizado de Erros ({len(registros)})</title>
<style>
  :root {{
    --bg: #f6f4ef; --card: #ffffff; --border: #e5e0d5;
    --text: #1e293b; --muted: #64748b; --accent: #c2410c;
    --red: #b91c1c; --red-soft: #fef2f2;
    --amber: #b45309; --amber-soft: #fffbeb;
    --blue: #1d4ed8; --blue-soft: #eff6ff;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; font-family: "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); padding: 24px; }}
  .container {{ max-width: 1460px; margin: 0 auto; }}
  .header {{
    background: var(--card); border: 1px solid var(--border); border-radius: 14px;
    padding: 20px 24px; display: flex; flex-wrap: wrap; justify-content: space-between;
    align-items: center; gap: 16px; margin-bottom: 16px;
  }}
  .header h1 {{ margin: 0 0 4px 0; font-size: 20px; color: #0f172a; }}
  .header .sub {{ font-size: 13px; color: var(--muted); }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; margin-bottom: 16px; }}
  .kpi {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 14px 16px; }}
  .kpi .lbl {{ font-size: 12px; color: var(--muted); margin-bottom: 4px; }}
  .kpi .val {{ font-size: 24px; font-weight: 700; color: #0f172a; }}
  .kpi.red .val {{ color: var(--red); }}
  .chips {{ display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 16px; }}
  .chip {{
    background: var(--card); border: 1px solid var(--border); border-radius: 999px;
    padding: 6px 12px; font-size: 12px; font-weight: 600; cursor: pointer;
  }}
  .chip.active {{ background: var(--accent); color: #fff; border-color: var(--accent); }}
  .filters {{
    background: var(--card); border: 1px solid var(--border); border-radius: 12px;
    padding: 14px 16px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; margin-bottom: 16px;
  }}
  .filters input, .filters select {{
    padding: 8px 12px; border: 1px solid var(--border); border-radius: 8px; font-size: 13px; background: #fff;
  }}
  .filters input {{ flex: 1 1 280px; }}
  .btn {{ background: #334155; color: #fff; border: none; border-radius: 8px; padding: 9px 14px; font-size: 13px; font-weight: 600; cursor: pointer; }}
  .btn:hover {{ background: #1e293b; }}
  .table-wrap {{ background: var(--card); border: 1px solid var(--border); border-radius: 14px; overflow: hidden; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{ background: #f8fafc; text-align: left; padding: 12px 14px; border-bottom: 1px solid var(--border); font-weight: 600; color: #334155; cursor: pointer; white-space: nowrap; }}
  td {{ padding: 11px 14px; border-bottom: 1px solid #f1efe9; vertical-align: top; }}
  tr:hover td {{ background: #fcfbf8; }}
  .badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 600; white-space: nowrap; }}
  .b-trib {{ background: var(--blue-soft); color: var(--blue); border: 1px solid #bfdbfe; }}
  .b-tipo {{ background: var(--red-soft); color: var(--red); border: 1px solid #fecaca; }}
  .ev-link {{ display: inline-block; margin-right: 6px; font-size: 12px; color: var(--accent); text-decoration: none; font-weight: 600; }}
  .ev-link:hover {{ text-decoration: underline; }}
  .empty {{ text-align: center; padding: 36px; color: var(--muted); }}
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <div>
      <h1>Relatório Centralizado de Erros Pendentes</h1>
      <div class="sub">Atualizado em {html.escape(agora_str)} &bull; Consolidado do checkpoint de 7 dias (processos já concluídos removidos automaticamente)</div>
    </div>
    <button class="btn" onclick="exportarCSV()">Exportar CSV (Excel)</button>
  </div>

  <div class="kpis">
    <div class="kpi red"><div class="lbl">Pendências Ativas</div><div id="kTotal" class="val">{len(registros)}</div></div>
    <div class="kpi"><div class="lbl">Tribunais Afetados</div><div class="val">{len(por_tribunal)}</div></div>
    <div class="kpi"><div class="lbl">Tipos de Erro</div><div class="val">{len(por_tipo)}</div></div>
  </div>

  <div id="chips" class="chips"></div>

  <div class="filters">
    <input id="busca" type="text" placeholder="Buscar por processo, cliente ou motivo..." oninput="render()" />
    <select id="fTrib" onchange="render()"><option value="">Todos os Tribunais</option></select>
    <select id="fTipo" onchange="render()"><option value="">Todos os Tipos</option></select>
  </div>

  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th onclick="ordenar('tribunal')">Tribunal</th>
          <th onclick="ordenar('tipo_erro')">Tipo de Erro</th>
          <th onclick="ordenar('processo')">Processo</th>
          <th onclick="ordenar('cliente')">Cliente</th>
          <th>Motivo</th>
          <th onclick="ordenar('data')">Última Ocorrência</th>
          <th>Evidências</th>
        </tr>
      </thead>
      <tbody id="tbody"></tbody>
    </table>
    <div id="vazio" class="empty" style="display:none;">Nenhum erro pendente para os filtros aplicados.</div>
  </div>
</div>
<script>
const DADOS = {dados_json};
const RESUMO_TRIB = {resumo_trib_json};
let sortCol = 'tribunal';
let sortAsc = true;

(function init() {{
  const selT = document.getElementById('fTrib');
  Array.from(new Set(DADOS.map(d => d.tribunal))).sort().forEach(t => {{
    const o = document.createElement('option'); o.value = t; o.textContent = t; selT.appendChild(o);
  }});
  const selTp = document.getElementById('fTipo');
  Array.from(new Set(DADOS.map(d => d.tipo_erro))).sort().forEach(tp => {{
    const o = document.createElement('option'); o.value = tp; o.textContent = tp; selTp.appendChild(o);
  }});
  const chips = document.getElementById('chips');
  const all = document.createElement('span');
  all.className = 'chip active';
  all.textContent = `Todos (${{DADOS.length}})`;
  all.onclick = () => {{ selT.value = ''; atualizarChips(); render(); }};
  chips.appendChild(all);
  RESUMO_TRIB.forEach(([t, q]) => {{
    const sp = document.createElement('span');
    sp.className = 'chip';
    sp.dataset.trib = t;
    sp.textContent = `${{t}} (${{q}})`;
    sp.onclick = () => {{ selT.value = (selT.value === t ? '' : t); atualizarChips(); render(); }};
    chips.appendChild(sp);
  }});
  render();
}})();

function atualizarChips() {{
  const t = document.getElementById('fTrib').value;
  document.querySelectorAll('.chip').forEach(c => {{
    const ct = c.dataset.trib || '';
    c.classList.toggle('active', ct === t);
  }});
}}

function esc(s) {{ return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }}
function toFileUri(p) {{ return 'file:///' + String(p || '').replace(/\\\\/g, '/'); }}
function ordenar(col) {{ if (sortCol === col) sortAsc = !sortAsc; else {{ sortCol = col; sortAsc = true; }} render(); }}

function filtrados() {{
  const q = document.getElementById('busca').value.trim().toLowerCase();
  const tr = document.getElementById('fTrib').value;
  const tp = document.getElementById('fTipo').value;
  return DADOS.filter(d => {{
    if (tr && d.tribunal !== tr) return false;
    if (tp && d.tipo_erro !== tp) return false;
    if (q) {{
      const txt = [d.tribunal, d.tipo_erro, d.processo, d.cliente, d.motivo].join(' ').toLowerCase();
      if (!txt.includes(q)) return false;
    }}
    return true;
  }}).sort((a, b) => {{
    const va = String(a[sortCol] || ''); const vb = String(b[sortCol] || '');
    return sortAsc ? va.localeCompare(vb) : vb.localeCompare(va);
  }});
}}

function render() {{
  atualizarChips();
  const lista = filtrados();
  document.getElementById('kTotal').textContent = lista.length;
  const tb = document.getElementById('tbody');
  const vz = document.getElementById('vazio');
  if (!lista.length) {{ tb.innerHTML = ''; vz.style.display = 'block'; return; }}
  vz.style.display = 'none';
  tb.innerHTML = lista.map(d => {{
    let evs = [];
    if (d.evidencia_txt) evs.push(`<a class="ev-link" target="_blank" href="${{esc(toFileUri(d.evidencia_txt))}}">TXT</a>`);
    (d.evidencia_prints || []).forEach((p, i) => {{
      const lbl = (d.evidencia_prints.length > 1) ? `Print ${{i+1}}` : 'Print';
      evs.push(`<a class="ev-link" target="_blank" href="${{esc(toFileUri(p))}}">${{lbl}}</a>`);
    }});
    return `<tr>
      <td><span class="badge b-trib">${{esc(d.tribunal)}} (${{esc(d.grau)}}ºG)</span></td>
      <td><span class="badge b-tipo">${{esc(d.tipo_erro)}}</span></td>
      <td><strong>${{esc(d.processo)}}</strong></td>
      <td>${{esc(d.cliente)}}</td>
      <td>${{esc(d.motivo)}}</td>
      <td style="white-space:nowrap;color:#64748b">${{esc(d.data || '-')}}</td>
      <td style="white-space:nowrap">${{evs.join('') || '-'}}</td>
    </tr>`;
  }}).join('');
}}

function exportarCSV() {{
  const lista = filtrados();
  const cols = ['Tribunal', 'Grau', 'Tipo de Erro', 'Processo', 'Cliente', 'Motivo', 'Data'];
  const linhas = [cols.join(';')];
  lista.forEach(d => {{
    linhas.push([d.tribunal, d.grau, d.tipo_erro, d.processo, d.cliente, d.motivo, d.data]
      .map(v => '"' + String(v || '').replace(/"/g, '""') + '"').join(';'));
  }});
  const blob = new Blob(['\\uFEFF' + linhas.join('\\r\\n')], {{ type: 'text/csv;charset=utf-8;' }});
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob);
  a.download = 'relatorio_erros_centralizado.csv'; a.click();
}}
</script>
</body>
</html>"""

    with open(caminho_html, "w", encoding="utf-8") as f:
        f.write(html_doc)

    return {
        "total": len(registros),
        "caminho_html": caminho_html,
        "caminho_txt": caminho_txt,
        "por_tribunal": dict(por_tribunal),
    }
