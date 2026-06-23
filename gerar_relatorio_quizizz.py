#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Gerador de Relatório Diagnóstico Quizizz / Wayground
===================================================

Entrada:
- Exportação .xlsx do Quizizz / Wayground.
- Planilha do quiz com aba "Mapa Diagnóstico".
- Opcional: Dicionário de Habilidades com aba "Dicionário".

Saída:
- HTML responsivo.
- PDF A4 opcional, mantendo cores e visual institucional.

Dependências:
    pip install pandas openpyxl reportlab
"""

from __future__ import annotations

import argparse
import html
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd


@dataclass
class ReportMeta:
    componente: str
    turma: str
    bimestre: str
    professor: str = ""
    escola: str = ""
    titulo: str = ""
    data_aplicacao: str = ""


def h(value) -> str:
    return html.escape("" if pd.isna(value) else str(value))


def clean_text(value) -> str:
    if pd.isna(value):
        return ""
    text = str(value).replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n", text)
    return text.strip()


def norm(value) -> str:
    return clean_text(value).lower().replace("º", "o").replace("ª", "a")


def pct_to_float(value) -> float:
    if pd.isna(value):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("%", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return 0.0


def normalize_question_code(value) -> Optional[int]:
    if pd.isna(value):
        return None
    match = re.search(r"(\d+)", str(value))
    return int(match.group(1)) if match else None


def status_from_pct(pct: float) -> str:
    if pct >= 70:
        return "Consolidada"
    if pct >= 50:
        return "Em desenvolvimento"
    return "Prioridade de recomposição"


def status_class(status: str) -> str:
    return {
        "Consolidada": "success",
        "Em desenvolvimento": "warning",
        "Prioridade de recomposição": "danger",
    }.get(status, "neutral")


def css_bar(width: float) -> str:
    width = max(0.0, min(100.0, float(width)))
    return f"width:{width:.1f}%"


def read_sheet(path: Path, sheet_name: str) -> pd.DataFrame:
    try:
        return pd.read_excel(path, sheet_name=sheet_name)
    except Exception as exc:
        raise SystemExit(f"Erro: não consegui ler a aba '{sheet_name}' de {path}. Detalhes: {exc}")


def load_quizizz_export(path: Path):
    overview = read_sheet(path, "Overview")
    participants = read_sheet(path, "Participant Data")
    quiz_details = read_sheet(path, "Quiz Details")

    required = {"#", "Question", "Question Accuracy", "Correct", "Incorrect"}
    missing = required - set(overview.columns)
    if missing:
        raise SystemExit(f"Erro: a aba Overview não tem colunas esperadas. Faltando: {sorted(missing)}")

    overview = overview.dropna(subset=["#"]).copy()
    overview["Q#"] = overview["#"].astype(int)
    overview["Acurácia (%)"] = overview["Question Accuracy"].apply(pct_to_float)

    if "Accuracy" in participants.columns:
        participants["Acurácia (%)"] = participants["Accuracy"].apply(pct_to_float)
    else:
        participants["Acurácia (%)"] = 0.0

    return overview, participants, quiz_details


def read_quiz_detail(quiz_details: pd.DataFrame, name: str, default=""):
    try:
        rows = quiz_details.loc[quiz_details["Name"] == name, "Value"]
        return rows.iloc[0] if len(rows) else default
    except Exception:
        return default


def load_map(path: Path) -> pd.DataFrame:
    try:
        xl = pd.ExcelFile(path)
    except Exception as exc:
        raise SystemExit(f"Erro: não consegui abrir o mapa diagnóstico {path}. Detalhes: {exc}")

    sheet = "Mapa Diagnóstico" if "Mapa Diagnóstico" in xl.sheet_names else xl.sheet_names[0]
    df = pd.read_excel(path, sheet_name=sheet).copy()
    required = ["Questão", "Habilidade", "Nível", "Conteúdo/Foco"]
    missing = [col for col in required if col not in df.columns]
    if missing:
        raise SystemExit(f"Erro: o mapa diagnóstico precisa das colunas {required}. Faltando: {missing}. Aba lida: {sheet}")

    df["Q#"] = df["Questão"].apply(normalize_question_code)
    df = df.dropna(subset=["Q#"]).copy()
    df["Q#"] = df["Q#"].astype(int)
    return df[["Q#", "Habilidade", "Nível", "Conteúdo/Foco"]]


def parse_standards(value):
    if pd.isna(value):
        return None
    text = str(value).strip()
    if not text:
        return None
    parts = re.split(r"\s*[|;]\s*", text)
    if not parts or not parts[0].strip():
        return None
    return {
        "Habilidade": parts[0].strip(),
        "Nível": parts[1].strip() if len(parts) > 1 else "Não informado",
        "Conteúdo/Foco": parts[2].strip() if len(parts) > 2 else "Não informado",
    }


def build_map_from_standards(overview: pd.DataFrame) -> Optional[pd.DataFrame]:
    if "Standards" not in overview.columns:
        return None
    rows = []
    for _, row in overview.iterrows():
        parsed = parse_standards(row.get("Standards"))
        if parsed:
            rows.append({"Q#": int(row["Q#"]), **parsed})
    return pd.DataFrame(rows) if rows else None


def merge_data(overview: pd.DataFrame, map_df: Optional[pd.DataFrame]) -> pd.DataFrame:
    if map_df is None or map_df.empty:
        data = overview.copy()
        data["Habilidade"] = "Sem habilidade informada"
        data["Nível"] = "Não informado"
        data["Conteúdo/Foco"] = "Sem mapa diagnóstico"
        data["Tem mapa"] = False
        return data

    data = overview.merge(map_df, on="Q#", how="left")
    data["Habilidade"] = data["Habilidade"].fillna("Sem habilidade informada")
    data["Nível"] = data["Nível"].fillna("Não informado")
    data["Conteúdo/Foco"] = data["Conteúdo/Foco"].fillna("Sem foco informado")
    data["Tem mapa"] = True
    return data


DICT_COLS = [
    "Título pedagógico", "Objeto de conhecimento", "Descrição da habilidade",
    "Expectativa de aprendizagem", "O que se espera do estudante", "Evidências de aprendizagem",
    "Dificuldades comuns", "Encaminhamento sugerido", "Sugestão de atividade",
    "Sugestão de material didático", "Arquivo", "Página(s)",
]


def ensure_dictionary_columns(data: pd.DataFrame) -> pd.DataFrame:
    data = data.copy()
    for col in DICT_COLS:
        if col not in data.columns:
            data[col] = ""
    data["Tem dicionário"] = data["Título pedagógico"].astype(str).str.strip().ne("")
    return data


def load_dictionary(path: Path) -> pd.DataFrame:
    try:
        xl = pd.ExcelFile(path)
    except Exception as exc:
        raise SystemExit(f"Erro: não consegui abrir o dicionário {path}. Detalhes: {exc}")

    sheet = "Dicionário" if "Dicionário" in xl.sheet_names else xl.sheet_names[0]
    df = pd.read_excel(path, sheet_name=sheet).copy()
    if "Código" not in df.columns:
        raise SystemExit(f"Erro: o dicionário precisa ter uma coluna 'Código'. Aba lida: {sheet}")

    for col in DICT_COLS:
        if col not in df.columns:
            df[col] = ""
    for col in ["Código", "Componente", "Ano", "Bimestre"] + DICT_COLS:
        if col in df.columns:
            df[col] = df[col].apply(clean_text)
    return df


def choose_dictionary_row(candidates: pd.DataFrame, meta: ReportMeta):
    if candidates.empty:
        return None
    scored = []
    meta_comp = norm(meta.componente)
    meta_ano = norm(meta.turma)
    meta_bim = norm(meta.bimestre)
    for idx, row in candidates.iterrows():
        score = 0
        if "Componente" in candidates.columns and norm(row.get("Componente", "")) in meta_comp:
            score += 2
        if "Ano" in candidates.columns and norm(row.get("Ano", "")) and norm(row.get("Ano", "")) in meta_ano:
            score += 3
        if "Bimestre" in candidates.columns and norm(row.get("Bimestre", "")) and norm(row.get("Bimestre", "")) in meta_bim:
            score += 3
        scored.append((score, idx))
    scored.sort(reverse=True)
    return candidates.loc[scored[0][1]]


def enrich_with_dictionary(data: pd.DataFrame, dictionary: Optional[pd.DataFrame], meta: ReportMeta) -> pd.DataFrame:
    data = ensure_dictionary_columns(data)
    if dictionary is None or dictionary.empty:
        return data

    rows = []
    for _, row in data.iterrows():
        new_row = row.copy()
        code = clean_text(row.get("Habilidade", ""))
        candidates = dictionary[dictionary["Código"].astype(str).str.strip() == code]
        chosen = choose_dictionary_row(candidates, meta)
        if chosen is not None:
            for col in DICT_COLS:
                new_row[col] = chosen.get(col, "")
        rows.append(new_row)
    enriched = pd.DataFrame(rows)
    enriched["Tem dicionário"] = enriched["Título pedagógico"].astype(str).str.strip().ne("")
    return enriched


def summarize_skills(data: pd.DataFrame) -> pd.DataFrame:
    df = (
        data.groupby("Habilidade", dropna=False)
        .agg(questoes=("Q#", "count"), acuracia=("Acurácia (%)", "mean"), acertos=("Correct", "sum"), erros=("Incorrect", "sum"))
        .reset_index()
        .sort_values("acuracia")
    )
    df["status"] = df["acuracia"].apply(status_from_pct)
    return df


def summarize_levels(data: pd.DataFrame) -> pd.DataFrame:
    order = {"Fácil": 0, "Facil": 0, "Médio": 1, "Medio": 1, "Difícil": 2, "Dificil": 2}
    df = (
        data.groupby("Nível", dropna=False)
        .agg(questoes=("Q#", "count"), acuracia=("Acurácia (%)", "mean"), acertos=("Correct", "sum"), erros=("Incorrect", "sum"))
        .reset_index()
    )
    df["status"] = df["acuracia"].apply(status_from_pct)
    df["ordem"] = df["Nível"].map(order).fillna(99)
    return df.sort_values(["ordem", "Nível"]).drop(columns=["ordem"])


def summarize_students(participants: pd.DataFrame) -> pd.DataFrame:
    name_col = "Player Name" if "Player Name" in participants.columns else "First Name"
    df = participants.copy()
    df["Aluno"] = df[name_col].fillna("Sem nome")
    df["status"] = df["Acurácia (%)"].apply(status_from_pct)
    return df.sort_values("Acurácia (%)", ascending=False)


def fallback_recommendation(skill: str, focus: str) -> str:
    text = f"{skill} {focus}".lower()
    if "lp07" in text or "sujeito" in text or "predicado" in text or "complement" in text:
        return "Retomar sujeito, predicado e complementos verbais com frases retiradas de textos lidos pela turma, usando marcação por cores e reescrita guiada."
    if "lp11" in text or "conjun" in text or "oposição" in text or "soma" in text:
        return "Reforçar períodos compostos e conectivos de soma/oposição com atividades de recorte, combinação e reescrita de frases."
    if "efeitos de sentido" in text or "ironia" in text or "humor" in text:
        return "Explorar humor, ironia e crítica com tirinhas, memes e comparação entre linguagem verbal e visual."
    if "acent" in text or "grafia" in text:
        return "Realizar revisão ortográfica contextualizada usando trechos das próprias produções dos estudantes."
    if "fração" in text or "frac" in text:
        return "Retomar frações com representações visuais, situações concretas, reta numérica e comparação por equivalência."
    if "porcent" in text:
        return "Trabalhar porcentagens por estratégias mentais, como 10%, 25%, 50% e 75%, evitando iniciar pela regra de três."
    if "probabilidade" in text:
        return "Realizar experimentos com dados, moedas e sorteios, comparando probabilidade teórica e frequência observada."
    if "gráfico" in text or "grafico" in text or "tabela" in text:
        return "Criar pesquisas simples com a turma e interpretar tabelas e gráficos gerados a partir dos próprios dados."
    if "área" in text or "area" in text or "malha" in text:
        return "Usar malha quadriculada para contagem, decomposição e comparação de áreas."
    return "Planejar retomada específica da habilidade com exemplos resolvidos, prática guiada e nova verificação após a intervenção."


def get_skill_rows(data: pd.DataFrame, habilidade: str) -> pd.DataFrame:
    return data.loc[data["Habilidade"] == habilidade].copy()


def first_non_empty(df: pd.DataFrame, col: str, default: str = "") -> str:
    if col not in df.columns:
        return default
    for value in df[col].tolist():
        text = clean_text(value)
        if text:
            return text
    return default


def expected_result_text(status: str, habilidade: str) -> str:
    if status == "Consolidada":
        return "O desempenho indica que a maioria da turma demonstrou domínio da habilidade. Recomenda-se manter a habilidade em atividades de aprofundamento e aplicação em novos contextos."
    if status == "Em desenvolvimento":
        return "O desempenho indica domínio parcial. A turma compreende parte dos procedimentos, mas ainda precisa de retomada guiada para consolidar a habilidade em situações com maior exigência de interpretação."
    return "O desempenho indica necessidade de recomposição. A habilidade deve ser retomada com intervenção específica, exemplos modelados, prática orientada e nova verificação de aprendizagem."


def render_html(data: pd.DataFrame, participants: pd.DataFrame, quiz_details: pd.DataFrame, meta: ReportMeta) -> str:
    skills = summarize_skills(data)
    levels = summarize_levels(data)
    students = summarize_students(participants)
    hardest = data.sort_values(["Acurácia (%)", "Q#"]).head(6)

    total_participants = int(read_quiz_detail(quiz_details, "Participants", len(students)))
    total_questions = int(data["Q#"].nunique())
    class_accuracy = pct_to_float(read_quiz_detail(quiz_details, "Class Accuracy", data["Acurácia (%)"].mean()))
    started = meta.data_aplicacao or str(read_quiz_detail(quiz_details, "Game Started On", "Não informado"))
    title = meta.titulo or f"{meta.componente} - {meta.turma}"

    critical_skill = skills.iloc[0] if not skills.empty else None
    best_skill = skills.sort_values("acuracia", ascending=False).iloc[0] if not skills.empty else None
    consolidated_count = int((students["Acurácia (%)"] >= 70).sum())
    developing_count = int(((students["Acurácia (%)"] >= 50) & (students["Acurácia (%)"] < 70)).sum())
    recomposition_count = int((students["Acurácia (%)"] < 50).sum())

    synthesis = f"A turma apresentou acurácia geral de {class_accuracy:.1f}%. "
    if critical_skill is not None:
        synthesis += f"O principal ponto de atenção foi {critical_skill['Habilidade']}, com {critical_skill['acuracia']:.1f}% de acerto. "
    if best_skill is not None:
        synthesis += f"O melhor desempenho apareceu em {best_skill['Habilidade']}, com {best_skill['acuracia']:.1f}% de acerto. "
    if bool(data["Tem dicionário"].any()):
        synthesis += "A análise foi enriquecida com o Dicionário de Habilidades, apresentando o que se espera do estudante, dificuldades comuns e encaminhamentos pedagógicos."
    elif bool(data["Tem mapa"].iloc[0]):
        synthesis += "A leitura por habilidade permite orientar a recomposição com base nos objetos de conhecimento avaliados."
    else:
        synthesis += "A análise por habilidade ficou limitada porque não foi informado mapa diagnóstico."

    skill_cards = []
    pedagogy_cards = []
    recommendations = []

    for _, row in skills.iterrows():
        skill_rows = get_skill_rows(data, row["Habilidade"])
        focus = first_non_empty(skill_rows, "Conteúdo/Foco")
        title_ped = first_non_empty(skill_rows, "Título pedagógico", focus)
        expected = first_non_empty(skill_rows, "O que se espera do estudante") or first_non_empty(skill_rows, "Expectativa de aprendizagem")
        evidences = first_non_empty(skill_rows, "Evidências de aprendizagem")
        difficulties = first_non_empty(skill_rows, "Dificuldades comuns")
        encaminhamento = first_non_empty(skill_rows, "Encaminhamento sugerido") or fallback_recommendation(row["Habilidade"], focus)
        activity = first_non_empty(skill_rows, "Sugestão de atividade")
        material = first_non_empty(skill_rows, "Sugestão de material didático")
        fonte = first_non_empty(skill_rows, "Arquivo")
        paginas = first_non_empty(skill_rows, "Página(s)")
        status = row["status"]
        klass = status_class(status)

        skill_cards.append(f"""
        <article class="skill-card {klass}">
          <div class="skill-top">
            <div><strong>{h(row['Habilidade'])}</strong><p>{h(title_ped or focus)}</p></div>
            <span class="badge {klass}">{row['acuracia']:.1f}%</span>
          </div>
          <div class="bar"><span style="{css_bar(row['acuracia'])}"></span></div>
          <small>{h(status)} - {int(row['questoes'])} questões - {int(row['erros'])} erros</small>
        </article>
        """)

        question_chips = []
        for _, q in skill_rows.sort_values("Q#").iterrows():
            st_q = status_from_pct(q["Acurácia (%)"])
            question_chips.append(f"<span class='question-chip {status_class(st_q)}'>Q{int(q['Q#']):02d} • {h(q['Nível'])} • {q['Acurácia (%)']:.0f}%</span>")

        pedagogy_cards.append(f"""
        <article class="pedagogy-card {klass}">
          <div class="skill-top">
            <div><strong>{h(row['Habilidade'])}</strong><p class="ped-title">{h(title_ped or focus)}</p></div>
            <span class="badge {klass}">{row['acuracia']:.1f}%</span>
          </div>
          <div class="ped-grid">
            <div><h3>O que se espera</h3><p>{h(expected or 'Expectativa não cadastrada no dicionário.')}</p></div>
            <div><h3>O que o resultado indica</h3><p>{h(expected_result_text(status, row['Habilidade']))}</p></div>
            <div><h3>Dificuldades comuns</h3><p>{h(difficulties or 'Dificuldades específicas não cadastradas.')}</p></div>
            <div><h3>Encaminhamento</h3><p>{h(encaminhamento)}</p></div>
          </div>
          <div class="question-list">{''.join(question_chips)}</div>
          {f'<p class="activity"><strong>Sugestão de atividade:</strong> {h(activity)}</p>' if activity else ''}
          {f'<p class="material"><strong>Material:</strong> {h(material)}</p>' if material else ''}
          {f'<small>Fonte: {h(fonte)} {"• p. " + h(paginas) if paginas else ""}</small>' if fonte else ''}
        </article>
        """)

        if len(recommendations) < 4:
            recommendations.append(f"""
            <article class="recommendation">
              <strong>{h(row['Habilidade'])} — {h(title_ped or focus)}</strong>
              <p>{h(encaminhamento)}</p>
            </article>
            """)

    level_cards = []
    for _, row in levels.iterrows():
        klass = status_class(row["status"])
        level_cards.append(f"""
        <article class="mini-card {klass}">
          <span>{h(row['Nível'])}</span>
          <strong>{row['acuracia']:.1f}%</strong>
          <small>{h(row['status'])}</small>
        </article>
        """)

    student_cards = []
    for _, row in students.iterrows():
        status = row["status"]
        klass = status_class(status)
        correct = row["Correct"] if "Correct" in row else "-"
        incorrect = row["Incorrect"] if "Incorrect" in row else "-"
        student_cards.append(f"""
        <article class="student-row">
          <div><strong>{h(row['Aluno'])}</strong><small>{h(status)} - Acertos: {h(correct)} - Erros: {h(incorrect)}</small></div>
          <span class="badge {klass}">{row['Acurácia (%)']:.0f}%</span>
        </article>
        """)

    hardest_cards = []
    for _, row in hardest.iterrows():
        st = status_from_pct(row["Acurácia (%)"])
        klass = status_class(st)
        hardest_cards.append(f"""
        <article class="critical-card {klass}">
          <div class="skill-top"><strong>Q{int(row['Q#']):02d}</strong><span class="badge {klass}">{row['Acurácia (%)']:.0f}%</span></div>
          <p>{h(row['Habilidade'])} - {h(row['Nível'])}</p>
          <small>{h(row['Conteúdo/Foco'])}</small>
        </article>
        """)

    generated = datetime.now().strftime("%d/%m/%Y às %H:%M")
    critical_skill_text = h(critical_skill["Habilidade"] if critical_skill is not None else "Não informado")

    return f"""<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Relatório Diagnóstico - {h(title)}</title>
  <style>
    :root {{
      --bg:#f4f7fb; --card:#ffffff; --text:#172033; --muted:#64748b; --primary:#1d4ed8; --primary-dark:#153e75;
      --success:#15803d; --success-soft:#dcfce7; --warning:#b45309; --warning-soft:#fef3c7; --danger:#b91c1c; --danger-soft:#fee2e2;
      --neutral:#475569; --neutral-soft:#f1f5f9; --border:#e2e8f0; --shadow:0 10px 30px rgba(15,23,42,.08); --radius:22px;
    }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; font-family:Inter,system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif; background:radial-gradient(circle at top left, rgba(29,78,216,.14), transparent 30%), var(--bg); color:var(--text); line-height:1.5; }}
    .wrap {{ width:min(1180px, calc(100% - 28px)); margin:0 auto; padding:28px 0 48px; }}
    .hero {{ background:linear-gradient(135deg,var(--primary-dark),var(--primary)); color:white; padding:28px; border-radius:var(--radius); box-shadow:var(--shadow); display:grid; gap:18px; grid-template-columns:1.5fr .9fr; align-items:end; }}
    .eyebrow {{ margin:0 0 6px; text-transform:uppercase; letter-spacing:.12em; font-size:.78rem; opacity:.82; font-weight:700; }}
    h1 {{ margin:0; font-size:clamp(1.7rem,4vw,3.2rem); line-height:1.04; }} h2 {{ margin:0 0 16px; font-size:clamp(1.2rem,2vw,1.55rem); }} h3 {{ margin:0 0 6px; font-size:.92rem; color:#0f172a; }}
    .hero-meta {{ display:flex; flex-wrap:wrap; gap:10px; justify-content:flex-end; }} .hero-meta span {{ background:rgba(255,255,255,.14); border:1px solid rgba(255,255,255,.22); padding:8px 12px; border-radius:999px; font-size:.9rem; }}
    .grid {{ display:grid; gap:16px; margin-top:18px; }} .kpis {{ grid-template-columns:repeat(4,minmax(0,1fr)); }} .two {{ grid-template-columns:1.35fr .85fr; align-items:start; }}
    .panel,.kpi,.mini-card,.skill-card,.student-row,.critical-card,.recommendation,.pedagogy-card {{ background:var(--card); border:1px solid var(--border); border-radius:var(--radius); box-shadow:var(--shadow); }}
    .kpi {{ padding:20px; min-height:128px; display:flex; flex-direction:column; justify-content:space-between; }} .kpi span {{ color:var(--muted); font-weight:700; font-size:.88rem; }} .kpi strong {{ font-size:clamp(1.55rem,4vw,2.35rem); line-height:1; }}
    .kpi.success {{ background:linear-gradient(135deg,var(--success-soft),white); }} .kpi.warning {{ background:linear-gradient(135deg,var(--warning-soft),white); }} .kpi.danger {{ background:linear-gradient(135deg,var(--danger-soft),white); }}
    .panel {{ padding:20px; }} .lead {{ font-size:1.02rem; color:#334155; margin:0; }} .range-grid,.level-grid {{ display:grid; grid-template-columns:repeat(3,1fr); gap:12px; }}
    .range,.mini-card {{ padding:16px; border-radius:18px; text-align:center; border:1px solid var(--border); box-shadow:none; }} .range strong,.mini-card strong {{ font-size:2rem; display:block; }} .mini-card strong {{ font-size:1.7rem; }}
    .range.success,.mini-card.success {{ background:var(--success-soft); color:var(--success); }} .range.warning,.mini-card.warning {{ background:var(--warning-soft); color:var(--warning); }} .range.danger,.mini-card.danger {{ background:var(--danger-soft); color:var(--danger); }}
    .skill-card,.critical-card,.recommendation,.student-row,.pedagogy-card {{ padding:14px; box-shadow:none; margin-bottom:10px; border-radius:18px; }} .skill-top {{ display:flex; align-items:center; justify-content:space-between; gap:14px; }}
    .skill-card p,.critical-card p,.recommendation p,.pedagogy-card p {{ margin:6px 0 0; color:#334155; }} .ped-title {{ font-weight:700; color:#334155; }}
    .badge {{ display:inline-flex; align-items:center; justify-content:center; padding:6px 10px; border-radius:999px; font-weight:800; white-space:nowrap; font-size:.86rem; }}
    .badge.success,.question-chip.success {{ background:var(--success-soft); color:var(--success); }} .badge.warning,.question-chip.warning {{ background:var(--warning-soft); color:var(--warning); }} .badge.danger,.question-chip.danger {{ background:var(--danger-soft); color:var(--danger); }} .badge.neutral,.question-chip.neutral {{ background:var(--neutral-soft); color:var(--neutral); }}
    .bar {{ height:12px; background:#e5e7eb; border-radius:999px; overflow:hidden; margin:14px 0 8px; }} .bar span {{ display:block; height:100%; background:linear-gradient(90deg,var(--primary),#60a5fa); border-radius:999px; }}
    .skill-card.success .bar span {{ background:linear-gradient(90deg,var(--success),#4ade80); }} .skill-card.warning .bar span {{ background:linear-gradient(90deg,var(--warning),#fbbf24); }} .skill-card.danger .bar span {{ background:linear-gradient(90deg,var(--danger),#f87171); }}
    .student-row {{ display:flex; justify-content:space-between; gap:12px; align-items:center; }} small {{ color:var(--muted); }}
    .ped-grid {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:12px; margin-top:14px; }} .ped-grid>div {{ background:#f8fafc; border:1px solid var(--border); border-radius:14px; padding:12px; }}
    .question-list {{ display:flex; flex-wrap:wrap; gap:8px; margin-top:12px; }} .question-chip {{ display:inline-flex; padding:6px 9px; border-radius:999px; font-size:.82rem; font-weight:700; }} .activity,.material {{ background:#f8fafc; border-left:4px solid var(--primary); padding:10px; border-radius:10px; }}
    footer {{ margin-top:26px; text-align:center; color:var(--muted); font-size:.9rem; }}
    @media (max-width:860px) {{ .hero,.kpis,.two,.ped-grid {{ grid-template-columns:1fr; }} .hero-meta {{ justify-content:flex-start; }} .level-grid,.range-grid {{ grid-template-columns:1fr; }} .kpi {{ min-height:105px; }} .skill-top {{ align-items:flex-start; }} }}
    @media print {{ body {{ background:white; -webkit-print-color-adjust:exact; print-color-adjust:exact; }} .wrap {{ width:100%; padding:0; }} .panel,.kpi,.mini-card,.student-row,.critical-card,.hero,.skill-card,.recommendation,.pedagogy-card {{ box-shadow:none; break-inside:avoid; }} @page {{ size:A4; margin:12mm; }} }}
  </style>
</head>
<body>
  <main class="wrap">
    <section class="hero"><div><p class="eyebrow">Relatório Diagnóstico</p><h1>{h(title)}</h1><p>{h(meta.bimestre)} - Aplicação: {h(started)}</p></div><div class="hero-meta"><span>Escola: {h(meta.escola or 'Não informada')}</span><span>Professor(a): {h(meta.professor or 'Não informado')}</span><span>Gerado em: {h(generated)}</span></div></section>
    <section class="grid kpis"><article class="kpi {status_class(status_from_pct(class_accuracy))}"><span>Acurácia geral</span><strong>{class_accuracy:.0f}%</strong></article><article class="kpi"><span>Participantes</span><strong>{total_participants}</strong></article><article class="kpi"><span>Total de questões</span><strong>{total_questions}</strong></article><article class="kpi danger"><span>Habilidade crítica</span><strong style="font-size:1.16rem">{critical_skill_text}</strong></article></section>
    <section class="grid two"><article class="panel"><h2>Síntese pedagógica</h2><p class="lead">{h(synthesis)}</p></article><article class="panel"><h2>Alunos por faixa</h2><div class="range-grid"><div class="range success"><strong>{consolidated_count}</strong><span>Consolidado</span></div><div class="range warning"><strong>{developing_count}</strong><span>Em desenvolvimento</span></div><div class="range danger"><strong>{recomposition_count}</strong><span>Recomposição</span></div></div></article></section>
    <section class="grid two"><article class="panel"><h2>Desempenho por habilidade</h2>{''.join(skill_cards)}</article><aside class="grid"><article class="panel"><h2>Desempenho por nível</h2><div class="level-grid">{''.join(level_cards)}</div></article><article class="panel"><h2>Questões mais críticas</h2>{''.join(hardest_cards)}</article></aside></section>
    <section class="grid"><article class="panel"><h2>Leitura pedagógica por habilidade</h2>{''.join(pedagogy_cards)}</article></section>
    <section class="grid two"><article class="panel"><h2>Desempenho por aluno</h2>{''.join(student_cards)}</article><article class="panel"><h2>Encaminhamentos prioritários</h2>{''.join(recommendations)}</article></section>
    <footer>Relatório gerado automaticamente a partir da exportação do Quizizz/Wayground, Mapa Diagnóstico e Dicionário de Habilidades.</footer>
  </main>
</body>
</html>"""


def generate_pdf_report(data: pd.DataFrame, participants: pd.DataFrame, quiz_details: pd.DataFrame, meta: ReportMeta, pdf_path: Path):
    try:
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_CENTER, TA_LEFT
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
    except Exception as exc:
        raise SystemExit("Erro: para gerar PDF, instale o ReportLab:\n    pip install reportlab\n\n" f"Detalhes: {exc}")

    skills = summarize_skills(data)
    levels = summarize_levels(data)
    students = summarize_students(participants)
    hardest = data.sort_values(["Acurácia (%)", "Q#"]).head(8)
    total_participants = int(read_quiz_detail(quiz_details, "Participants", len(students)))
    total_questions = int(data["Q#"].nunique())
    class_accuracy = pct_to_float(read_quiz_detail(quiz_details, "Class Accuracy", data["Acurácia (%)"].mean()))
    started = meta.data_aplicacao or str(read_quiz_detail(quiz_details, "Game Started On", "Não informado"))
    critical_skill = skills.iloc[0] if not skills.empty else None
    best_skill = skills.sort_values("acuracia", ascending=False).iloc[0] if not skills.empty else None
    title = meta.titulo or f"{meta.componente} - {meta.turma}"

    consolidated_count = int((students["Acurácia (%)"] >= 70).sum())
    developing_count = int(((students["Acurácia (%)"] >= 50) & (students["Acurácia (%)"] < 70)).sum())
    recomposition_count = int((students["Acurácia (%)"] < 50).sum())

    synthesis = f"A turma apresentou acurácia geral de {class_accuracy:.1f}%. "
    if critical_skill is not None:
        synthesis += f"O principal ponto de atenção foi {critical_skill['Habilidade']}, com {critical_skill['acuracia']:.1f}% de acerto. "
    if best_skill is not None:
        synthesis += f"O melhor desempenho apareceu em {best_skill['Habilidade']}, com {best_skill['acuracia']:.1f}% de acerto. "
    synthesis += "A análise foi enriquecida com o Dicionário de Habilidades, quando informado."

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(pdf_path), pagesize=A4, leftMargin=13*mm, rightMargin=13*mm, topMargin=12*mm, bottomMargin=12*mm)
    styles = getSampleStyleSheet()
    primary = colors.HexColor("#1d4ed8"); primary_dark = colors.HexColor("#153e75"); text = colors.HexColor("#172033"); muted = colors.HexColor("#64748b"); border = colors.HexColor("#d9e2ec")
    success_soft = colors.HexColor("#dcfce7"); warning_soft = colors.HexColor("#fef3c7"); danger_soft = colors.HexColor("#fee2e2"); light = colors.HexColor("#eef5ff")
    st_title = ParagraphStyle('TitleCustom', parent=styles['Title'], fontName='Helvetica-Bold', fontSize=21, leading=25, textColor=colors.white, alignment=TA_LEFT)
    st_sub = ParagraphStyle('SubWhite', parent=styles['Normal'], fontSize=9.5, leading=12, textColor=colors.white)
    st_h2 = ParagraphStyle('H2', parent=styles['Heading2'], fontName='Helvetica-Bold', fontSize=14, leading=17, textColor=text, spaceBefore=8, spaceAfter=8)
    st_h3 = ParagraphStyle('H3', parent=styles['Heading3'], fontName='Helvetica-Bold', fontSize=10.5, leading=13, textColor=text, spaceBefore=5, spaceAfter=3)
    st_body = ParagraphStyle('Body', parent=styles['BodyText'], fontSize=9, leading=12, textColor=text)
    st_small = ParagraphStyle('Small', parent=styles['BodyText'], fontSize=7.5, leading=9, textColor=muted)
    st_card_label = ParagraphStyle('CardLabel', parent=styles['BodyText'], fontName='Helvetica-Bold', fontSize=8, leading=10, textColor=muted, alignment=TA_CENTER)
    st_card_value = ParagraphStyle('CardValue', parent=styles['BodyText'], fontName='Helvetica-Bold', fontSize=18, leading=21, textColor=text, alignment=TA_CENTER)
    st_th = ParagraphStyle('TH', parent=styles['BodyText'], fontName='Helvetica-Bold', fontSize=8.5, leading=10, textColor=colors.white, alignment=TA_CENTER)
    st_td = ParagraphStyle('TD', parent=styles['BodyText'], fontSize=8, leading=9.5, textColor=text)
    st_td_center = ParagraphStyle('TDC', parent=st_td, alignment=TA_CENTER)

    def P(txt, style=st_body):
        return Paragraph(h(clean_text(txt)), style)

    story = []
    generated = datetime.now().strftime("%d/%m/%Y às %H:%M")

    hero = Table([[Paragraph("Relatório Diagnóstico", st_sub), Paragraph(f"Gerado em: {generated}", st_sub)], [Paragraph(title, st_title), Paragraph(f"{meta.bimestre}<br/>Aplicação: {started}<br/>Professor(a): {meta.professor or 'Não informado'}<br/>Escola: {meta.escola or 'Não informada'}", st_sub)]], colWidths=[120*mm, 55*mm])
    hero.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),primary_dark),('BOX',(0,0),(-1,-1),0.5,primary_dark),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('LEFTPADDING',(0,0),(-1,-1),10),('RIGHTPADDING',(0,0),(-1,-1),10),('TOPPADDING',(0,0),(-1,-1),9),('BOTTOMPADDING',(0,0),(-1,-1),9)]))
    story.append(hero); story.append(Spacer(1, 8))

    crit = critical_skill['Habilidade'] if critical_skill is not None else 'Não informado'
    kpi_data = [[[P('Acurácia geral', st_card_label), P(f'{class_accuracy:.0f}%', st_card_value)], [P('Participantes', st_card_label), P(str(total_participants), st_card_value)], [P('Questões', st_card_label), P(str(total_questions), st_card_value)], [P('Habilidade crítica', st_card_label), P(str(crit), ParagraphStyle('Crit', parent=st_card_value, fontSize=9.5, leading=12))]]]
    kpi = Table(kpi_data, colWidths=[43.75*mm]*4)
    kpi.setStyle(TableStyle([('BACKGROUND',(0,0),(0,0),success_soft if class_accuracy>=70 else warning_soft if class_accuracy>=50 else danger_soft),('BACKGROUND',(3,0),(3,0),danger_soft),('BOX',(0,0),(-1,-1),0.4,border),('INNERGRID',(0,0),(-1,-1),0.4,border),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('TOPPADDING',(0,0),(-1,-1),9),('BOTTOMPADDING',(0,0),(-1,-1),9)]))
    story.append(kpi); story.append(Spacer(1, 10))

    story.append(P('Síntese pedagógica', st_h2))
    story.append(Table([[P(synthesis, st_body)]], colWidths=[175*mm], style=[('BOX',(0,0),(-1,-1),0.4,border),('LEFTPADDING',(0,0),(-1,-1),8),('RIGHTPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8)]))
    story.append(Spacer(1, 8))
    ranges = Table([[[P('Consolidado', st_card_label), P(str(consolidated_count), st_card_value)], [P('Em desenvolvimento', st_card_label), P(str(developing_count), st_card_value)], [P('Recomposição', st_card_label), P(str(recomposition_count), st_card_value)]]], colWidths=[58.3*mm]*3)
    ranges.setStyle(TableStyle([('BACKGROUND',(0,0),(0,0),success_soft),('BACKGROUND',(1,0),(1,0),warning_soft),('BACKGROUND',(2,0),(2,0),danger_soft),('BOX',(0,0),(-1,-1),0.4,border),('INNERGRID',(0,0),(-1,-1),0.4,border),('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8)]))
    story.append(ranges); story.append(Spacer(1, 8))

    story.append(P('Desempenho por habilidade', st_h2))
    skill_table_data = [[P('Habilidade', st_th), P('Título/Foco', st_th), P('Acurácia', st_th), P('Status', st_th), P('Erros', st_th)]]
    for _, row in skills.iterrows():
        skill_rows = get_skill_rows(data, row['Habilidade'])
        focus = first_non_empty(skill_rows, 'Título pedagógico', first_non_empty(skill_rows, 'Conteúdo/Foco'))
        skill_table_data.append([P(row['Habilidade'], st_td), P(focus, st_td), P(f"{row['acuracia']:.1f}%", st_td_center), P(row['status'], st_td_center), P(int(row['erros']), st_td_center)])
    tbl = Table(skill_table_data, colWidths=[34*mm, 69*mm, 20*mm, 34*mm, 18*mm], repeatRows=1)
    tbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),primary),('BOX',(0,0),(-1,-1),0.4,border),('INNERGRID',(0,0),(-1,-1),0.3,border),('VALIGN',(0,0),(-1,-1),'TOP'),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]))
    story.append(tbl); story.append(Spacer(1, 8))

    story.append(P('Desempenho por nível', st_h2))
    level_data = [[P('Nível', st_th), P('Acurácia', st_th), P('Status', st_th), P('Questões', st_th)]]
    for _, row in levels.iterrows():
        level_data.append([P(row['Nível'], st_td), P(f"{row['acuracia']:.1f}%", st_td_center), P(row['status'], st_td_center), P(int(row['questoes']), st_td_center)])
    lev_tbl = Table(level_data, colWidths=[40*mm,35*mm,65*mm,35*mm], repeatRows=1)
    lev_tbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),primary),('BOX',(0,0),(-1,-1),0.4,border),('INNERGRID',(0,0),(-1,-1),0.3,border),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]))
    story.append(lev_tbl); story.append(Spacer(1, 8))

    story.append(P('Questões mais críticas', st_h2))
    hard_data = [[P('Questão', st_th), P('Habilidade', st_th), P('Nível', st_th), P('Acurácia', st_th), P('Foco', st_th)]]
    for _, row in hardest.iterrows():
        hard_data.append([P(f"Q{int(row['Q#']):02d}", st_td_center), P(row['Habilidade'], st_td), P(row['Nível'], st_td_center), P(f"{row['Acurácia (%)']:.0f}%", st_td_center), P(row['Conteúdo/Foco'], st_td)])
    hard_tbl = Table(hard_data, colWidths=[19*mm,38*mm,24*mm,24*mm,70*mm], repeatRows=1)
    hard_tbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),primary),('BOX',(0,0),(-1,-1),0.4,border),('INNERGRID',(0,0),(-1,-1),0.3,border),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]))
    story.append(hard_tbl)

    story.append(PageBreak())
    story.append(P('Leitura pedagógica por habilidade', st_h2))
    for _, row in skills.iterrows():
        skill_rows = get_skill_rows(data, row['Habilidade'])
        title_ped = first_non_empty(skill_rows, 'Título pedagógico', first_non_empty(skill_rows, 'Conteúdo/Foco'))
        expected = first_non_empty(skill_rows, 'O que se espera do estudante') or first_non_empty(skill_rows, 'Expectativa de aprendizagem') or 'Expectativa não cadastrada no dicionário.'
        difficulties = first_non_empty(skill_rows, 'Dificuldades comuns') or 'Dificuldades específicas não cadastradas.'
        encaminhamento = first_non_empty(skill_rows, 'Encaminhamento sugerido') or fallback_recommendation(row['Habilidade'], title_ped)
        activity = first_non_empty(skill_rows, 'Sugestão de atividade')
        qs = ', '.join([f"Q{int(q['Q#']):02d} ({q['Nível']}, {q['Acurácia (%)']:.0f}%)" for _, q in skill_rows.sort_values('Q#').iterrows()])
        card = [
            [P(f"{row['Habilidade']} — {title_ped}", st_h3)],
            [P(f"Desempenho: {row['acuracia']:.1f}% • {row['status']} • Questões: {qs}", st_small)],
            [P(f"<b>O que se espera:</b> {expected}", st_body)],
            [P(f"<b>O que o resultado indica:</b> {expected_result_text(row['status'], row['Habilidade'])}", st_body)],
            [P(f"<b>Dificuldades comuns:</b> {difficulties}", st_body)],
            [P(f"<b>Encaminhamento:</b> {encaminhamento}", st_body)],
        ]
        if activity:
            card.append([P(f"<b>Sugestão de atividade:</b> {activity}", st_body)])
        t = Table(card, colWidths=[175*mm])
        t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),light),('BOX',(0,0),(-1,-1),0.4,border),('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),7),('RIGHTPADDING',(0,0),(-1,-1),7),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]))
        story.append(t); story.append(Spacer(1, 6))

    story.append(PageBreak())
    story.append(P('Desempenho por aluno', st_h2))
    student_data = [[P('Aluno', st_th), P('Acurácia', st_th), P('Status', st_th), P('Acertos', st_th), P('Erros', st_th)]]
    for _, row in students.iterrows():
        student_data.append([P(row['Aluno'], st_td), P(f"{row['Acurácia (%)']:.0f}%", st_td_center), P(row['status'], st_td_center), P(row['Correct'] if 'Correct' in row else '-', st_td_center), P(row['Incorrect'] if 'Incorrect' in row else '-', st_td_center)])
    stu_tbl = Table(student_data, colWidths=[62*mm,25*mm,45*mm,22*mm,21*mm], repeatRows=1)
    stu_tbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),primary),('BOX',(0,0),(-1,-1),0.4,border),('INNERGRID',(0,0),(-1,-1),0.3,border),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]))
    story.append(stu_tbl)

    def footer(canvas, doc):
        canvas.saveState(); canvas.setFont('Helvetica', 8); canvas.setFillColor(muted)
        canvas.drawString(13*mm, 8*mm, 'Relatório gerado automaticamente a partir do Quizizz/Wayground, Mapa Diagnóstico e Dicionário de Habilidades.')
        canvas.drawRightString(A4[0]-13*mm, 8*mm, f'Página {doc.page}'); canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)


def main():
    parser = argparse.ArgumentParser(description="Gera relatório HTML/PDF responsivo a partir do Quizizz/Wayground.")
    parser.add_argument("--resultado", required=True, help="Arquivo .xlsx exportado do Quizizz/Wayground.")
    parser.add_argument("--mapa", help="Arquivo .xlsx com aba Mapa Diagnóstico. Opcional se Standards vier preenchido.")
    parser.add_argument("--dicionario", help="Arquivo .xlsx com aba Dicionário de Habilidades. Opcional, mas recomendado.")
    parser.add_argument("--saida-html", default="relatorio_diagnostico.html", help="Caminho do HTML gerado.")
    parser.add_argument("--saida-pdf", help="Caminho do PDF gerado. Se omitido, não gera PDF.")
    parser.add_argument("--pdf", action="store_true", help="Gera PDF usando o mesmo nome do HTML, trocando extensão para .pdf.")
    parser.add_argument("--componente", default="Componente curricular")
    parser.add_argument("--turma", default="Turma não informada")
    parser.add_argument("--bimestre", default="Bimestre não informado")
    parser.add_argument("--professor", default="")
    parser.add_argument("--escola", default="")
    parser.add_argument("--titulo", default="")
    parser.add_argument("--data-aplicacao", default="")
    args = parser.parse_args()

    resultado_path = Path(args.resultado)
    if not resultado_path.exists():
        raise SystemExit(f"Erro: arquivo de resultado não encontrado: {resultado_path}")

    overview, participants, quiz_details = load_quizizz_export(resultado_path)

    map_df = None
    if args.mapa:
        mapa_path = Path(args.mapa)
        if not mapa_path.exists():
            raise SystemExit(f"Erro: arquivo de mapa não encontrado: {mapa_path}")
        map_df = load_map(mapa_path)
    else:
        map_df = build_map_from_standards(overview)

    meta = ReportMeta(args.componente, args.turma, args.bimestre, args.professor, args.escola, args.titulo, args.data_aplicacao)
    data = merge_data(overview, map_df)

    dictionary = None
    if args.dicionario:
        dicionario_path = Path(args.dicionario)
        if not dicionario_path.exists():
            raise SystemExit(f"Erro: arquivo de dicionário não encontrado: {dicionario_path}")
        dictionary = load_dictionary(dicionario_path)
    data = enrich_with_dictionary(data, dictionary, meta)

    html_text = render_html(data, participants, quiz_details, meta)
    html_path = Path(args.saida_html)
    html_path.parent.mkdir(parents=True, exist_ok=True)
    html_path.write_text(html_text, encoding="utf-8")
    print(f"HTML gerado: {html_path.resolve()}")

    pdf_path = Path(args.saida_pdf) if args.saida_pdf else (html_path.with_suffix(".pdf") if args.pdf else None)
    if pdf_path:
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        generate_pdf_report(data, participants, quiz_details, meta, pdf_path)
        print(f"PDF gerado: {pdf_path.resolve()}")

    if map_df is None or map_df.empty:
        print("Aviso: relatório gerado sem mapa diagnóstico. Para análise por habilidade, informe --mapa.")
    if dictionary is None:
        print("Aviso: relatório gerado sem Dicionário de Habilidades. Para análise pedagógica enriquecida, informe --dicionario.")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit("Operação cancelada.")
