"""
Auditor de Planilha de Comissão
================================
Uso:
    python audit_commission.py <caminho_para_planilha.xlsx>

Exemplo:
    python audit_commission.py comissao.xlsx

Saída:
    - Estrutura de abas (input / cálculo / output)
    - Dimensões de cada aba
    - Colunas e tipos de dado
    - Fórmulas detectadas
    - Regras implícitas identificadas
    - Relatório salvo em audit_report.txt
"""

import sys
import os
import openpyxl
import pandas as pd
from collections import defaultdict

SEPARATOR = "=" * 70


def classify_sheet(ws):
    """Classifica a aba como input, cálculo ou output com base em heurísticas."""
    has_formulas = False
    has_raw_data = False
    formula_count = 0
    data_count = 0

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            if isinstance(cell.value, str) and cell.value.startswith("="):
                has_formulas = True
                formula_count += 1
            else:
                has_raw_data = True
                data_count += 1

    formula_ratio = formula_count / max(formula_count + data_count, 1)

    if formula_ratio > 0.5:
        return "CÁLCULO", formula_count, data_count
    elif has_formulas and has_raw_data:
        if formula_ratio > 0.2:
            return "CÁLCULO/MISTO", formula_count, data_count
        else:
            return "INPUT/MISTO", formula_count, data_count
    elif has_formulas and not has_raw_data:
        return "OUTPUT", formula_count, data_count
    elif has_raw_data and not has_formulas:
        return "INPUT", formula_count, data_count
    else:
        return "VAZIA", 0, 0


def extract_formulas(ws, max_samples=10):
    """Extrai amostras de fórmulas da aba."""
    formulas = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                formulas.append((cell.coordinate, cell.value))
                if len(formulas) >= max_samples:
                    return formulas
    return formulas


def detect_implicit_rules(ws, sheet_name):
    """Detecta padrões que indicam regras implícitas de negócio."""
    rules = []
    all_values = []

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                all_values.append((cell.coordinate, cell.value))

    # Detecta IF/SE em fórmulas (regras condicionais)
    conditional_cells = [
        (coord, val) for coord, val in all_values
        if isinstance(val, str) and val.startswith("=") and
        any(kw in val.upper() for kw in ["IF(", "SE(", "IFS(", "SES("])
    ]
    if conditional_cells:
        rules.append({
            "tipo": "Regra Condicional (IF/SE)",
            "ocorrencias": len(conditional_cells),
            "amostras": conditional_cells[:3]
        })

    # Detecta VLOOKUP/PROCV (tabelas de referência / faixas)
    lookup_cells = [
        (coord, val) for coord, val in all_values
        if isinstance(val, str) and val.startswith("=") and
        any(kw in val.upper() for kw in ["VLOOKUP(", "PROCV(", "XLOOKUP(", "PROX(", "INDEX(", "ÍNDICE(", "MATCH(", "CORRESP("])
    ]
    if lookup_cells:
        rules.append({
            "tipo": "Lookup / Tabela de Faixas (VLOOKUP/PROCV)",
            "ocorrencias": len(lookup_cells),
            "amostras": lookup_cells[:3]
        })

    # Detecta percentuais (valores entre 0 e 1 ou com %)
    pct_cells = [
        (coord, val) for coord, val in all_values
        if isinstance(val, float) and 0 < val < 1
    ]
    if len(pct_cells) > 2:
        rules.append({
            "tipo": "Percentuais / Taxas de Comissão",
            "ocorrencias": len(pct_cells),
            "amostras": pct_cells[:5]
        })

    # Detecta valores que parecem metas/targets (inteiros grandes)
    target_cells = [
        (coord, val) for coord, val in all_values
        if isinstance(val, (int, float)) and val > 1000 and not (0 < val < 1)
    ]
    if len(target_cells) > 2:
        rules.append({
            "tipo": "Metas / Valores de Referência",
            "ocorrencias": len(target_cells),
            "amostras": target_cells[:5]
        })

    # Detecta palavras-chave de comissão em cabeçalhos
    keywords = ["meta", "target", "comissão", "commission", "acelerador",
                 "accel", "attainment", "atingimento", "quota", "kicker",
                 "bonus", "bônus", "tier", "faixa", "percentual", "rate",
                 "base", "variável", "variable", "ote", "otc", "on-target"]
    found_keywords = []
    for coord, val in all_values:
        if isinstance(val, str):
            for kw in keywords:
                if kw.lower() in val.lower():
                    found_keywords.append((coord, val, kw))

    if found_keywords:
        rules.append({
            "tipo": "Termos de Incentivo Detectados",
            "ocorrencias": len(found_keywords),
            "amostras": found_keywords[:5]
        })

    return rules


def get_column_types(ws):
    """Infere tipos de dados por coluna."""
    col_data = defaultdict(list)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if cell.value is not None:
                col_data[cell.column_letter].append(cell.value)

    col_summary = {}
    for col, values in col_data.items():
        types = set(type(v).__name__ for v in values)
        has_formula = any(isinstance(v, str) and v.startswith("=") for v in values)
        col_summary[col] = {
            "tipos": list(types),
            "tem_formula": has_formula,
            "total_valores": len(values),
            "amostra": str(values[0])[:50] if values else ""
        }
    return col_summary


def audit_workbook(filepath):
    """Executa auditoria completa da planilha."""
    print(f"\n{SEPARATOR}")
    print(f"  AUDITOR DE PLANILHA DE COMISSÃO")
    print(f"  Arquivo: {os.path.basename(filepath)}")
    print(SEPARATOR)

    # Carrega com fórmulas visíveis
    wb = openpyxl.load_workbook(filepath, data_only=False)
    wb_data = openpyxl.load_workbook(filepath, data_only=True)

    report_lines = []
    report_lines.append(f"RELATÓRIO DE AUDITORIA — {os.path.basename(filepath)}\n")
    report_lines.append(f"Abas encontradas: {len(wb.sheetnames)}\n")

    # ------------------------------------------------------------------ #
    # ETAPA 1A — Estrutura geral
    # ------------------------------------------------------------------ #
    print(f"\n{'─'*70}")
    print("  ETAPA 1A — ESTRUTURA GERAL")
    print(f"{'─'*70}")
    print(f"  Total de abas: {len(wb.sheetnames)}")
    report_lines.append(f"\n{'='*60}")
    report_lines.append("ETAPA 1A — ESTRUTURA GERAL")
    report_lines.append(f"Total de abas: {len(wb.sheetnames)}")

    for i, name in enumerate(wb.sheetnames, 1):
        print(f"  {i}. {name}")
        report_lines.append(f"  {i}. {name}")

    # ------------------------------------------------------------------ #
    # ETAPA 1B — Classificação das abas
    # ------------------------------------------------------------------ #
    print(f"\n{'─'*70}")
    print("  ETAPA 1B — CLASSIFICAÇÃO DAS ABAS (input / cálculo / output)")
    print(f"{'─'*70}")
    report_lines.append(f"\n{'='*60}")
    report_lines.append("ETAPA 1B — CLASSIFICAÇÃO DAS ABAS")

    sheet_classifications = {}
    for name in wb.sheetnames:
        ws = wb[name]
        classification, formulas, data = classify_sheet(ws)
        dims = f"{ws.max_row} linhas x {ws.max_column} colunas"
        sheet_classifications[name] = classification

        print(f"\n  [{classification}] {name}")
        print(f"    Dimensões : {dims}")
        print(f"    Fórmulas  : {formulas} células")
        print(f"    Dados     : {data} células")

        report_lines.append(f"\n[{classification}] {name}")
        report_lines.append(f"  Dimensões : {dims}")
        report_lines.append(f"  Fórmulas  : {formulas} | Dados: {data}")

    # ------------------------------------------------------------------ #
    # ETAPA 1C — Detalhamento por aba
    # ------------------------------------------------------------------ #
    print(f"\n{'─'*70}")
    print("  ETAPA 1C — DETALHAMENTO POR ABA")
    print(f"{'─'*70}")
    report_lines.append(f"\n{'='*60}")
    report_lines.append("ETAPA 1C — DETALHAMENTO POR ABA")

    for name in wb.sheetnames:
        ws = wb[name]
        print(f"\n  ► Aba: {name}")
        report_lines.append(f"\n► Aba: {name}")

        # Cabeçalhos (primeira linha)
        headers = []
        first_row = next(ws.iter_rows(min_row=1, max_row=1), [])
        for cell in first_row:
            if cell.value:
                headers.append(f"{cell.column_letter}: {cell.value}")

        if headers:
            print(f"    Cabeçalhos detectados:")
            report_lines.append(f"  Cabeçalhos:")
            for h in headers:
                print(f"      - {h}")
                report_lines.append(f"    - {h}")

        # Amostras de fórmulas
        formulas = extract_formulas(ws, max_samples=5)
        if formulas:
            print(f"    Fórmulas (amostras):")
            report_lines.append(f"  Fórmulas (amostras):")
            for coord, formula in formulas:
                print(f"      {coord}: {formula[:80]}")
                report_lines.append(f"    {coord}: {formula[:80]}")

    # ------------------------------------------------------------------ #
    # ETAPA 1D — Regras implícitas
    # ------------------------------------------------------------------ #
    print(f"\n{'─'*70}")
    print("  ETAPA 1D — REGRAS IMPLÍCITAS IDENTIFICADAS")
    print(f"{'─'*70}")
    report_lines.append(f"\n{'='*60}")
    report_lines.append("ETAPA 1D — REGRAS IMPLÍCITAS IDENTIFICADAS")

    for name in wb.sheetnames:
        ws = wb[name]
        rules = detect_implicit_rules(ws, name)

        if rules:
            print(f"\n  ► Aba: {name}")
            report_lines.append(f"\n► Aba: {name}")
            for rule in rules:
                print(f"    [{rule['tipo']}] — {rule['ocorrencias']} ocorrência(s)")
                report_lines.append(f"  [{rule['tipo']}] — {rule['ocorrencias']} ocorrência(s)")
                for sample in rule['amostras']:
                    sample_str = " | ".join(str(s)[:60] for s in sample)
                    print(f"      ex: {sample_str}")
                    report_lines.append(f"    ex: {sample_str}")

    # ------------------------------------------------------------------ #
    # Salva relatório
    # ------------------------------------------------------------------ #
    report_path = filepath.replace(".xlsx", "_audit_report.txt").replace(".xls", "_audit_report.txt")
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(report_lines))

    print(f"\n{SEPARATOR}")
    print(f"  Relatório salvo em: {report_path}")
    print(SEPARATOR)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso: python audit_commission.py <caminho_para_planilha.xlsx>")
        print("Exemplo: python audit_commission.py comissao.xlsx")
        sys.exit(1)

    filepath = sys.argv[1]

    if not os.path.exists(filepath):
        print(f"Erro: arquivo '{filepath}' não encontrado.")
        sys.exit(1)

    if not filepath.lower().endswith((".xlsx", ".xls")):
        print("Erro: suporte apenas para arquivos .xlsx e .xls")
        sys.exit(1)

    audit_workbook(filepath)
