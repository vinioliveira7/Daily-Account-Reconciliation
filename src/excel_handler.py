import io
import re
import unicodedata
from datetime import date, datetime
from difflib import SequenceMatcher
from typing import Dict, List, Optional

import openpyxl

TARGET_SHEET_NAME = "DIARIO FINANCEIRO"

IGNORED_TOKENS = {
    "PIX",
    "PAG",
    "TRANSF",
    "COMPRA",
    "CARTAO",
    "DEB",
    "CRED",
    "BB",
    "BANCO",
    "BRASIL",
}


def normalize_text(text: Optional[str]) -> str:
    if not text:
        return ""
    normalized = str(text).strip().upper()
    normalized = unicodedata.normalize("NFKD", normalized).encode("ASCII", "ignore").decode("ASCII")
    return re.sub(r"\s+", " ", normalized)


def parse_currency(val) -> Optional[float]:
    """Converte valores monetários em formato BR (1.234,56) ou US/padrão (1234.56) para float."""
    if val is None or val == "":
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 2)

    cleaned = str(val).replace("R$", "").replace("\u00a0", "").strip()
    if not cleaned:
        return None

    # Caso tenha vírgula e ponto: descobre qual é o separador decimal pelo último ocorrido
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            # Formato BR: 1.234,56 -> remove pontos de milhar e troca vírgula por ponto
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            # Formato US: 1,234.56 -> remove vírgulas de milhar
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        # Apenas vírgula: 1234,56 -> troca vírgula por ponto
        cleaned = cleaned.replace(",", ".")
    # Se tiver apenas ponto (ex.: 1234.56), mantém o ponto como decimal

    try:
        return round(float(cleaned), 2)
    except ValueError:
        return None


def find_last_data_row(ws) -> int:
    for r in range(ws.max_row, 1, -1):
        row_vals = [ws.cell(r, c).value for c in range(1, 11)]
        if any(v is not None and str(v).strip() != "" for v in row_vals):
            return r
    return 1


def extract_sheet_context(xlsx_bytes: bytes) -> Dict:
    """Lê assinaturas existentes, histórico de classificação, listas de apoio e saldo acumulado."""
    wb_formulas = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    wb_values = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    TARGET_SHEET_NAME = "DIARIO FINANCEIRO"


    def resolve_target_sheet(sheetnames: List[str]) -> str:
        # 1. Busca exata
        if TARGET_SHEET_NAME in sheetnames:
            return TARGET_SHEET_NAME

        # 2. Busca ignorando maiúsculas/minúsculas e espaços nas pontas
        for name in sheetnames:
            if name.strip().upper() == TARGET_SHEET_NAME:
                return name

        # 3. Fallback caso a aba não exista no arquivo enviado
        raise ValueError(
            f"A aba '{TARGET_SHEET_NAME}' não foi encontrada na planilha. "
            f"Abas disponíveis: {', '.join(sheetnames)}"
        )
    wb_formulas = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    wb_values = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    sheet_name = resolve_target_sheet(wb_formulas.sheetnames)
    ws_f = wb_formulas[sheet_name]
    ws_v = wb_values[sheet_name]

    last_row = find_last_data_row(ws_f)

    existing_signatures = set()
    history_records: List[Dict] = []
    codigos = set()
    subcodigos = set()
    tipos = set()
    running_balance = 0.0

    for r in range(2, last_row + 1):
        cod = ws_f.cell(r, 2).value
        subcod = ws_f.cell(r, 3).value
        evento = ws_f.cell(r, 4).value
        tipo = ws_f.cell(r, 7).value
        desp = parse_currency(ws_f.cell(r, 8).value)
        rec = parse_currency(ws_f.cell(r, 9).value)
        saldo_cached = parse_currency(ws_v.cell(r, 10).value)

        if saldo_cached is not None:
            running_balance = saldo_cached
        else:
            if desp is not None:
                running_balance -= desp
            if rec is not None:
                running_balance += rec

        if cod:
            codigos.add(str(cod).strip())
        if subcod:
            subcodigos.add(str(subcod).strip())
        if tipo:
            tipos.add(str(tipo).strip())

        norm_evento = normalize_text(evento)
        if norm_evento:
            if desp is not None:
                existing_signatures.add((norm_evento, round(desp, 2)))
            if rec is not None:
                existing_signatures.add((norm_evento, round(rec, 2)))

        if evento or cod:
            history_records.append(
                {
                    "evento": str(evento).strip() if evento else "",
                    "norm_evento": norm_evento,
                    "codigo": str(cod).strip() if cod else "",
                    "subcodigo": str(subcod).strip() if subcod else "",
                    "tipo": str(tipo).strip() if tipo else "",
                    "is_despesa": desp is not None,
                }
            )

    return {
        "sheet_name": sheet_name,
        "last_row": last_row,
        "last_balance": round(running_balance, 2),
        "existing_signatures": existing_signatures,
        "history_records": history_records,
        "codigos": sorted(codigos),
        "subcodigos": sorted(subcodigos),
        "tipos": sorted(tipos),
    }


def is_duplicate_transaction(tx: Dict, existing_signatures: set) -> bool:
    signature = (normalize_text(tx["historico_original"]), tx["valor_abs"])
    return signature in existing_signatures


def suggest_classification(tx: Dict, history_records: List[Dict]) -> Dict:
    """Sugere CODIGO, SUB CODIGO, TIPO e EVENTO com base em similaridade com a planilha."""
    norm_tx = normalize_text(tx["historico_original"])
    tx_tokens = {
        w for w in re.findall(r"[A-Z0-9]{3,}", norm_tx) if w not in IGNORED_TOKENS
    }

    best_score = 0.0
    best_match = None

    for rec in history_records:
        if not rec["codigo"] and not rec["subcodigo"]:
            continue

        seq_ratio = SequenceMatcher(None, norm_tx, rec["norm_evento"]).ratio()
        rec_tokens = set(re.findall(r"[A-Z0-9]{3,}", rec["norm_evento"]))
        overlap = (
            len(tx_tokens & rec_tokens) / max(len(tx_tokens | rec_tokens), 1)
            if tx_tokens
            else 0.0
        )

        score = (seq_ratio * 0.55) + (overlap * 0.45)
        if rec["is_despesa"] == tx["is_despesa"]:
            score += 0.05

        if score > best_score:
            best_score = score
            best_match = rec

    if best_match and best_score >= 0.42:
        return {
            "codigo": best_match["codigo"],
            "subcodigo": best_match["subcodigo"],
            "tipo": best_match["tipo"],
            "evento_sugerido": best_match["evento"],
            "confianca": min(int(best_score * 100), 99),
        }

    return {
        "codigo": "",
        "subcodigo": "",
        "tipo": "",
        "evento_sugerido": "",
        "confianca": 0,
    }


def append_records_to_workbook(
    xlsx_bytes: bytes, sheet_name: str, approved_rows: List[Dict]
) -> bytes:
    """Insere os novos registros após a última linha preenchida mantendo fórmulas e formatação."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    ws = wb[sheet_name]

    start_row = find_last_data_row(ws) + 1

    for idx, item in enumerate(approved_rows):
        row_idx = start_row + idx
        prev_row = row_idx - 1

        # Coluna A: DATA
        c_data = ws.cell(row_idx, 1)
        dt_val = item["data"]
        if isinstance(dt_val, date) and not isinstance(dt_val, datetime):
            dt_val = datetime(dt_val.year, dt_val.month, dt_val.day)
        c_data.value = dt_val
        c_data.number_format = "mm-dd-yy"

        # Coluna B: CODIGO
        ws.cell(row_idx, 2).value = item["codigo"].strip() if item["codigo"] else None

        # Coluna C: SUB CODIGO
        ws.cell(row_idx, 3).value = item["subcodigo"].strip() if item["subcodigo"] else None

        # Coluna D: EVENTO
        ws.cell(row_idx, 4).value = item["evento"].strip() if item["evento"] else None

        # Coluna E: EXERCÍCIO
        ws.cell(row_idx, 5).value = None

        # Coluna F: Banco fixo 'BB'
        ws.cell(row_idx, 6).value = "BB"

        # Coluna G: TIPO
        ws.cell(row_idx, 7).value = item["tipo"].strip() if item["tipo"] else None

        # Coluna H: DESPESAS
        c_desp = ws.cell(row_idx, 8)
        desp_val = parse_currency(item.get("despesa"))
        c_desp.value = float(desp_val) if desp_val is not None else None
        c_desp.number_format = "#,##0.00"

        # Coluna I: RECEITAS
        c_rec = ws.cell(row_idx, 9)
        rec_val = parse_currency(item.get("receita"))
        c_rec.value = float(rec_val) if rec_val is not None else None
        c_rec.number_format = "#,##0.00"

        # Coluna J: SALDO
        c_saldo = ws.cell(row_idx, 10)
        c_saldo.value = f"=J{prev_row}-H{row_idx}+(I{row_idx})"
        c_saldo.number_format = "#,##0.00"

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()