import re
from datetime import datetime
from typing import Dict, List


def _decode_ofx_bytes(raw_bytes: bytes) -> str:
    for encoding in ("utf-8", "cp1252", "latin-1"):
        try:
            return raw_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("latin-1", errors="replace")


def _extract_tag(block: str, tag: str) -> str:
    pattern = rf"<{tag}>\s*([^<\r\n]+)"
    match = re.search(pattern, block, flags=re.IGNORECASE)
    return match.group(1).strip() if match else ""


def parse_bb_ofx(raw_bytes: bytes) -> List[Dict]:
    """Extrai lançamentos padronizados a partir do conteúdo binário de um OFX do BB."""
    text = _decode_ofx_bytes(raw_bytes)
    transactions: List[Dict] = []

    blocks = re.findall(r"<STMTTRN>(.*?)</STMTTRN>", text, flags=re.DOTALL | re.IGNORECASE)
    if not blocks:
        parts = re.split(r"<STMTTRN>", text, flags=re.IGNORECASE)[1:]
        blocks = [part.split("</BANKTRANLIST>")[0] for part in parts]

    for idx, block in enumerate(blocks):
        dt_raw = _extract_tag(block, "DTPOSTED")
        amt_raw = _extract_tag(block, "TRNAMT")
        memo = _extract_tag(block, "MEMO")
        name = _extract_tag(block, "NAME")
        trntype = _extract_tag(block, "TRNTYPE")
        fitid = _extract_tag(block, "FITID")

        if not dt_raw or not amt_raw:
            continue

        dt_digits = re.sub(r"\D", "", dt_raw)[:8]
        try:
            dt_obj = datetime.strptime(dt_digits, "%Y%m%d").date()
        except ValueError:
            continue

        try:
            amount = float(amt_raw.replace(",", "."))
        except ValueError:
            continue

        if memo and name and memo.lower() != name.lower():
            historico_original = f"{name} - {memo}"
        else:
            historico_original = memo or name or trntype or "LANÇAMENTO BB"

        historico_original = re.sub(r"\s+", " ", historico_original).strip()

        is_despesa = amount < 0
        valor_abs = round(abs(amount), 2)

        transactions.append(
            {
                "id": f"{idx}_{fitid}_{dt_digits}_{valor_abs}",
                "fitid": fitid,
                "data": dt_obj,
                "historico_original": historico_original,
                "trntype": trntype,
                "despesa": valor_abs if is_despesa else None,
                "receita": None if is_despesa else valor_abs,
                "valor_abs": valor_abs,
                "is_despesa": is_despesa,
            }
        )

    return transactions