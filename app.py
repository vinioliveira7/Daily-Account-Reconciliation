import io
import re
import unicodedata
from difflib import SequenceMatcher
from datetime import datetime, date
from typing import Dict, List, Optional, Tuple

import openpyxl
import streamlit as st
from ofx_parser import parse_bb_ofx


st.set_page_config(
    page_title="Diário Bancário BB -> Excel",
    page_icon="📒",
    layout="wide",
)


def normalize_text(text: Optional[str]) -> str:
    if not text:
        return ""
    text = str(text).strip().upper()
    text = unicodedata.normalize("NFKD", text).encode("ASCII", "ignore").decode("ASCII")
    text = re.sub(r"\s+", " ", text)
    return text


def to_float(val) -> Optional[float]:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return round(float(val), 2)
    try:
        cleaned = str(val).replace("R$", "").replace(".", "").replace(",", ".").strip()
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
    wb_formulas = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    wb_values = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    sheet_name = "Plan1" if "Plan1" in wb_formulas.sheetnames else wb_formulas.sheetnames[0]
    ws_f = wb_formulas[sheet_name]
    ws_v = wb_values[sheet_name]

    last_row = find_last_data_row(ws_f)

    existing_signatures = set()
    history_records = []
    codigos = set()
    subcodigos = set()
    tipos = set()

    running_balance = 0.0

    for r in range(2, last_row + 1):
        dt_val = ws_f.cell(r, 1).value
        cod = ws_f.cell(r, 2).value
        subcod = ws_f.cell(r, 3).value
        evento = ws_f.cell(r, 4).value
        tipo = ws_f.cell(r, 7).value
        desp = to_float(ws_f.cell(r, 8).value)
        rec = to_float(ws_f.cell(r, 9).value)
        saldo_cached = to_float(ws_v.cell(r, 10).value)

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
            history_records.append({
                "evento": str(evento).strip() if evento else "",
                "norm_evento": norm_evento,
                "codigo": str(cod).strip() if cod else "",
                "subcodigo": str(subcod).strip() if subcod else "",
                "tipo": str(tipo).strip() if tipo else "",
                "is_despesa": desp is not None,
            })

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


def suggest_classification(tx: Dict, history_records: List[Dict]) -> Dict:
    norm_tx = normalize_text(tx["historico_original"])
    tx_tokens = set(w for w in re.findall(r"[A-Z0-9]{3,}", norm_tx) if w not in {"PIX", "PAG", "TRANSF", "COMPRA", "CARTAO", "DEB", "CRED"})

    best_score = 0.0
    best_match = None

    for rec in history_records:
        if not rec["codigo"] and not rec["subcodigo"]:
            continue

        seq_ratio = SequenceMatcher(None, norm_tx, rec["norm_evento"]).ratio()
        rec_tokens = set(w for w in re.findall(r"[A-Z0-9]{3,}", rec["norm_evento"]))
        overlap = (len(tx_tokens & rec_tokens) / max(len(tx_tokens | rec_tokens), 1)) if tx_tokens else 0.0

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


def append_records_to_workbook(xlsx_bytes: bytes, sheet_name: str, approved_rows: List[Dict]) -> bytes:
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    ws = wb[sheet_name]

    start_row = find_last_data_row(ws) + 1

    for idx, item in enumerate(approved_rows):
        r = start_row + idx
        prev_r = r - 1

        # Coluna A: DATA
        c_data = ws.cell(r, 1)
        dt_val = item["data"]
        if isinstance(dt_val, date) and not isinstance(dt_val, datetime):
            dt_val = datetime(dt_val.year, dt_val.month, dt_val.day)
        c_data.value = dt_val
        c_data.number_format = "mm-dd-yy"

        # Coluna B: CODIGO
        ws.cell(r, 2).value = item["codigo"].strip() if item["codigo"] else None

        # Coluna C: SUB CODIGO
        ws.cell(r, 3).value = item["subcodigo"].strip() if item["subcodigo"] else None

        # Coluna D: EVENTO
        ws.cell(r, 4).value = item["evento"].strip() if item["evento"] else None

        # Coluna E: EXERCÍCIO (mantém em branco conforme padrão)
        ws.cell(r, 5).value = None

        # Coluna F: Banco ('BB' fixo conforme solicitado)
        ws.cell(r, 6).value = "BB"

        # Coluna G: TIPO
        ws.cell(r, 7).value = item["tipo"].strip() if item["tipo"] else None

        # Coluna H: DESPESAS
        c_desp = ws.cell(r, 8)
        c_desp.value = round(float(item["despesa"]), 2) if item["despesa"] is not None else None
        c_desp.number_format = "#,##0.00"

        # Coluna I: RECEITAS
        c_rec = ws.cell(r, 9)
        c_rec.value = round(float(item["receita"]), 2) if item["receita"] is not None else None
        c_rec.number_format = "#,##0.00"

        # Coluna J: SALDO (fórmula idêntica à planilha original: =J{anterior}-H{atual}+(I{atual}))
        c_saldo = ws.cell(r, 10)
        c_saldo.value = f"=J{prev_r}-H{r}+(I{r})"
        c_saldo.number_format = "#,##0.00"

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


def reset_session():
    keys = [
        "processed",
        "pending_txs",
        "current_idx",
        "approved_rows",
        "skipped_count",
        "duplicates_count",
        "sheet_ctx",
        "xlsx_bytes",
        "xlsx_name",
    ]
    for k in keys:
        if k in st.session_state:
            del st.session_state[k]


# --- INTERFACE ---
st.title("📒 Conciliador Diário — Banco do Brasil (OFX → Excel)")

with st.sidebar:
    st.header("1. Arquivos de Entrada")
    uploaded_xlsx = st.file_uploader("Planilha do Diário (.xlsx)", type=["xlsx"])
    uploaded_ofx = st.file_uploader("Extrato Banco do Brasil (.ofx)", type=["ofx"])

    if uploaded_xlsx and uploaded_ofx:
        if st.button("Carregar e Analisar Lançamentos", type="primary", use_container_width=True):
            xlsx_bytes = uploaded_xlsx.getvalue()
            ofx_bytes = uploaded_ofx.getvalue()

            ctx = extract_sheet_context(xlsx_bytes)
            raw_txs = parse_bb_ofx(ofx_bytes)

            pending = []
            dup_count = 0

            for tx in raw_txs:
                sig_orig = (normalize_text(tx["historico_original"]), tx["valor_abs"])
                if sig_orig in ctx["existing_signatures"]:
                    dup_count += 1
                    continue

                sug = suggest_classification(tx, ctx["history_records"])
                tx["sugestao"] = sug
                pending.append(tx)

            st.session_state.processed = True
            st.session_state.xlsx_bytes = xlsx_bytes
            st.session_state.xlsx_name = uploaded_xlsx.name
            st.session_state.sheet_ctx = ctx
            st.session_state.pending_txs = pending
            st.session_state.current_idx = 0
            st.session_state.approved_rows = []
            st.session_state.skipped_count = 0
            st.session_state.duplicates_count = dup_count
            st.rerun()

    if st.session_state.get("processed"):
        st.divider()
        if st.button("Reiniciar / Novos Arquivos", use_container_width=True):
            reset_session()
            st.rerun()

if not st.session_state.get("processed"):
    st.info("Envie a planilha do diário (`.xlsx`) e o extrato do Banco do Brasil (`.ofx`) na barra lateral para iniciar.")
    st.stop()

ctx = st.session_state.sheet_ctx
pending_txs = st.session_state.pending_txs
idx = st.session_state.current_idx
approved_rows = st.session_state.approved_rows
total_pending = len(pending_txs)

# Métricas superiores
col_m1, col_m2, col_m3, col_m4 = st.columns(4)
col_m1.metric("Novos no OFX", total_pending)
col_m2.metric("Duplicados Ignorados", st.session_state.duplicates_count)
col_m3.metric("Salvos nesta Sessão", len(approved_rows))
col_m4.metric("Última Linha da Planilha", ctx["last_row"])

# Calcula saldo corrente acumulado
saldo_atual = ctx["last_balance"]
for row in approved_rows:
    if row["despesa"] is not None:
        saldo_atual -= row["despesa"]
    if row["receita"] is not None:
        saldo_atual += row["receita"]
saldo_atual = round(saldo_atual, 2)

# Fluxo de revisão individual
if idx < total_pending:
    tx = pending_txs[idx]
    sug = tx["sugestao"]

    st.progress((idx) / total_pending, text=f"Revisando registro {idx + 1} de {total_pending}")

    st.subheader(f"Registro {idx + 1} de {total_pending}")
    st.caption(f"**Histórico Original do Banco (OFX):** `{tx['historico_original']}` | **Tipo OFX:** `{tx['trntype'] or 'N/A'}`")

    if sug["confianca"] > 0:
        st.success(
            f"💡 Sugestão baseada no histórico ({sug['confianca']}% de similaridade): "
            f"**Código:** `{sug['codigo'] or '-'}` | **Sub Código:** `{sug['subcodigo'] or '-'}` | **Tipo:** `{sug['tipo'] or '-'}`"
        )

    with st.form(key=f"form_tx_{idx}"):
        c1, c2, c3 = st.columns([1, 1.5, 1.5])
        data_val = c1.date_input("DATA (Col A)", value=tx["data"], format="DD/MM/YYYY")

        # Combobox híbrido: permite escolher existente ou digitar novo
        cod_options = [""] + sorted(set(ctx["codigos"] + [r["codigo"] for r in approved_rows if r["codigo"]]))
        default_cod = sug["codigo"] if sug["codigo"] in cod_options else ""
        cod_select = c2.selectbox("CODIGO existente (Col B)", options=cod_options, index=cod_options.index(default_cod))
        cod_custom = c2.text_input("Ou digite novo CODIGO", value="" if default_cod else sug["codigo"])
        codigo_final = cod_custom.strip().upper() if cod_custom.strip() else cod_select

        sub_options = [""] + sorted(set(ctx["subcodigos"] + [r["subcodigo"] for r in approved_rows if r["subcodigo"]]))
        default_sub = sug["subcodigo"] if sug["subcodigo"] in sub_options else ""
        sub_select = c3.selectbox("SUB CODIGO existente (Col C)", options=sub_options, index=sub_options.index(default_sub))
        sub_custom = c3.text_input("Ou digite novo SUB CODIGO", value="" if default_sub else sug["subcodigo"])
        subcodigo_final = sub_custom.strip().upper() if sub_custom.strip() else sub_select

        c4, c5 = st.columns([3, 1])
        # Inicia com o histórico original do banco na coluna EVENTO para edição conforme solicitado
        evento_val = c4.text_input(
            "EVENTO (Col D — inicia com histórico original do banco; edite se desejar)",
            value=tx["historico_original"],
        )
        if sug["evento_sugerido"] and sug["evento_sugerido"] != tx["historico_original"]:
            c4.caption(f"Evento usado anteriormente em lançamento parecido: `{sug['evento_sugerido']}`")

        tipo_options = [""] + sorted(set(ctx["tipos"] + [r["tipo"] for r in approved_rows if r["tipo"]]))
        default_tipo = sug["tipo"] if sug["tipo"] in tipo_options else ""
        tipo_select = c5.selectbox("TIPO existente (Col G)", options=tipo_options, index=tipo_options.index(default_tipo))
        tipo_custom = c5.text_input("Ou digite novo TIPO", value="" if default_tipo else sug["tipo"])
        tipo_final = tipo_custom.strip().upper() if tipo_custom.strip() else tipo_select

        c6, c7, c8, c9 = st.columns([1, 1.2, 1.2, 1.4])
        c6.text_input("Banco (Col F)", value="BB", disabled=True)

        desp_str = c7.text_input(
            "DESPESAS (Col H)",
            value=f"{tx['despesa']:.2f}" if tx["despesa"] is not None else "",
            placeholder="Em branco se receita",
        )
        rec_str = c8.text_input(
            "RECEITAS (Col I)",
            value=f"{tx['receita']:.2f}" if tx["receita"] is not None else "",
            placeholder="Em branco se despesa",
        )

        # Cálculo prévio do saldo após este lançamento
        desp_preview = to_float(desp_str)
        rec_preview = to_float(rec_str)
        saldo_previsto = saldo_atual - (desp_preview or 0.0) + (rec_preview or 0.0)
        c9.metric("SALDO Após Registro (Col J)", f"R$ {saldo_previsto:,.2f}")

        b_save, b_skip = st.columns([2, 1])
        submitted = b_save.form_submit_button("💾 Salvar Registro e Ir para o Próximo", type="primary", use_container_width=True)
        skipped = b_skip.form_submit_button("⏭️ Pular este Registro", use_container_width=True)

        if submitted:
            desp_num = to_float(desp_str)
            rec_num = to_float(rec_str)

            if desp_num is not None and rec_num is not None:
                st.error("Preencha apenas DESPESAS ou RECEITAS — deixe o outro campo em branco.")
            elif desp_num is None and rec_num is None:
                st.error("Informe um valor válido em DESPESAS ou em RECEITAS.")
            else:
                st.session_state.approved_rows.append({
                    "data": data_val,
                    "codigo": codigo_final,
                    "subcodigo": subcodigo_final,
                    "evento": evento_val,
                    "tipo": tipo_final,
                    "despesa": desp_num,
                    "receita": rec_num,
                })
                st.session_state.current_idx += 1
                st.rerun()

        if skipped:
            st.session_state.skipped_count += 1
            st.session_state.current_idx += 1
            st.rerun()

else:
    st.success("✅ Todos os registros do extrato OFX foram revisados!")

    if approved_rows:
        st.subheader(f"Resumo dos {len(approved_rows)} Lançamentos a Incrementar na Planilha")
        preview_table = []
        temp_saldo = ctx["last_balance"]
        for i, r in enumerate(approved_rows, start=ctx["last_row"] + 1):
            temp_saldo = round(temp_saldo - (r["despesa"] or 0.0) + (r["receita"] or 0.0), 2)
            preview_table.append({
                "Linha Excel": i,
                "DATA": r["data"].strftime("%d/%m/%Y"),
                "CODIGO": r["codigo"],
                "SUB CODIGO": r["subcodigo"],
                "EVENTO": r["evento"],
                "BANCO (F)": "BB",
                "TIPO": r["tipo"],
                "DESPESAS": r["despesa"],
                "RECEITAS": r["receita"],
                "SALDO": temp_saldo,
            })

        st.dataframe(preview_table, use_container_width=True, hide_index=True)

        final_xlsx_bytes = append_records_to_workbook(
            st.session_state.xlsx_bytes,
            ctx["sheet_name"],
            approved_rows,
        )

        st.download_button(
            label="📥 Baixar Planilha do Diário Atualizada (.xlsx)",
            data=final_xlsx_bytes,
            file_name=st.session_state.xlsx_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    else:
        st.warning("Nenhum lançamento novo foi salvo (todos eram duplicados ou foram pulados).")