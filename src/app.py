import streamlit as st

try:
    from src.excel_handler import (
        append_records_to_workbook,
        extract_sheet_context,
        is_duplicate_transaction,
        parse_currency,
        suggest_classification,
    )
    from src.ofx_parser import parse_bb_ofx
except ModuleNotFoundError:
    from excel_handler import (
        append_records_to_workbook,
        extract_sheet_context,
        is_duplicate_transaction,
        parse_currency,
        suggest_classification,
    )
    from ofx_parser import parse_bb_ofx


st.set_page_config(
    page_title="Diário Bancário BB -> Excel",
    page_icon="📒",
    layout="wide",
)

SESSION_KEYS = [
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


def reset_session() -> None:
    for key in SESSION_KEYS:
        st.session_state.pop(key, None)


def render_sidebar() -> None:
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
                    if is_duplicate_transaction(tx, ctx["existing_signatures"]):
                        dup_count += 1
                        continue
                    tx["sugestao"] = suggest_classification(tx, ctx["history_records"])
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


def calculate_running_balance(base_balance: float, approved_rows: list) -> float:
    saldo = base_balance
    for row in approved_rows:
        if row["despesa"] is not None:
            saldo -= row["despesa"]
        if row["receita"] is not None:
            saldo += row["receita"]
    return round(saldo, 2)


def render_review_step(ctx: dict, tx: dict, idx: int, total_pending: int, approved_rows: list, saldo_atual: float) -> None:
    sug = tx["sugestao"]

    st.progress(idx / total_pending, text=f"Revisando registro {idx + 1} de {total_pending}")
    st.subheader(f"Registro {idx + 1} de {total_pending}")
    st.caption(
        f"**Histórico Original do Banco (OFX):** `{tx['historico_original']}` | "
        f"**Tipo OFX:** `{tx['trntype'] or 'N/A'}`"
    )

    if sug["confianca"] > 0:
        st.success(
            f"💡 Sugestão baseada no histórico ({sug['confianca']}% de similaridade): "
            f"**Código:** `{sug['codigo'] or '-'}` | "
            f"**Sub Código:** `{sug['subcodigo'] or '-'}` | "
            f"**Tipo:** `{sug['tipo'] or '-'}`"
        )

    with st.form(key=f"form_tx_{idx}"):
        c1, c2, c3 = st.columns([1, 1.5, 1.5])
        data_val = c1.date_input("DATA (Col A)", value=tx["data"], format="DD/MM/YYYY")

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

        desp_preview = parse_currency(desp_str)
        rec_preview = parse_currency(rec_str)
        saldo_previsto = saldo_atual - (desp_preview or 0.0) + (rec_preview or 0.0)
        c9.metric("SALDO Após Registro (Col J)", f"R$ {saldo_previsto:,.2f}")

        b_save, b_skip = st.columns([2, 1])
        submitted = b_save.form_submit_button("💾 Salvar Registro e Ir para o Próximo", type="primary", use_container_width=True)
        skipped = b_skip.form_submit_button("⏭️ Pular este Registro", use_container_width=True)

        if submitted:
            desp_num = parse_currency(desp_str)
            rec_num = parse_currency(rec_str)

            if desp_num is not None and rec_num is not None:
                st.error("Preencha apenas DESPESAS ou RECEITAS — deixe o outro campo em branco.")
            elif desp_num is None and rec_num is None:
                st.error("Informe um valor válido em DESPESAS ou em RECEITAS.")
            else:
                st.session_state.approved_rows.append(
                    {
                        "data": data_val,
                        "codigo": codigo_final,
                        "subcodigo": subcodigo_final,
                        "evento": evento_val,
                        "tipo": tipo_final,
                        "despesa": desp_num,
                        "receita": rec_num,
                    }
                )
                st.session_state.current_idx += 1
                st.rerun()

        if skipped:
            st.session_state.skipped_count += 1
            st.session_state.current_idx += 1
            st.rerun()


def render_summary(ctx: dict, approved_rows: list) -> None:
    st.success("✅ Todos os registros do extrato OFX foram revisados!")

    if not approved_rows:
        st.warning("Nenhum lançamento novo foi salvo (todos eram duplicados ou foram pulados).")
        return

    st.subheader(f"Resumo dos {len(approved_rows)} Lançamentos a Incrementar na Planilha")
    preview_table = []
    temp_saldo = ctx["last_balance"]

    for row_num, item in enumerate(approved_rows, start=ctx["last_row"] + 1):
        temp_saldo = round(temp_saldo - (item["despesa"] or 0.0) + (item["receita"] or 0.0), 2)
        preview_table.append(
            {
                "Linha Excel": row_num,
                "DATA": item["data"].strftime("%d/%m/%Y"),
                "CODIGO": item["codigo"],
                "SUB CODIGO": item["subcodigo"],
                "EVENTO": item["evento"],
                "BANCO (F)": "BB",
                "TIPO": item["tipo"],
                "DESPESAS": item["despesa"],
                "RECEITAS": item["receita"],
                "SALDO": temp_saldo,
            }
        )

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


def main() -> None:
    st.title("📒 Conciliador Diário — Banco do Brasil (OFX → Excel)")
    render_sidebar()

    if not st.session_state.get("processed"):
        st.info("Envie a planilha do diário (`.xlsx`) e o extrato do Banco do Brasil (`.ofx`) na barra lateral para iniciar.")
        return

    ctx = st.session_state.sheet_ctx
    pending_txs = st.session_state.pending_txs
    idx = st.session_state.current_idx
    approved_rows = st.session_state.approved_rows
    total_pending = len(pending_txs)

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Novos no OFX", total_pending)
    m2.metric("Duplicados Ignorados", st.session_state.duplicates_count)
    m3.metric("Salvos nesta Sessão", len(approved_rows))
    m4.metric("Última Linha da Planilha", ctx["last_row"])

    saldo_atual = calculate_running_balance(ctx["last_balance"], approved_rows)

    if idx < total_pending:
        render_review_step(ctx, pending_txs[idx], idx, total_pending, approved_rows, saldo_atual)
    else:
        render_summary(ctx, approved_rows)


if __name__ == "__main__":
    main()