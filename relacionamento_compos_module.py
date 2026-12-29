import glob
import io
import json
import os
import subprocess
import sys
import tempfile
from datetime import datetime
import pandas as pd
import streamlit as st

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
COMPOS_DIR = os.path.join(BASE_DIR, "Relacionamento compos")
ROBO_COMPOS_SCRIPT = os.path.join(COMPOS_DIR, "robot.py")
EMAIL_REMETENTE_PADRAO = "david.melo@montecarlo.com.br"
EMAIL_FISCAL_PADRAO = "Dpto.Fiscal@montecarlo.com.br"


def _build_excel_bytes_from_payload(summary_rows: list, detail_rows: list) -> bytes:
    buf = io.BytesIO()
    cols = ["Página", "Fornecedor", "Item do Fornecedor", "Código Interno", "Status", "Mensagem"]
    df_sum = pd.DataFrame(summary_rows or [{"Métrica": "Status", "Valor": 0}])
    df_det = pd.DataFrame(detail_rows, columns=cols) if detail_rows else pd.DataFrame(columns=cols)
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_sum.to_excel(writer, sheet_name="Resumo", index=False)
        df_det.to_excel(writer, sheet_name="Detalhes", index=False)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def _load_existing_report_cached(report_path: str, mtime: float):
    try:
        with pd.ExcelFile(report_path) as xl:
            sheets = xl.sheet_names
            df_res = pd.read_excel(xl, sheet_name="Resumo") if "Resumo" in sheets else pd.read_excel(xl, sheet_name=sheets[0])
            df_det = pd.read_excel(xl, sheet_name="Detalhes") if "Detalhes" in sheets else pd.DataFrame()
        with open(report_path, "rb") as rf:
            raw_bytes = rf.read()
        return df_res.to_dict("records"), df_det.to_dict("records"), raw_bytes
    except Exception:
        return [], [], b""


def _estimate_progress_from_log_line(line: str, cur_pct: float) -> tuple:
    l_low = line.lower()
    if "sincronizando versão mais recente" in l_low:
        return 0.08, "Sincronizando planilha Estoque_Compos.xlsx da pasta da equipe..."
    if "solicitando atualização dos dados" in l_low or "atualizando conexão" in l_low:
        return 0.20, "Atualizando consulta SQL (Power Query) na planilha Estoque_Compos.xlsx..."
    if "planilha atualizada e salva" in l_low or "lendo dados de toda a aba" in l_low:
        return 0.36, "Carregando base De-Para (aba Cadastro_Rodes_fiscal_SVP_Novo)..."
    if "iniciando o navegador" in l_low or "acessando a página do mxm" in l_low:
        return 0.50, "Autenticando no MXM-WebManager e abrindo EFD Importador..."
    if "clicando no botão 'buscar'" in l_low or "grid estabilizado" in l_low:
        return 0.62, "Consultando itens pendentes de relacionamento no grid do MXM..."
    if "processando página" in l_low or "linha " in l_low:
        return min(0.84, max(cur_pct, 0.68) + 0.01), f"Relacionando itens no MXM ({line.strip()[-55:]})..."
    if "clicando no botão 'gravar'" in l_low or "relatório em excel gerado" in l_low:
        return 0.90, "Persistindo gravação final no MXM e gerando relatório em Excel..."
    if "enviando relatório em excel por e-mail" in l_low:
        return 0.96, f"Enviando planilha Excel de {EMAIL_REMETENTE_PADRAO} para {EMAIL_FISCAL_PADRAO}..."
    return cur_pct, None


def render_relacionamento_compos():
    # Barra superior de retorno ao Hub
    col_top_back, col_top_title = st.columns([1.5, 4])
    with col_top_back:
        if st.button("⬅ Hub de Rotinas", key="btn_back_home_compos"):
            st.session_state.current_page = "home"
            st.rerun()
    with col_top_title:
        st.markdown(
            "<div style='font-size: 0.88rem; color: #64748b; padding-top: 6px;'>"
            "<b>Portal Contábil Monte Carlo</b> &nbsp;/&nbsp; "
            "<span style='color: #0b0b0b; font-weight: 600;'>Relacionamento de Itens (EFD Importador MXM)</span></div>",
            unsafe_allow_html=True,
        )

    st.markdown("## 🔗 Relacionamento de Itens & De-Para Fornecedor (EFD Importador MXM)")
    st.markdown(
        f"<p style='color: #475569; font-size: 1.0rem; margin-top: -6px; margin-bottom: 22px;'>"
        f"Execução completa em <b>1 clique</b>: atualiza a planilha <code>Estoque_Compos.xlsx</code>, "
        f"relaciona todos os itens pendentes no EFD Importador do MXM e envia o relatório em Excel a partir de "
        f"<b>{EMAIL_REMETENTE_PADRAO}</b> para <b>{EMAIL_FISCAL_PADRAO}</b>."
        f"</p>",
        unsafe_allow_html=True,
    )

    # Card Único de Execução em 1 Clique (zero inputs manuais)
    with st.container(border=True):
        c_info, c_action = st.columns([3.2, 1.8])
        with c_info:
            st.markdown(
                f"""
                <div style='padding: 4px 0;'>
                    <span style='font-weight: 700; color: #0b0b0b; font-size: 1.02rem;'>⚡ Automação Integrada Ponta a Ponta</span><br>
                    <span style='color: #475569; font-size: 0.88rem;'>
                        1️⃣ Atualiza consulta SQL (<code>Estoque_Compos.xlsx</code>) &nbsp;➔&nbsp;
                        2️⃣ Relaciona itens no MXM &nbsp;➔&nbsp;
                        3️⃣ Envia Excel (<code>{EMAIL_REMETENTE_PADRAO}</code> ➔ <b>{EMAIL_FISCAL_PADRAO}</b>)
                    </span>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with c_action:
            st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)
            executar_agora = st.button(
                "▶️ Executar Relacionamento de Itens",
                type="primary",
                use_container_width=True,
                key="btn_oneclick_compos",
            )

    # Execução em Segundo Plano ao Clicar
    if executar_agora:
        if not os.path.exists(ROBO_COMPOS_SCRIPT):
            st.error(f"Script da automação não encontrado em: `{ROBO_COMPOS_SCRIPT}`")
        else:
            progress_bar = st.progress(0.04)
            status_box = st.empty()
            status_box.markdown("**⏳ Em execução:** Inicializando automação de Relacionamento de Itens...")

            with tempfile.NamedTemporaryFile(delete=False, suffix=".json") as tmp_jf:
                json_result_path = tmp_jf.name

            env = os.environ.copy()
            env["PYTHONUTF8"] = "1"
            env["PYTHONUNBUFFERED"] = "1"

            cur_pct = 0.04
            last_lines = []
            try:
                proc = subprocess.Popen(
                    [sys.executable, ROBO_COMPOS_SCRIPT, "--json-result", json_result_path],
                    cwd=COMPOS_DIR,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    env=env,
                )
                for raw_line in proc.stdout:
                    line = raw_line.strip()
                    if not line:
                        continue
                    last_lines.append(line)
                    new_pct, label_msg = _estimate_progress_from_log_line(line, cur_pct)
                    cur_pct = new_pct
                    progress_bar.progress(min(max(cur_pct, 0.0), 1.0))
                    if label_msg:
                        status_box.markdown(f"**⏳ Em execução:** {label_msg}")

                ret_code = proc.wait()
                progress_bar.progress(1.0)

                payload = None
                if os.path.exists(json_result_path) and os.path.getsize(json_result_path) > 0:
                    try:
                        with open(json_result_path, "r", encoding="utf-8") as jf:
                            payload = json.load(jf)
                    except Exception:
                        payload = None

                if not payload:
                    # Extrai eventual mensagem de erro das últimas linhas do log
                    err_lines = [ln for ln in last_lines if "[-]" in ln or "ERRO" in ln.upper()]
                    err_detail = " | ".join(err_lines[-3:]) if err_lines else (last_lines[-1] if last_lines else f"Código de saída {ret_code}")
                    payload = {
                        "status": "error" if ret_code != 0 else "success",
                        "executed_at": datetime.now().strftime("%d/%m/%Y às %H:%M:%S"),
                        "report_path": "",
                        "summary": [],
                        "details": [],
                        "email_sent": False,
                        "email_sender": EMAIL_REMETENTE_PADRAO,
                        "email_recipient": EMAIL_FISCAL_PADRAO,
                        "email_message": "O e-mail não foi enviado porque a execução encerrou antes da geração do relatório.",
                        "error_message": err_detail,
                    }

                st.session_state["compos_last_execution"] = payload
            except Exception as ex:
                st.session_state["compos_last_execution"] = {
                    "status": "error",
                    "executed_at": datetime.now().strftime("%d/%m/%Y às %H:%M:%S"),
                    "report_path": "",
                    "summary": [],
                    "details": [],
                    "email_sent": False,
                    "email_sender": EMAIL_REMETENTE_PADRAO,
                    "email_recipient": EMAIL_FISCAL_PADRAO,
                    "email_message": "Execução interrompida por erro técnico.",
                    "error_message": str(ex),
                }
            finally:
                progress_bar.empty()
                status_box.empty()
                if os.path.exists(json_result_path):
                    try:
                        os.unlink(json_result_path)
                    except Exception:
                        pass

    # Exibição do Resultado da Execução Atual (ou Último Relatório Salvo)
    payload = st.session_state.get("compos_last_execution")

    if not payload:
        st.markdown(
            f"""
            <div class="custom-card" style="text-align: center; padding: 36px 24px; margin-top: 10px;">
                <div style="font-size: 2.2rem; margin-bottom: 10px;">🔗</div>
                <h4 style="margin-bottom: 6px; color: #0b0b0b;">Pronto para Execução em 1 Clique</h4>
                <p style="color: #64748b; font-size: 0.94rem; max-width: 640px; margin: 0 auto;">
                    Clique em <b>Executar Relacionamento de Itens</b> acima para iniciar o robô em segundo plano.
                    Ao concluir, o resumo aparecerá nesta tela e a planilha Excel completa será enviada automaticamente para
                    <b>{EMAIL_FISCAL_PADRAO}</b>.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # Histórico rápido do último relatório disponível na pasta (discreto e opcional)
        existing_reports = sorted(
            glob.glob(os.path.join(COMPOS_DIR, "Relatorio_MXM_Relacionamento_*.xlsx")),
            reverse=True,
        )
        if existing_reports:
            latest_rep = existing_reports[0]
            with st.expander(f"📂 Consultar último relatório salvo ({os.path.basename(latest_rep)})"):
                sum_rows, det_rows, raw_b = _load_existing_report_cached(latest_rep, os.path.getmtime(latest_rep))
                if sum_rows:
                    st.dataframe(pd.DataFrame(sum_rows), use_container_width=True, hide_index=True)
                if det_rows:
                    st.dataframe(pd.DataFrame(det_rows), use_container_width=True, hide_index=True)
                if raw_b:
                    st.download_button(
                        f"📥 Baixar {os.path.basename(latest_rep)}",
                        data=raw_b,
                        file_name=os.path.basename(latest_rep),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
        return

    # Renderização do Relatório da Execução
    st.markdown("---")
    rep_path = payload.get("report_path") or ""
    summary_list = payload.get("summary") or []
    details_list = payload.get("details") or []
    dest_email = payload.get("email_recipient", EMAIL_FISCAL_PADRAO)
    sender_email = payload.get("email_sender", EMAIL_REMETENTE_PADRAO)

    if rep_path and os.path.exists(rep_path):
        with open(rep_path, "rb") as rf:
            excel_bytes = rf.read()
        dl_name = os.path.basename(rep_path)
    else:
        excel_bytes = _build_excel_bytes_from_payload(summary_list, details_list)
        dl_name = f"Relatorio_MXM_Relacionamento_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    col_h1, col_h2 = st.columns([3.2, 1.3])
    with col_h1:
        st.markdown("### 📊 Resultado do Relacionamento de Itens (EFD MXM)")
        st.caption(f"Concluído em {payload.get('executed_at', '-')}")
    with col_h2:
        st.download_button(
            "📥 Baixar Planilha Excel (.xlsx)",
            data=excel_bytes,
            file_name=dl_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    # Status de erro fatal (ex: planilha aberta no Excel ou falha de login)
    if payload.get("status") == "error":
        st.error(
            f"⚠️ **A execução encontrou um impedimento:** {payload.get('error_message', 'Falha durante o processamento.')}"
        )

    # Status do envio automático de e-mail corporativo para Dpto.Fiscal@montecarlo.com.br
    if payload.get("email_sent"):
        st.success(
            f"📧 **E-mail enviado automaticamente de `{sender_email}` para `{dest_email}`** com o relatório Excel em anexo!"
        )
    else:
        st.warning(
            f"📧 **Status do envio de e-mail (`{sender_email}` ➔ `{dest_email}`):** {payload.get('email_message', '')}"
        )

    # KPIs de Resumo
    metrics_map = {str(m.get("Métrica", "")): m.get("Valor", 0) for m in summary_list}
    if metrics_map:
        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("Páginas Processadas", f"{metrics_map.get('Páginas Processadas', 0)}")
        k2.metric("Mapeados com Sucesso", f"{metrics_map.get('Itens Mapeados com Sucesso', 0)}")
        k3.metric("Já Relacionados", f"{metrics_map.get('Itens Já Relacionados no ERP', 0)}")
        k4.metric("Não Encontrados no Excel", f"{metrics_map.get('Itens Não Encontrados no Excel', 0)}")
        k5.metric("Erros", f"{metrics_map.get('Erros no Processamento', 0)}")

    # Tabela detalhada dos itens processados
    st.markdown("#### 📋 Detalhamento dos Itens Processados")
    if details_list:
        df_det_show = pd.DataFrame(details_list)
        filtro_st = st.radio(
            "Filtrar visualização:",
            options=["Todos", "Mapeados com Sucesso", "Não Encontrados no Excel", "Erros"],
            horizontal=True,
            key="compos_filter_result_radio",
        )
        if filtro_st == "Mapeados com Sucesso":
            df_det_show = df_det_show[df_det_show["Status"] == "Mapeado com Sucesso"]
        elif filtro_st == "Não Encontrados no Excel":
            df_det_show = df_det_show[df_det_show["Status"] == "Não Encontrado no Excel"]
        elif filtro_st == "Erros":
            df_det_show = df_det_show[df_det_show["Status"].astype(str).str.contains("Erro", case=False, na=False)]

        st.dataframe(df_det_show, use_container_width=True, hide_index=True)
    elif payload.get("status") != "error":
        st.info("Nenhum item pendente de relacionamento foi encontrado no grid do MXM nesta execução.")
