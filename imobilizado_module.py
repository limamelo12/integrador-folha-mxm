import io
import os
import sys
from datetime import datetime
import pandas as pd
import streamlit as st

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
IMOB_DIR = os.path.join(BASE_DIR, "Cadastro Imobilizado")

if IMOB_DIR not in sys.path and os.path.exists(IMOB_DIR):
    sys.path.insert(0, IMOB_DIR)

NOMES_MESES = {
    1: "Janeiro",
    2: "Fevereiro",
    3: "Março",
    4: "Abril",
    5: "Maio",
    6: "Junho",
    7: "Julho",
    8: "Agosto",
    9: "Setembro",
    10: "Outubro",
    11: "Novembro",
    12: "Dezembro",
}

EMPRESAS_OPCOES = {
    "0001": "0001 - MC Via Parque Comércio de Relógios Ltda",
    "0002": "0002 - Jasper Forest Participações Ltda",
    "0003": "0003 - MC Indústria de Joias Ltda",
}


def _gerar_opcoes_competencia():
    """Gera lista de meses recentes/atuais (MM/AAAA) ordenada do mais recente para os anteriores."""
    hoje = datetime.now()
    ano_ref = hoje.year
    mes_ref = hoje.month

    opcoes = []
    # Inclui mês atual e últimos 14 meses (padrão: mês anterior ao fechamento atual vem pré-selecionado)
    y, m = ano_ref, mes_ref
    for _ in range(15):
        opcoes.append(f"{m:02d}/{y}")
        m -= 1
        if m == 0:
            m = 12
            y -= 1
    return opcoes


def _gerar_excel_relatorio_bytes(report: dict) -> bytes:
    buf = io.BytesIO()
    cadastrados = report.get("cadastrados") or []
    problemas = report.get("problemas") or []
    ja_cadastrados = report.get("ja_cadastrados") or []

    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame(
            cadastrados or [{"Resultado": "Nenhum novo item cadastrado nesta execução."}]
        ).to_excel(writer, index=False, sheet_name="Itens_Cadastrados")

        pd.DataFrame(
            problemas or [{"Resultado": "Nenhum problema ou pendência identificado."}]
        ).to_excel(writer, index=False, sheet_name="Problemas_Diagnostico")

        if ja_cadastrados:
            pd.DataFrame(ja_cadastrados).to_excel(
                writer, index=False, sheet_name="Ja_Cadastrados_35975"
            )
    return buf.getvalue()


def render_ativo_imobilizado():
    # Barra superior de retorno ao Hub
    col_top_back, col_top_title = st.columns([1.5, 4])
    with col_top_back:
        if st.button("⬅ Hub de Rotinas", key="btn_back_home_ativo"):
            st.session_state.current_page = "home"
            st.rerun()
    with col_top_title:
        st.markdown(
            "<div style='font-size: 0.88rem; color: #64748b; padding-top: 6px;'>"
            "<b>Portal Contábil Monte Carlo</b> &nbsp;/&nbsp; "
            "<span style='color: #0b0b0b; font-weight: 600;'>Ativo Imobilizado</span></div>",
            unsafe_allow_html=True,
        )

    st.markdown("## 🏭 Cadastro Automático do Ativo Imobilizado")
    st.markdown(
        "<p style='color: #475569; font-size: 1.0rem; margin-top: -6px; margin-bottom: 22px;'>"
        "Selecione apenas a <b>Empresa</b> e o <b>Mês</b> de competência. A automação consulta o Razão no MXM, "
        "localiza as notas fiscais no NF-Stock, realiza o cadastro na rotina <b>2056</b> e emite o relatório final."
        "</p>",
        unsafe_allow_html=True,
    )

    # Painel único e limpo: APENAS Empresa + Mês + Botão Executar
    opcoes_mes = _gerar_opcoes_competencia()
    default_mes_idx = 1 if len(opcoes_mes) > 1 else 0  # Mês anterior ao atual por padrão

    with st.container(border=True):
        col_emp, col_mes, col_btn = st.columns([2.2, 1.6, 1.5])

        with col_emp:
            empresa_sel = st.selectbox(
                "Empresa",
                options=list(EMPRESAS_OPCOES.keys()),
                format_func=lambda k: EMPRESAS_OPCOES[k],
                key="imob_unica_empresa",
            )

        with col_mes:
            mes_sel = st.selectbox(
                "Mês de Consulta do Razão",
                options=opcoes_mes,
                index=default_mes_idx,
                format_func=lambda ma: f"{ma} — {NOMES_MESES[int(ma.split('/')[0])]}/{ma.split('/')[1]}",
                key="imob_unico_mes",
            )

        with col_btn:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            executar_click = st.button(
                "▶️ Consultar e Cadastrar",
                type="primary",
                use_container_width=True,
                key="btn_executar_imob_unico",
            )

    report_state_key = f"imob_exec_report_{empresa_sel}_{mes_sel}"

    # Disparo autônomo da automação
    if executar_click:
        progress_bar = st.progress(0.0)
        status_box = st.empty()

        def _update_progress(pct: float, msg: str):
            progress_bar.progress(min(max(float(pct), 0.0), 1.0))
            status_box.markdown(f"**⏳ Em execução:** {msg}")

        try:
            from core.orchestrator import ImobilizadoOrchestrator

            orch = ImobilizadoOrchestrator(
                progress_callback=_update_progress,
                log_callback=lambda _: None,
            )
            resultado = orch.run_by_company_and_month(empresa=empresa_sel, mes_ano=mes_sel)
            st.session_state[report_state_key] = resultado
        except ImportError as ie:
            st.session_state[report_state_key] = {
                "status": "env_error",
                "message": "Ambiente sem Playwright instalado.",
                "empresa": empresa_sel,
                "competencia": mes_sel,
                "cadastrados": [],
                "ja_cadastrados": [],
                "problemas": [
                    {
                        "Empresa": empresa_sel,
                        "Competência": mes_sel,
                        "Conta Contábil": "-",
                        "NF / Documento": "-",
                        "Valor Razão (R$)": 0.0,
                        "Etapa": "Ambiente de Execução",
                        "Motivo do Problema": (
                            f"A biblioteca de automação do navegador (Playwright) não está disponível neste servidor ({ie}). "
                            "Execute o portal localmente na máquina corporativa."
                        ),
                    }
                ],
                "executado_em": datetime.now().strftime("%d/%m/%Y às %H:%M:%S"),
            }
        except Exception as ex:
            st.session_state[report_state_key] = {
                "status": "fatal_error",
                "message": str(ex),
                "empresa": empresa_sel,
                "competencia": mes_sel,
                "cadastrados": [],
                "ja_cadastrados": [],
                "problemas": [
                    {
                        "Empresa": empresa_sel,
                        "Competência": mes_sel,
                        "Conta Contábil": "-",
                        "NF / Documento": "-",
                        "Valor Razão (R$)": 0.0,
                        "Etapa": "Execução Geral da Automação",
                        "Motivo do Problema": f"Ocorreu uma falha inesperada durante a execução: {ex}",
                    }
                ],
                "executado_em": datetime.now().strftime("%d/%m/%Y às %H:%M:%S"),
            }
        finally:
            progress_bar.empty()
            status_box.empty()

    # Exibição do Relatório Final
    report = st.session_state.get(report_state_key)
    if not report:
        st.markdown(
            """
            <div class="custom-card" style="text-align: center; padding: 38px 24px; margin-top: 10px;">
                <div style="font-size: 2.2rem; margin-bottom: 10px;">🏭</div>
                <h4 style="margin-bottom: 6px; color: #0b0b0b;">Pronto para Execução Automática</h4>
                <p style="color: #64748b; font-size: 0.94rem; max-width: 620px; margin: 0 auto;">
                    Selecione a <b>Empresa</b> e o <b>Mês</b> desejado acima e clique em <b>Consultar e Cadastrar</b>.
                    Ao finalizar, o relatório completo dos itens cadastrados e o diagnóstico de eventuais pendências serão exibidos aqui.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        return

    cadastrados = report.get("cadastrados") or []
    problemas = report.get("problemas") or []
    ja_cadastrados = report.get("ja_cadastrados") or []
    vl_total_cad = sum(float(i.get("Valor Cadastrado (R$)", 0.0)) for i in cadastrados)

    st.markdown("---")
    col_hdr1, col_hdr2 = st.columns([3, 1.3])
    with col_hdr1:
        st.markdown(
            f"### 📊 Relatório da Execução — Empresa `{empresa_sel}` | Competência `{mes_sel}`"
        )
        st.caption(f"Processado em {report.get('executado_em', '-')}")
    with col_hdr2:
        excel_bytes = _gerar_excel_relatorio_bytes(report)
        st.download_button(
            "📥 Baixar Relatório (.xlsx)",
            data=excel_bytes,
            file_name=f"Relatorio_Imobilizado_Empresa_{empresa_sel}_{mes_sel.replace('/', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    # Indicadores de Resumo
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Itens Cadastrados (2056)", f"{len(cadastrados)}")
    m2.metric("Valor Total Cadastrado", f"R$ {vl_total_cad:,.2f}")
    m3.metric("Já Cadastrados no Mês", f"{len(ja_cadastrados)}")
    m4.metric(
        "Problemas / Pendências",
        f"{len(problemas)}",
        delta="Atenção Necessária" if len(problemas) > 0 else "Sem Erros",
        delta_color="inverse" if len(problemas) > 0 else "normal",
    )

    # 1. Tabela do que foi cadastrado
    st.markdown("#### ✅ Itens Cadastrados no Ativo Imobilizado (`Rotina 2056`)")
    if cadastrados:
        df_cad = pd.DataFrame(cadastrados)
        st.dataframe(
            df_cad,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Valor Cadastrado (R$)": st.column_config.NumberColumn("Valor Cadastrado (R$)", format="R$ %.2f"),
                "Qtd": st.column_config.NumberColumn("Qtd", format="%d"),
                "Descrição (DANFE)": st.column_config.TextColumn("Descrição (DANFE)", width="large"),
            },
        )
    elif report.get("status") == "empty":
        st.info(report.get("message", "Nenhuma aquisição encontrada no Razão para este mês."))
    else:
        st.info("Nenhum novo item foi gravado nesta execução.")

    # 2. Notas já cadastradas anteriormente (quando houver, para transparência)
    if ja_cadastrados:
        st.markdown("#### ℹ️ Notas Já Cadastradas Anteriormente (`Rotina 35975`)")
        st.dataframe(
            pd.DataFrame(ja_cadastrados),
            use_container_width=True,
            hide_index=True,
            column_config={
                "Valor Razão (R$)": st.column_config.NumberColumn("Valor Razão (R$)", format="R$ %.2f"),
            },
        )

    # 3. Diagnóstico específico de problemas (especificando o porquê)
    st.markdown("#### ⚠️ Ocorrências e Problemas Identificados")
    if problemas:
        st.error(
            f"Foram identificados **{len(problemas)} problema(s)** que impediram o cadastro automático. "
            "Confira abaixo o motivo específico de cada ocorrência:"
        )
        df_prob = pd.DataFrame(problemas)
        st.dataframe(
            df_prob,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Valor Razão (R$)": st.column_config.NumberColumn("Valor Razão (R$)", format="R$ %.2f"),
                "Etapa": st.column_config.TextColumn("Etapa da Falha", width="medium"),
                "Motivo do Problema": st.column_config.TextColumn("Motivo Detalhado / Porquê", width="large"),
            },
        )
    else:
        st.success("✅ Nenhum problema ou erro identificado nesta execução.")
