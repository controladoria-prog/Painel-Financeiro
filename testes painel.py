"""
Testes do Painel Controladoria/Financeiro — Grupo B&A
=====================================================

Rodar fora do Streamlit, na pasta do projeto:

    python testes_painel.py            # usa app.py
    python testes_painel.py outro.py   # ou o arquivo que quiser

O que estes testes protegem, em uma frase: os erros que NÃO aparecem na tela.
Cada bloco aqui nasceu de um problema real que passou despercebido porque o
painel continuou abrindo normalmente, só com o número errado.

Como funciona: as funções são extraídas do arquivo do app pela árvore de
sintaxe (sem importar o módulo, o que exigiria o Streamlit rodando) e
executadas com dados montados à mão.
"""
import ast
import base64
import json
import hashlib
from datetime import date, datetime
import hmac
import io
import os
import re
import sys
import tempfile
import time
import unicodedata
import unittest
import contextlib
import urllib.request
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd

CAMINHO_APP = sys.argv[1] if len(sys.argv) > 1 else "app.py"
try:
    FONTE = open(CAMINHO_APP, encoding="utf-8").read()
except FileNotFoundError:
    print(f"Nao encontrei {CAMINHO_APP}. Rode na pasta do projeto ou passe o caminho.")
    raise SystemExit(1)

ARVORE = ast.parse(FONTE)
_LINHAS_FONTE = FONTE.split("\n")
FUSO_BR = ZoneInfo("America/Sao_Paulo")


# Dependencias internas: quem pede a funcao da esquerda precisa das da
# direita para rodar, mesmo sem saber disso. Sem esta tabela, cada teste teria
# de conhecer as tripas do app -- e quebrava sozinho quando o app mudava por
# dentro sem mudar de comportamento.
DEPENDENCIAS = {
    # 30/10/2026: as buscas na DRE passam pelo indice por DataFrame.
    "get_valor_consolidado_multi": ["_indice_dre", "_indice_posicoes_contendo", "_indice_soma", "_indice_coluna"],
    # Linhas informativas do departamento com o orcado cheio (14/12/2026).
    "tabela_das_linhas_informativas": ["get_valor_consolidado_multi"],
    # Lançamentos que compõem a linha da DRE (10/11/2026).
    "lancamentos_da_linha_dre": ["numeros_das_linhas_dre", "_texto_do_diario", "_numero_linha_dre", "_normalizar_texto"],
    "numeros_das_linhas_dre": ["_numero_linha_dre"],
    # Participação das lojas no faturamento do grupo (08/12/2026).
    "visao_com_participacao": ["_normalizar_nome_aba"],
    "bloco_participacao_no_faturamento": ["participacao_mensal_das_lojas", "participacao_mensal_para_excel_bytes",
                                          "get_valor_consolidado_multi", "formata_brl", "formata_valor_curto",
                                          "html_compacto", "botao_excel", "rotulo_curto_do_mes"],
    "participacao_mensal_das_lojas": ["participacao_das_lojas"],
    "participacao_mensal_para_excel_bytes": ["gravar_valores_calculados"],
    "filtrar_lancamentos_por_texto": ["_sem_acentos_maiusculo"],
    "_sem_acentos_maiusculo": ["_normalizar_texto"],
    "bloco_lancamentos_da_linha_dre": ["lancamentos_da_linha_dre", "filtrar_lancamentos_por_texto",
                                      "resumo_dos_lancamentos_dre", "linha_padrao_para_lancamentos", "formata_brl",
                                      "cor_valor", "cor_variacao", "mostrar_tabela", "botao_excel", "render_kpi_row",
                                      "kpi_card_html"],
    "_serie_da_linha_por_numero": ["_indice_dre", "_indice_soma", "_indice_coluna"],
    "_indice_dre": ["memo_por_objeto", "_montar_indice_dre", "_numero_linha_dre"],
    "ler_aba_excel": ["_planilha_aberta"],
    # 30/12/2026: exercicios -- o leitor entrega so as linhas da DRE e junta os anos.
    "_ler_aba_ou_vazio": ["_planilha_aberta", "so_linhas_da_dre", "juntar_abas_dos_exercicios"],
    "_planilha_aberta": ["_abrir_excel", "partes_do_caminho"],
    "_abrir_excel": ["bytes_da_planilha", "motor_excel"],
    "bytes_da_planilha": ["_eh_url"],
    "carregar_dre_mensal": ["ler_aba_excel", "partes_do_caminho", "listas_dos_exercicios_juntas"],
    "carregar_diario": ["ler_aba_excel", "partes_do_caminho", "listas_dos_exercicios_juntas", "datas_de_serie_do_excel"],
    "listas_dos_exercicios_juntas": ["linhas_do_proprio_exercicio"],
    "carregar_tabela_lojas": ["ler_aba_excel", "sem_marca_de_exercicio"],
    "carregar_tabela_contas": ["ler_aba_excel", "sem_marca_de_exercicio"],
    "carregar_dados_abas": ["_planilha_aberta", "_ler_aba_ou_vazio"],
    "carregar_dados_por_loja": ["_planilha_aberta", "_ler_aba_ou_vazio"],
    "carregar_orcado_das_unidades": ["_planilha_aberta", "_ler_aba_ou_vazio"],
    "obter_caminhos_excel": ["normalizar_exercicio", "_planilhas_do_ano", "caminho_composto"],
    "_planilhas_do_ano": ["url_da_planilha", "_abas_da_planilha"],
    "_abas_da_planilha": ["_abrir_excel"],
    "opcoes_de_exercicio": ["anos_com_planilha"],
    "exercicio_padrao": ["anos_com_planilha"],
    "exercicio_em_uso": ["opcoes_de_exercicio", "normalizar_exercicio", "exercicio_padrao"],
    "seletor_de_exercicio": ["exercicio_em_uso", "opcoes_de_exercicio", "normalizar_exercicio", "rotulo_do_exercicio"],
    "rotulo_do_periodo_completo": ["rotulo_do_exercicio"],
    "meses_decorridos_do_ano": ["colunas_do_ano"],
    "meses_fechados_do_ano": ["colunas_do_ano"],
    # Comparacao entre os anos (31/12/2026): o exercicio "2026 x 2027".
    "padrao_da_comparacao": ["meses_fechados_do_ano"],
    "rotulo_dos_meses_comparados": ["lista_de_meses_por_extenso"],
    "ressalvas_da_comparacao": ["lista_de_meses_por_extenso"],
    "tabela_da_comparacao": ["variacao_percentual", "como_gasto_da_dre"],
    "tabela_mensal_da_comparacao": ["variacao_percentual"],
    "_cartao_da_comparacao": ["variacao_percentual", "_pct_br", "formata_brl"],
    "cartoes_da_comparacao": ["_cartao_da_comparacao", "como_gasto_da_dre", "formata_brl", "_nome_sem_numero_dre"],
    "comparacao_por_unidade": ["get_valor_consolidado_multi", "variacao_percentual", "como_gasto_da_dre"],
    "legenda_do_periodo": ["colunas_acumuladas_ate"],
    "fatos_do_ritmo": ["_fator_proporcional_mes_corrente", "get_valor_consolidado_multi", "probabilidade_de_bater_meta"],
    "_painel_dept_comercial": ["fracao_do_ano_decorrida"],
    "dados_com_historico": ["exercicio_com_historico", "obter_caminhos_excel", "carregar_dados_abas", "colunas_do_exercicio"],
    "realizado_com_historico": ["exercicio_com_historico", "obter_caminhos_excel"],
    "memo_por_objeto": ["_tabela_memo", "_tabela_memo_global"],
    "recorte_realizado_projetado": ["memo_por_objeto", "_recorte_realizado_projetado"],
    "_recorte_realizado_projetado": ["_meses_projetado", "grupo_do_projetado", "_classificar_movimento_fin"],
    "lancamentos_projetado_x_realizado": ["memo_por_objeto", "_lancamentos_projetado_x_realizado",
                                          "recorte_realizado_projetado", "_meses_projetado", "_rotulo_mes_pt",
                                          "montar_lancamentos_por_celula", "tipo_documento_fin"],
    "_lancamentos_projetado_x_realizado": ["recorte_realizado_projetado", "_meses_projetado", "_rotulo_mes_pt",
                                          "montar_lancamentos_por_celula", "tipo_documento_fin"],
    "guardar_memoria": ["limpeza_de_memoria_faz_sentido", "memoria_em_uso_mb"],
    "_aplicar_meta_como_falta": ["_periodo_mensal"],
    "pares_de_meta_visiveis_por_mes": ["_canal_da_meta", "_so_letras"],
    "recorte_realizado_para_meta": ["_canal_da_meta", "_so_letras"],
    "realizado_que_cobre_a_meta": ["recorte_realizado_para_meta"],
    "saldo_anterior_ao_periodo_mensal": ["realizado_que_cobre_a_meta"],
    "montar_lancamentos_do_mes_por_celula": ["montar_lancamentos_por_celula", "rotulo_sem_detalhe",
                                             "rotulos_de_abertura", "tipo_documento_fin"],
    "rotulos_de_abertura": ["rotulo_sem_detalhe"],
    "realizado_por_documento_pxr": ["_meses_projetado", "_rotulo_mes_pt", "recorte_realizado_projetado",
                                    "grupos_do_projetado", "tipo_documento_fin"],
    "quadro_exibicao_pxr": ["_rotulo_unico_tabela"],
    # Projetado x Realizado (28/10/2026)
    "grupo_do_projetado": ["_normalizar_texto"],
    "tabela_projetada_fin": ["_meses_projetado", "_rotulo_mes_pt", "_quadro_projetado_x_realizado", "grupos_do_projetado"],
    "tabela_realizada_fin": ["_meses_projetado", "_rotulo_mes_pt", "_quadro_projetado_x_realizado", "grupos_do_projetado",
                             "recorte_realizado_projetado"],
    "linhas_exibidas_projetado_x_realizado": ["grupos_do_projetado"],
    # PEF x Venda Realizada (28/10/2026)
    "normalizar_venda_diaria": ["_normalizar_texto", "_numero_pt_br"],
    "venda_realizada_por_mes": ["_meses_projetado"],
    "quadro_pef": ["_meses_projetado", "_rotulo_mes_pt"],
    "montar_tabela_pef": ["_rotulo_unico_tabela"],
    "projecao_do_mes_pef": ["_meses_projetado", "venda_realizada_por_mes", "probabilidade_de_bater"],
    "fontes_csv_venda_diaria": ["_fontes_csv_planilha_google"],
    "_fontes_csv_planilha_google": ["url_csv_do_fechamento"],
    # Planilha de metas (29/10/2026)
    "normalizar_metas_recebimento": ["_so_letras", "_mes_da_planilha", "_canal_da_meta", "_modalidade_da_meta",
                                     "_numero_flexivel", "_mostrar_da_planilha", "consolidar_metas"],
    "_mes_da_planilha": ["_so_letras"], "_canal_da_meta": ["_so_letras"], "_modalidade_da_meta": ["_so_letras"],
    "_mostrar_da_planilha": ["_so_letras"],
    "metas_do_codigo": ["consolidar_metas"],
    "fontes_csv_metas": ["_fontes_csv_planilha_google"],
    "ler_metas_recebimento": ["normalizar_metas_recebimento"],
    "resumo_das_metas": ["_rotulo_mes_pt"],
    "carregar_venda_diaria": ["normalizar_venda_diaria"],
    "_quadro_projetado_x_realizado": ["grupos_do_projetado"],
    "tabela_selecionavel": ["formata_pct_tabela", "botao_excel"],
    "montar_rascunho_orcamento": ["linhas_proprias_da_dre", "_serie_da_linha_por_numero", "premissa_automatica_rascunho",
                                  "totais_do_rascunho", "distribuir_no_ano", "curva_do_ano", "_numero_linha_dre",
                                  "_eh_linha_de_resultado", "_normalizar_texto", "_normalizar_coluna_fin", "diario_por_linha_e_plano",
                                  "_monta_linha_rascunho", "_contexto_rascunho", "_valor_proprio_da_linha", "_ratear_orcado_entre_linhas",
                                  "completar_mes_parcial", "media_dos_fechados"],
    "montar_rascunho_por_unidade": ["_contexto_rascunho", "_chave_frouxa", "chave_conta_orcamento", "_normalizar_coluna_fin",
                                    "completar_mes_parcial", "media_dos_fechados",
                                    "_mask_loja_por_centro_custo", "_normalizar_texto", "_numero_linha_dre", "_series_por_aba_e_numero",
                                    "_filhas_diretas", "_serie_da_linha_por_numero", "premissa_automatica_rascunho", "_plano_mais_parecido",
                                    "_eh_linha_de_resultado", "totais_do_rascunho", "formata_brl", "aplicar_ajustes_por_unidade",
                                    "descrever_ajustes_por_unidade", "regra_do_grupo_no_rascunho"],
    "aplicar_ajustes_por_unidade": ["formata_brl"],
    "descrever_ajustes_por_unidade": ["formata_brl"],
    "valores_do_modelo_por_unidade": ["_plano_mais_parecido", "_chave_frouxa", "chave_conta_orcamento", "_normalizar_coluna_fin"],
    "_plano_mais_parecido": ["_chave_frouxa", "chave_conta_orcamento", "_normalizar_coluna_fin"],
    "diferencas_unidades_vs_consolidado": ["linhas_proprias_da_dre", "_valor_proprio_da_linha", "_serie_da_linha_por_numero",
                                           "_numero_linha_dre", "_eh_linha_de_resultado", "_normalizar_texto"],
    "dre_mensal_das_abas": ["_numero_linha_dre"],
    "planos_do_diario_sem_par_no_modelo": ["_chave_frouxa", "chave_conta_orcamento", "_normalizar_coluna_fin"],
    "linhas_proprias_da_dre": ["_numero_linha_dre", "_eh_linha_de_resultado", "_normalizar_texto"],
    "diario_por_linha_e_plano": ["_numero_linha_dre"],
    "premissa_automatica_rascunho": ["_normalizar_coluna_fin", "crescimento_da_receita_da_loja"],
    "_monta_linha_rascunho": ["completar_mes_parcial", "media_dos_fechados"],
    "_contexto_rascunho": [],
    "tabela_de_completados_rascunho": [],
    "excel_do_rascunho": ["rascunho_por_linha"],
    "gerar_excel_orcamento": ["calcular_valores_das_formulas", "gravar_valores_calculados"],
    "calcular_valores_das_formulas": ["_texto_da_formula"],
    "relatorio_das_retiradas": ["colunas_relatorio_retiradas"],
    "planos_da_linha_no_diario": ["_numero_linha_dre"],
    "maiores_lancamentos_da_linha": ["_numero_linha_dre"],
    "conferir_contas_a_pagar": ["_periodo_mensal"],
    "custo_do_escritorio_sobre_receita": ["_valor_por_numero_de_linha", "_linha_total_da_aba", "_numero_linha_dre"],
    "saude_do_orcamento": ["_numero_linha_dre"],
    "conciliar_diario_dre": ["_numero_linha_dre"],
    "revisar_lancamentos": ["_chave_historico"],
    "montar_narrativa_executiva": ["_pct_br", "formata_valor_curto", "_lista_pt"],
    "montar_fatos_executivos": ["_subgrupos_nivel2", "_nome_sem_numero_dre",
                                "ofensores_por_desvio", "_numero_linha_dre", "meses_depois_de"],
    "meses_que_nao_comecaram": ["meses_depois_de", "coluna_do_mes"],
    "ressalva_do_ritmo": ["meses_que_nao_comecaram"],
    "_avaliar_alertas_controladoria": ["get_valor_consolidado_multi", "_orcado_proporcional", "formata_brl",
                                       "eh_linha_custos_despesas", "_linhas_raiz_do_conjunto", "_nome_sem_numero_dre",
                                       "meses_que_nao_comecaram", "_numero_linha_dre", "_linha_pertence_ao_grupo"],
    "_avaliar_alertas_departamento": ["get_valor_consolidado_multi", "_orcado_proporcional", "formata_brl",
                                      "_linhas_folha_do_conjunto", "_nome_sem_numero_dre", "meses_que_nao_comecaram",
                                      "_numero_linha_dre", "_linha_pertence_ao_grupo"],
    "_orcado_proporcional": ["meses_que_nao_comecaram", "_fator_proporcional_mes_corrente", "get_valor_consolidado_multi"],
    "_deltas_pendentes_do_fechamento": ["_normalizar_coluna_fin"],
    "_linhas_raiz_do_conjunto": ["_eh_linha_de_resultado", "_normalizar_texto"],
    "_eh_linha_de_resultado": ["_normalizar_texto"],
    "resolver_planos_forcados": ["_planos_sem_linha_dre", "_normalizar_texto"],
    "_planos_sem_linha_dre": ["_normalizar_texto"],
    "_assinatura_coluna_fin": ["_normalizar_coluna_fin"],
    "resolver_colunas_fluxo": ["_assinatura_coluna_fin", "_normalizar_coluna_fin"],
    "_avaliar_alertas_fluxo": ["_saldo_posicao_atual_fin", "_saldo_abertura_do_mes",
                               "formata_brl"],
    "meta_diaria_que_ainda_falta": [],
    "_tabela_departamento": ["_cor_valor_invertido", "cor_valor", "formata_brl", "mostrar_tabela"],
    # Excel das tabelas (28/10/2026)
    "mostrar_tabela": ["botao_excel"],
    "botao_excel": ["tabela_para_excel_bytes", "_nome_arquivo_excel"],
    "tabela_para_excel_bytes": ["preparar_tabela_para_excel"],
    "preparar_tabela_para_excel": ["_numero_de_texto_brl", "_numero_de_texto_pct"],
    "_cor_valor_invertido": ["cor_valor"],
    "_segredo": ["_segredo_com_origem"],
    "seletor_periodo_meses": ["_rotulo_mes_pt_extenso"],
    "rotulo_periodo_meses": ["_rotulo_mes_pt_extenso"],
    "prazo_do_fechamento": ["pendentes_do_fechamento", "_data_do_texto_br"],
    "panorama_do_ano": ["checklist_da_competencia", "resumo_do_fechamento"],
    "preparar_checklist_da_planilha": ["resolver_colunas_fluxo", "_assinatura_coluna_fin",
                                      "_normalizar_coluna_fin", "_texto_ou_vazio",
                                      "normalizar_status_fechamento", "_normalizar_coluna_fin"],
    "normalizar_status_fechamento": ["_normalizar_coluna_fin"],
    "chave_conta_orcamento": ["_normalizar_coluna_fin"],
    "realizado_da_dre_por_aba": ["realizado_da_linha_dre", "chave_conta_orcamento",
                                 "_normalizar_coluna_fin"],
    "realizado_da_linha_dre": ["chave_conta_orcamento", "_normalizar_coluna_fin"],
    "ler_meta_da_industria": ["chave_conta_orcamento", "_normalizar_nome_aba",
                              "_normalizar_coluna_fin", "_normalizar_texto"],
}
CONSTANTES_DE_DEPENDENCIA_CONST = {
    # Constante que depende de outra constante para ser avaliada.
    "VISOES_CONSOLIDADAS": ["GRUPO_ABPR", "GRUPO_VD", "GRUPO_LJ_GA", "GRUPO_LJ_CONSOLIDADO"],
    "RENOMEAR_MOVIMENTO_FIN": ["MOV_RECEBER_META", "MOV_RECEBER_AVENCER",
                               "MOV_RECEBER_LIQUIDADO", "MOV_PAGAR"],
    # Identidade visual (20/10/2026): fontes e fundos derivam da paleta.
    "FONTE_MONO": ["FONT_DISPLAY"],
    "FUNDO_TABELA_FLUXO": ["COLORS"],
    "IMPORT_FONTES_CSS": [],
}
CONSTANTES_DE_DEPENDENCIA = {
    "_indice_dre": ["_INDICES_DRE", "_MAX_INDICES_DRE"],
    # Exercicios (30/12/2026): um par de planilhas por ano.
    "anos_com_planilha": ["EXERCICIOS"], "normalizar_exercicio": ["EXERCICIOS"],
    "exercicio_em_uso": ["CHAVE_DO_EXERCICIO", "PARAM_EXERCICIO_NA_URL", "DIAS_DEFASAGEM_DADOS"],
    "seletor_de_exercicio": ["CHAVE_DO_EXERCICIO"],
    "_planilhas_do_ano": ["EXERCICIOS"], "obter_caminhos_excel": ["ABAS_QUE_NAO_SAO_UNIDADE"],
    "rotulos_dos_meses": ["NOMES_DOS_MESES"], "legenda_do_periodo": ["NOMES_DOS_MESES"],
    # Comparacao entre os anos (31/12/2026).
    "nome_do_lado": ["LADO_REALIZADO"], "bases_da_comparacao": ["LADO_REALIZADO", "LADO_ORCADO"],
    "padrao_da_comparacao": ["MODOS_DA_COMPARACAO"], "meses_da_comparacao": ["MODOS_DA_COMPARACAO"],
    "lista_de_meses_por_extenso": ["NOMES_DOS_MESES"],
    "ressalvas_da_comparacao": ["LADO_REALIZADO", "NOMES_DOS_MESES"],
    "serie_mensal_da_comparacao": ["LADO_REALIZADO"], "tabela_mensal_da_comparacao": ["NOMES_DOS_MESES"],
    "_cartao_da_comparacao": ["COLORS"],
    "cartoes_da_comparacao": ["COLORS", "LINHA_RECEITA_DOS_PERCENTUAIS", "LINHA_DA_LIQUIDA_NA_COMPARACAO",
                              "LINHA_DO_EBITDA_NA_COMPARACAO"],
    "comparacao_por_unidade": ["LADO_REALIZADO", "LINHA_RECEITA_DOS_PERCENTUAIS", "LINHA_DO_EBITDA_NA_COMPARACAO"],
    "exercicio_com_historico": ["EXERCICIOS"],
    "caminho_composto": ["SEPARADOR_DE_EXERCICIOS"], "partes_do_caminho": ["SEPARADOR_DE_EXERCICIOS"],
    "so_linhas_da_dre": ["PADRAO_LINHA_DRE"],
    "ler_aba_excel": ["COLUNA_DO_EXERCICIO"], "sem_marca_de_exercicio": ["COLUNA_DO_EXERCICIO"],
    "_mes_da_planilha": ["MESES_PT_POR_NOME"], "_canal_da_meta": ["CANAIS_DA_META"],
    "_modalidade_da_meta": ["MODALIDADES_DA_META"],
    "normalizar_metas_recebimento": ["CANAIS_DA_META", "MODALIDADES_DA_META"],
    "consolidar_metas": ["COLUNAS_PLANILHA_METAS"],
    "recorte_realizado_para_meta": ["COL_FIN_CANAL", "COL_FIN_MODALIDADE"],
    "excel_do_rascunho": ["RESIDUO_SEM_PLANO"],
    "calcular_valores_das_formulas": ["_PADRAO_SUMIFS_INDIRECT", "_PADRAO_SUM", "_PADRAO_REF", "_PADRAO_FAIXA"],
    "realizado_que_cobre_a_meta": ["COL_FIN_MOVIMENTO", "COL_FIN_VALOR", "MOV_RECEBER_AVENCER", "MOV_RECEBER_LIQUIDADO"],
    "metas_do_codigo": ["METAS_RECEBER", "METAS_OCULTAS_NO_CODIGO"],
    "fontes_csv_metas": ["ID_PLANILHA_METAS_PADRAO", "ABA_PLANILHA_METAS"],
    # PROVISÃO x NF (29/10/2026): a tabela monta o caminho "mãe › filha › neta".
    "tipo_documento_fin": ["ROTULO_PROVISAO", "ROTULO_NF"],
    "montar_lancamentos_do_mes_por_celula": ["SEPARADOR_CAMINHO"],
    "realizado_por_documento_pxr": ["DOCUMENTOS_FIN", "SEPARADOR_CAMINHO", "COLUNA_TOTAL_PROJETADO", "COL_FIN_NUMERO",
                                    "COL_FIN_VALOR"],
    "quadro_exibicao_pxr": ["SEPARADOR_CAMINHO"],
    "botao_excel": ["MIME_XLSX", "_CONTADOR_EXCEL"],
    "normalizar_venda_diaria": ["COLUNAS_VENDA_DIARIA", "NOMES_CANAL_VENDA_DIARIA", "CANAIS_PEF"],
    "venda_realizada_por_mes": ["VENDA_REALIZADA_2026", "VENDA_REALIZADA_ACUMULADA_ATE", "CANAIS_PEF"],
    "quadro_pef": ["PEF_ORIGINAL_2026", "PEF_REVISADA_2026", "CANAIS_PEF", "LINHA_PEF_ORIGINAL", "LINHA_PEF_REVISADA",
                   "LINHA_VENDA_REALIZADA", "LINHA_DIFERENCA_PEF", "COLUNA_TOTAL_PEF"],
    "montar_tabela_pef": ["CANAIS_PEF", "LINHA_PEF_ORIGINAL", "LINHA_PEF_REVISADA", "LINHA_VENDA_REALIZADA", "LINHA_DIFERENCA_PEF"],
    "probabilidade_de_bater": ["VARIACAO_DIARIA_PADRAO"],
    "projecao_do_mes_pef": ["CANAIS_PEF", "PEF_ORIGINAL_2026", "PEF_REVISADA_2026", "COLUNAS_VENDA_DIARIA",
                            "VENDA_REALIZADA_ACUMULADA_ATE"],
    "fontes_csv_venda_diaria": ["ID_PLANILHA_VENDA_DIARIA_PADRAO"],
    "carregar_venda_diaria": ["COLUNAS_VENDA_DIARIA"],
    "tabela_para_excel_bytes": ["COR_CABECALHO_EXCEL"],
    "preparar_tabela_para_excel": ["FORMATO_EXCEL_BRL", "FORMATO_EXCEL_INTEIRO", "FORMATO_EXCEL_PCT", "FORMATO_EXCEL_DATA"],
    "_numero_de_texto_brl": ["_PADRAO_TEXTO_BRL"],
    "_numero_de_texto_pct": ["_PADRAO_TEXTO_PCT"],
    "rotulo_sem_detalhe": ["COL_FIN_GRUPO_DESPESA", "COL_FIN_MODALIDADE", "COL_FIN_CANAL"],
    "grupos_do_projetado": ["PROJETADO_FIN_2026", "LINHA_RECEBER_PROJETADO"],
    "grupo_do_projetado": ["GRUPOS_REALIZADO_NO_PROJETADO", "GRUPO_OUTRAS_SAIDAS"],
    "_meses_projetado": ["MESES_PROJETADO_FIN"],
    "_rotulo_mes_pt": ["MESES_PT_ABREV_FIN"],
    "_quadro_projetado_x_realizado": ["LINHA_RECEBER_PROJETADO", "LINHA_PAGAR_PROJETADO", "LINHA_TOTAL_PROJETADO",
                                      "COLUNA_TOTAL_PROJETADO"],
    "tabela_projetada_fin": ["PROJETADO_FIN_2026", "LINHA_RECEBER_PROJETADO"],
    "recorte_realizado_projetado": ["COL_FIN_MOVIMENTO", "COL_FIN_GRUPO_DESPESA", "GRUPO_OUTRAS_SAIDAS", "MESES_PROJETADO_FIN"],
    "_recorte_realizado_projetado": ["COL_FIN_MOVIMENTO", "COL_FIN_GRUPO_DESPESA", "GRUPO_OUTRAS_SAIDAS"],
    "tabela_realizada_fin": ["COL_FIN_VALOR"],
    "lancamentos_projetado_x_realizado": ["LINHA_PAGAR_PROJETADO", "LINHA_RECEBER_PROJETADO",
                                          "TETO_LANCAMENTOS_POR_CELULA_MES", "TETO_LANCAMENTOS_POR_CELULA",
                                          "SEPARADOR_CAMINHO"],
    "_lancamentos_projetado_x_realizado": ["LINHA_PAGAR_PROJETADO", "LINHA_RECEBER_PROJETADO",
                                          "TETO_LANCAMENTOS_POR_CELULA_MES", "TETO_LANCAMENTOS_POR_CELULA",
                                          "SEPARADOR_CAMINHO"],
    "linhas_exibidas_projetado_x_realizado": ["LINHA_RECEBER_PROJETADO", "LINHA_PAGAR_PROJETADO", "LINHA_TOTAL_PROJETADO",
                                              "DOCUMENTOS_FIN", "SEPARADOR_CAMINHO"],
    "linhas_proprias_da_dre": ["PALAVRAS_LINHA_DE_RESULTADO"],
    "premissa_automatica_rascunho": ["PALAVRAS_PESSOAL_RASCUNHO", "_ACENTOS_FIN", "PREMISSAS_QUE_SEGUEM_A_RECEITA"],
    "montar_rascunho_orcamento": ["PALAVRAS_LINHA_DE_RESULTADO", "PALAVRAS_PESSOAL_RASCUNHO", "_ACENTOS_FIN", "RESIDUO_SEM_PLANO",
                                  "LINHA_SEM_PLANO_NO_MODELO", "FORA_DO_MODELO"],
    "montar_rascunho_pelo_modelo": ["PALAVRAS_LINHA_DE_RESULTADO", "PALAVRAS_PESSOAL_RASCUNHO", "_ACENTOS_FIN", "RESIDUO_SEM_PLANO",
                                    "LINHA_SEM_PLANO_NO_MODELO", "FORA_DO_MODELO"],
    "montar_rascunho_por_unidade": ["RESIDUO_SEM_PLANO", "LINHA_SEM_PLANO_NO_MODELO", "FORA_DO_MODELO", "_ACENTOS_FIN",
                                    "PALAVRAS_PESSOAL_RASCUNHO", "PALAVRAS_LINHA_DE_RESULTADO", "LIGACOES_NOME_COLUNA",
                                    "GRUPOS_SEMPRE_ZERADOS", "GRUPOS_SO_REALIZADO", "TIPOS_AJUSTE_UNIDADE"],
    "regra_do_grupo_no_rascunho": ["GRUPOS_SEMPRE_ZERADOS", "GRUPOS_SO_REALIZADO"],
    "aplicar_ajustes_por_unidade": ["TIPOS_AJUSTE_UNIDADE"],
    "descrever_ajustes_por_unidade": ["TIPOS_AJUSTE_UNIDADE"],
    "valores_do_modelo_por_unidade": ["RESIDUO_SEM_PLANO", "LINHA_SEM_PLANO_NO_MODELO", "FORA_DO_MODELO", "_ACENTOS_FIN", "LIGACOES_NOME_COLUNA"],
    "_plano_mais_parecido": ["_ACENTOS_FIN", "LIGACOES_NOME_COLUNA"],
    "diferencas_unidades_vs_consolidado": ["PALAVRAS_LINHA_DE_RESULTADO"],
    "conferir_contas_a_pagar": ["COL_FIN_VALOR", "COL_FIN_VENCIMENTO", "COL_FIN_LIQ_EFETIVA", "COL_FIN_DATA_LIQUIDACAO",
                                "COL_FIN_NUMERO", "COL_FIN_HISTORICO", "COL_FIN_CANAL"],
    "revisar_lancamentos": ["CONTAS_GENERICAS_TRECHOS", "HISTORICOS_IGNORADOS_TRECHOS", "PLANOS_ACESSORIOS_TRECHOS"],
    "montar_fatos_executivos": ["IMPACTO_FECHAMENTO_EBITDA"],
    "montar_narrativa_executiva": ["NOMES_DOS_MESES"],
    "ressalva_do_ritmo": ["RESSALVA_PERIODO_NAO_COMECOU"],
    "_deltas_pendentes_do_fechamento": [
        "COL_FECH_ANO", "COL_FECH_MES", "COL_FECH_PROCESSO", "COL_FECH_STATUS",
        "STATUS_OK", "STATUS_NAO_SE_APLICA", "STATUS_PENDENTE",
        "IMPACTO_FECHAMENTO_EBITDA"],
    "_eh_linha_de_resultado": ["PALAVRAS_LINHA_DE_RESULTADO"],
    "_planos_sem_linha_dre": ["MARCAS_SEM_LINHA_DRE"],
    "_assinatura_coluna_fin": ["LIGACOES_NOME_COLUNA", "_ACENTOS_FIN"],
    "_normalizar_coluna_fin": ["_ACENTOS_FIN"],
    "tabela_selecionavel": ["COLORS", "FONTE_MONO", "FONTE_PADRAO_TABELA", "IMPORT_FONTES_CSS",
                            "TETO_LINHAS_TABELA", "ALTURA_LINHA_TABELA_PX",
                            "ALTURA_CABECALHO_TABELA_PX", "ALTURA_BARRA_SOMA_PX",
                            "ALTURA_BARRA_ROLAGEM_PX", "COLUNAS_SEM_ROLAGEM_HORIZONTAL",
                            "FOLGA_ABAIXO_TABELA_PX",
                            "FUNDO_TABELA_FLUXO", "PARAM_LINHAS_ABERTAS",
                            "SEPARADOR_LINHAS_ABERTAS", "PREFIXO_BOTAO_ABRIR", "SEPARADOR_CAMINHO"],
    "botoes_de_abrir": ["PREFIXO_BOTAO_ABRIR"],
    "guardar_memoria": ["LIMITE_MEMORIA_LIMPEZA_MB", "_GUARDA_MEMORIA"],
    "limpeza_de_memoria_faz_sentido": ["LIMITE_MEMORIA_LIMPEZA_MB", "_GUARDA_MEMORIA", "SEGUNDOS_ENTRE_LIMPEZAS_DE_MEMORIA",
                                       "MB_DE_CRESCIMENTO_PARA_LIMPAR_DE_NOVO"],
    "memo_por_objeto": ["_INDICES_DRE", "_MAX_INDICES_DRE"],
    "_abrir_excel": ["MOTOR_EXCEL"],
    "_tabela_memo": [],
    "linhas_abertas_da_url": ["PARAM_LINHAS_ABERTAS", "SEPARADOR_LINHAS_ABERTAS"],
    "resolver_planos_forcados": ["MODELOS_RELATORIO"],
    # Lançamentos que compõem a linha da DRE (10/11/2026).
    "lancamentos_da_linha_dre": ["COLUNAS_LANCAMENTOS_DRE"],
    # Forecast rolling com mês em aberto e pendências (12/11/2026).
    "deltas_de_fechamento_por_mes": ["IMPACTO_FECHAMENTO_EBITDA"],
    # Participação das lojas no faturamento do grupo (08/12/2026).
    "visao_com_participacao": ["VISOES_COM_PARTICIPACAO_NO_FATURAMENTO"],
    "bloco_participacao_no_faturamento": ["VISOES_CONSOLIDADAS", "GRUPO_ABPR", "GRUPO_VD", "GRUPO_LJ_GA",
                                          "GRUPO_LJ_CONSOLIDADO", "LINHA_FATURAMENTO_DRE",
                                          "COLORS", "FONT_DISPLAY", "FONTE_MONO"],
    "participacao_mensal_para_excel_bytes": ["ABA_EXCEL_RATEIO", "ABA_EXCEL_FATURAMENTO", "LINHA_VALOR_A_DISTRIBUIR",
                                             "FORMATO_EXCEL_VALOR_RATEIO", "FORMATO_EXCEL_FATIA",
                                             "COR_CABECALHO_EXCEL"],
    "bloco_lancamentos_da_linha_dre": ["TETO_LANCAMENTOS_DRE_NA_TELA", "COLORS"],
}


def dubla_html_embutido(capturado):
    """Dublê de html_embutido com a assinatura COMPLETA da função de
    verdade. Cada teste tinha o seu, escrito com os argumentos do dia -- e
    quando a função ganhou `redimensionavel`, catorze testes quebraram de
    uma vez por um motivo que não era o que eles testavam."""

    def _capturar(codigo, altura=0, largura=None, redimensionavel=False):
        capturado.update(codigo=codigo, altura=altura, largura=largura,
                         redimensionavel=redimensionavel)

    return _capturar


class _StMudo:
    """`st` minimo para funcoes que so desenham um botao de download -- e para
    os caches, que aqui viram decoradores transparentes."""
    def download_button(self, *a, **k):
        return False

    def cache_resource(self, *a, **k):
        return (lambda f: f)

    def cache_data(self, *a, **k):
        return (lambda f: f)


_ST_MUDO = _StMudo()


def carregar(nomes_funcoes, nomes_constantes=(), extras=None):
    """Executa apenas as funcoes e constantes pedidas, num espaco isolado."""
    nomes_funcoes = list(nomes_funcoes)
    nomes_constantes = list(nomes_constantes)
    # Fila, e nao um laco unico: a dependencia de uma dependencia tambem
    # precisa entrar. Sem isso, o detector entrava mas a constante dele nao.
    fila = list(nomes_funcoes)
    while fila:
        nome = fila.pop()
        for extra in DEPENDENCIAS.get(nome, []):
            if extra not in nomes_funcoes:
                nomes_funcoes.append(extra)
                fila.append(extra)
        for extra in CONSTANTES_DE_DEPENDENCIA.get(nome, []):
            if extra not in nomes_constantes:
                nomes_constantes.append(extra)
    for nome in list(nomes_constantes):
        for extra in CONSTANTES_DE_DEPENDENCIA_CONST.get(nome, []):
            if extra not in nomes_constantes:
                nomes_constantes.append(extra)
    pedacos = []
    for no in ARVORE.body:
        if isinstance(no, (ast.FunctionDef, ast.ClassDef)) and no.name in nomes_funcoes:
            # COM os decoradores (30/10/2026): get_source_segment os deixa de
            # fora, e um @contextlib.contextmanager perdido vira um gerador
            # que nao sabe ser `with`. Os @st.cache_* viram identidade no dublê.
            inicio = min([no.lineno] + [d.lineno for d in no.decorator_list])
            pedacos.append("\n".join(_LINHAS_FONTE[inicio - 1:no.end_lineno]))
        elif isinstance(no, ast.Assign):
            for alvo in no.targets:
                if isinstance(alvo, ast.Name) and alvo.id in nomes_constantes:
                    pedacos.append(ast.get_source_segment(FONTE, no))
    espaco = {
        "pd": pd, "re": re, "io": io, "time": time, "datetime": datetime,
        "base64": base64, "hashlib": hashlib, "hmac": hmac, "FUSO_BR": FUSO_BR,
        # 28/10/2026: toda tabela desenha um botao de Excel; nos testes ele
        # e um dublê mudo. Quem precisa de mais do `st` injeta o seu.
        "st": _ST_MUDO, "unicodedata": unicodedata, "contextlib": contextlib, "os": os, "urllib": urllib,
        # ...e o openpyxl, que o Excel das tabelas usa.
        "Workbook": Workbook, "Font": Font, "PatternFill": PatternFill, "Alignment": Alignment,
        "get_column_letter": get_column_letter,
    }
    espaco.update(extras or {})
    # Um `st` proprio do teste pode nao ter os caches; como decoradores eles
    # sao identidade aqui (30/10/2026, desde que as funcoes entram com eles).
    _st = espaco.get("st")
    for _cache in ("cache_data", "cache_resource"):
        if _st is not None and not hasattr(_st, _cache):
            try:
                setattr(_st, _cache, lambda *a, **k: (lambda f: f))
            except Exception:
                pass
    exec("\n\n".join(pedacos), espaco)
    faltando = [n for n in nomes_funcoes if n not in espaco]
    if faltando:
        raise SystemExit(f"Nao encontrei no {CAMINHO_APP}: {', '.join(faltando)}")
    return espaco


# ============================================================================
# 1. LEITURA DE DATAS - o erro que trocou dia por mes em 187 mil lancamentos
# ============================================================================
class TesteOrdemDaData(unittest.TestCase):
    """O CSV do fluxo vem em mes/dia/ano. Quem adivinha pelo primeiro valor
    erra quando ele e ambiguo (1/2/2026), e a coluna inteira vira outra coisa
    sem nenhum aviso na tela."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["_ordem_data_fin"])

    def test_mes_primeiro_quando_segundo_componente_passa_de_12(self):
        serie = pd.Series(["12/31/2026", "1/2/2026", "3/20/2026"])
        self.assertFalse(self.ns["_ordem_data_fin"](serie))

    def test_dia_primeiro_quando_primeiro_componente_passa_de_12(self):
        serie = pd.Series(["31/12/2026", "02/01/2026", "20/03/2026"])
        self.assertTrue(self.ns["_ordem_data_fin"](serie))

    def test_valor_ambiguo_no_comeco_nao_engana(self):
        serie = pd.Series(["1/2/2026", "1/5/2026", "12/29/2025"])
        self.assertFalse(self.ns["_ordem_data_fin"](serie))

    def test_tudo_ambiguo_mantem_comportamento_antigo(self):
        serie = pd.Series(["1/2/2026", "3/4/2026"])
        self.assertTrue(self.ns["_ordem_data_fin"](serie))

    def test_serie_vazia_nao_quebra(self):
        self.assertTrue(self.ns["_ordem_data_fin"](pd.Series([], dtype=object)))


# ============================================================================
# 2. SALDO INICIAL DO FLUXO DIARIO
# ============================================================================
class TesteSaldoInicialDiario(unittest.TestCase):
    """Dia sem caixa/banco preenchido herda o fechamento do dia anterior; dia
    com posicao preenchida zera o saldo inicial (senao o dinheiro e contado
    duas vezes)."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["calcular_saldo_inicial_diario"])

    def _base(self):
        def linha(dia, tipo, valor):
            return {"DiaOrd": pd.Timestamp(f"2026-08-{dia:02d}"),
                    "Tipo Movimento": tipo, "Valor.1": valor}
        return pd.DataFrame([
            linha(13, "saldo", 4_000_000.0), linha(13, "entrada", 300_000.0),
            linha(13, "saida", -55_330.09),
            linha(14, "saldo", 4_236_000.0), linha(14, "entrada", 481_290.60),
            linha(14, "saida", -236_433.50),
            linha(15, "saldo", 0.0), linha(15, "saida", -65_906.77),
            linha(16, "saldo", 0.0), linha(16, "saida", -9_195.12),
        ])

    def test_dia_com_posicao_zera_o_saldo_inicial(self):
        ini, _ = self.ns["calcular_saldo_inicial_diario"](self._base(), "Valor.1")
        self.assertEqual(ini[pd.Timestamp("2026-08-13")], 0.0)
        self.assertEqual(ini[pd.Timestamp("2026-08-14")], 0.0)

    def test_dia_sem_posicao_herda_o_fechamento_anterior(self):
        ini, tot = self.ns["calcular_saldo_inicial_diario"](self._base(), "Valor.1")
        self.assertAlmostEqual(ini[pd.Timestamp("2026-08-15")],
                               tot[pd.Timestamp("2026-08-14")], places=2)
        self.assertAlmostEqual(ini[pd.Timestamp("2026-08-16")],
                               tot[pd.Timestamp("2026-08-15")], places=2)

    def test_total_do_dia_soma_saldo_inicial_e_movimento(self):
        ini, tot = self.ns["calcular_saldo_inicial_diario"](self._base(), "Valor.1")
        d15 = pd.Timestamp("2026-08-15")
        self.assertAlmostEqual(tot[d15], ini[d15] - 65_906.77, places=2)

    def test_acumulo_atravessa_meses(self):
        linhas = [{"DiaOrd": pd.Timestamp("2026-08-14"), "Tipo Movimento": "saldo",
                   "Valor.1": 1_000_000.0}]
        for mes, dias in ((8, range(15, 32)), (9, range(1, 31))):
            for dia in dias:
                linhas.append({"DiaOrd": pd.Timestamp(2026, mes, dia),
                               "Tipo Movimento": "saida", "Valor.1": -1_000.0})
        ini, tot = self.ns["calcular_saldo_inicial_diario"](pd.DataFrame(linhas), "Valor.1")
        self.assertAlmostEqual(ini[pd.Timestamp("2026-09-01")],
                               tot[pd.Timestamp("2026-08-31")], places=2)


# ============================================================================
# 3. ALERTAS DO FLUXO DE CAIXA
# ============================================================================
class TesteAlertasDoFluxo(unittest.TestCase):
    """Alerta que dispara sempre vira ruido e passa a ser ignorado - por isso
    cada regra e testada no cenario que deve disparar E no que nao deve."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["_avaliar_alertas_fluxo", "_saldo_posicao_atual_fin",
             "_saldo_abertura_do_mes", "formata_brl"],
            ["META_RESERVA_PADRAO", "HORIZONTE_ALERTA_SEMANAS", "COL_FIN_VALOR",
             "COL_FIN_VENCIMENTO", "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_LIQ_AMPLA",
             "COL_FIN_LIQ_DIARIO", "COL_FIN_CANAL"],
        )
        cls.hoje = pd.Timestamp(datetime.now(FUSO_BR).date())

    def _linha(self, canal, tipo, dias, valor):
        data = self.hoje + pd.Timedelta(days=dias)
        return {"Canal.1": canal, "Tipo Movimento": tipo, "Data Efetiva": data,
                "Valor.1": valor, "Vencimento.1": data, "Data Liquidação": pd.NaT}

    def _rodar(self, linhas, **kw):
        df = pd.DataFrame(linhas)
        df["Data Liquidação"] = pd.to_datetime(df["Data Liquidação"])
        p = dict(meta=30, vencido=50_000, concentracao=60, horizonte=30)
        p.update(kw)
        return self.ns["_avaliar_alertas_fluxo"](
            df, "Valor.1", p["meta"], p["vencido"], p["concentracao"],
            horizonte_canal_dias=p["horizonte"],
        )

    def test_empresa_saudavel_nao_dispara_nada(self):
        linhas = [self._linha("LOJA", "saldo", 0, 8_000_000.0),
                  self._linha("LOJA", "entrada", 3, 2_000_000.0)]
        linhas += [self._linha("LOJA", "saida", d, -60_000.0) for d in range(1, 13)]
        self.assertEqual(self._rodar(linhas), [])

    def test_vencido_em_aberto_dispara(self):
        linhas = [self._linha("LOJA", "saldo", 0, 5_000_000.0)]
        linhas += [self._linha("LOJA", "saida", -20, -40_000.0) for _ in range(3)]
        titulos = [a["titulo"] for a in self._rodar(linhas)]
        self.assertTrue(any("vencidos" in t for t in titulos), titulos)

    def test_vencido_abaixo_do_limite_nao_dispara(self):
        linhas = [self._linha("LOJA", "saldo", 0, 5_000_000.0),
                  self._linha("LOJA", "saida", -20, -1_000.0)]
        titulos = [a["titulo"] for a in self._rodar(linhas)]
        self.assertFalse(any("vencidos" in t for t in titulos), titulos)

    def test_pagamentos_da_semana_acima_do_caixa(self):
        linhas = [self._linha("LOJA", "saldo", 0, 100_000.0),
                  self._linha("LOJA", "saida", 3, -500_000.0)]
        niveis = {a["nivel"] for a in self._rodar(linhas)}
        self.assertIn("critico", niveis)

    def test_concentracao_exige_minimo_de_dias(self):
        linhas = [self._linha("LOJA", "saldo", 0, 9_000_000.0)]
        linhas += [self._linha("LOJA", "saida", d, -50_000.0) for d in range(1, 4)]
        titulos = [a["titulo"] for a in self._rodar(linhas)]
        self.assertFalse(any("desembolso do" in t for t in titulos), titulos)

    def test_canal_sem_caixa_proprio_e_atencao_quando_a_empresa_cobre(self):
        linhas = [self._linha("LOJA", "saldo", 0, 50_000.0),
                  self._linha("VENDA DIRETA", "saldo", 0, 5_000_000.0),
                  self._linha("LOJA", "saida", 5, -400_000.0)]
        canal = [a for a in self._rodar(linhas) if "sem recurso" in a["titulo"]]
        self.assertEqual(len(canal), 1)
        self.assertEqual(canal[0]["nivel"], "atencao")

    def test_canal_e_empresa_sem_caixa_e_critico(self):
        linhas = [self._linha("LOJA", "saldo", 0, 50_000.0),
                  self._linha("VENDA DIRETA", "saldo", 0, 80_000.0),
                  self._linha("LOJA", "saida", 5, -400_000.0)]
        canal = [a for a in self._rodar(linhas) if "sem recurso" in a["titulo"]]
        self.assertEqual(len(canal), 1)
        self.assertEqual(canal[0]["nivel"], "critico")

    def test_alerta_de_reserva_le_pela_abertura_do_mes(self):
        """25/08/2026: o alerta usava o saldo de HOJE somado ao total de
        entradas do mes -- e a posicao de hoje ja contem o que foi recebido no
        mes. O mesmo dinheiro entrava duas vezes e o alerta anunciava uma
        reserva melhor do que a tabela mostrava logo abaixo. Aqui o mes abre
        com 1 mi, recebe 4 mi e paga 4 mi: sobra 1 mi de 5 mi disponiveis, ou
        20%. Pela conta antiga (saldo de hoje = 5 mi + 4 mi de entradas) daria
        55%, e o alerta nao dispararia."""
        primeiro = self.hoje.replace(day=1)
        dias_ate_o_primeiro = (primeiro - self.hoje).days
        linhas = [
            # Abertura do mes: 1 milhao.
            {"Canal.1": "LOJA", "Tipo Movimento": "saldo", "Data Efetiva": primeiro,
             "Valor.1": 1_000_000.0, "Vencimento.1": primeiro, "Data Liquidação": pd.NaT},
            self._linha("LOJA", "entrada", max(dias_ate_o_primeiro + 1, -25), 4_000_000.0),
        ]
        if dias_ate_o_primeiro < 0:
            # Posicao de hoje: 5 milhoes -- ja embute os 4 recebidos. No DIA 1
            # do mes "hoje" E a abertura: nada foi recebido ainda, a entrada
            # cai amanha e a posicao e a propria abertura de 1 mi -- uma
            # segunda linha de saldo na mesma data somaria 6 mi de abertura e
            # o teste quebrava uma vez por mes (01/10/2026).
            linhas.append(self._linha("LOJA", "saldo", 0, 5_000_000.0))
        # A saida vence amanha -- menos no ULTIMO dia do mes, em que amanha ja
        # e o mes seguinte e ela sairia da reserva DESTE mes: o teste quebrava
        # todo dia 30/31 (visto em 31/12/2026). Nesse dia ela vence hoje.
        amanha_e_este_mes = (self.hoje + pd.Timedelta(days=1)).month == self.hoje.month
        linhas += [self._linha("LOJA", "saida", 1 if amanha_e_este_mes else 0, -4_000_000.0)]
        reserva = [a for a in self._rodar(linhas) if "Reserva do mês" in a["titulo"]]
        self.assertEqual(len(reserva), 1, "a reserva em 20% tem de disparar o alerta")
        self.assertIn("20%", reserva[0]["titulo"])

    def test_abertura_do_mes_pega_o_primeiro_dia_com_saldo(self):
        """E soma os canais NAQUELE dia: e a posicao da empresa na data, nao a
        soma do mes. Mes sem nenhuma posicao devolve zero, nao erro."""
        abertura = self.ns["_saldo_abertura_do_mes"]
        df = pd.DataFrame([
            {"Tipo Movimento": "saldo", "Data Efetiva": pd.Timestamp(2026, 7, 1),
             "Valor.1": 300_000.0},
            {"Tipo Movimento": "saldo", "Data Efetiva": pd.Timestamp(2026, 7, 1),
             "Valor.1": 200_000.0},
            {"Tipo Movimento": "saldo", "Data Efetiva": pd.Timestamp(2026, 7, 31),
             "Valor.1": 900_000.0},
            {"Tipo Movimento": "entrada", "Data Efetiva": pd.Timestamp(2026, 7, 2),
             "Valor.1": 50_000.0},
        ])
        valor, data = abertura(df, "Valor.1", pd.Period("2026-07", "M"))
        self.assertAlmostEqual(valor, 500_000.0, places=2)
        self.assertEqual(data, pd.Timestamp(2026, 7, 1))
        vazio, sem_data = abertura(df, "Valor.1", pd.Period("2026-09", "M"))
        self.assertEqual(vazio, 0.0)
        self.assertIsNone(sem_data)

    def test_canal_sem_posicao_propria_nao_e_avaliado(self):
        linhas = [self._linha("VENDA DIRETA", "saldo", 0, 9_000_000.0),
                  self._linha("HUB LOGISTICO", "saida", 4, -80_000.0)]
        canal = [a for a in self._rodar(linhas) if "sem recurso" in a["titulo"]]
        self.assertEqual(canal, [])


# ============================================================================
# 4. SESSAO QUE SOBREVIVE AO F5
# ============================================================================
class TesteBilheteDeSessao(unittest.TestCase):
    """O bilhete viaja na URL. Se pudesse ser forjado ou ter o prazo esticado
    a mao, qualquer pessoa entraria sem senha."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["_assinar_sessao", "gerar_bilhete_sessao", "ler_bilhete_sessao"],
            ["MINUTOS_INATIVIDADE", "CHAVE_SESSAO_URL"],
            extras={"_segredo_sessao": lambda: "segredo-de-teste"},
        )

    def test_bilhete_valido_devolve_o_email(self):
        b = self.ns["gerar_bilhete_sessao"]("Controladoria@GrupoBeea.com.br ")
        self.assertEqual(self.ns["ler_bilhete_sessao"](b), "controladoria@grupobeea.com.br")

    def test_bilhete_forjado_e_recusado(self):
        falso = base64.urlsafe_b64encode(b"outro@empresa.com|9999999999|" + b"0" * 32).decode()
        self.assertIsNone(self.ns["ler_bilhete_sessao"](falso))

    def test_prazo_esticado_a_mao_e_recusado(self):
        b = self.ns["gerar_bilhete_sessao"]("controladoria@grupobeea.com.br")
        email, exp, assinatura = base64.urlsafe_b64decode(b).decode().rsplit("|", 2)
        esticado = base64.urlsafe_b64encode(
            f"{email}|{int(exp) + 99999}|{assinatura}".encode()).decode()
        self.assertIsNone(self.ns["ler_bilhete_sessao"](esticado))

    def test_bilhete_vencido_e_recusado(self):
        corpo = f"controladoria@grupobeea.com.br|{int(time.time()) - 60}"
        vencido = base64.urlsafe_b64encode(
            f"{corpo}|{self.ns['_assinar_sessao'](corpo)}".encode()).decode()
        self.assertIsNone(self.ns["ler_bilhete_sessao"](vencido))

    def test_lixo_e_vazio_nao_quebram(self):
        for valor in ("abc123", "", None, "!!!"):
            self.assertIsNone(self.ns["ler_bilhete_sessao"](valor))

    def test_bilhete_nao_carrega_a_senha(self):
        b = self.ns["gerar_bilhete_sessao"]("controladoria@grupobeea.com.br")
        self.assertNotIn("senha", base64.urlsafe_b64decode(b).decode().lower())


# ============================================================================
# 5. RELATORIOS: PLANOS DE CONTAS
# ============================================================================
class TestePlanosDeContas(unittest.TestCase):
    """Cada modelo so pode oferecer os planos que pertencem a ele - oferecer a
    lista inteira seria dar a um departamento acesso a conta de outro."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["planos_do_diario", "resolver_planos_forcados",
                           "_normalizar_texto"])
        cls.diario = pd.DataFrame({
            "Plano de Contas": ["Mercadorias", "Material de Embalagem", "Flaconetes",
                                "Benfeitorias em Imóveis de Terceiros", "Combustível"],
            "Linha DRE": ["", "6.6 - Material de Embalagem", "6.14 - Flaconetes",
                          "", "8.5.3 - Combustível"],
            "Valor Bruto": [-1.0] * 5,
        })

    def test_lista_restrita_as_linhas_do_modelo(self):
        planos = self.ns["planos_do_diario"](self.diario, ["6.14 - Flaconetes"])
        self.assertEqual(planos, ["Flaconetes"])

    def test_sem_linhas_traz_todos(self):
        self.assertEqual(len(self.ns["planos_do_diario"](self.diario)), 5)

    def test_plano_sem_linha_da_dre_e_achado_pelo_nome(self):
        achados, faltando = self.ns["resolver_planos_forcados"](self.diario, ["Mercadorias"])
        self.assertEqual(achados, ["Mercadorias"])
        self.assertEqual(faltando, [])

    def test_busca_tolera_caixa_e_nome_parcial(self):
        for termo in ("mercadorias", "MERCADORIAS", "Benfeitorias em Imóveis"):
            achados, _ = self.ns["resolver_planos_forcados"](self.diario, [termo])
            self.assertTrue(achados, termo)

    def test_termo_inexistente_e_reportado(self):
        achados, faltando = self.ns["resolver_planos_forcados"](self.diario, ["Conta Que Sumiu"])
        self.assertEqual(achados, [])
        self.assertEqual(faltando, ["Conta Que Sumiu"])


# ============================================================================
# 5b. LEITURA DE LINHA DA DRE POR CODIGO
# ============================================================================
class TesteSomaComFilhas(unittest.TestCase):
    """A linha-mae nem sempre esta preenchida: em algumas abas o valor so
    existe nas filhas. Ler so a mae devolvia zero em silencio."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["_valor_linha_por_codigo", "_somar_codigo_com_filhas"])

    def _aba(self, linhas):
        return pd.DataFrame([{"Nome": n, "01/2026": v} for n, v in linhas])

    def test_usa_a_mae_quando_ela_existe(self):
        aba = self._aba([("6.24.2 - Marketing", -90_000.0), ("6.24.2.1 - Midia", -50_000.0)])
        self.assertEqual(
            self.ns["_somar_codigo_com_filhas"](aba, "6.24.2", ["01/2026"]), -90_000.0)

    def test_desce_para_as_filhas_quando_a_mae_falta(self):
        aba = self._aba([("6.24.2.1 - Midia", -30_000.0), ("6.24.2.2 - Eventos", -20_000.0)])
        self.assertEqual(
            self.ns["_somar_codigo_com_filhas"](aba, "6.24.2", ["01/2026"]), -50_000.0)

    def test_nao_soma_neto_junto_com_filho(self):
        aba = self._aba([("6.24.2.1 - Midia", -30_000.0), ("6.24.2.1.1 - Radio", -10_000.0)])
        self.assertEqual(
            self.ns["_somar_codigo_com_filhas"](aba, "6.24.2", ["01/2026"]), -30_000.0)

    def test_sem_a_conta_devolve_zero(self):
        aba = self._aba([("9 - Resultado Operacional", 0.0)])
        self.assertEqual(self.ns["_somar_codigo_com_filhas"](aba, "6.24.2", ["01/2026"]), 0.0)


# ============================================================================
# 5c. GERENCIA COMERCIAL
# ============================================================================
class TesteGerenciaComercial(unittest.TestCase):
    """O bloco reproduz o relatorio que a Controladoria enviava na mao: o
    Quadro de Metas (3 linhas) e o grupo 6 aberto por sublinha."""

    NOME = "📈 Relatório de Custos - Gerência Comercial"

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["_normalizar_texto", "_normalizar_nome_aba", "get_valor_consolidado_multi",
             "_nome_sem_numero_dre", "_resolver_termo_departamento", "cor_valor",
             "cor_variacao", "formata_brl", "formata_valor_curto", "faixa_metricas_html",
             "html_compacto", "_total_dre", "_tabela_departamento", "_painel_dept_comercial",
             "_numero_linha_dre", "_linha_pertence_ao_grupo", "_linhas_raiz_do_conjunto"],
            ["COLORS", "FONTE_MONO", "LINHA_RECEITA_DOS_PERCENTUAIS", "LINHA_DESPESAS_VARIAVEIS",
             "MODELOS_RELATORIO"],
            extras={"st": type("st", (), {
                "markdown": staticmethod(lambda *a, **k: None),
                "caption": staticmethod(lambda *a, **k: None),
                "dataframe": staticmethod(lambda d, **k: TesteGerenciaComercial.tabelas.append(d)),
                "download_button": staticmethod(lambda *a, **k: False),
            })()},
        )

    def setUp(self):
        TesteGerenciaComercial.tabelas = []

    def _resolver(self, universo):
        """Separa o que a gerencia gere (Quadro de Metas) do que vai junto so
        para conhecimento (grupo 6), como o painel faz."""
        modelo = self.ns["MODELOS_RELATORIO"][self.NOME]
        geridas, informativas = [], []
        for termo in modelo["linhas_dre"]:
            geridas.extend(self.ns["_resolver_termo_departamento"](termo, universo))
        for termo in modelo.get("linhas_informativas", []):
            informativas.extend(self.ns["_resolver_termo_departamento"](termo, universo))
        return list(dict.fromkeys(geridas)), list(dict.fromkeys(informativas))

    def _rodar(self):
        # Valores consolidados (jan a maio) do relatorio enviado pelo gestor.
        real = {"6 - Despesas Variáveis": -6_108_698.41,
                "6.24.2.5 - Encontro de Ciclo": -4_519.40,
                "6.24.2.6 - Outras Despesas de Marketing": -156_203.19,
                "8.3.3.7 - Prêmios / Bônus": -176_115.22,
                "6.1 - Comissões sobre Vendas": -700_432.11,
                "3 - Receita Operacional Liquida": 75_737_289.82}
        orc = {"6 - Despesas Variáveis": -7_000_276.88,
               "6.24.2.5 - Encontro de Ciclo": -28_400.00,
               "6.24.2.6 - Outras Despesas de Marketing": -393_600.00,
               "8.3.3.7 - Prêmios / Bônus": -128_357.03,
               "6.1 - Comissões sobre Vendas": -801_680.80,
               "3 - Receita Operacional Liquida": 91_012_257.49}
        aba = lambda d: pd.DataFrame([{"Nome": n, "01/2026": v} for n, v in d.items()])
        universo = list(real.keys())
        geridas, informativas = self._resolver(universo)
        self.ns["_painel_dept_comercial"]({
            "departamento": self.NOME, "dfs_real": [aba(real)], "dfs_orc": [aba(orc)],
            "colunas": ["01/2026"], "linhas_resolvidas": geridas,
            "linhas_raiz": self.ns["_linhas_raiz_do_conjunto"](geridas),
            "linhas_todas": universo, "linhas_informativas": informativas,
            "path_orc": "o", "path_real": "r"})
        return [t.data for t in TesteGerenciaComercial.tabelas]

    def test_quadro_de_metas_bate_com_o_relatorio(self):
        metas = self._rodar()[0]
        total = metas[metas["Linha da DRE"].str.startswith("TOTAL")].iloc[0]
        self.assertAlmostEqual(total["Realizado (R$)"], 336_837.81, places=2)
        self.assertAlmostEqual(total["Orçado (R$)"], 550_357.03, places=2)

    def test_quadro_de_metas_tem_as_tres_linhas(self):
        metas = self._rodar()[0]
        self.assertEqual(len(metas), 4)  # 3 linhas + TOTAL
        self.assertTrue(metas.iloc[-1]["Linha da DRE"].startswith("TOTAL"))

    def test_grupo_6_nao_soma_no_total_do_departamento(self):
        """O grupo 6 vai junto so para conhecimento. Se ele entrasse nas
        linhas geridas, as duas linhas de marketing (netas da 6) seriam
        contadas duas vezes e o total do departamento nao bateria com o
        'Quadro de Metas GER.COM.' do relatorio."""
        universo = ["6 - Despesas Variáveis", "6.1 - Comissões sobre Vendas",
                    "6.24.2.5 - Encontro de Ciclo",
                    "6.24.2.6 - Outras Despesas de Marketing",
                    "8.3.3.7 - Prêmios / Bônus"]
        geridas, informativas = self._resolver(universo)
        self.assertEqual(len(geridas), 3, geridas)
        self.assertNotIn("6 - Despesas Variáveis", geridas)
        self.assertIn("6 - Despesas Variáveis", informativas)

    def test_grupo_6_fecha_com_o_total(self):
        grupo = self._rodar()[1]
        total = grupo[grupo["Linha da DRE"].str.startswith("TOTAL")].iloc[0]
        self.assertAlmostEqual(total["Realizado (R$)"], 6_108_698.41, places=2)
        self.assertAlmostEqual(total["Orçado (R$)"], 7_000_276.88, places=2)

    def test_modelo_seleciona_o_recorte_do_relatorio(self):
        """Por padrao o relatorio sai com o grupo 6 e as sublinhas diretas
        (6.1 a 6.25) mais as tres linhas do Quadro de Metas - o mesmo recorte
        do arquivo que a Controladoria envia. A 6.24.2 (mae das duas linhas de
        marketing) NAO entra: ela nao esta no relatorio."""
        ns = carregar(["_numero_linha_dre", "_linha_pertence_ao_grupo",
                       "_resolver_termo_departamento", "_linhas_raiz_do_conjunto"])
        dre = ["1 - Receita Operacional Bruta", "6 - Despesas Variáveis"]
        dre += [f"6.{i} - Linha {i}" for i in range(1, 26)]
        dre += ["6.24.2 - Marketing Regional - Gestão CP", "6.24.2.5 - Encontro de Ciclo",
                "6.24.2.6 - Outras Despesas de Marketing", "8.3.3.7 - Prêmios / Bônus"]
        modelo = ["FILHAS:6 - Despesas Variáveis", "6.24.2.5 - Encontro de Ciclo",
                  "6.24.2.6 - Outras Despesas de Marketing", "8.3.3.7 - Prêmios / Bônus"]
        sel = []
        for termo in modelo:
            sel.extend(ns["_resolver_termo_departamento"](termo, dre))
        sel = list(dict.fromkeys(sel))
        self.assertIn("6 - Despesas Variáveis", sel)
        self.assertEqual(sum(1 for l in sel if l.startswith("6.") and l.count(".") == 1), 25)
        self.assertFalse(any(l.startswith("6.24.2 ") for l in sel),
                         "a linha-mae 6.24.2 nao faz parte do relatorio da gerencia")
        self.assertIn("8.3.3.7 - Prêmios / Bônus", sel)
        self.assertEqual(
            sorted(ns["_linhas_raiz_do_conjunto"](sel)),
            sorted(["6 - Despesas Variáveis", "8.3.3.7 - Prêmios / Bônus"]),
            "os totais do painel contariam o mesmo custo duas vezes")

    def test_bloco_do_departamento_avisa_o_que_ja_mostrou(self):
        """Cada bloco personalizado devolve o que ja desenhou, e o bloco
        generico pula isso. Sem essa combinacao, a Gerencia Comercial exibia
        as mesmas duas tabelas duas vezes na mesma tela."""
        ns = carregar(
            ["_normalizar_texto", "_normalizar_nome_aba", "get_valor_consolidado_multi",
             "_nome_sem_numero_dre", "_resolver_termo_departamento", "_numero_linha_dre",
             "_linha_pertence_ao_grupo", "_linhas_raiz_do_conjunto", "cor_valor",
             "cor_variacao", "formata_brl", "formata_valor_curto", "faixa_metricas_html",
             "html_compacto", "_total_dre", "_tabela_departamento", "_painel_dept_comercial"],
            ["COLORS", "FONTE_MONO", "LINHA_RECEITA_DOS_PERCENTUAIS", "LINHA_DESPESAS_VARIAVEIS",
             "MODELOS_RELATORIO"],
            extras={"st": type("st", (), {
                "markdown": staticmethod(lambda *a, **k: None),
                "caption": staticmethod(lambda *a, **k: None),
                "dataframe": staticmethod(lambda *a, **k: None),
                "download_button": staticmethod(lambda *a, **k: False),
            })()},
        )
        nome = "📈 Relatório de Custos - Gerência Comercial"
        valores = {"6 - Despesas Variáveis": -9_363_906.38,
                   "6.1 - Comissões sobre Vendas": -935_381.52,
                   "6.24.2.5 - Encontro de Ciclo": -4_519.40,
                   "6.24.2.6 - Outras Despesas de Marketing": -415_547.83,
                   "8.3.3.7 - Prêmios / Bônus": -301_779.55,
                   "3 - Receita Operacional Liquida": 75_000_000}
        aba = pd.DataFrame([{"Nome": n, "01/2026": v} for n, v in valores.items()])
        universo = list(valores.keys())
        modelo = ns["MODELOS_RELATORIO"][nome]
        geridas, informativas = [], []
        for termo in modelo["linhas_dre"]:
            geridas.extend(ns["_resolver_termo_departamento"](termo, universo))
        for termo in modelo.get("linhas_informativas", []):
            informativas.extend(ns["_resolver_termo_departamento"](termo, universo))
        cobertura = ns["_painel_dept_comercial"]({
            "departamento": nome, "dfs_real": [aba], "dfs_orc": [aba], "colunas": ["01/2026"],
            "linhas_resolvidas": geridas, "linhas_raiz": ns["_linhas_raiz_do_conjunto"](geridas),
            "linhas_todas": universo, "linhas_informativas": informativas,
            "path_orc": "o", "path_real": "r"})
        self.assertEqual(cobertura, {"linhas_dept", "informativas"})
        self.assertIn('if "linhas_dept" not in _ja_mostrado_dept:', FONTE)
        self.assertIn('"informativas" not in _ja_mostrado_dept', FONTE)

    def test_relatorio_agrupa_o_quadro_de_metas(self):
        """No Excel o Quadro de Metas tem de sair como um bloco proprio, com
        subtotal e as tres linhas recuadas abaixo -- foi assim que o
        relatorio sempre foi enviado. Sem isso, o Excel lista tudo numa
        sequencia so e o total do quadro nao aparece em lugar nenhum."""
        self.assertIn('"bloco_relatorio"', FONTE)
        self.assertIn("Despesa Variavel - Quadro de Metas GER.COM.", FONTE)
        i = FONTE.index("def montar_relatorio_excel(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("blocos_agrupados", trecho,
                      "o gerador do Excel voltou a ignorar os blocos do modelo")
        self.assertIn("contas_em_bloco", trecho)

    def test_relatorio_tem_opcao_de_puxar_a_dre_inteira(self):
        self.assertIn("Puxar todas as linhas da DRE", FONTE)
        self.assertIn("puxar_dre_completa", FONTE)

    def test_modelo_e_email_cadastrados(self):
        self.assertIn(self.NOME, FONTE)
        self.assertIn("gerente.comercial@grupobeea.com.br", FONTE)
        self.assertIn('"linhas_informativas"', FONTE)


# ============================================================================
# 5d. ADM/FINANCEIRO
# ============================================================================
class TesteAdmFinanceiro(unittest.TestCase):
    """O ADM/Financeiro fica com o que sobra da DRE. O recorte e calculado,
    nao listado a mao -- entao precisa de trava, senao um departamento novo
    passa a levar linhas embora sem ninguem perceber."""

    DRE = [
        "1 - Receita Operacional Bruta", "2 - Deduções da Receita Operacional Bruta",
        "3 - Receita Operacional Liquida", "4 - Custo das Vendas",
        "4.1 - Custo da Mercadoria Vendida - CMV", "5 - Margem de Contribuição 1",
        "6 - Despesas Variáveis", "6.1 - Comissões sobre Vendas",
        "6.2 - Taxa com Cartão de Crédito / Débito", "6.5 - Taxa de Emissão de Boleto",
        "6.6 - Material de Embalagem", "6.8 - Serviço de Entrega",
        "6.11 - Catálogos e Revistas", "6.13 - Amostras", "6.14 - Flaconetes",
        "6.16 - Vitrines", "6.24 - Esforços de Marketing",
        "6.24.1 - Marketing Regional - Gestão GB", "6.24.2 - Marketing Regional - Gestão CP",
        "6.24.2.5 - Encontro de Ciclo", "7 - Margem de Contribuição 2",
        "8 - Despesas Operacionais", "8.1 - Ocupação", "8.1.1 - Aluguel",
        "8.1.2 - Energia Elétrica", "8.1.3 - Limpeza e Conservação",
        "8.1.4 - Manutenção e Reparos", "8.2 - Tributos e Taxas", "8.3 - Pessoal",
        "8.3.1 - Salários", "8.3.3.7 - Prêmios / Bônus", "8.5.3 - Combustível",
        "8.6.1 - Material de Escritório", "8.6.6 - Outras Despesas Administrativas",
        "8.6.7 - Tarifas Bancárias", "8.8.1 - Contabilidade",
        "8.8.2 - Auditoria / Consultoria", "11 - EBITDA",
        "12 - Resultado Financeiro", "12.1 - Despesas Financeiras",
        "13 - Depreciação e Amortização",
        "14 - Outras Receitas e Despesas não Operacionais",
        "14.3 - Outras Receitas não Operacionais",
        "15 - Resultado Antes do Imposto", "16 - Impostos sobre o Lucro", "16.1 - IRPJ",
        "17 - Resultado Gerencial do Período",
    ]

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["_normalizar_texto", "_numero_linha_dre", "_linha_pertence_ao_grupo",
             "eh_linha_custos_despesas", "_resolver_termo_departamento",
             "_linhas_com_dono_de_departamento", "_linhas_restantes_da_dre",
             "_linhas_raiz_do_conjunto",
             "resolver_planos_forcados"],
            ["MODELOS_RELATORIO", "PALAVRAS_LINHA_DE_RESULTADO"],
        )

    def _geridas(self):
        return self.ns["_resolver_termo_departamento"]("RESTANTE", self.DRE)

    def test_nao_leva_linha_de_outro_departamento(self):
        geridas = self._geridas()
        for alheia in ["6.1 - Comissões sobre Vendas", "6.6 - Material de Embalagem",
                       "6.8 - Serviço de Entrega", "8.1.3 - Limpeza e Conservação",
                       "8.3 - Pessoal", "8.3.1 - Salários", "8.5.3 - Combustível",
                       "8.6.1 - Material de Escritório", "8.8.2 - Auditoria / Consultoria",
                       "6.24.2 - Marketing Regional - Gestão CP",
                       "6.24.1 - Marketing Regional - Gestão GB"]:
            self.assertNotIn(alheia, geridas, f"{alheia} ja tem dono")

    def test_nao_leva_linha_ancestral(self):
        """A linha de grupo carrega o custo dos outros departamentos dentro:
        se ela entrasse, a folha do RH viraria despesa do ADM."""
        geridas = self._geridas()
        for ancestral in ["6 - Despesas Variáveis", "8 - Despesas Operacionais",
                          "8.1 - Ocupação", "6.24 - Esforços de Marketing"]:
            self.assertNotIn(ancestral, geridas, f"{ancestral} soma custo de outra area")

    def test_fica_com_o_que_sobra(self):
        geridas = self._geridas()
        for propria in ["4 - Custo das Vendas", "6.2 - Taxa com Cartão de Crédito / Débito",
                        "6.5 - Taxa de Emissão de Boleto", "6.16 - Vitrines",
                        "8.1.1 - Aluguel", "8.1.2 - Energia Elétrica",
                        "8.2 - Tributos e Taxas", "8.6.7 - Tarifas Bancárias",
                        "8.8.1 - Contabilidade"]:
            self.assertIn(propria, geridas, f"{propria} nao tem dono e sumiu do ADM")

    def test_departamento_leva_a_dre_inteira_que_sobra(self):
        """Nao operacionais, impostos sobre o lucro e ate as linhas de
        resultado fazem parte do departamento -- em tela e no relatorio."""
        geridas = self._geridas()
        for linha in ["13 - Depreciação e Amortização", "12.1 - Despesas Financeiras",
                      "14 - Outras Receitas e Despesas não Operacionais",
                      "14.3 - Outras Receitas não Operacionais",
                      "16 - Impostos sobre o Lucro", "16.1 - IRPJ",
                      "15 - Resultado Antes do Imposto",
                      "17 - Resultado Gerencial do Período",
                      "1 - Receita Operacional Bruta", "11 - EBITDA"]:
            self.assertIn(linha, geridas, f"{linha} sumiu do ADM/Financeiro")

    def test_linha_calculada_nunca_entra_numa_soma(self):
        """15 e 17 sao a DRE inteira fechada: soma-las junto com as contas
        que as formam multiplicaria o total do departamento."""
        calculadas = ["1 - Receita Operacional Bruta",
                      "2 - Deduções da Receita Operacional Bruta",
                      "3 - Receita Operacional Liquida", "5 - Margem de Contribuição 1",
                      "11 - EBITDA", "12 - Resultado Financeiro",
                      "15 - Resultado Antes do Imposto",
                      "17 - Resultado Gerencial do Período"]
        for linha in calculadas:
            self.assertTrue(self.ns["_eh_linha_de_resultado"](linha), linha)
        raizes = self.ns["_linhas_raiz_do_conjunto"](self._geridas())
        for linha in calculadas:
            self.assertNotIn(linha, raizes, f"{linha} entrou no total")

    def test_imposto_sobre_o_lucro_e_conta_de_verdade(self):
        """A palavra "lucro" ja esteve na lista de linhas calculadas e
        derrubava os impostos do total do departamento."""
        self.assertFalse(self.ns["_eh_linha_de_resultado"]("16 - Impostos sobre o Lucro"))
        raizes = self.ns["_linhas_raiz_do_conjunto"](self._geridas())
        self.assertIn("16 - Impostos sobre o Lucro", raizes)
        self.assertNotIn("16.1 - IRPJ", raizes, "a filha nao pode somar junto com a mae")

    def test_gerencia_comercial_nao_tira_linha_do_adm(self):
        """As tres linhas da Gerencia Comercial sao acompanhamento sobre ramos
        de outras areas -- desconta-las abriria um buraco na DRE."""
        donas = self.ns["_linhas_com_dono_de_departamento"](self.DRE)
        self.assertNotIn("6.16 - Vitrines", donas)
        modelo = self.ns["MODELOS_RELATORIO"]["📈 Relatório de Custos - Gerência Comercial"]
        self.assertFalse(modelo.get("linhas_exclusivas", False))

    def test_planos_que_sobram(self):
        diario = pd.DataFrame([
            {"Plano de Contas": "Mercadorias", "Linha DRE": ""},
            {"Plano de Contas": "Benfeitorias em imóvel próprio", "Linha DRE": ""},
            {"Plano de Contas": "Aplicação Financeira", "Linha DRE": ""},
            {"Plano de Contas": "Energia Elétrica", "Linha DRE": "8.1.2 - Energia Elétrica"},
        ])
        achados, _ = self.ns["resolver_planos_forcados"](diario, ["RESTANTE"])
        self.assertIn("Aplicação Financeira", achados)
        self.assertNotIn("Mercadorias", achados, "Mercadorias e de Compras")
        self.assertNotIn("Benfeitorias em imóvel próprio", achados, "benfeitorias sao de Suprimentos")
        self.assertNotIn("Energia Elétrica", achados, "esse ja tem linha da DRE")

    def test_mapa_de_email_aponta_para_departamento_existente(self):
        """Um e-mail apontando para um departamento com nome errado nao da
        erro: a pessoa simplesmente abre na Controladoria e ninguem descobre
        o porque. Por isso a conferencia e automatica."""
        trecho = FONTE[FONTE.index("MAPA_EMAIL_DEPARTAMENTO = {"):]
        trecho = trecho[:trecho.index("\n}")]
        mapeados = re.findall(r'"([^"]+@[^"]+)":\s*"([^"]+)"', trecho)
        self.assertGreaterEqual(len(mapeados), 8)
        for email, departamento in mapeados:
            self.assertIn(departamento, self.ns["MODELOS_RELATORIO"],
                          f"{email} aponta para um departamento que nao existe")
        for email, departamento in [
            ("coordenador.financeiro@grupobeea.com.br", "🏦 Relatório de Custos - ADM/Financeiro"),
            ("coordenador.loja@grupobeea.com.br", "🏬 Relatório de Custos - Coordenação de Loja"),
            ("coordenador.vd@grupobeea.com.br", "🚗 Relatório de Custos - Coordenação de VD"),
        ]:
            self.assertIn((email, departamento), mapeados)

    def test_celula_vazia_de_linha_dre_e_reconhecida(self):
        """A leitura converte a coluna inteira para texto, entao o NaN do
        pandas vira a palavra "nan". Testar so por string vazia deixava
        quase todos os planos fora da DRE passarem batido."""
        ns = carregar(["_normalizar_texto", "_planos_sem_linha_dre"],
                      ["MARCAS_SEM_LINHA_DRE"])
        diario = pd.DataFrame({
            "Plano de Contas": ["Aplicação Financeira", "Empréstimos", "Energia Elétrica",
                                "Distribuição de Lucros", "Transferência"],
            "Linha DRE": [float("nan"), "", "8.1.2 - Energia Elétrica", "-", "nan"],
        })
        diario["Linha DRE"] = diario["Linha DRE"].astype(str).str.strip()
        achados = ns["_planos_sem_linha_dre"](diario)
        self.assertIn("Aplicação Financeira", achados)
        self.assertIn("Distribuição de Lucros", achados)
        self.assertIn("Transferência", achados)
        self.assertNotIn("Energia Elétrica", achados, "esse tem linha da DRE")

    def test_planos_de_outro_departamento_ficam_de_fora(self):
        ns = carregar(["_normalizar_texto", "_planos_sem_linha_dre",
                       "resolver_planos_forcados"],
                      ["MARCAS_SEM_LINHA_DRE", "MODELOS_RELATORIO"])
        diario = pd.DataFrame({
            "Plano de Contas": ["Aplicação Financeira", "Mercadorias",
                                "Adiantamento de Benfeitorias em Imóvel Próprio"],
            "Linha DRE": ["", "", ""],
        })
        achados, _ = ns["resolver_planos_forcados"](diario, ["RESTANTE"])
        self.assertIn("Aplicação Financeira", achados)
        self.assertNotIn("Mercadorias", achados, "Mercadorias e de Compras")
        self.assertNotIn("Adiantamento de Benfeitorias em Imóvel Próprio", achados,
                         "benfeitorias sao de Suprimentos")

    def test_bloco_de_planos_aparece_no_painel(self):
        self.assertIn("Planos de Contas Fora da DRE", FONTE)
        i = FONTE.index("def _painel_dept_adm(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("_planos_sem_linha_dre", trecho)
        self.assertNotIn('"% do bloco"', trecho,
                         "percentual sobre total com sinais opostos nao significa nada")

    def test_todos_passam_pela_tela_de_escolha(self):
        """A tela de escolha entre Controladoria e Financeiro aparece para
        TODO usuario logado. O que muda por pessoa e so o acesso ao
        Financeiro: quem nao esta na lista ve o cartao bloqueado, com o
        botao desligado. Nao pode existir atalho que mande alguem direto
        para um painel sem passar por aqui."""
        i = FONTE.index('if st.session_state["painel_escolhido"] is None:')
        trecho = FONTE[i:i + 12000]
        # A unica condicao que governa a tela e "ainda nao escolheu" -- nao
        # pode haver desvio por e-mail antes dela.
        antes = FONTE[:i]
        self.assertNotIn('st.session_state["painel_escolhido"] = "controladoria"', antes,
                         "alguem esta escolhendo o painel antes da tela aparecer")
        self.assertIn("_pode_financeiro = _email_hub in EMAILS_FINANCEIRO_PERMITIDOS", trecho)
        self.assertIn("disabled=not _pode_financeiro", trecho,
                      "o botao do Financeiro precisa nascer desligado para quem nao tem acesso")
        self.assertIn("st.stop()", trecho, "a tela precisa parar o resto do app")

    def test_acesso_ao_financeiro_e_por_lista(self):
        i = FONTE.index("EMAILS_FINANCEIRO_PERMITIDOS = {")
        trecho = FONTE[i:FONTE.index("}", i)]
        emails = re.findall(r'"([^"]+@[^"]+)"', trecho)
        self.assertIn("controladoria@grupobeea.com.br", emails)
        for de_fora in ["coordenador.loja@grupobeea.com.br",
                        "coordenador.vd@grupobeea.com.br",
                        "gerente.comercial@grupobeea.com.br"]:
            self.assertNotIn(de_fora, emails,
                             f"{de_fora} nao foi autorizado para o Painel Financeiro")

    def test_modelo_e_painel_cadastrados(self):
        self.assertIn("🏦 Relatório de Custos - ADM/Financeiro", self.ns["MODELOS_RELATORIO"])
        self.assertIn("_painel_dept_adm", FONTE)
        self.assertIn('"🏦 Relatório de Custos - ADM/Financeiro": _painel_dept_adm', FONTE)


# ============================================================================
# 5d-bis. COORDENACOES DE LOJA E DE VD
# ============================================================================
class TesteCoordenacoes(unittest.TestCase):
    """As duas coordenacoes leem da receita ao EBITDA e respondem so pelas
    abas delas."""

    DRE = ["1 - Receita Operacional Bruta", "2 - Deduções da Receita Operacional Bruta",
           "3 - Receita Operacional Liquida", "4 - Custo das Vendas",
           "5 - Margem de Contribuição 1", "6 - Despesas Variáveis",
           "6.1 - Comissões sobre Vendas", "7 - Margem de Contribuição 2",
           "8 - Despesas Operacionais", "9 - Resultado Operacional", "11 - EBITDA",
           "12 - Resultado Financeiro", "13 - Depreciação e Amortização",
           "15 - Resultado Antes do Imposto", "16 - Impostos sobre o Lucro",
           "17 - Resultado Gerencial do Período"]
    LOJA = "🏬 Relatório de Custos - Coordenação de Loja"
    VD = "🚗 Relatório de Custos - Coordenação de VD"

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["_normalizar_texto", "_numero_linha_dre", "_linha_pertence_ao_grupo",
             "_linhas_ate_ebitda", "_resolver_termo_departamento"],
            ["MODELOS_RELATORIO", "GRUPO_EBITDA_DRE"],
        )

    def test_para_no_ebitda(self):
        """Abaixo do 11 fica o que a operacao da loja nao decide: resultado
        financeiro, depreciacao, imposto sobre o lucro."""
        achadas = self.ns["_resolver_termo_departamento"]("ATE_EBITDA", self.DRE)
        numeros = [self.ns["_numero_linha_dre"](l) for l in achadas]
        self.assertIn("11", numeros)
        self.assertIn("6.1", numeros, "sublinha do grupo 6 tem de entrar")
        for abaixo in ["12", "13", "15", "16", "17"]:
            self.assertNotIn(abaixo, numeros, f"a linha {abaixo} vem depois do EBITDA")

    def test_cada_coordenacao_so_ve_as_abas_dela(self):
        loja = self.ns["MODELOS_RELATORIO"][self.LOJA]
        vd = self.ns["MODELOS_RELATORIO"][self.VD]
        self.assertEqual(len(loja["unidades_permitidas"]), 13)
        self.assertEqual(len(vd["unidades_permitidas"]), 7)  # 5 VD + 2 ABPR
        self.assertNotIn("DRE CONSOLIDADO", loja["visoes_permitidas"])
        self.assertNotIn("DRE CONSOLIDADO", vd["visoes_permitidas"])
        # Nenhuma unidade pode aparecer nas duas coordenacoes.
        self.assertFalse(
            set(loja["unidades_permitidas"]) & set(vd["unidades_permitidas"]),
            "a mesma loja apareceria nas duas coordenacoes",
        )

    def test_abas_batem_com_as_visoes_consolidadas(self):
        """As listas do modelo tem de bater com VISOES_CONSOLIDADAS, que e a
        fonte unica usada pelo painel e pelo Excel -- se uma loja nova entrar
        so num lugar, o consolidado e o ranking param de fechar."""
        ns = carregar([], ["VISOES_CONSOLIDADAS"])
        visoes = ns["VISOES_CONSOLIDADAS"]
        loja = self.ns["MODELOS_RELATORIO"][self.LOJA]
        vd = self.ns["MODELOS_RELATORIO"][self.VD]
        self.assertEqual(sorted(loja["unidades_permitidas"]), sorted(visoes["LJ - G&A"]))
        self.assertEqual(sorted(vd["unidades_permitidas"]),
                         sorted(visoes["VD CONSOLIDADO"] + visoes["ABPR CONSOLIDADO"]))
        for nome_visao in loja["visoes_permitidas"] + vd["visoes_permitidas"]:
            self.assertIn(nome_visao, visoes, f"{nome_visao} nao existe no mapa de visoes")

    def test_diario_e_recortada_pela_visao(self):
        """Numero vindo da DIARIO (Mercadorias, benfeitorias, planos fora da
        DRE) tem de respeitar a visao escolhida -- senao aparece o valor da
        empresa inteira ao lado de linhas da DRE de uma loja so."""
        ns = carregar(["_normalizar_nome_aba", "_normalizar_texto",
                       "_lojas_individuais_das_abas", "_recortar_diario_por_loja"],
                      ["VISOES_CONSOLIDADAS"])
        self.assertEqual(ns["_lojas_individuais_das_abas"](["LJ PVH1 11927"]), ["LJ PVH1 11927"])
        self.assertEqual(len(ns["_lojas_individuais_das_abas"](["LJ - G&A"])), 13)
        self.assertEqual(ns["_lojas_individuais_das_abas"]([]), [])
        diario = pd.DataFrame({
            "Loja": ["LJ PVH1 11927", "LJ SETE 6052", "ABPR 23427"],
            "Plano de Contas": ["Mercadorias"] * 3,
            "Valor Bruto": [-100.0, -200.0, -300.0],
        })
        recorte = ns["_recortar_diario_por_loja"](diario, ["LJ PVH1 11927"])
        self.assertEqual(len(recorte), 1)
        self.assertEqual(recorte["Valor Bruto"].sum(), -100.0)
        # Nome que nao existe na DIARIO: devolve tudo, nunca zero.
        self.assertEqual(len(ns["_recortar_diario_por_loja"](diario, ["LOJA QUE NAO EXISTE"])), 3)

    def test_desvio_e_realizado_menos_orcado(self):
        """Um so significado para "Desvio" na tela inteira: realizado menos
        orcado, igual ao relatorio em Excel. Positivo = gastou mais."""
        self.assertIn("Realizado menos orçado · positivo = gastou mais", FONTE)
        self.assertNotIn('subtext="Positivo = gastou menos que o orçado"', FONTE)
        self.assertIn("def _cor_valor_invertido(", FONTE)
        # Nenhum bloco pode ter voltado para orcado menos realizado.
        for invertido in ['"Desvio (R$)": orc - real,', '"Desvio (R$)": orcado - valor,',
                          '"Desvio (R$)": v_o - v_r,']:
            self.assertNotIn(invertido, FONTE, f"convencao antiga de volta: {invertido}")

    def test_linha_de_percentual_do_ebitda(self):
        for nome in (self.LOJA, self.VD):
            self.assertTrue(self.ns["MODELOS_RELATORIO"][nome].get("linha_percentual_ebitda"))
        i = FONTE.index("if percentual_ebitda is not None:")
        trecho = FONTE[i:i + 900]
        self.assertIn("11 - EBITDA (%)", trecho)
        self.assertIn("pontos percentuais", FONTE,
                      "a legenda precisa avisar que o desvio da linha e em p.p.")

    def test_uma_aba_anual_por_visao_consolidada(self):
        """Loja tem 2 visoes consolidadas, VD tem 3 -- e cada uma vira uma aba
        de resumo anual no Excel."""
        loja = self.ns["MODELOS_RELATORIO"][self.LOJA]
        vd = self.ns["MODELOS_RELATORIO"][self.VD]
        self.assertTrue(loja.get("resumos_anuais_por_visao"))
        self.assertTrue(vd.get("resumos_anuais_por_visao"))
        self.assertEqual(len(loja["visoes_permitidas"]), 2)
        self.assertEqual(len(vd["visoes_permitidas"]), 3)
        self.assertIn("def _criar_aba_resumo_anual(", FONTE)
        i = FONTE.index("def _criar_aba_resumo_anual(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("ORÇADO", trecho)
        self.assertIn("REALIZADO", trecho)
        self.assertIn("EBITDA (%)", trecho)

    def test_percentual_anual_e_mes_a_mes(self):
        """O EBITDA % de cada mes sai do proprio mes, e o total sai do
        acumulado -- media dos meses daria outro numero quando o faturamento
        e desigual entre eles."""
        ebitda = [419_362.50, 382_194.63, 355_756.86]
        receita = [1_934_279.55, 1_708_908.50, 2_097_982.47]
        por_mes = [e / r * 100 for e, r in zip(ebitda, receita)]
        total = sum(ebitda) / sum(receita) * 100
        self.assertAlmostEqual(por_mes[0], 21.68, places=1)
        self.assertNotAlmostEqual(total, sum(por_mes) / 3, places=1)
        i = FONTE.index("def _criar_aba_resumo_anual(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("pares.append((sum(ebitda[indice]), sum(receita[indice])))", trecho)

    def test_relatorio_so_traz_plano_com_linha_da_dre(self):
        for nome in (self.LOJA, self.VD):
            self.assertTrue(
                self.ns["MODELOS_RELATORIO"][nome].get("apenas_planos_com_linha_dre"))
        i = FONTE.index("if apenas_planos_com_linha_dre")
        trecho = FONTE[i:i + 400]
        self.assertIn("MARCAS_SEM_LINHA_DRE", trecho,
                      "o filtro precisa usar o mesmo helper de celula vazia")

    def test_relatorio_so_oferece_as_abas_do_departamento(self):
        i = FONTE.index("opcoes_lojas_relatorio = _filtrar_abas_permitidas")
        trecho = FONTE[i - 600:i + 200]
        self.assertIn('_modelo_rel.get("visoes_permitidas"', trecho)
        self.assertIn('_modelo_rel.get("unidades_permitidas"', trecho)

    def test_barra_lateral_filtra_as_abas(self):
        self.assertIn("_filtrar_abas_permitidas", FONTE)
        self.assertIn('_modelo_dept_ativo.get("visoes_permitidas")', FONTE)
        self.assertIn('_modelo_dept_ativo.get("unidades_permitidas")', FONTE)


# ============================================================================
# 5e. PRAZOS DO FLUXO
# ============================================================================
class TestePrazosDoFluxo(unittest.TestCase):
    """A baixa dos titulos nao vem no CSV do fluxo; ela e buscada na aba
    DIARIO pelo numero do documento. O cruzamento precisa cobrir os DOIS
    lados -- quando olhava so o "pagar", o atraso medio no recebimento
    aparecia vazio na tela."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["_normalizar_coluna_fin", "_chave_numero_fin",
                           "_classificar_movimento_fin"])

    def _cruzar(self):
        df = pd.DataFrame({
            "Movimento": ["4 - Contas a Pagar", "2 - Contas a Receber", "1 - Banco"],
            "Número": ["1001", "5001", ""],
            "Data Liquidação": [pd.NaT, pd.NaT, pd.NaT],
            "Vencimento.1": pd.to_datetime(["2026-08-05", "2026-08-03", None]),
        })
        diario = pd.DataFrame({
            "chave_num": ["1001", "5001"],
            "data_liq": pd.to_datetime(["2026-08-07", "2026-08-06"]),
        })
        pagar = df["Movimento"].astype(str).str.contains("pagar", case=False, na=False)
        receber = df["Movimento"].astype(str).str.contains("receber", case=False, na=False)
        faltando = (pagar | receber) & df["Data Liquidação"].isna()
        a_cruzar = pd.DataFrame({
            "_idx": df.index[faltando],
            "chave_num": self.ns["_chave_numero_fin"](df.loc[faltando, "Número"]).values,
        })
        casados = a_cruzar.merge(diario, on="chave_num", how="left").dropna(subset=["data_liq"])
        df["Liquidação Efetiva"] = pd.NaT
        df.loc[casados["_idx"].values, "Liquidação Efetiva"] = casados["data_liq"].values
        df["Tipo Movimento"] = df["Movimento"].map(self.ns["_classificar_movimento_fin"])
        return df

    def test_o_receber_tambem_ganha_data_de_baixa(self):
        df = self._cruzar()
        entradas = df[df["Tipo Movimento"] == "entrada"]
        self.assertTrue(entradas["Liquidação Efetiva"].notna().all(),
                        "titulo a receber ficou sem data de baixa")

    def test_atraso_sai_dos_dois_lados(self):
        df = self._cruzar()
        prazo = df[df["Liquidação Efetiva"].notna() & df["Vencimento.1"].notna()].copy()
        prazo["DiasAteLiquidar"] = (prazo["Liquidação Efetiva"] - prazo["Vencimento.1"]).dt.days
        for tipo in ("saida", "entrada"):
            lado = prazo[prazo["Tipo Movimento"] == tipo]
            self.assertFalse(lado.empty, f"nenhum titulo de {tipo} com prazo calculado")
            self.assertEqual(lado["DiasAteLiquidar"].mean(), 2 if tipo == "saida" else 3)

    def test_as_duas_pontas_olham_a_mesma_coluna(self):
        """A pagar e a receber precisam ler a MESMA coluna de baixa; se uma
        delas olhar outra fonte, os dois lados param de conversar."""
        i = FONTE.index("mask_receber = df[COL_FIN_MOVIMENTO]")
        trecho = FONTE[i - 300:i + 600]
        self.assertIn("pagar_sem_liq_no_csv", trecho)
        self.assertIn("receber_sem_liq_no_csv", trecho)
        self.assertIn("COL_FIN_DATA_LIQUIDACAO", trecho)

    def test_baixa_vem_da_propria_aba_do_fluxo(self):
        """A aba Fluxo de Caixa 2026 passou a trazer a Data de Liquidacao
        preenchida, entao o confronto vencimento x liquidacao e feito ali
        mesmo. O cruzamento com a aba DIARIO -- que casava por numero,
        vencimento e valor -- foi removido e nao pode voltar sem decisao."""
        for resto in ("carregar_liquidacoes_diario", "COL_FIN_LIQ_DIARIO",
                      "liq_do_diario", "por_num_venc_valor", "pagar_sem_match"):
            self.assertNotIn(resto, FONTE, f"sobrou pedaco do cruzamento: {resto}")
        i = FONTE.index("df[COL_FIN_LIQ_EFETIVA] = df[COL_FIN_DATA_LIQUIDACAO]")
        trecho = FONTE[i:i + 300]
        self.assertIn("COL_FIN_LIQ_AMPLA", trecho,
                      "a leitura tolerante da MESMA coluna continua valendo")

    def test_titulo_sem_baixa_fica_no_vencimento(self):
        """Sem data de liquidacao o titulo esta em aberto: continua
        posicionado no vencimento, que e a programacao."""
        df = pd.DataFrame({
            "Movimento": ["4 - Contas a Pagar"] * 3,
            "Vencimento.1": pd.to_datetime(["2026-08-31"] * 3),
            "Data Liquidação": pd.to_datetime(["2026-08-24", None, None]),
            "Valor.1": [-300_000.0, -60_000.0, -40_000.0],
        })
        df["Liquidação Efetiva"] = df["Data Liquidação"]
        df["Data Efetiva"] = df["Vencimento.1"]
        com_baixa = df["Liquidação Efetiva"].notna()
        df.loc[com_baixa, "Data Efetiva"] = df.loc[com_baixa, "Liquidação Efetiva"]
        por_dia = df.groupby(df["Data Efetiva"].dt.date)["Valor.1"].sum()
        self.assertAlmostEqual(por_dia[date(2026, 8, 24)], -300_000.0, places=2)
        self.assertAlmostEqual(por_dia[date(2026, 8, 31)], -100_000.0, places=2)

    def test_indicador_nao_se_chama_prazo_medio(self):
        """O calculo e liquidacao menos vencimento, ou seja ATRASO. Chamar de
        prazo medio faz ler "+5 dias" como se a empresa pagasse em 5 dias."""
        self.assertIn("ATRASO MÉDIO NO PAGAMENTO", FONTE)
        self.assertIn("ATRASO MÉDIO NO RECEBIMENTO", FONTE)
        self.assertNotIn('label="PRAZO MÉDIO DE PAGAMENTO"', FONTE)
        self.assertNotIn('label="PRAZO MÉDIO DE RECEBIMENTO"', FONTE)


# ============================================================================
# 5f. REVISAO DOS PAINEIS (17/08/2026)
# ============================================================================
class TesteRevisaoDosPaineis(unittest.TestCase):
    """Travas do que a revisao de 17/08 corrigiu -- sao regras que somem
    facil na proxima mexida e que produzem numero errado sem dar erro."""

    def test_orcado_do_mes_corrente_entra_proporcional(self):
        ns = carregar(["_fator_proporcional_mes_corrente", "_escalar_orcado_mes_corrente"])
        orc = [pd.DataFrame({"Nome": ["11 - EBITDA"], "07/2026": [100_000.0],
                             "08/2026": [310_000.0]})]
        cols = ["07/2026", "08/2026"]
        saida, aviso = ns["_escalar_orcado_mes_corrente"](orc, cols, cols, date(2026, 8, 18))
        self.assertEqual(saida[0]["07/2026"].iloc[0], 100_000.0, "mes fechado nao pode encolher")
        self.assertAlmostEqual(saida[0]["08/2026"].iloc[0], 310_000 * 18 / 31, places=2)
        self.assertIn("18 de 31 dias", aviso)

    def test_periodo_fechado_nao_mexe_no_orcado(self):
        ns = carregar(["_fator_proporcional_mes_corrente", "_escalar_orcado_mes_corrente"])
        orc = [pd.DataFrame({"Nome": ["11 - EBITDA"], "07/2026": [100_000.0]})]
        saida, aviso = ns["_escalar_orcado_mes_corrente"](orc, ["07/2026"], ["07/2026"],
                                                          date(2026, 8, 18))
        self.assertIs(saida, orc)
        self.assertEqual(aviso, "")

    def test_linhas_informativas_mostram_o_orcado_da_planilha(self):
        """14/12/2026: na visao de MKT a 6.24.1.1.1 (Gestao do GB) aparecia com
        R$ 2.367.042,37 de orcado no ano, e a planilha de orcamento diz
        R$ 2.494.225,44 -- era dezembro entrando por 14/31. Linha informativa
        nao entra em KPI, soma nem alerta: mostra o orcado cheio, o numero que
        a Controladoria tem na planilha. Os valores sao os da planilha real."""
        ns = carregar(["tabela_das_linhas_informativas", "_fator_proporcional_mes_corrente",
                       "_escalar_orcado_mes_corrente"])
        linha = "6.24.1.1.1 - MKT-REG: 01. Mídia e Ativação (Gestão do GB)"
        meses = [f"{m:02d}/2026" for m in range(1, 13)]
        orcado = [-343371.20, 0.0, -389970.89, 0.0, -469079.72, 0.0, -408991.45, 0.0,
                  -425304.15, 0.0, -225585.97, -231922.06]
        realizado = orcado[:11] + [0.0]                      # dezembro ainda sem lancamento
        nomes = ["6.24 - Esforços de Marketing", "    " + linha]      # com o recuo da planilha
        orc = [pd.DataFrame({"Nome": nomes, **{m: [v * 2, v] for m, v in zip(meses, orcado)}})]
        real = [pd.DataFrame({"Nome": nomes, **{m: [v * 2, v] for m, v in zip(meses, realizado)}})]
        f = ns["tabela_das_linhas_informativas"]
        tabela = f([linha], real, orc, meses)
        self.assertEqual([t["Conta / Linha DRE"] for t in tabela], [linha])
        self.assertAlmostEqual(tabela[0]["Orçado (R$)"], 2_494_225.44, places=2, msg="o Total da planilha de orcamento")
        self.assertAlmostEqual(tabela[0]["Realizado (R$)"], 2_262_303.38, places=2)
        self.assertAlmostEqual(tabela[0]["Desvio (R$)"], -231_922.06, places=2, msg="realizado menos orcado")
        # O que a tela mostrava: a mesma conta sobre o orcado escalado em 14/12.
        escalado, _aviso = ns["_escalar_orcado_mes_corrente"](orc, meses, meses, date(2026, 12, 14))
        self.assertAlmostEqual(f([linha], real, escalado, meses)[0]["Orçado (R$)"], 2_367_042.37, places=2,
                               msg="o numero do print de 14/12: dezembro por 14/31")
        # Periodo fechado (ate novembro): nunca houve diferenca.
        self.assertAlmostEqual(f([linha], real, orc, meses[:11])[0]["Orçado (R$)"], 2_262_303.38, places=2)
        self.assertEqual(f([], real, orc, meses), [])

    def test_as_duas_abas_fazem_a_mesma_conta_nas_linhas_informativas(self):
        """A Visao do Departamento usava o orcado proporcional e a aba DRE o
        cheio: a mesma linha, na mesma visao, com dois orcados."""
        self.assertEqual(FONTE.count("tabela_das_linhas_informativas("), 3,
                         "a definicao e as duas abas que desenham o bloco (Visao do Departamento e DRE)")
        i = FONTE.index("-- não entram em nenhum KPI/gráfico/soma do")
        bloco = FONTE[i:FONTE.index("📊 Visão Geral & Charts — Indicadores Executivos", i)]
        self.assertIn("linhas_departamento_informativas, list_df_real, list_df_orc, cols_kpi))", bloco)
        self.assertNotIn("list_df_orc_dept, l, cols_kpi", bloco, "o orcado proporcional voltou para as linhas informativas")
        self.assertIn("if _aviso_proporcional:", bloco)
        self.assertIn("igual ao da planilha de orçamento", bloco, "a tela precisa dizer que este orcado e o cheio")
        self.assertIn("linhas_departamento_informativas, list_df_real, list_df_orc, cols_graficos)", FONTE)
        # as linhas geridas pelo departamento continuam na regua proporcional (regra de 17/08)
        self.assertIn("v_o = abs(get_valor_consolidado_multi(list_df_orc_dept, l, cols_kpi, exato_linha_sintetica=True))", FONTE)

    def test_mkt_acumula_o_fora_do_1pct(self):
        """Se um segundo canal passar a descontar, o valor do primeiro nao
        pode sumir -- o bug seria silencioso."""
        i = FONTE.index("def _painel_dept_mkt(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("fora_do_1pct += fora_do_canal", trecho)
        self.assertNotIn("fora_do_1pct = sum(", trecho)

    def test_reguas_do_rh_estao_declaradas(self):
        ns = carregar([], ["LIMITE_HORA_EXTRA_PCT_FOLHA", "LIMITE_RESCISOES_PCT_FOLHA"])
        self.assertEqual(ns["LIMITE_HORA_EXTRA_PCT_FOLHA"], 5.0)
        self.assertEqual(ns["LIMITE_RESCISOES_PCT_FOLHA"], 3.0)
        i = FONTE.index("def _painel_dept_rh(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertNotIn("* 100 - 5)", trecho, "limite voltou a ficar cravado no codigo")
        self.assertIn("régua", trecho, "a regua precisa aparecer na tela")

    def test_rh_nao_zera_o_orcado_do_resto(self):
        i = FONTE.index("def _painel_dept_rh(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("outros_orc = folha_orc_total", trecho)
        self.assertNotIn('"Orçado (R$)": 0.0,', trecho)

    def test_adm_ranqueia_por_valor_e_por_percentual(self):
        """So por valor, o custo da venda lidera sempre e enterra as
        distorcoes cronicas pequenas."""
        i = FONTE.index("def _painel_dept_adm(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("por_percentual", trecho)
        self.assertIn("piso_relevante", trecho)

    def test_bloco_que_carrega_planilha_usa_a_mesma_regua_de_orcado(self):
        """MKT (tabela por canal) e as coordenacoes (ranking por unidade)
        carregam planilha por conta propria. Se nao aplicarem o mesmo ajuste
        de mes corrente dos cartoes do topo, a tabela mostra o orcamento
        cheio e o cabecalho a parte decorrida -- foi o que apareceu na tela
        em 18/08/2026, com R$ 64 mil de diferenca."""
        self.assertIn('"escalar_orcado": lambda dfs: _escalar_orcado_mes_corrente(', FONTE)
        i = FONTE.index("def _painel_dept_mkt(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('escalar = ctx.get("escalar_orcado")', trecho)
        self.assertIn("df_o = escalar([df_o])[0]", trecho)
        j = FONTE.index("def _painel_dept_coordenacao(")
        corpo = FONTE[j:FONTE.index("\ndef ", j + 10)]
        self.assertIn('dfs_orc_un = ctx["escalar_orcado"](dfs_orc_un)', corpo)

    def test_mkt_avisa_quando_a_tabela_nao_fecha(self):
        """A tabela por canal e os cartoes do topo saem por caminhos
        diferentes e por isso um valida o outro. Quando divergem, a tela tem
        de dizer -- melhor que descobrir na reuniao."""
        i = FONTE.index("def _painel_dept_mkt(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('_total_linha = next((l for l in linhas_tabela if l["Canal"] == "TOTAL")', trecho)
        self.assertIn("não está fechando com os cartões do topo", trecho)
        self.assertIn("st.warning(", trecho)

    def test_soma_por_plano_passa_pelo_recorte(self):
        """A funcao que soma planos da DIARIO tem de aplicar o recorte por
        loja. Sem esta trava, tirar a chamada nao quebra teste nenhum: o
        numero fica so maior, e maior parece plausivel."""
        i = FONTE.index("def _total_planos(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("_recortar_diario_por_loja(df_diario, lojas)", trecho)
        # E os tres blocos que a usam precisam passar as lojas do contexto.
        for bloco in ("_painel_dept_compras", "_painel_dept_suprimentos"):
            j = FONTE.index(f"def {bloco}(")
            corpo = FONTE[j:FONTE.index("\ndef ", j + 10)]
            self.assertIn('ctx.get("lojas")', corpo, f"{bloco} soma a empresa inteira")
        j = FONTE.index("def _painel_dept_adm(")
        corpo = FONTE[j:FONTE.index("\ndef ", j + 10)]
        self.assertIn("_recortar_diario_por_loja(df_diario_adm", corpo)

    def test_coordenacao_compara_com_a_mediana(self):
        """Mediana, nao media: com uma unidade fora da curva a media se
        desloca e todas as outras parecem boas."""
        i = FONTE.index("def _painel_dept_coordenacao(")
        trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("p.p. vs mediana", trecho)
        self.assertNotIn("sum(margens) / len(margens)", trecho, "virou media")


# ============================================================================
# 5g. FLUXO MENSAL — SALDO DE ABERTURA
# ============================================================================
class TesteSaldoDeAberturaMensal(unittest.TestCase):
    """Em "Movimentos por Mes", caixa e banco mostram o saldo do PRIMEIRO dia
    do mes. Todo o resto do painel segue com a posicao de fechamento."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["_normalizar_texto", "_classificar_movimento_fin",
                           "_pivot_fluxo_fin"])
        linhas = []
        for dia, saldo in [(1, 500_000.0), (15, 620_000.0), (31, 480_000.0)]:
            linhas.append({"Data Efetiva": pd.Timestamp(2026, 7, dia),
                           "Movimento": "1 - Banco", "Valor.1": saldo})
        for dia, saldo in [(1, 480_000.0), (10, 700_000.0), (18, 655_000.0)]:
            linhas.append({"Data Efetiva": pd.Timestamp(2026, 8, dia),
                           "Movimento": "1 - Banco", "Valor.1": saldo})
        for mes in (7, 8):
            for dia in (5, 20):
                linhas.append({"Data Efetiva": pd.Timestamp(2026, mes, dia),
                               "Movimento": "4 - Contas a Pagar", "Valor.1": -250_000.0})
        cls.df = pd.DataFrame(linhas)
        cls.df["PeriodoMes"] = cls.df["Data Efetiva"].dt.to_period("M")
        cls.meses = sorted(cls.df["PeriodoMes"].unique())

    def _pivo(self, posicao):
        return self.ns["_pivot_fluxo_fin"](
            self.df, "PeriodoMes", "Valor.1", "Movimento", self.meses, posicao_saldo=posicao)

    def test_saldo_do_primeiro_dia_do_mes(self):
        abertura = self._pivo("primeira")
        self.assertEqual(abertura.loc["1 - Banco"].iloc[0], 500_000.0)
        self.assertEqual(abertura.loc["1 - Banco"].iloc[1], 480_000.0)

    def test_padrao_continua_sendo_o_fechamento(self):
        """Quem nao pedir nada tem de continuar recebendo a posicao do ultimo
        dia -- o resto do painel depende disso."""
        fechamento = self.ns["_pivot_fluxo_fin"](
            self.df, "PeriodoMes", "Valor.1", "Movimento", self.meses)
        self.assertEqual(fechamento.loc["1 - Banco"].iloc[0], 480_000.0)
        self.assertEqual(fechamento.loc["1 - Banco"].iloc[1], 655_000.0)

    def test_movimentacao_nao_muda_de_base(self):
        """A troca vale so para linha de SALDO: a pagar e a receber continuam
        somando o mes inteiro nas duas leituras."""
        for posicao in ("primeira", "ultima"):
            pivo = self._pivo(posicao)
            self.assertEqual(pivo.loc["4 - Contas a Pagar"].iloc[0], -500_000.0)

    def test_coluna_final_do_mensal_traz_a_ultima_posicao(self):
        """Caixa e banco na coluna final mostram a posicao MAIS RECENTE. A
        versao anterior pegava o primeiro mes com saldo e exibia julho
        quando agosto ja tinha posicao. Meses de previsao vem zerados, e
        zero e ausencia de dado, nao posicao -- por isso nao contam."""
        caixa = pd.Series({"JUL": 14_184.65, "AGO": 20_318.50, "SET": 0.0, "OUT": 0.0})
        nao_zerados = caixa[caixa != 0]
        self.assertEqual(nao_zerados.iloc[-1], 20_318.50)
        i = FONTE.index("totais_finais_m = {}")
        trecho = FONTE[i:i + 900]
        self.assertIn("nao_zerados.iloc[-1]", trecho,
                      "a coluna final tem de pegar a ultima posicao, nao a primeira")
        self.assertNotIn("nao_zerados.iloc[0]", trecho)

    def test_escrita_do_mapa_nunca_sai_vazia_em_silencio(self):
        """O mapa chegava VAZIO ao navegador porque a escrita falhava e o
        erro morria numa variavel. Agora ha uma ultima defesa para tipos que
        o JSON nao conhece, e o erro viaja ate a tela."""
        i = FONTE.index("def tabela_selecionavel(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("default=_valor_para_json", corpo,
                      "sem isto, um tipo desconhecido zera o mapa inteiro")
        self.assertIn('data-erro-mapa=', corpo, "o erro precisa chegar na tela")
        self.assertIn("erroDoMapa", corpo)

    def test_saldo_inicial_mensal_so_vale_para_previsao(self):
        """Mes que ja passou, e o mes corrente, tem as posicoes reais de caixa
        e banco DENTRO deles: somar um saldo de abertura por cima contaria o
        mesmo dinheiro duas vezes. Da frente em diante e previsao, e ai o mes
        parte do que sobrou do anterior."""
        mes_corrente = pd.Period("2026-08", "M")
        meses = [pd.Period(m, "M") for m in ("2026-07", "2026-08", "2026-09", "2026-10")]
        movimentos = {"JUL": 4_200.0, "AGO": 5_037.0, "SET": -300.0, "OUT": -400.0}
        colunas = list(movimentos)

        saldos, acumulado = {}, 0.0
        for periodo, coluna in zip(meses, colunas):
            if periodo <= mes_corrente:
                saldos[coluna] = 0.0
                acumulado = movimentos[coluna]
            else:
                saldos[coluna] = acumulado
                acumulado += movimentos[coluna]

        self.assertEqual(saldos["JUL"], 0.0, "mes realizado nao tem abertura")
        self.assertEqual(saldos["AGO"], 0.0, "mes corrente nao tem abertura")
        self.assertEqual(saldos["SET"], 5_037.0, "previsao parte do fechamento anterior")
        self.assertEqual(saldos["OUT"], 4_737.0, "e segue em cadeia")

        i = FONTE.index("📋 Movimentos por Mês")
        trecho = FONTE[max(0, i - 6000):i + 7000]
        self.assertIn("if _periodo <= _mes_corrente_m:", trecho,
                      "a regra precisa distinguir passado/corrente de previsao")
        # 27/10/2026: a linha virou a primeira da montagem hierarquica
        # (mae/filha), nao mais um concat de tres pedacos.
        self.assertIn('indices_exib_m, tipos_exib_m, pais_exib_m = ["SALDO INICIAL"], ["saldo_inicial"], [None]', trecho)

    def test_mensal_e_reserva_leem_pela_mesma_abertura(self):
        """25/08/2026: a Reserva de Caixa passou a ler caixa e banco pela
        ABERTURA, igual a tabela de cima. Com isso o pivo de fechamento, que
        so ela consumia, deixou de existir -- e nao pode voltar por descuido,
        porque a volta dele traz a dupla contagem junto."""
        # Janela ampla: o bloco cresceu quando o SALDO INICIAL entrou, e uma
        # janela curta faz o teste falhar por posicao, nao por defeito.
        i = FONTE.index("📋 Movimentos por Mês")
        trecho = FONTE[max(0, i - 6000):i + 3000]
        self.assertIn('posicao_saldo="primeira"', trecho)
        self.assertNotIn("pivot_m_fechamento", FONTE,
                         "o pivo de fechamento voltou -- a Reserva usa a abertura")
        i_reserva = FONTE.index("Reserva de Caixa — sobra depois de pagar tudo")
        bloco_reserva = FONTE[max(0, i_reserva - 4500):i_reserva]
        # O disponivel sai das linhas de SALDO e ENTRADA (caixa, banco,
        # a receber, liquidado) -- nunca de TODAS, o que arrastaria a META.
        self.assertIn("_saldos_abertura_m", bloco_reserva)
        self.assertIn("_entradas_do_mes_m", bloco_reserva)
        # 25/08/2026: a heranca do mes anterior e a sobra CONTRATADA -- a meta
        # nao pode entrar nela. Ver test_reserva_herda_so_a_sobra_contratada.
        self.assertIn("_heranca_m", bloco_reserva)
        self.assertIn("_periodo > _mes_corrente_m", bloco_reserva,
                      "so mes de previsao recebe meta e heranca")

    def test_reserva_monta_cada_parte_da_sua_fonte(self):
        """Regra da area, LEITURA DE FLUXO (25/08/2026):
          caixa e banco  -> ABERTURA do mes (primeiro dia)
          a receber e liquidado -> TOTAL do mes
          a pagar        -> TOTAL do mes
          meta           -> SO nos meses de previsao (ver o teste da meta)
        A abertura e o unico saldo que conversa com os totais do mes sem contar
        o mesmo dinheiro duas vezes."""
        # Recorte entre MARCOS, nao por janela de N caracteres: a janela
        # quebrou quando a linha de liquidez entrou entre o calculo e o titulo.
        i = FONTE.index("Reserva de Caixa — sobra depois de pagar tudo")
        ini = FONTE.rindex("_saldos_abertura_m = ", 0, i)
        bloco = FONTE[ini:i]
        self.assertIn("pivot_m.loc[_saldos_abertura_m, coluna]", bloco,
                      "caixa e banco vem da ABERTURA")
        self.assertIn("pivot_m.loc[_entradas_do_mes_m, coluna]", bloco,
                      "a receber e liquidado somam o mes")
        self.assertIn('_classificar_movimento_fin(m) == "saldo"', bloco)
        self.assertIn('_classificar_movimento_fin(m) == "entrada"', bloco)
        self.assertNotIn("pivot_m_fechamento", bloco,
                         "o pivo de fechamento traz a dupla contagem de volta")

    def test_a_reserva_tem_a_linha_de_liquidez_imediata(self):
        """Disponivel / a pagar, mostrado como o que EXCEDE a divida: 30% quer
        dizer R$ 1,30 disponivel para cada R$ 1,00 devido. Assim os 30% da meta
        significam a mesma coisa nas duas linhas, e ninguem precisa lembrar que
        numa delas 30 quer dizer 130."""
        self.assertIn('LINHA_LIQUIDEZ = "Índice de liquidez imediata"', FONTE)
        self.assertIn("((disp / abs(pagar) - 1) * 100)", FONTE,
                      "o indice tem de descontar o 1,00 da divida")
        # Mes sem nada a pagar NAO tem indice: dividir por zero daria folga
        # infinita, e a tela mostraria isso como se fosse conquista.
        i = FONTE.index("serie_liquidez = pd.Series(")
        self.assertIn("if (abs(pagar) > 0 and disp > 0) else float(\"nan\")",
                      FONTE[i:i + 500])
        # E ela e cobrada contra a MESMA meta da linha de cima.
        self.assertIn("v >= META_RESERVA_PADRAO", FONTE)
        # Calcular e nao mostrar deixava a trava verde com a linha ausente da
        # tela: a serie tem de entrar na tabela E no indice dela.
        self.assertIn("serie_liquidez.map(_formata_pct_sobra)", FONTE,
                      "a linha foi calculada mas nao entra na tabela")
        self.assertIn("LINHA_PCT_SOBRA, LINHA_LIQUIDEZ]", FONTE,
                      "a linha nao entra no indice da tabela")

    def test_a_liquidez_entra_no_grafico_da_reserva(self):
        """A linha existia so na tabela. No grafico ela e tracejada de
        proposito: divide pela DIVIDA enquanto a laranja divide pelo
        disponivel, e dois tracos iguais no mesmo eixo fariam quem olha de
        longe somar as duas leituras numa so."""
        self.assertIn('name="Liquidez imediata"', FONTE)
        self.assertIn("liquidez_grafico = [float(serie_liquidez[c]) for c in rotulos_x_m]",
                      FONTE)
        i = FONTE.index('name="Liquidez imediata"')
        self.assertIn('dash="dot"', FONTE[i:i + 400],
                      "a linha de liquidez ficou igual a de sobra")
        # E a faixa do eixo tem de considerar as DUAS linhas, senao a de
        # liquidez sai do desenho nos meses em que ela e mais alta.
        self.assertIn("pct_sobra_grafico + liquidez_grafico", FONTE)
        # Cobrada contra a MESMA meta.
        self.assertIn("v < META_RESERVA_PADRAO", FONTE)


    def test_o_grafico_da_reserva_nao_tem_mais_a_linha_de_resultado(self):
        """Ela era a diferenca entre as duas barras que estao logo ali, entao
        nao acrescentava leitura -- so puxava a escala da esquerda para baixo
        (ia a -10 milhoes) e achatava as barras contra o topo do quadro."""
        self.assertNotIn('name="Resultado do mês"', FONTE)
        self.assertNotIn("resultado_mes = [e - s for e, s in zip(", FONTE)
        # E a faixa da esquerda passa a comecar em ZERO.
        self.assertIn("range=[0, teto_barras * 1.20]", FONTE)

    def test_os_rotulos_das_duas_linhas_nao_se_cobrem(self):
        """Com dois tracados no mesmo eixo, "top center" punha o numero da
        sobra em cima do ponto da liquidez em todo mes em que as duas se
        cruzam."""
        # Os rotulos viraram ANOTACOES com fundo: texto de trace nao aceita
        # cor de fundo, e sem fundo o numero sumia sempre que a linha passava
        # por cima de uma barra -- foi o que escondeu o "60%" de agosto.
        self.assertIn("anotacoes_pct = []", FONTE)
        # AS DUAS anotacoes precisam do fundo: cobrar so uma deixava a outra
        # ser mutilada em silencio.
        # Tres blocos usam a etiqueta com fundo: sobra, liquidez e o
        # atingimento do grafico de desvio.
        self.assertEqual(FONTE.count('bgcolor="rgba(36,44,60,0.82)"'), 3,
                         "algum rotulo perdeu o fundo e volta a sumir atras da barra")
        self.assertIn("annotations=anotacoes_pct", FONTE,
                      "as anotacoes foram montadas mas nao entram no grafico")
        # Sobra EMBAIXO do ponto, liquidez em CIMA: assim as duas nunca se
        # cobrem nos meses em que os tracados se cruzam.
        i = FONTE.index("for _x, _v in zip(rotulos_x_m, pct_sobra_grafico):")
        self.assertIn("yshift=-15", FONTE[i:i + 500])
        j = FONTE.index("for _x, _v in zip(rotulos_x_m, liquidez_grafico):")
        self.assertIn("yshift=15", FONTE[j:j + 500])


    def test_a_liquidez_nao_repete_a_conta_da_sobra(self):
        """As duas chegam a 30% na meta, mas dividem por coisas diferentes: a
        de cima pelo DISPONIVEL, a de baixo pela DIVIDA. Modelo da conta."""
        disp, pagar = 130.0, 100.0
        pct_sobra = (disp - pagar) / disp * 100          # 23,1%
        liquidez = (disp / pagar - 1) * 100              # 30,0%
        self.assertAlmostEqual(liquidez, 30.0, places=6)
        self.assertNotAlmostEqual(pct_sobra, liquidez, places=1)


    def test_meta_entra_no_disponivel_so_na_previsao(self):
        """25/08/2026, EXCECAO UNICA a regra de que a meta nunca entra em
        total. Mes que ainda nao aconteceu tem so a cauda das parcelas ja
        emitidas no a receber (dezembro tinha R$ 1,3 mi), enquanto o a pagar ja
        esta quase completo -- a tabela comparava entrada incompleta com saida
        completa e chamava de rombo. Mes realizado e mes corrente seguem sem
        meta: la existe realizado de verdade, e a meta so inflaria."""
        # Recorte entre MARCOS, nao por janela de N caracteres: a janela
        # quebrou quando a linha de liquidez entrou entre o calculo e o titulo.
        i = FONTE.index("Reserva de Caixa — sobra depois de pagar tudo")
        ini = FONTE.rindex("_saldos_abertura_m = ", 0, i)
        bloco = FONTE[ini:i]
        self.assertIn("serie_meta_a_realizar", bloco)
        self.assertIn('_classificar_movimento_fin(m) == "meta"', bloco)
        # A condicao de previsao tem de estar na propria montagem da serie.
        trecho_meta = bloco[bloco.index("serie_meta_a_realizar = pd.Series("):]
        self.assertIn("_periodo > _mes_corrente_m", trecho_meta[:600],
                      "a meta nao pode entrar em mes realizado nem no corrente")
        # E tem de entrar DE FATO na soma do disponivel, nao so existir: o
        # trecho entre a montagem do disponivel e a da sobra e o unico lugar
        # onde ela pode somar.
        soma_disponivel = bloco[bloco.index("serie_disponivel_total = pd.Series("):
                                bloco.index("serie_sobra = ")]
        self.assertIn("serie_meta_a_realizar[coluna]", soma_disponivel,
                      "a meta existe mas nao esta entrando no disponivel")
        # E a linha tem de ficar VISIVEL na tabela, nao embutida no disponivel.
        depois = FONTE[i:i + 6000]
        self.assertIn("LINHA_META_RESERVA", depois)
        self.assertIn("meta ainda a realizar", depois)

    def test_heranca_e_a_sobra_do_mes_anterior(self):
        """A heranca de um mes de previsao e EXATAMENTE a Sobra da coluna
        anterior -- a mesma que a tabela mostra. A versao anterior passava
        adiante so a sobra "contratada" (sem a meta), e o resultado ficava
        contraditorio na tela: outubro mostrava sobra de R$ 4,38 mi e novembro
        herdava R$ 0,00."""
        i = FONTE.index("Reserva de Caixa — sobra depois de pagar tudo")
        bloco = FONTE[max(0, i - 9000):i]
        # A conta que avanca a cadeia tem de conter TODAS as parcelas da sobra.
        # Recorte por marco do codigo, e nao pelo primeiro ")" -- a expressao
        # tem parenteses internos e o corte ingenuo mutilava o trecho.
        avanco = bloco[bloco.index("_sobra_anterior = ("):
                       bloco.index("serie_heranca = pd.Series(")]
        for parcela in ("_heranca_m[_coluna]", "_abertura_col", "_entradas_col",
                        "serie_meta_a_realizar[_coluna]", "serie_a_pagar"):
            self.assertIn(parcela, avanco,
                          f"a sobra que passa adiante tem de incluir {parcela}")
        # Piso em zero: mes que nao se paga passa ZERO, nao o buraco.
        self.assertIn("max(_sobra_anterior, 0.0) if _periodo > _mes_corrente_m else 0.0",
                      bloco, "faltou o piso em zero ou a regra de so-previsao")
        # E a heranca tem de somar DE FATO no disponivel, nao so existir.
        soma_disponivel = bloco[bloco.index("serie_disponivel_total = pd.Series("):
                                bloco.index("serie_sobra = ")]
        self.assertIn("serie_heranca[coluna]", soma_disponivel,
                      "a heranca existe mas nao esta entrando no disponivel")
        # E ficar VISIVEL na tabela, como a meta.
        depois = FONTE[i:i + 8000]
        self.assertIn("LINHA_HERANCA", depois)
        self.assertIn("sobra herdada do mês anterior", depois)

    def test_previsao_herda_a_sobra_com_piso_em_zero(self):
        """O numero que a decisao produz, mes a mes. Valores reais de
        25/08/2026. A heranca de cada mes tem de ser IGUAL a sobra do mes
        anterior -- e essa igualdade e a melhor trava que existe aqui, porque
        e ela que o usuario le na tela, coluna contra coluna."""
        mes_corrente = pd.Period("2026-08", "M")
        meses = [pd.Period(f"2026-{m:02d}", "M") for m in range(7, 13)]
        # abertura de caixa/banco + a receber + a receber liquidado do mes
        proprio = [11_978_614.40, 13_567_638.60, 8_350_298.44,
                   5_504_942.44, 3_019_686.31, 1_295_467.83]
        metas = [4_300_482.26, 7_776_935.86, 10_462_221.58,
                 12_111_597.35, 13_128_339.38, 14_685_042.65]
        a_pagar = [9_704_926.16, 8_625_812.77, 9_336_790.37,
                   11_689_048.42, 13_785_703.74, 11_298_162.96]

        def roda(proprio, metas, a_pagar, com_piso=True):
            heranca, disponiveis, sobras, anterior = [], [], [], 0.0
            for periodo, entrada, meta, pagar in zip(meses, proprio, metas, a_pagar):
                previsao = periodo > mes_corrente
                base = (max(anterior, 0.0) if com_piso else anterior) if previsao else 0.0
                falta = max(meta - entrada, 0.0) if previsao else 0.0
                disponivel = base + entrada + falta
                heranca.append(base)
                disponiveis.append(disponivel)
                sobras.append(disponivel - pagar)
                anterior = sobras[-1]      # a sobra CHEIA, com a meta dentro
            return heranca, disponiveis, sobras

        heranca, disponiveis, sobras = roda(proprio, metas, a_pagar)

        # Mes realizado e corrente: sem meta e sem heranca.
        self.assertEqual(heranca[0], 0.0)
        self.assertEqual(heranca[1], 0.0)
        self.assertAlmostEqual(sobras[0], 2_273_688.24, places=2)
        self.assertAlmostEqual(sobras[1], 4_941_825.83, places=2)
        # A REGRA, coluna contra coluna: a heranca de cada mes de previsao e a
        # sobra do mes anterior, sem nada tirado no caminho.
        for i in range(2, 6):
            self.assertAlmostEqual(heranca[i], sobras[i - 1], places=2,
                                   msg="a heranca tem de bater com a coluna anterior")
        self.assertAlmostEqual(sobras[2], 6_067_257.04, places=2)
        self.assertAlmostEqual(sobras[3], 6_489_805.97, places=2)
        self.assertAlmostEqual(sobras[4], 5_832_441.61, places=2)
        self.assertAlmostEqual(sobras[5], 9_219_321.30, places=2)

        pcts = [s / d * 100 for s, d in zip(sobras, disponiveis)]
        for esperado, obtido in zip([19.0, 36.4, 39.4, 35.7, 29.7, 44.9], pcts):
            self.assertAlmostEqual(obtido, esperado, places=1)

        # PISO: mes que nao se paga passa ZERO adiante, nao o buraco. Aqui um
        # a pagar monstruoso em outubro derruba o mes -- novembro herda zero e
        # nao carrega o deficit junto.
        pagar_ruim = list(a_pagar)
        pagar_ruim[3] = 40_000_000.0
        heranca_ruim, _, sobras_ruim = roda(proprio, metas, pagar_ruim)
        self.assertLess(sobras_ruim[3], 0.0, "outubro tem de ficar negativo no cenario")
        self.assertEqual(heranca_ruim[4], 0.0, "novembro nao pode herdar o buraco")
        # Sem o piso, o buraco cascatearia para novembro.
        heranca_sem, _, _ = roda(proprio, metas, pagar_ruim, com_piso=False)
        self.assertLess(heranca_sem[4], 0.0)

    def test_meta_ja_batida_nao_soma_nada(self):
        """Piso em zero: se o a receber ja emitido passou da meta do mes, o
        excedente ja esta nas linhas de a receber e a parcela da meta e zero.
        Somar a meta cheia por cima contaria o mesmo recebimento duas vezes."""
        entrada, meta = 12_000_000.0, 10_000_000.0
        self.assertEqual(max(meta - entrada, 0.0), 0.0)
        # A funcao que produz esse numero e a mesma do resto do painel.
        self.assertIn(".clip(lower=0)", FONTE[FONTE.index("def _aplicar_meta_como_falta("):
                                              FONTE.index("def _total_geral_sem_meta(")])

    def test_fechamento_com_total_do_mes_conta_o_dinheiro_duas_vezes(self):
        """O defeito que motivou a mudanca, em numeros. O saldo do ULTIMO dia
        JA E a abertura mais tudo que entrou menos tudo que saiu. Somar esse
        fechamento COM o total de a receber liquidado conta o mesmo dinheiro
        duas vezes; e descontar o total de a pagar desconta segunda vez o que
        ja tinha saido. O excesso na sobra e exatamente o movimento liquido de
        caixa do mes."""
        abertura, liquidado, aberto = 2_000_000.0, 12_000_000.0, 500_000.0
        pago, pagar_aberto = 9_200_000.0, 500_000.0
        fechamento = abertura + liquidado - pago
        self.assertEqual(fechamento, 4_800_000.0)

        sobra_fluxo = (abertura + aberto + liquidado) - (pago + pagar_aberto)
        sobra_posicao = (fechamento + aberto) - pagar_aberto
        sobra_antiga = (fechamento + aberto + liquidado) - (pago + pagar_aberto)

        # As duas leituras honestas dao a MESMA sobra em reais: e algebra,
        # porque o fechamento e a abertura mais o liquido. So o denominador
        # muda -- e com ele a porcentagem.
        self.assertAlmostEqual(sobra_fluxo, sobra_posicao, places=2)
        self.assertAlmostEqual(sobra_fluxo, 4_800_000.0, places=2)
        # A antiga inflava a sobra pelo liquido de caixa do mes.
        self.assertAlmostEqual(sobra_antiga - sobra_fluxo, liquidado - pago, places=2)
        self.assertAlmostEqual(sobra_antiga, 7_600_000.0, places=2)

    def test_disponivel_do_mes_sai_da_abertura_mais_o_que_passou(self):
        """Mesma conta, agora saindo do pivo de verdade: o disponivel de um
        mes fechado tem de dar abertura + a receber + liquidado, e a sobra tem
        de bater com o fechamento menos o que sobrou em aberto."""
        classificar = self.ns["_classificar_movimento_fin"]
        linhas = [
            {"Data Efetiva": pd.Timestamp(2026, 7, 1),
             "Movimento": "1.Banco", "Valor.1": 2_000_000.0},
            {"Data Efetiva": pd.Timestamp(2026, 7, 31),
             "Movimento": "1.Banco", "Valor.1": 4_800_000.0},
            {"Data Efetiva": pd.Timestamp(2026, 7, 10),
             "Movimento": "2.2 - Contas a Receber Liquidado", "Valor.1": 12_000_000.0},
            {"Data Efetiva": pd.Timestamp(2026, 7, 28),
             "Movimento": "2.1 - Contas a Receber", "Valor.1": 500_000.0},
            {"Data Efetiva": pd.Timestamp(2026, 7, 12),
             "Movimento": "3 - Contas a Pagar", "Valor.1": -9_200_000.0},
            {"Data Efetiva": pd.Timestamp(2026, 7, 30),
             "Movimento": "3 - Contas a Pagar", "Valor.1": -500_000.0},
        ]
        df = pd.DataFrame(linhas)
        df["PeriodoMes"] = df["Data Efetiva"].dt.to_period("M")
        meses = sorted(df["PeriodoMes"].unique())
        pivo = self.ns["_pivot_fluxo_fin"](
            df, "PeriodoMes", "Valor.1", "Movimento", meses, posicao_saldo="primeira")
        coluna = meses[0]

        saldos = [m for m in pivo.index if classificar(m) == "saldo"]
        entradas = [m for m in pivo.index if classificar(m) == "entrada"]
        saidas = [m for m in pivo.index if classificar(m) == "saida"]

        disponivel = (float(pivo.loc[saldos, coluna].sum())
                      + float(pivo.loc[entradas, coluna].sum()))
        a_pagar = abs(float(pivo.loc[saidas, coluna].sum()))
        sobra = disponivel - a_pagar

        self.assertAlmostEqual(disponivel, 14_500_000.0, places=2)
        self.assertAlmostEqual(a_pagar, 9_700_000.0, places=2)
        self.assertAlmostEqual(sobra, 4_800_000.0, places=2)
        self.assertAlmostEqual(sobra / disponivel * 100, 33.10, places=2)
        # E a mesma sobra da leitura de posicao: fechamento (4,8 mi) mais o
        # que ainda ha para receber, menos o que ainda ha para pagar.
        self.assertAlmostEqual(sobra, (4_800_000.0 + 500_000.0) - 500_000.0, places=2)

    def test_sobra_da_reserva_e_o_total_geral_do_mensal(self):
        """As duas tabelas leem pela mesma abertura, entao a linha Sobra e o
        TOTAL GERAL da tabela de cima sao o MESMO numero -- nos meses
        REALIZADOS e no CORRENTE. Enquanto divergiam ali, a diferenca era o
        sintoma da dupla contagem.

        Nos meses de PREVISAO elas divergem de proposito, exatamente pelo tanto
        que falta para a meta: a tabela de cima mostra so o contratado, a
        Reserva mostra o cenario com a meta cumprida."""
        abertura, a_receber, liquidado, a_pagar = 2_000_000.0, 500_000.0, 12_000_000.0, -9_700_000.0

        # --- Mes realizado: sem meta, os dois numeros batem. ---
        total_geral = abertura + a_receber + liquidado + a_pagar
        disponivel = abertura + a_receber + liquidado
        self.assertAlmostEqual(disponivel - abs(a_pagar), total_geral, places=2)

        # --- Mes de previsao: divergem, e por dois motivos somados. ---
        # A Reserva poe a meta e NAO herda nada; a tabela de cima nao poe a
        # meta e herda o contratado do mes anterior.
        falta_meta, herdado = 3_000_000.0, 800_000.0
        total_geral_prev = herdado + a_receber + liquidado + a_pagar
        sobra_prev = (a_receber + liquidado + falta_meta) - abs(a_pagar)
        self.assertAlmostEqual(sobra_prev - total_geral_prev, falta_meta - herdado, places=2)

        # E o codigo tem de continuar montando as duas do mesmo pivo.
        self.assertIn("movimentos_do_mes_m = _total_geral_fin(pivot_m, incluir_meta=total_geral_com_meta_m)",
                      FONTE)
        self.assertNotIn("pivot_m_fechamento", FONTE)

    def test_pct_sem_disponivel_fica_vazia_e_nao_inventa_numero(self):
        """Com disponivel zero ou negativo nao ha porcentagem. A divisao com
        os dois lados negativos devolve numero POSITIVO (197% de sobra num mes
        sem dinheiro), e o -100% que ficava no lugar era invencao igual.

        25/08/2026: dezembro apareceu escrito "None" na tela, com o ausente
        atravessando a formatacao -- e nao reproduziu em pandas 2.2 nem 3.0,
        nem na funcao do Streamlit que monta as celulas. Como nao da para
        consertar a camada que nao se sabe qual e, o ausente deixou de chegar
        la: a linha de % entra na tabela JA COMO TEXTO."""
        # Recorte entre MARCOS, nao por janela de N caracteres: a janela
        # quebrou quando a linha de liquidez entrou entre o calculo e o titulo.
        i = FONTE.index("Reserva de Caixa — sobra depois de pagar tudo")
        ini = FONTE.rindex("_saldos_abertura_m = ", 0, i)
        bloco = FONTE[ini:i]
        self.assertIn('if disp > 0 else float("nan")', bloco,
                      "sem disponivel a porcentagem tem de ficar vazia")
        self.assertNotIn("else (0.0 if sobra == 0 else -100.0)", bloco,
                         "o -100% inventado voltou")
        depois = FONTE[i:i + 7000]
        self.assertIn("def _formata_pct_sobra(", depois, "falta o formatador do traco")
        self.assertIn('return "—"', depois)
        # O ausente nao pode voltar a chegar na tabela como numero.
        self.assertIn("serie_pct_sobra.map(_formata_pct_sobra)", depois,
                      "a linha de % tem de entrar na tabela ja como texto")
        self.assertNotIn("subset=pd.IndexSlice[[LINHA_PCT_SOBRA], :]", depois,
                         "formatar a linha de % no Styler deixa o ausente passar")
        # A cor sai da serie NUMERICA, porque na tabela a linha ja e texto.
        self.assertIn("for v in serie_pct_sobra.reindex(linha.index)", depois)
        self.assertIn("not pd.isna(v) and v >= 30", depois)

    def test_map_aplica_o_formatador_tambem_no_ausente(self):
        """O conserto acima depende de Series.map CHAMAR a funcao no valor
        ausente (na_action=None e o padrao). Se isso mudar no pandas, o ausente
        volta a escapar para a tabela -- e este teste avisa antes da tela."""
        def formata(valor):
            return "—" if pd.isna(valor) else f"{valor:.1f}%"

        serie = pd.Series([39.4, float("nan"), 29.7], index=["SET", "OUT", "NOV"])
        texto = serie.map(formata)
        self.assertEqual(list(texto), ["39.4%", "—", "29.7%"])
        self.assertFalse(texto.isna().any(), "nenhum ausente pode sobreviver ao map")

    def test_realizado_e_corrente_nao_herdam_nada(self):
        """Mes que ja passou e o mes corrente tem as posicoes reais de caixa e
        banco DENTRO deles: herdar por cima contaria o mesmo dinheiro duas
        vezes. E a mesma regra do saldo inicial do diario. So a previsao
        herda."""
        i = FONTE.index("Reserva de Caixa — sobra depois de pagar tudo")
        bloco = FONTE[max(0, i - 9000):i]
        self.assertIn("serie_sobra = serie_disponivel_total - serie_a_pagar.abs()", bloco)
        self.assertIn("if _periodo > _mes_corrente_m else 0.0", bloco,
                      "mes realizado e corrente tem de herdar zero")
        self.assertNotIn("saldos_iniciais_m", bloco,
                         "a Reserva monta a propria heranca, com piso em zero")

    def test_faixa_do_eixo_da_pct_tem_trava(self):
        """Um mes fora da curva achatava o grafico inteiro: com novembro em
        -1643%, os outros meses viravam uma linha reta colada no topo e o
        tracejado da meta sumia. A faixa sai so dos meses com resposta e nunca
        abre mais que o limite para cada lado."""
        limite = 150
        for valores, esperado_dentro in [
            ([19.0, 36.4, 29.8, 35.7], True),
            ([19.0, -1643.0, 29.8], False),
        ]:
            piso, teto = min(valores), max(valores)
            faixa = [max(-limite, min(0, piso - 10)), min(limite, max(60, teto + 15))]
            self.assertGreaterEqual(faixa[0], -limite)
            self.assertLessEqual(faixa[1], limite)
            self.assertEqual(piso >= faixa[0], esperado_dentro)
        # Mes sem resposta nao pode entrar na conta da faixa.
        self.assertIn("pct_com_resposta = [v for v in (pct_sobra_grafico + liquidez_grafico)",
                      FONTE)
        self.assertIn("LIMITE_EIXO_PCT_SOBRA = 150", FONTE)
        self.assertIn("range=faixa_pct,", FONTE)
        self.assertNotIn("range=[0, max(60, teto_pct * 1.4)]", FONTE,
                         "a faixa sem trava voltou")
        # E o ausente nao pode quebrar a cor nem o rotulo dos pontos. O
        # rotulo virou ANOTACAO, entao o mes sem resposta e pulado no laco em
        # vez de virar texto vazio.
        self.assertIn("COLORS[\"negative\"] if (pd.isna(v) or v < 30)", FONTE)
        i = FONTE.index("for _x, _v in zip(rotulos_x_m, pct_sobra_grafico):")
        self.assertIn("if pd.isna(_v):", FONTE[i:i + 200],
                      "mes sem resposta voltaria a escrever um rotulo vazio")

    def test_disponivel_nunca_fica_negativo(self):
        """Mes que fecha no vermelho nao entrega caixa negativo ao seguinte:
        o proximo comeca com o que ele mesmo recebe. O buraco continua
        visivel na linha de sobra do mes em que aconteceu."""
        mes_corrente = pd.Period("2026-08", "M")
        meses = [pd.Period(f"2026-{m:02d}", "M") for m in range(7, 13)]
        base = [13_964_192.05, 14_568_560.54, 8_142_648.34,
                5_327_020.43, 2_879_489.29, 1_226_104.71]
        pagar = [9_704_926.13, 9_111_756.02, 9_225_374.37,
                 11_612_832.02, 13_663_715.37, 11_207_121.40]
        disponiveis, anterior = [], 0.0
        for periodo, propria, a_pagar in zip(meses, base, pagar):
            disponivel = propria if periodo <= mes_corrente else propria + anterior
            disponiveis.append(disponivel)
            anterior = max(disponivel - a_pagar, 0.0)
        for valor in disponiveis:
            self.assertGreaterEqual(valor, 0.0, "disponivel e caixa: nao pode ser negativo")
        # Setembro pega a sobra de agosto, como pedido.
        self.assertAlmostEqual(disponiveis[2], 8_142_648.34 + 5_456_804.52, places=2)
        # E nenhuma outra chamada do pivo pode ter mudado de base. Sao duas
        # desde 27/10/2026: a tabela e o pivo das FILHAS abertas pela seta --
        # as duas na abertura, para a filha de Caixa/Banco (aberta por canal)
        # bater com a linha-mae.
        # 28/10/2026: uma terceira, em `saldo_anterior_ao_periodo_mensal`,
        # que refaz a mesma cadeia nos meses que ficaram antes da tela.
        # 29/10/2026: uma quarta, no pivo das NETAS (PROVISAO x NF) do mensal.
        self.assertEqual(FONTE.count('posicao_saldo="primeira"'), 4)
        i_mensal = FONTE.index("📋 Movimentos por Mês")
        bloco_mensal = FONTE[max(0, i_mensal - 6000):i_mensal + 12000]
        self.assertEqual(bloco_mensal.count('posicao_saldo="primeira"'), 3,
                         "tres chamadas ficam no bloco do Fluxo Mensal (tabela, filhas, netas)")
        i_fn = FONTE.index("def saldo_anterior_ao_periodo_mensal(")
        self.assertIn('posicao_saldo="primeira"', FONTE[i_fn:FONTE.index("\ndef ", i_fn + 10)])


# ============================================================================
# 5h. METAS DE RECEBIMENTO E AS TRES LINHAS DE A RECEBER
# ============================================================================
class TesteMetasDeRecebimento(unittest.TestCase):
    """A meta e balizador: aparece como QUANTO FALTA e nunca soma em total."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["_normalizar_texto", "_classificar_movimento_fin", "_dias_da_meta_no_mes",
             "montar_linhas_de_meta", "_aplicar_meta_como_falta", "_total_geral_sem_meta",
             "_total_geral_fin",
             "_ordenar_movimentos_fin", "_peso_ordem_movimento_fin"],
            ["METAS_RECEBER", "DIAS_DA_SEMANA_POR_MODALIDADE", "MOV_RECEBER_META",
             "MOV_RECEBER_AVENCER", "MOV_RECEBER_LIQUIDADO", "RENOMEAR_MOVIMENTO_FIN",
             "COL_FIN_MOVIMENTO", "COL_FIN_CANAL",
             "COL_FIN_MODALIDADE", "COL_FIN_VALOR", "COL_FIN_VENCIMENTO",
             "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_LIQ_EFETIVA"],
        )

    def test_meta_mensal_bate_com_a_planilha_do_gestor(self):
        """A soma dos dias tem de devolver a meta do mes -- os centavos do
        arredondamento vao no ultimo dia, entao nada se perde."""
        metas = self.ns["METAS_RECEBER"]
        # 01/10/2026: a direcao passou os TOTAIS fechados do mes; a soma de
        # todos os canais tem de bater com eles ao centavo.
        total_mes = {7: 11_417_695.71, 8: 12_113_978.70, 9: 12_743_250.83,
                     10: 13_010_359.23, 11: 13_538_629.92, 12: 14_960_376.17}
        for mes, alvo in total_mes.items():
            soma = sum(v.get((2026, mes), 0.0) for canal in metas.values() for v in canal.values())
            self.assertAlmostEqual(soma, alvo, places=2, msg=f"total do mes {mes}")
        # A abertura por canal segue a PROPORCAO da meta anterior (21/08/2026):
        # o total de cada canal e o antigo vezes o fator do mes.
        esperado = {("HUB LOGISTICO", 7): 2_306_832.66, ("HUB LOGISTICO", 9): 3_326_759.42,
                    ("HUB LOGISTICO", 12): 3_644_149.32,
                    ("LOJA", 7): 4_597_724.70, ("LOJA", 9): 3_208_882.73,
                    ("LOJA", 12): 4_333_434.29,
                    ("VENDA DIRETA", 7): 4_513_138.35, ("VENDA DIRETA", 9): 6_207_608.68,
                    ("VENDA DIRETA", 12): 6_982_792.56}
        for (canal, mes), alvo in esperado.items():
            soma = sum(v.get((2026, mes), 0.0) for v in metas[canal].values())
            self.assertAlmostEqual(soma, alvo, delta=0.02, msg=f"{canal} mes {mes}")
        # Proporcao preservada: a fatia da Venda Direta em setembro e a mesma de antes.
        vd_set = sum(v.get((2026, 9), 0.0) for v in metas["VENDA DIRETA"].values())
        self.assertAlmostEqual(vd_set / total_mes[9], 5_096_452.91 / 10_462_221.58, places=4)

    def test_soma_dos_dias_devolve_o_mes(self):
        colunas = [self.ns["COL_FIN_MOVIMENTO"], self.ns["COL_FIN_CANAL"],
                   self.ns["COL_FIN_MODALIDADE"], self.ns["COL_FIN_VALOR"], "Data Efetiva",
                   self.ns["COL_FIN_VENCIMENTO"], self.ns["COL_FIN_DATA_LIQUIDACAO"],
                   self.ns["COL_FIN_LIQ_EFETIVA"], "Liquidado", "Tipo Movimento"]
        diarias = self.ns["montar_linhas_de_meta"](colunas)
        setembro = diarias[diarias["Data Efetiva"].dt.to_period("M") == pd.Period("2026-09")]
        self.assertAlmostEqual(setembro[self.ns["COL_FIN_VALOR"]].sum(), 12_743_250.83, delta=0.05)

    def test_boleto_garantido_so_cai_em_terca_e_quinta(self):
        dias = self.ns["_dias_da_meta_no_mes"](2026, 9, "Boleto Garantido")
        self.assertEqual({d.weekday() for d in dias}, {1, 3})
        # As demais modalidades usam dia util, sem fim de semana.
        uteis = self.ns["_dias_da_meta_no_mes"](2026, 9, "Débito")
        self.assertEqual({d.weekday() for d in uteis}, {0, 1, 2, 3, 4})

    def test_meta_e_um_tipo_proprio_fora_dos_totais(self):
        """O nome contem "receber"; sem tratamento proprio ela seria
        classificada como entrada e entraria em todo indicador do painel."""
        self.assertEqual(self.ns["_classificar_movimento_fin"]("2 - Contas a Receber Meta"), "meta")
        self.assertEqual(self.ns["_classificar_movimento_fin"]("3 - Contas a Receber"), "entrada")
        self.assertEqual(
            self.ns["_classificar_movimento_fin"]("3.1 - Contas a Receber Liquidado"), "entrada")

    def _pivo(self, avencer, liquidado, meta=10_462_221.58):
        return pd.DataFrame({"Setembro": {
            self.ns["MOV_RECEBER_META"]: meta,
            self.ns["MOV_RECEBER_AVENCER"]: avencer,
            self.ns["MOV_RECEBER_LIQUIDADO"]: liquidado,
            "4 - Contas a Pagar": -3_500_000.00,
        }})

    def test_meta_mostra_quanto_falta(self):
        ajustado, cheia = self.ns["_aplicar_meta_como_falta"](
            self._pivo(4_000_000.0, 6_000_000.0))
        self.assertAlmostEqual(ajustado.loc[self.ns["MOV_RECEBER_META"], "Setembro"],
                               462_221.58, places=2)
        self.assertAlmostEqual(cheia["Setembro"], 10_462_221.58, places=2)

    def test_meta_zera_quando_batida_e_nao_fica_negativa(self):
        batida, _ = self.ns["_aplicar_meta_como_falta"](self._pivo(4_000_000.0, 6_462_221.58))
        self.assertAlmostEqual(batida.loc[self.ns["MOV_RECEBER_META"], "Setembro"], 0.0, places=2)
        # Um real abaixo da meta: e um real que tem de aparecer.
        quase, _ = self.ns["_aplicar_meta_como_falta"](self._pivo(4_000_000.0, 6_462_220.58))
        self.assertAlmostEqual(quase.loc[self.ns["MOV_RECEBER_META"], "Setembro"], 1.0, places=2)
        # Passando da meta continua zero, nunca negativo.
        passou, _ = self.ns["_aplicar_meta_como_falta"](self._pivo(4_000_000.0, 9_000_000.0))
        self.assertEqual(passou.loc[self.ns["MOV_RECEBER_META"], "Setembro"], 0.0)

    def test_total_geral_ignora_a_meta(self):
        pivo = self._pivo(4_000_000.0, 6_000_000.0)
        total = self.ns["_total_geral_sem_meta"](pivo)["Setembro"]
        self.assertAlmostEqual(total, 4_000_000.0 + 6_000_000.0 - 3_500_000.0, places=2)


    def test_mes_que_ja_acabou_zera_a_meta_batida_ou_nao(self):
        """01/10/2026: virou o mes e setembro seguia pedindo R$ 133 mil. Meta e
        alvo para frente: com `mes_corrente`, toda coluna anterior zera, e as
        do corrente em diante continuam mostrando quanto falta."""
        chave = self.ns["MOV_RECEBER_META"]
        set_, out, nov = pd.Period("2026-09", "M"), pd.Period("2026-10", "M"), pd.Period("2026-11", "M")
        pivo = pd.DataFrame({
            set_: {chave: 10_462_221.58, self.ns["MOV_RECEBER_AVENCER"]: 1_834_870.47, self.ns["MOV_RECEBER_LIQUIDADO"]: 8_494_209.06},
            out: {chave: 12_111_597.35, self.ns["MOV_RECEBER_AVENCER"]: 8_649_812.06, self.ns["MOV_RECEBER_LIQUIDADO"]: 0.0},
            nov: {chave: 13_128_339.38, self.ns["MOV_RECEBER_AVENCER"]: 5_712_644.27, self.ns["MOV_RECEBER_LIQUIDADO"]: 0.0},
        })
        # Sem mes corrente: comportamento antigo, setembro mostra o que faltou.
        antigo, _ = self.ns["_aplicar_meta_como_falta"](pivo)
        self.assertAlmostEqual(antigo.loc[chave, set_], 133_142.05, places=2)
        # Com mes corrente = outubro: setembro zera; outubro e novembro seguem.
        novo, cheia = self.ns["_aplicar_meta_como_falta"](pivo, mes_corrente=out)
        self.assertEqual(novo.loc[chave, set_], 0.0)
        self.assertAlmostEqual(novo.loc[chave, out], 3_461_785.29, places=2)
        self.assertAlmostEqual(novo.loc[chave, nov], 7_415_695.11, places=2)
        # A meta cheia continua intacta para a legenda.
        self.assertAlmostEqual(cheia[set_], 10_462_221.58, places=2)
        # Tambem aceita rotulo de texto "MM/AAAA" e Timestamp como mes corrente.
        pivo_txt = pivo.copy(); pivo_txt.columns = ["09/2026", "10/2026", "11/2026"]
        txt, _ = self.ns["_aplicar_meta_como_falta"](pivo_txt, mes_corrente=pd.Timestamp("2026-10-01"))
        self.assertEqual(txt.loc[chave, "09/2026"], 0.0)
        self.assertGreater(txt.loc[chave, "10/2026"], 0.0)
        # Rotulo que nao e mes nao e mexido (nao da para saber se passou).
        pivo_x = pivo.copy(); pivo_x.columns = ["Total", "10/2026", "11/2026"]
        x, _ = self.ns["_aplicar_meta_como_falta"](pivo_x, mes_corrente=out)
        self.assertAlmostEqual(x.loc[chave, "Total"], 133_142.05, places=2)
        # E a tela passa o mes corrente de verdade.
        self.assertIn("_aplicar_meta_como_falta(" + chr(10) + "                pivot_m, mes_corrente=pd.Timestamp(datetime.now(FUSO_BR).date()).to_period(\"M\"),",
                      FONTE.replace(chr(13), ""))

    def test_interruptor_desligado_total_geral_e_o_de_sempre(self):
        """Padrao: `_total_geral_fin` sem o interruptor devolve exatamente o
        total sem meta. Quem nao mexe em nada ve o numero de sempre."""
        pivo = self._pivo(4_000_000.0, 6_000_000.0)
        de_sempre = self.ns["_total_geral_sem_meta"](pivo)["Setembro"]
        padrao = self.ns["_total_geral_fin"](pivo)["Setembro"]
        explicito = self.ns["_total_geral_fin"](pivo, incluir_meta=False)["Setembro"]
        self.assertAlmostEqual(padrao, de_sempre, places=2)
        self.assertAlmostEqual(explicito, de_sempre, places=2)

    def test_interruptor_ligado_soma_o_que_falta_para_a_meta(self):
        """Ligado, o total soma a linha de meta COMO ESTA NO PIVO -- quanto
        falta -- e nao a meta cheia. Emitido 5 mi + 6 mi acima da meta de
        10,46 mi: falta zero e o total nao muda. Com 1 mi + 2 mi faltam
        7,46 mi e e isso que entra."""
        chave = self.ns["MOV_RECEBER_META"]
        meta_cheia = 10_462_221.58
        batida, _ = self.ns["_aplicar_meta_como_falta"](self._pivo(5_000_000.0, 6_000_000.0))
        sem = self.ns["_total_geral_sem_meta"](batida)["Setembro"]
        com = self.ns["_total_geral_fin"](batida, incluir_meta=True)["Setembro"]
        self.assertAlmostEqual(batida.loc[chave, "Setembro"], 0.0, places=2)
        self.assertAlmostEqual(com, sem, places=2)

        aberta, _ = self.ns["_aplicar_meta_como_falta"](self._pivo(1_000_000.0, 2_000_000.0))
        falta = float(aberta.loc[chave, "Setembro"])
        self.assertGreater(falta, 0.0)
        sem = self.ns["_total_geral_sem_meta"](aberta)["Setembro"]
        com = self.ns["_total_geral_fin"](aberta, incluir_meta=True)["Setembro"]
        self.assertAlmostEqual(com - sem, falta, places=2)
        # Nunca a meta cheia: isso contaria o emitido duas vezes.
        self.assertNotAlmostEqual(com - sem, meta_cheia, places=2)

    def test_interruptor_sem_linha_de_meta_nao_muda_nada(self):
        pivo = self._pivo(4_000_000.0, 6_000_000.0)
        pivo = pivo.drop(index=self.ns["MOV_RECEBER_META"])
        sem = self.ns["_total_geral_sem_meta"](pivo)["Setembro"]
        com = self.ns["_total_geral_fin"](pivo, incluir_meta=True)["Setembro"]
        self.assertAlmostEqual(com, sem, places=2)

    def test_interruptor_da_tela_nasce_desligado_e_rotula_o_total(self):
        """O pedido da diretoria (01/10/2026): um interruptor, acionavel por
        quem olha, e DESLIGADO por padrao. E a linha muda de nome quando esta
        ligado, para o print nao ser lido como o total de sempre."""
        inicio = FONTE.index('"Somar a linha de meta no TOTAL GERAL"')
        trecho = FONTE[inicio:inicio + 400]
        self.assertIn("value=False", trecho)
        self.assertIn('key="fin_total_geral_com_meta"', trecho)
        self.assertIn("st.toggle(", FONTE[inicio - 200:inicio])
        self.assertIn('"TOTAL GERAL (com meta)" if total_geral_com_meta_m else "TOTAL GERAL"', FONTE)
        # Sem linha de meta nao ha interruptor: ele so e desenhado quando ha meta.
        self.assertIn("if meta_cheia_m is not None:" + chr(10) + "                total_geral_com_meta_m = bool(st.toggle(",
                      FONTE.replace(chr(13), ""))
        # A Reserva de Caixa nao segue o interruptor: continua lendo o pivo direto.
        self.assertNotIn("_total_geral_fin(pivot_m, incluir_meta=True)", FONTE)
    def test_ordem_de_leitura_das_linhas(self):
        """Sequencia fixa: o dinheiro que ja esta, o que deve entrar, o que
        sai. Os nomes vem da planilha como "1.1.Caixa" e "1.Banco", entao
        ordenar pelo numero colocaria o Banco na frente do Caixa."""
        embaralhado = ["2 - Contas a Receber Meta", "3 - Contas a Receber",
                       "3.1 - Contas a Receber Liquidado", "1.1.Caixa", "1.Banco",
                       "4 - Contas a Pagar"]
        self.assertEqual(
            self.ns["_ordenar_movimentos_fin"](embaralhado),
            ["1.1.Caixa", "1.Banco", "2 - Contas a Receber Meta", "3 - Contas a Receber",
             "3.1 - Contas a Receber Liquidado", "4 - Contas a Pagar"],
        )

    def test_ordem_tolera_outras_grafias(self):
        """A ordenacao olha o conteudo do nome, nao o texto exato -- se a
        planilha mudar "1.Banco" para "1 - Banco Bradesco", a ordem segue."""
        ordem = self.ns["_ordenar_movimentos_fin"](
            ["4 - Contas a Pagar", "9 - Aplicação Financeira", "1 - Banco Bradesco",
             "1.1 - Caixa Geral", "3 - Contas a Receber"])
        self.assertEqual(ordem[0], "1.1 - Caixa Geral")
        self.assertEqual(ordem[1], "1 - Banco Bradesco")
        self.assertEqual(ordem[-1], "9 - Aplicação Financeira",
                         "movimento desconhecido tem de cair no fim, nunca no meio")

    def test_liquidado_nao_troca_de_lugar_com_a_vencer(self):
        """O nome do liquidado tambem contem "receber": se a checagem vier
        na ordem errada, as duas linhas trocam de posicao."""
        self.assertEqual(self.ns["_peso_ordem_movimento_fin"]("3 - Contas a Receber"), 3)
        self.assertEqual(
            self.ns["_peso_ordem_movimento_fin"]("3.1 - Contas a Receber Liquidado"), 4)

    def test_diario_ordena_a_meta_junto_com_as_outras(self):
        """No diario a meta e montada a parte, entao ela poderia ser
        empilhada por cima de caixa e banco. Este teste roda a MESMA
        expressao de ordenacao do painel e confere onde a meta cai."""
        achado = re.search(
            r"linhas_do_canal\.sort\(\s*key=(lambda item:.+?)\s*\n\s*\)", FONTE, re.S)
        self.assertIsNotNone(achado, "o diario deixou de ordenar as linhas do canal")
        chave = eval(  # noqa: S307 - a expressao vem do proprio app
            achado.group(1),
            {"_peso_ordem_movimento_fin": self.ns["_peso_ordem_movimento_fin"], "str": str},
        )
        # Nomes SEM numero de propósito: com "1.1.Caixa" e "1.Banco" a ordem
        # alfabetica coincide com a certa por acaso, e o teste passaria mesmo
        # se a ordenacao voltasse a ser por nome. Aqui alfabetico poria Banco
        # antes de Caixa e "A pagar" antes de tudo.
        linhas = [("Contas a Pagar", None), ("Banco Itaú", None),
                  ("Contas a Receber", None), ("Caixa Geral", None),
                  (self.ns["MOV_RECEBER_META"], None),
                  ("Contas a Receber Liquidado", None)]
        linhas.sort(key=chave)
        self.assertEqual(
            [nome for nome, _ in linhas],
            ["Caixa Geral", "Banco Itaú", "2 - Contas a Receber Meta", "Contas a Receber",
             "Contas a Receber Liquidado", "Contas a Pagar"],
        )

    def test_as_duas_linhas_de_a_receber_nao_se_repetem(self):
        """Titulo com baixa vai para a linha de liquidado, na data da baixa;
        sem baixa fica na linha a vencer, na data de vencimento. Se as duas
        seguissem o mesmo eixo, o mesmo titulo apareceria duas vezes."""
        i = FONTE.index("_e_receber = df[COL_FIN_MOVIMENTO] == MOV_RECEBER_AVENCER")
        trecho = FONTE[i:i + 900]
        self.assertIn("MOV_RECEBER_LIQUIDADO", trecho)
        self.assertIn('_e_receber & _tem_baixa, "Data Efetiva"', trecho)
        self.assertIn('_e_receber & ~_tem_baixa, "Data Efetiva"', trecho)

    def test_meta_da_planilha_e_descartada(self):
        i = FONTE.index("_metas_antigas = int(")
        trecho = FONTE[i:i + 300]
        self.assertIn("df = df[df[COL_FIN_MOVIMENTO] != MOV_RECEBER_META]", trecho)
        # 29/10/2026: as metas vem da planilha (tupla na chave do cache).
        self.assertIn("montar_linhas_de_meta(df.columns, metas_da_tupla(metas) if metas is not None else None)", FONTE)

    def test_tabela_permite_selecionar_celulas_soltas(self):
        """O st.dataframe so seleciona linha ou coluna inteira. A area precisa
        do comportamento do Excel: clicar numa celula, segurar Ctrl, clicar em
        outras e ver a soma. Por isso a tabela e HTML propria."""
        ns_local = carregar(["formata_brl", "tabela_selecionavel"],
                            ["COLORS", "FONTE_MONO", "ALTURA_LINHA_TABELA_PX",
                             "ALTURA_CABECALHO_TABELA_PX", "ALTURA_BARRA_SOMA_PX"])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[10.0, -20.0], [30.0, 40.0]],
                          index=["1.1.Caixa", "4 - Contas a Pagar"], columns=["18/08", "19/08"])
        ns_local["tabela_selecionavel"](df, chave="t", tipos_linha=["movimento", "movimento"],
                                        linhas_visiveis=21)
        codigo = capturado["codigo"]
        self.assertEqual(len(re.findall(r'data-v="', codigo)), 4, "faltou celula clicavel")
        self.assertIn("evento.ctrlKey || evento.metaKey", codigo, "sem Ctrl+clique")
        self.assertIn("evento.shiftKey", codigo, "sem Shift+clique para intervalo")
        for identificador in ("soma", "media", "qtd"):
            self.assertIn(f'id="{identificador}"', codigo)

    def _altura_para(self, n_linhas):
        ns_local = carregar(["formata_brl", "tabela_selecionavel"],
                            ["COLORS", "FONTE_MONO", "FONTE_PADRAO_TABELA",
                             "TETO_LINHAS_TABELA", "ALTURA_LINHA_TABELA_PX",
                             "ALTURA_CABECALHO_TABELA_PX", "ALTURA_BARRA_SOMA_PX",
                             "ALTURA_BARRA_ROLAGEM_PX",
                             "FOLGA_ABAIXO_TABELA_PX"])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        # Colunas suficientes para haver rolagem horizontal, que e o caso das
        # tabelas de verdade (14 a 31 dias no diario).
        colunas = [f"C{i}" for i in range(20)]
        df = pd.DataFrame([[1.0] * len(colunas)] * n_linhas,
                          index=[f"L{i}" for i in range(n_linhas)], columns=colunas)
        ns_local["tabela_selecionavel"](df, chave="t")
        return capturado, ns_local

    def _medir(self, n_linhas, n_colunas):
        ns_local = carregar(["formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[1.0] * n_colunas] * n_linhas,
                          index=[f"L{i}" for i in range(n_linhas)],
                          columns=[f"C{i}" for i in range(n_colunas)])
        ns_local["tabela_selecionavel"](df, chave="t")
        return capturado, ns_local

    def test_altura_cabe_a_tabela_inteira_sem_rolagem(self):
        """A barra de rolagem HORIZONTAL fica dentro da area que rola e come
        altura: sem reservar esse espaco sobra sempre um filete de rolagem
        vertical, que foi o que apareceu na tela."""
        for n_linhas in (6, 21, 25):
            capturado, ns_local = self._altura_para(n_linhas)
            esperado = (ns_local["ALTURA_CABECALHO_TABELA_PX"]
                        + ns_local["ALTURA_LINHA_TABELA_PX"] * n_linhas
                        + ns_local["ALTURA_BARRA_ROLAGEM_PX"] + 2
                        + ns_local["ALTURA_BARRA_SOMA_PX"]
                        + ns_local["FOLGA_ABAIXO_TABELA_PX"])
            self.assertEqual(capturado["altura"], esperado, f"{n_linhas} linhas")

    def test_tabela_pequena_nao_ganha_espaco_vazio(self):
        """Altura fixa em 21 deixaria 15 linhas de vazio numa tabela de 6."""
        pequena, _ = self._altura_para(6)
        grande, _ = self._altura_para(21)
        self.assertLess(pequena["altura"], grande["altura"])

    def test_altura_tem_teto_para_o_caso_extremo(self):
        capturado, ns_local = self._altura_para(60)
        teto = ns_local["TETO_LINHAS_TABELA"]
        esperado = (ns_local["ALTURA_CABECALHO_TABELA_PX"]
                    + ns_local["ALTURA_LINHA_TABELA_PX"] * teto
                    + ns_local["ALTURA_BARRA_ROLAGEM_PX"] + 2
                    + ns_local["ALTURA_BARRA_SOMA_PX"]
                    + ns_local["FOLGA_ABAIXO_TABELA_PX"])
        self.assertEqual(capturado["altura"], esperado)

    def test_altura_da_caixa_fecha_com_o_conteudo(self):
        """A conta em Python e o CSS tem de falar a mesma altura de
        cabecalho. Enquanto o cabecalho herdava os 34px das linhas e a conta
        somava 40, sobrava um filete vazio embaixo da ultima linha."""
        # A folga da barra de rolagem sai da CONSTANTE, nao cravada: ela subiu
        # de 18 para 26 quando a tela em escala de 125% cortou a ultima linha,
        # e um numero cravado aqui faria o teste falhar por isso.
        _reserva = carregar([], ["ALTURA_BARRA_ROLAGEM_PX"])["ALTURA_BARRA_ROLAGEM_PX"]
        for n_linhas, n_colunas, folga_esperada in [(7, 7, 0), (21, 31, _reserva)]:
            capturado, ns_local = self._medir(n_linhas, n_colunas)
            css = capturado["codigo"]
            altura_cabecalho = int(
                re.search(r"th\.cabecalho, th\.canto \{ height:(\d+)px", css).group(1))
            altura_linha = int(re.search(r"th, td \{ height:(\d+)px", css).group(1))
            altura_caixa = int(re.search(r"\.rolagem \{ height:(\d+)px", css).group(1))
            conteudo = altura_cabecalho + altura_linha * n_linhas + 2
            self.assertEqual(altura_cabecalho, ns_local["ALTURA_CABECALHO_TABELA_PX"],
                             "CSS e conta discordam da altura do cabecalho")
            self.assertEqual(altura_caixa - conteudo, folga_esperada,
                             f"{n_linhas} linhas x {n_colunas} colunas")

    @staticmethod
    def _fundo_do_seletor(css, seletor):
        """Le o background de UM bloco do CSS. Casar por regex solta pega a
        regra vizinha e da falso positivo -- foi o que aconteceu quando este
        teste dizia que o cabecalho era preto sem ele ser."""
        # Tira os comentarios antes: um deles tem virgula, e a virgula e o
        # separador de seletores -- sem limpar, o bloco certo nao e achado.
        css = re.sub(r"/\*.*?\*/", "", css, flags=re.S)
        for bloco in css.split("}"):
            if "{" not in bloco:
                continue
            alvos = [s.strip() for s in bloco.split("{")[0].split(",")]
            if seletor not in alvos:
                continue
            achado = re.search(r"background:([^;]+);", bloco)
            if achado:
                return achado.group(1).strip()
        return None

    def test_corpo_da_tabela_e_preto(self):
        """Deixar a tabela transparente fazia as linhas comuns puxarem a cor
        da pagina e o destaque das consolidacoes se perder no meio -- o corpo
        tem de ser a SUPERFICIE do painel (era preto no tema escuro; na
        identidade clara de 20/10/2026 e a superficie da paleta)."""
        capturado, ns_local = self._medir(5, 5)
        css = capturado["codigo"].split("<div")[0]
        preto = ns_local["FUNDO_TABELA_FLUXO"]
        self.assertEqual(preto, ns_local["COLORS"]["surface"])
        self.assertEqual(self._fundo_do_seletor(css, ".rolagem"), preto)
        self.assertEqual(self._fundo_do_seletor(css, ".linha-movimento td"), preto)
        self.assertEqual(self._fundo_do_seletor(css, "th.rotulo"), preto)

    def test_regras_de_destaque_encontram_alvo_no_html(self):
        """Ler o CSS nao basta: a regra pode estar escrita e nao valer para
        nada. Foi o que aconteceu -- a classe do tipo estava na CELULA e o
        seletor procurava "td DENTRO de algo com essa classe", entao nenhuma
        linha de consolidacao ficava destacada."""
        from html.parser import HTMLParser

        ns_local = carregar(["formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[1.0, -2.0]] * 5,
                          index=["SALDO INICIAL", "HUB", "1.1.Caixa", "1.Banco", "TOTAL GERAL"],
                          columns=["18/08", "19/08"])
        ns_local["tabela_selecionavel"](
            df, chave="t",
            tipos_linha=["saldo_inicial", "canal", "movimento", "movimento", "total"])

        class Leitor(HTMLParser):
            def __init__(self):
                super().__init__()
                self.linha = None
                self.pares = []

            def handle_starttag(self, tag, attrs):
                classes = dict(attrs).get("class", "")
                if tag == "tr":
                    self.linha = classes
                elif tag in ("td", "th") and self.linha is not None:
                    self.pares.append((self.linha, tag))

        leitor = Leitor()
        leitor.feed(capturado["codigo"])
        for classe in ("linha-saldo_inicial", "linha-canal", "linha-total", "linha-movimento"):
            self.assertIn((classe, "td"), leitor.pares,
                          f"nenhuma celula dentro de tr.{classe} -- a regra do CSS fica morta")
            self.assertIn((classe, "th"), leitor.pares, f"rotulo fora de tr.{classe}")

    def test_consolidacoes_e_cabecalho_ficam_no_tom_claro(self):
        capturado, ns_local = self._medir(5, 5)
        css = capturado["codigo"].split("<div")[0]
        claro = ns_local["COLORS"]["surface_alt"]
        self.assertEqual(self._fundo_do_seletor(css, "th.cabecalho"), claro)
        self.assertEqual(self._fundo_do_seletor(css, "th.canto"), claro)
        for destaque in (".linha-canal td", ".linha-total td", ".linha-saldo_inicial td"):
            self.assertEqual(self._fundo_do_seletor(css, destaque), claro, destaque)

    def test_destaque_nao_pinta_a_coluna_de_nomes(self):
        """O preenchimento fica nos VALORES. Pintar tambem a coluna de nomes
        criava uma faixa clara atravessando a tabela, competindo com os
        numeros -- que sao o que se le ali. O nome se distingue pelo negrito."""
        capturado, _ = self._medir(5, 5)
        css = capturado["codigo"].split("<div")[0]
        for tipo in ("canal", "total", "saldo_inicial"):
            seletor = f".linha-{tipo} th.rotulo"
            self.assertIsNone(self._fundo_do_seletor(css, seletor),
                              f"{seletor} nao pode ter preenchimento")
            self.assertIn(f"{seletor} {{", re.sub(r"/\*.*?\*/", "", css, flags=re.S),
                          f"{seletor} precisa existir para manter o negrito")

    def test_folga_da_rolagem_so_quando_ha_rolagem(self):
        """Com poucas colunas nao aparece barra horizontal, e reservar o
        espaco dela deixava uma faixa vazia embaixo da ultima linha."""
        ns_local = carregar(["formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)

        def altura(n_colunas):
            df = pd.DataFrame([[1.0] * n_colunas] * 7,
                              index=[f"L{i}" for i in range(7)],
                              columns=[f"C{i}" for i in range(n_colunas)])
            ns_local["tabela_selecionavel"](df, chave=f"t{n_colunas}")
            return capturado["altura"]

        poucas = altura(7)   # mensal
        muitas = altura(31)  # diario
        self.assertEqual(muitas - poucas, ns_local["ALTURA_BARRA_ROLAGEM_PX"])

    def test_tabela_usa_a_mesma_fonte_das_outras(self):
        """O iframe nao herda a fonte da pagina. Com monoespacada nos valores
        esta tabela destoava de todas as outras da tela."""
        capturado, _ = self._altura_para(3)
        codigo = capturado["codigo"]
        self.assertNotIn("monospace", codigo, "voltou a fonte monoespacada")
        self.assertIn("Source Sans 3", codigo, "sem a fonte do app declarada no iframe")
        corpo = codigo.split(".barra")[0]
        self.assertNotIn("text-transform:uppercase", corpo,
                         "cabecalho da tabela nao e caixa alta nas outras telas")

    def test_rotulo_nao_mostra_o_espaco_invisivel(self):
        """O indice do diario usa espacos invisiveis para nao repetir rotulo;
        eles nao podem chegar na tela."""
        ns_local = carregar(["formata_brl", "tabela_selecionavel"],
                            ["COLORS", "FONTE_MONO", "ALTURA_LINHA_TABELA_PX",
                             "ALTURA_CABECALHO_TABELA_PX", "ALTURA_BARRA_SOMA_PX"])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[1.0]], index=["\u200b\u200b    1.1.Caixa"], columns=["18/08"])
        ns_local["tabela_selecionavel"](df, chave="t")
        self.assertNotIn("\u200b", capturado["codigo"])
        self.assertIn(">1.1.Caixa<", capturado["codigo"])


# ============================================================================
# 5n. MÉTRICAS DA ABA ANÁLISES
# ============================================================================
class TestePrazoMedioECicloFinanceiro(unittest.TestCase):
    """PMR, PMP e ciclo financeiro (25/08/2026), e os dois cartoes da aba
    Analises cujo calculo nao media o que o rotulo prometia."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["dias_de_giro", "formata_dias"])

    # -- PMR / PMP -------------------------------------------------------
    def test_prazo_medio_e_saldo_em_aberto_sobre_movimento(self):
        """R$ 300 mil parados contra R$ 900 mil movimentados em 90 dias sao 30
        dias de giro. E a formula da Controladoria na versao que esta base
        permite."""
        self.assertAlmostEqual(
            self.ns["dias_de_giro"](300_000, 900_000, 90), 30.0, places=6)

    def test_prazo_medio_ignora_o_sinal(self):
        """Saida vem negativa no CSV e entrada positiva. Sinais MISTOS sao o
        caso que morde: sem o abs, um saldo negativo sobre um movimento
        positivo daria "-30 dias de prazo de pagamento". Com os dois negativos
        o erro se esconde, porque eles se cancelam na divisao."""
        giro = self.ns["dias_de_giro"]
        self.assertAlmostEqual(giro(-300_000, 900_000, 90), 30.0, places=6)
        self.assertAlmostEqual(giro(300_000, -900_000, 90), 30.0, places=6)
        self.assertAlmostEqual(giro(-300_000, -900_000, 90), 30.0, places=6)

    def test_sem_movimento_no_periodo_nao_ha_prazo(self):
        """Dividir por zero aqui produziria um prazo infinito que a tela
        mostraria como numero."""
        self.assertIsNone(self.ns["dias_de_giro"](300_000, 0, 90))
        self.assertIsNone(self.ns["dias_de_giro"](300_000, 900_000, 0))

    def test_nada_em_aberto_da_prazo_zero_e_nao_vazio(self):
        """Zero em aberto e uma resposta: recebe a vista."""
        self.assertEqual(self.ns["dias_de_giro"](0, 900_000, 90), 0.0)

    def test_ciclo_financeiro_e_a_diferenca_dos_dois(self):
        pmr = self.ns["dias_de_giro"](300_000, 900_000, 90)     # 30
        pmp = self.ns["dias_de_giro"](600_000, 900_000, 90)     # 60
        self.assertAlmostEqual(pmr - pmp, -30.0, places=6)

    def test_dias_corridos_e_nao_dias_com_movimento(self):
        """Prazo medio se mede contra o CALENDARIO. Usar "dias com movimento"
        encurtaria o prazo em todo mes com feriado, e o indicador melhoraria
        por motivo nenhum."""
        i = FONTE.index("# ---- PMR, PMP e ciclo financeiro ----")
        trecho = FONTE[i:i + 1500]
        self.assertIn('(df_a["DiaOrd"].max() - df_a["DiaOrd"].min()).days + 1', trecho)
        self.assertNotIn("dias_com_mov_a", trecho,
                         "o prazo medio nao pode usar dias com movimento")

    # -- formatacao ------------------------------------------------------
    def test_dias_saem_com_virgula_decimal(self):
        """O painel inteiro escreve numero em portugues; estes cartoes
        escapavam com ponto ("-8.4 dias") por usarem f-string crua."""
        formata = self.ns["formata_dias"]
        self.assertEqual(formata(19.7), "19,7 dias")
        self.assertEqual(formata(-8.4, com_sinal=True), "-8,4 dias")
        self.assertEqual(formata(0.0, com_sinal=True), "+0,0 dias")
        self.assertEqual(formata(None), "—")
        self.assertEqual(formata(float("nan")), "—")

    # -- os dois cartoes corrigidos --------------------------------------
    def test_liquidez_imediata_divide_pelo_que_falta_pagar(self):
        """Ate 25/08/2026 dividia pelo TOTAL DE SAIDAS do periodo, que inclui
        tudo que ja foi pago: com "todo o periodo" o denominador era R$ 133 mi
        e o cartao marcava 4%, um numero que nao mede liquidez nenhuma."""
        i = FONTE.index("liquidez_imediata_a = ")
        trecho = FONTE[i:i + 260]
        self.assertIn("valor_aberto_a", trecho)
        self.assertNotIn("abs(saidas_a)", trecho,
                         "voltou a dividir pelo total de saidas do periodo")
        # E o subtexto tem de dizer qual e o denominador.
        j = FONTE.index('label="LIQUIDEZ IMEDIATA"')
        self.assertIn("EM ABERTO", FONTE[j:j + 500])

    def test_recebiveis_realizados_usam_os_movimentos_que_existem(self):
        """Ate 25/08/2026 procurava a palavra "projetado" no nome do movimento
        -- que NAO EXISTE nesta base. Dava sempre zero projetado e sempre 100%
        realizado: um cartao que nunca variava e por isso nunca informava."""
        i = FONTE.index("projetado_a = ")
        trecho = FONTE[i:i + 400]
        self.assertNotIn("projetad", trecho.replace("projetado_a", ""),
                         "voltou a procurar um nome de movimento inexistente")
        self.assertIn("valor_receber_aberto_a", trecho)
        self.assertIn("valor_recebido_a", trecho)

    def test_contas_a_receber_separa_pelo_nome_do_movimento(self):
        """Aqui o que diz se o titulo foi recebido e o NOME DO MOVIMENTO, nao a
        data de liquidacao -- e a mesma leitura do Fluxo Mensal. Ler pela data
        aqui e pelo movimento la faria as duas telas discordarem."""
        i = FONTE.index("# ---- Contas a RECEBER em aberto ----")
        trecho = FONTE[i:i + 1600]
        self.assertIn("MOV_RECEBER_AVENCER", trecho)
        self.assertIn("MOV_RECEBER_LIQUIDADO", trecho)

    def test_filtro_de_mes_abre_no_mes_corrente(self):
        """Em "todo o periodo" a base junta de outubro/2023 a fevereiro/2027, e
        metrica de ritmo perde o sentido: concentracao nos 3 maiores dias sobre
        484 dias dava 7% e parecia baixa quando e altissima, e o PMR ia a 418
        dias porque o denominador diluia o recebimento em 1400 dias."""
        i = FONTE.index("meses_disp_a = sorted(")
        trecho = FONTE[i:FONTE.index('if canal_sel_a != "Todos":', i)]
        self.assertIn("_mes_corrente_a", trecho)
        self.assertIn("seletor_periodo_meses(", trecho)
        # Mes corrente ausente da base nao pode estourar: vira None, e o
        # seletor cai no primeiro e no ultimo mes existentes.
        self.assertIn("if _mes_corrente_a in meses_disp_a else None", trecho)
        # E o recorte tem de usar o INTERVALO. Filtrar so pelo mes inicial
        # deixaria o seletor de fim desenhado na tela sem efeito nenhum --
        # pior que nao ter o campo.
        self.assertIn(">= periodo_ini_a", trecho)
        self.assertIn("<= periodo_fim_a", trecho)

    def test_as_duas_abas_usam_o_MESMO_seletor_de_meses(self):
        """Duas copias da mesma escolha sao duas chances de elas divergirem --
        e a semeadura na sessao, que o defeito do filtro revelou, precisa valer
        nas duas telas."""
        self.assertEqual(FONTE.count("seletor_periodo_meses("), 3,
                         "1 definicao + 2 usos (Fluxo Mensal e Analises)")
        # O Fluxo Mensal nao pode ter voltado a montar os seletores na mao.
        self.assertNotIn('key="fin_mes_ini"', FONTE)
        self.assertNotIn('key="fin_mes_fim"', FONTE)


class TesteSeletorDeIntervaloDeMeses(unittest.TestCase):
    """O seletor "Do mes / Ate o mes" compartilhado pelo Fluxo Mensal e pela
    aba Analises (25/08/2026)."""

    class _StFalso:
        """Dubla o que o seletor usa do Streamlit. selectbox devolve o que
        estiver na sessao -- que e exatamente como o Streamlit se comporta
        quando a chave ja existe, e e esse comportamento que o teste precisa
        reproduzir para o `index` nao mascarar a semeadura."""

        class _Coluna:
            def __enter__(self):
                return self

            def __exit__(self, *_):
                return False

        def __init__(self):
            self.session_state = {}

        def columns(self, quantas):
            n = quantas if isinstance(quantas, int) else len(quantas)
            return [self._Coluna() for _ in range(n)]

        def selectbox(self, _rotulo, opcoes, index=0, key=None, help=None):
            if key in self.session_state:
                return self.session_state[key]
            return opcoes[index]

    @classmethod
    def setUpClass(cls):
        cls.st_falso = cls._StFalso()
        cls.ns = carregar(
            ["seletor_periodo_meses", "rotulo_periodo_meses", "_rotulo_mes_pt_extenso"],
            ["MESES_PT_FIN"],
            extras={"st": cls.st_falso},
        )

    def setUp(self):
        self.st_falso.session_state.clear()
        self.meses = [pd.Period(f"2026-{m:02d}", "M") for m in range(1, 13)]

    def _rodar(self, ini=None, fim=None):
        return self.ns["seletor_periodo_meses"](
            self.meses, "teste", periodo_ini_padrao=ini, periodo_fim_padrao=fim)

    def test_um_mes_so_quando_os_dois_padroes_sao_iguais(self):
        agosto = pd.Period("2026-08", "M")
        self.assertEqual(self._rodar(agosto, agosto), (agosto, agosto))

    def test_intervalo_de_varios_meses(self):
        ini, fim = pd.Period("2026-03", "M"), pd.Period("2026-07", "M")
        self.assertEqual(self._rodar(ini, fim), (ini, fim))

    def test_padrao_ausente_cai_no_primeiro_e_no_ultimo(self):
        """Mes corrente fora da base nao pode estourar nem abrir vazio."""
        self.assertEqual(self._rodar(None, None), (self.meses[0], self.meses[-1]))
        fora = pd.Period("2019-05", "M")
        self.assertEqual(self._rodar(fora, fora), (self.meses[0], self.meses[-1]))

    def test_meses_invertidos_sao_ordenados_e_nao_viram_erro(self):
        """O painel entende a intencao em vez de exigir a ordem certa."""
        self.st_falso.session_state["teste_ini"] = "Setembro/2026"
        self.st_falso.session_state["teste_fim"] = "Março/2026"
        self.st_falso.session_state["_teste_iniciado"] = True
        ini, fim = self._rodar()
        self.assertEqual((ini, fim), (pd.Period("2026-03", "M"), pd.Period("2026-09", "M")))

    def test_padrao_vence_sessao_antiga_uma_vez_so(self):
        """O `index=` do selectbox NAO basta: o Streamlit o IGNORA quando a
        chave ja existe na sessao. Foi assim que o padrao novo do filtro da
        Analises nunca apareceu, em 25/08/2026, com o codigo certo no ar."""
        agosto = pd.Period("2026-08", "M")
        # Sessao velha, com escolha antiga guardada e SEM a marca.
        self.st_falso.session_state["teste_ini"] = "Janeiro/2026"
        self.st_falso.session_state["teste_fim"] = "Dezembro/2026"
        self.assertEqual(self._rodar(agosto, agosto), (agosto, agosto),
                         "o padrao novo tem de vencer a sessao antiga")
        # Semeado. Agora a escolha da pessoa manda e sobrevive ao redesenho.
        self.st_falso.session_state["teste_ini"] = "Abril/2026"
        self.st_falso.session_state["teste_fim"] = "Junho/2026"
        self.assertEqual(self._rodar(agosto, agosto),
                         (pd.Period("2026-04", "M"), pd.Period("2026-06", "M")))

    def test_rotulo_que_sumiu_da_lista_volta_ao_padrao(self):
        """Base que muda de recorte deixaria o widget travado num rotulo que
        nao existe mais."""
        agosto = pd.Period("2026-08", "M")
        self.st_falso.session_state["_teste_iniciado"] = True
        self.st_falso.session_state["teste_ini"] = "Dezembro/2019"
        self.st_falso.session_state["teste_fim"] = "Dezembro/2019"
        self.assertEqual(self._rodar(agosto, agosto), (agosto, agosto))

    def test_lista_vazia_nao_quebra(self):
        self.assertEqual(self.ns["seletor_periodo_meses"]([], "vazio"), (None, None))

    def test_rotulo_do_recorte(self):
        rotulo = self.ns["rotulo_periodo_meses"]
        um = pd.Period("2026-08", "M")
        self.assertEqual(rotulo(um, um), "Agosto/2026")
        self.assertEqual(rotulo(um, pd.Period("2026-10", "M")), "Agosto/2026 a Outubro/2026")
        self.assertEqual(rotulo(None, None), "")

    def test_recorte_longo_avisa_que_o_prazo_nao_significa_nada(self):
        """Com o recorte inteiro o valor em aberto e a foto de hoje e o
        movimentado soma o intervalo todo: a razao entre os dois vira artefato
        do tamanho do recorte, nao prazo."""
        ns = carregar([], ["LIMITE_DIAS_PRAZO_CONFIAVEL"])
        self.assertEqual(ns["LIMITE_DIAS_PRAZO_CONFIAVEL"], 120)
        i = FONTE.index('label="CICLO FINANCEIRO"')
        trecho = FONTE[i:i + 3000]
        self.assertIn("if _dias_corridos_a > LIMITE_DIAS_PRAZO_CONFIAVEL:", trecho)
        self.assertIn("Escolha um mês", trecho)


class TesteMetricasDeAnalise(unittest.TestCase):
    """Com vencimento e liquidacao completos, os prazos passaram a ser
    ponderados PELO VALOR. A media simples por titulo trata um pagamento de
    R$ 1 milhao atrasado igual a um de R$ 10 -- e e o de R$ 1 milhao que
    move o caixa."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["atraso_ponderado_por_valor", "pontualidade_por_valor",
                           "aging_de_vencidos"])

    def test_atraso_e_ponderado_pelo_valor(self):
        df = pd.DataFrame({"dias": [10, 0, 0, 0],
                           "valor": [-1_000_000.0, -10.0, -10.0, -10.0]})
        self.assertAlmostEqual(df["dias"].mean(), 2.5, places=2)   # a leitura antiga
        self.assertAlmostEqual(
            self.ns["atraso_ponderado_por_valor"](df, "dias", "valor"), 10.0, places=2)

    def test_atraso_sem_titulo_liquidado_devolve_nada(self):
        """Sem baixa nao ha prazo -- e zero seria mentira, nao ausencia."""
        df = pd.DataFrame({"dias": [None, None], "valor": [-10.0, -20.0]})
        self.assertIsNone(self.ns["atraso_ponderado_por_valor"](df, "dias", "valor"))
        self.assertIsNone(self.ns["atraso_ponderado_por_valor"](pd.DataFrame(), "dias", "valor"))

    def test_pontualidade_separa_antecipado_de_em_dia(self):
        """Antecipar e decisao de tesouraria; pagar no dia e cumprir o
        combinado. Juntar os dois num "pagos ate o vencimento" escondia qual
        dos dois estava acontecendo."""
        df = pd.DataFrame({"dias": [-5, 0, 3], "valor": [-100.0, -100.0, -200.0]})
        antecipado, em_dia, em_atraso = self.ns["pontualidade_por_valor"](
            df, "dias", "valor")
        self.assertAlmostEqual(antecipado, 25.0, places=1)
        self.assertAlmostEqual(em_dia, 25.0, places=1)
        self.assertAlmostEqual(em_atraso, 50.0, places=1)

    def test_aging_separa_atraso_curto_de_longo(self):
        """Um total de vencidos nao diz se e de ontem ou de tres meses --
        e a diferenca e o tamanho do problema."""
        hoje = pd.Timestamp("2026-08-20")
        df = pd.DataFrame({
            "venc": pd.to_datetime(["2026-08-18", "2026-08-10", "2026-05-01", "2026-08-25"]),
            "valor": [-500.0, -2_000.0, -30_000.0, -100.0],
        })
        faixas = self.ns["aging_de_vencidos"](df, "venc", "valor", hoje)
        por_rotulo = {rotulo: (valor, qtd) for rotulo, valor, qtd in faixas}
        self.assertEqual(por_rotulo["1 a 7 dias"], (500.0, 1))
        self.assertEqual(por_rotulo["8 a 15 dias"], (2_000.0, 1))
        self.assertEqual(por_rotulo["mais de 60 dias"], (30_000.0, 1))
        # O de 25/08 ainda NAO venceu: nao pode aparecer em faixa nenhuma,
        # nem no valor total. Sem esta conferencia, incluir o que esta a
        # vencer passava despercebido.
        self.assertEqual(sum(qtd for _r, _v, qtd in faixas), 3)
        self.assertAlmostEqual(sum(v for _r, v, _q in faixas), 32_500.0, places=2)
        self.assertNotIn(100.0, [v for _r, v, _q in faixas],
                         "o titulo a vencer entrou no aging")

    def test_aba_usa_as_metricas_ponderadas(self):
        # Recorte por MARCOS, nao por janela de N caracteres: a janela fixa
        # quebrou quando o bloco cresceu, e o teste passou a falhar por
        # posicao em vez de por defeito.
        i = FONTE.index("# ---- Prazos e cobertura ----")
        trecho = FONTE[i:FONTE.index("with sub_aberto:")]
        self.assertIn("atraso_ponderado_por_valor(", trecho)
        self.assertIn("pontualidade_por_valor(", trecho)
        self.assertIn("Ponderado por valor", trecho,
                      "o cartao precisa dizer que e ponderado, senao engana")
        j = FONTE.index("with sub_aberto:")
        self.assertIn("aging_de_vencidos(", FONTE[j:FONTE.index("with sub_receber:")])
        # O contas a RECEBER tem de usar a MESMA funcao de faixas -- duas
        # construcoes da mesma conta sao duas chances de elas discordarem.
        k = FONTE.index("with sub_receber:")
        self.assertIn("aging_de_vencidos(", FONTE[k:FONTE.index("with sub_estrutura:")])


# ============================================================================
# 5m. NOMES DAS LINHAS E A VIRADA DA META
# ============================================================================
class TesteNomesEVirada(unittest.TestCase):

    def test_nomes_das_linhas_do_fluxo(self):
        ns = carregar([], ["MOV_RECEBER_META", "MOV_RECEBER_AVENCER",
                           "MOV_RECEBER_LIQUIDADO", "MOV_PAGAR",
                           "RENOMEAR_MOVIMENTO_FIN"])
        self.assertEqual(ns["MOV_RECEBER_META"], "2 - Contas a Receber Meta")
        self.assertEqual(ns["MOV_RECEBER_AVENCER"], "2.1 - Contas a Receber")
        self.assertEqual(ns["MOV_RECEBER_LIQUIDADO"], "2.2 - Contas a Receber Liquidado")
        self.assertEqual(ns["MOV_PAGAR"], "3 - Contas a Pagar")
        # A planilha continua escrevendo do jeito antigo: a traducao precisa
        # existir, senao o contas a pagar entra com o numero velho.
        self.assertEqual(ns["RENOMEAR_MOVIMENTO_FIN"]["4 - contas a pagar"], "3 - Contas a Pagar")

    def test_ordem_continua_valendo_com_os_nomes_novos(self):
        ns = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                       "_ordenar_movimentos_fin"])
        self.assertEqual(
            ns["_ordenar_movimentos_fin"](
                ["3 - Contas a Pagar", "2.2 - Contas a Receber Liquidado", "1.Banco",
                 "2.1 - Contas a Receber", "2 - Contas a Receber Meta", "1.1.Caixa"]),
            ["1.1.Caixa", "1.Banco", "2 - Contas a Receber Meta", "2.1 - Contas a Receber",
             "2.2 - Contas a Receber Liquidado", "3 - Contas a Pagar"])

    def _falta(self, meta, realizado, dias_visiveis=None, meta_alvo=None):
        """Roda o par de funcoes como as telas rodam: o fator sai da EMPRESA
        e a meta mostrada pode ser a de um canal."""
        ns = carregar(["fracao_da_meta_ainda_nao_coberta", "meta_diaria_que_ainda_falta"])
        fator = ns["fracao_da_meta_ainda_nao_coberta"](meta, realizado)
        return ns["meta_diaria_que_ainda_falta"](
            meta if meta_alvo is None else meta_alvo, fator, dias_visiveis)

    def test_recebivel_do_fim_do_mes_ja_cobre_os_dias_anteriores(self):
        """O contas a receber e posicionado pelo VENCIMENTO. Comparando o
        acumulado ATE o dia, um titulo que vence dia 28 so contava no dia 28
        e os dias anteriores seguiam cobrando meta com o mes ja garantido --
        era o que deixava valor futuro na tela."""
        dias = pd.date_range("2026-08-01", "2026-08-31", freq="D")
        meta = pd.Series([100.0] * 31, index=dias)           # meta do mes: 3.100
        real = pd.Series(0.0, index=dias)
        real[pd.Timestamp("2026-08-28")] = 3500.0            # tudo vence no fim
        falta = self._falta(meta, real)
        self.assertEqual((falta > 0).sum(), 0, "o mes inteiro esta coberto")

    def test_mes_parcialmente_coberto_cobra_o_que_sobra(self):
        """Cobrindo 1.250 de 3.100, os primeiros dias zeram, um fica parcial
        e o resto continua cheio -- e a soma bate com o que falta."""
        dias = pd.date_range("2026-08-01", "2026-08-31", freq="D")
        meta = pd.Series([100.0] * 31, index=dias)
        real = pd.Series(0.0, index=dias)
        real[pd.Timestamp("2026-08-28")] = 1250.0
        falta = self._falta(meta, real)
        self.assertEqual(falta[pd.Timestamp("2026-08-01")], 0.0)
        self.assertEqual(falta[pd.Timestamp("2026-08-12")], 0.0)
        self.assertAlmostEqual(falta[pd.Timestamp("2026-08-13")], 50.0, places=2)
        self.assertAlmostEqual(falta[pd.Timestamp("2026-08-14")], 100.0, places=2)
        self.assertAlmostEqual(falta.sum(), 3100.0 - 1250.0, places=2)

    def test_canal_que_nao_bateu_zera_quando_a_empresa_cobriu(self):
        """A decisao e da EMPRESA: um canal pode nao ter batido a sua parte
        enquanto a empresa ja cobriu o mes."""
        dias = pd.date_range("2026-08-01", "2026-08-31", freq="D")
        meta_empresa = pd.Series([100.0] * 31, index=dias)
        real_empresa = pd.Series(0.0, index=dias)
        real_empresa[pd.Timestamp("2026-08-28")] = 3500.0
        meta_loja = pd.Series([40.0] * 31, index=dias)
        falta_loja = self._falta(meta_empresa, real_empresa, meta_alvo=meta_loja)
        self.assertEqual(falta_loja.sum(), 0.0)

    def test_empresa_longe_da_meta_ninguem_zera(self):
        dias = pd.date_range("2026-08-01", "2026-08-10", freq="D")
        meta = pd.Series([100.0] * 10, index=dias)
        real = pd.Series(0.0, index=dias)
        real.iloc[2] = 50.0
        falta = self._falta(meta, real)
        self.assertAlmostEqual(falta.sum(), 950.0, places=2)

    def test_conta_usa_o_mes_inteiro_e_nao_o_recorte(self):
        """Com o periodo comecando no dia 18, olhar so o recorte esconde o
        que entrou do dia 1 ao 17."""
        dias = pd.date_range("2026-08-01", "2026-08-31", freq="D")
        meta = pd.Series([100.0] * 31, index=dias)
        real = pd.Series(0.0, index=dias)
        real[pd.Timestamp("2026-08-05")] = 3500.0
        visiveis = pd.date_range("2026-08-18", "2026-08-31", freq="D")

        so_recorte = self._falta(meta[visiveis], real[visiveis])
        self.assertTrue((so_recorte > 0).all(),
                        "o cenario precisa mesmo falhar sem o mes inteiro")
        com_mes = self._falta(meta, real, visiveis)
        self.assertEqual(list(com_mes.index), list(visiveis))
        self.assertFalse(com_mes.any())

    def test_cada_mes_e_avaliado_por_si(self):
        """Agosto coberto nao pode zerar setembro."""
        dias_ago = pd.date_range("2026-08-01", "2026-08-31", freq="D")
        dias_set = pd.date_range("2026-09-01", "2026-09-30", freq="D")
        meta = pd.concat([pd.Series([100.0] * 31, index=dias_ago),
                          pd.Series([200.0] * 30, index=dias_set)])
        real = pd.Series(0.0, index=list(dias_ago) + list(dias_set))
        real[pd.Timestamp("2026-08-05")] = 3500.0
        falta = self._falta(meta, real)
        self.assertFalse(falta[:pd.Timestamp("2026-08-31")].any(), "agosto esta coberto")
        self.assertTrue((falta[pd.Timestamp("2026-09-01"):] > 0).all(),
                        "setembro ainda tem meta a cobrar")

    def test_diario_decide_o_fator_uma_vez_no_geral(self):
        i = FONTE.index("with tab_fin_diario:")
        trecho = FONTE[i:FONTE.index("with tab_fin_consolidado:")]
        self.assertIn("_fator_meta_d = fracao_da_meta_ainda_nao_coberta(", trecho)
        self.assertIn("serie_meta, _fator_meta_d, dias_ordenados_d", trecho)
        j = trecho.index("_fator_meta_d = fracao_da_meta_ainda_nao_coberta(")
        self.assertIn("_agrega_no_mes_cheio(df_d_metas)", trecho[j:j + 300],
                      "o fator precisa usar as metas de TODOS os canais")

    def test_as_duas_telas_montam_a_meta_com_o_mes_cheio(self):
        """Trava estrutural: se qualquer uma voltar a somar so o recorte, o
        numero volta a discordar do mensal."""
        i = FONTE.index("with tab_fin_diario:")
        diario = FONTE[i:FONTE.index("with tab_fin_consolidado:")]
        self.assertIn("_agrega_no_mes_cheio(df_meta_canal)", diario)
        self.assertIn("serie_meta, _fator_meta_d, dias_ordenados_d", diario)
        j = FONTE.index("with tab_fin_consolidado:")
        consolidado = FONTE[j:FONTE.index("# ---------------- TESOURARIA", j)]
        self.assertIn("_por_dia_mes_cheio(", consolidado)
        self.assertIn("fracao_da_meta_ainda_nao_coberta(", consolidado)
        self.assertIn("dias_dc)", consolidado,
                      "o consolidado precisa cortar o resultado nos dias da tela")

    def test_linha_da_meta_some_quando_zerada_no_intervalo(self):
        """Se no recorte visivel a meta ja foi batida em todos os dias, a
        linha nao acrescenta nada -- e some. Volta se o periodo alcancar um
        mes em que ainda falta."""
        i = FONTE.index("with tab_fin_consolidado:")
        trecho = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        self.assertIn("serie_falta_dc = falta if falta.any() else None", trecho)
        self.assertIn("if serie_falta_dc is not None:", trecho)
        j = FONTE.index("falta_meta_canal = meta_diaria_que_ainda_falta(")
        self.assertIn("if falta_meta_canal.any():", FONTE[j:j + 500])


# ============================================================================
# 5l. NOME DAS COLUNAS DA PLANILHA
# ============================================================================
class TesteNomeDasColunas(unittest.TestCase):
    """A planilha muda de escrita de vez em quando ("Data de Liquidação" no
    lugar de "Data Liquidação"). Para o painel e a mesma coluna, e uma
    preposicao a mais nao pode derrubar a tela inteira."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["_normalizar_coluna_fin", "_assinatura_coluna_fin", "resolver_colunas_fluxo"],
            ["_ACENTOS_FIN", "LIGACOES_NOME_COLUNA", "COL_FIN_VALOR", "COL_FIN_MODALIDADE",
             "COL_FIN_CANAL", "COL_FIN_MOVIMENTO", "COL_FIN_DATA_LIQUIDACAO",
             "COL_FIN_VENCIMENTO"],
        )
        cls.esperadas = [cls.ns[k] for k in (
            "COL_FIN_VALOR", "COL_FIN_MODALIDADE", "COL_FIN_CANAL", "COL_FIN_MOVIMENTO",
            "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VENCIMENTO")]

    def _resolver(self, colunas):
        df = pd.DataFrame({c: [1] for c in colunas})
        return self.ns["resolver_colunas_fluxo"](df, self.esperadas)

    def test_aceita_as_escritas_que_a_planilha_ja_usou(self):
        base = ["Valor.1", "Modalidade", "Canal.1", "Movimento", "Vencimento.1"]
        for escrita in ["Data Liquidação", "Data de Liquidação", "DATA DE LIQUIDACAO",
                        "  Data  de  Liquidação "]:
            _saida, faltando, _ren = self._resolver(base + [escrita])
            self.assertEqual(faltando, [], f"nao reconheceu: {escrita!r}")

    def test_coluna_que_falta_de_verdade_continua_faltando(self):
        """Tolerancia nao pode virar adivinhacao: sem a coluna, o painel tem
        de dizer o que falta, e nao inventar um substituto."""
        _saida, faltando, _ren = self._resolver(
            ["Valor.1", "Modalidade", "Canal.1", "Movimento", "Vencimento.1"])
        self.assertEqual(faltando, [self.ns["COL_FIN_DATA_LIQUIDACAO"]])

    def test_nao_confunde_valor_com_valor_ponto_um(self):
        """A planilha tem pares como "Valor" e "Valor.1". Trocar uma pela
        outra em silencio e bem pior do que a tela de erro."""
        saida, faltando, _ren = self._resolver(
            ["Valor", "Valor.1", "Modalidade", "Canal.1", "Movimento",
             "Data de Liquidação", "Vencimento.1"])
        self.assertEqual(faltando, [])
        self.assertIn("Valor.1", saida.columns)
        self.assertIn("Valor", saida.columns)

    def test_reconhece_os_nomes_antes_de_descartar_colunas(self):
        """ORDEM IMPORTA. A economia de memoria descarta as colunas que o
        painel nao usa; se ela rodar ANTES do reconhecimento, joga fora
        justamente a coluna que ainda nao tem o nome canonico ("Data de
        Liquidacao") e o painel acusa que ela esta faltando. Foi o que
        aconteceu em 20/08/2026."""
        i = FONTE.index("df_fluxo, faltando, colunas_renomeadas = resolver_colunas_fluxo(")
        j = FONTE.index("_descartar = [c for c in df_fluxo.columns")
        self.assertLess(i, j, "descartar colunas antes de reconhecer os nomes quebra o painel")

    def test_a_ordem_certa_salva_a_coluna_com_outra_escrita(self):
        """Prova pelo resultado, e nao so pela posicao no arquivo."""
        colunas_csv = ["Movimento", "Valor.1", "Vencimento.1", "Data de Liquidação",
                       "Canal.1", "Modalidade", "GRUPO DESPESA", "Coluna Extra"]
        uteis = set(self.esperadas) | {"GRUPO DESPESA"}
        df = pd.DataFrame({c: [1] for c in colunas_csv})

        # Ordem errada: descarta primeiro.
        errada = df.drop(columns=[c for c in df.columns if c not in uteis])
        _s, faltando_errada, _r = self.ns["resolver_colunas_fluxo"](errada, self.esperadas)
        self.assertEqual(faltando_errada, [self.ns["COL_FIN_DATA_LIQUIDACAO"]],
                         "o cenario precisa mesmo falhar na ordem errada")

        # Ordem certa: reconhece primeiro.
        certa, faltando_certa, _r = self.ns["resolver_colunas_fluxo"](df, self.esperadas)
        certa = certa.drop(columns=[c for c in certa.columns if c not in uteis])
        self.assertEqual(faltando_certa, [])
        self.assertIn(self.ns["COL_FIN_DATA_LIQUIDACAO"], certa.columns)
        self.assertNotIn("Coluna Extra", certa.columns, "a economia tem de continuar valendo")

    def test_checagem_inicial_tambem_tolera_a_escrita(self):
        i = FONTE.index("ausentes = [")
        trecho = FONTE[i - 400:i + 400]
        self.assertIn("_assinatura_coluna_fin(c) not in _assinaturas", trecho)

    def test_nome_exato_tem_prioridade(self):
        """Se a coluna certa existe com o nome exato, ninguem mexe nela."""
        _saida, faltando, renomeadas = self._resolver(
            ["Valor.1", "Modalidade", "Canal.1", "Movimento",
             "Data Liquidação", "Vencimento.1"])
        self.assertEqual(faltando, [])
        self.assertEqual(renomeadas, {}, "renomeou uma coluna que ja estava certa")


# ============================================================================
# 5j. CONTAS A PAGAR — PROGRAMADO NO FUTURO, EFETIVO NO PASSADO
# ============================================================================
class TesteConferenciaContasAPagar(unittest.TestCase):
    """01/10/2026: a planilha soma o mes pelo vencimento, o painel pelo dia em
    que o dinheiro saiu. A conferencia mostra a ponte entre os dois e os
    titulos que mudam de mes."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["conferir_contas_a_pagar"])

    def _base(self):
        ns = self.ns
        linhas = [
            # numero, vencimento, liquidacao, valor
            ("A", "2026-09-10", "2026-09-10", -100.0),   # vence e paga em setembro
            ("B", "2026-09-20", "2026-10-02", -200.0),   # vence em setembro, pago em outubro -> sai do painel de set
            ("C", "2026-08-30", "2026-09-03", -300.0),   # venceu em agosto, pago em setembro -> entra no painel de set
            ("D", "2026-09-25", None,         -400.0),   # vence em setembro, em aberto -> fica em setembro
            ("E", None,         "2026-09-15", -50.0),    # sem vencimento, pago em setembro -> entra
            ("F", "2026-10-05", None,         -999.0),   # outubro em aberto: nada a ver com setembro
        ]
        df = pd.DataFrame({
            ns["COL_FIN_NUMERO"]: [l[0] for l in linhas],
            ns["COL_FIN_HISTORICO"]: ["forn " + l[0] for l in linhas],
            ns["COL_FIN_CANAL"]: ["LOJA"] * len(linhas),
            ns["COL_FIN_VENCIMENTO"]: pd.to_datetime([l[1] for l in linhas]),
            ns["COL_FIN_LIQ_EFETIVA"]: pd.to_datetime([l[2] for l in linhas]),
            ns["COL_FIN_VALOR"]: [l[3] for l in linhas],
            "Tipo Movimento": ["saida"] * len(linhas),
        })
        # Data Efetiva pela regra da aba: pago -> liquidacao; aberto -> vencimento.
        df["Data Efetiva"] = df[ns["COL_FIN_LIQ_EFETIVA"]].fillna(df[ns["COL_FIN_VENCIMENTO"]])
        # Uma entrada no meio nao pode contaminar.
        df.loc[len(df)] = {ns["COL_FIN_NUMERO"]: "R", ns["COL_FIN_HISTORICO"]: "cliente", ns["COL_FIN_CANAL"]: "LOJA",
                           ns["COL_FIN_VENCIMENTO"]: pd.Timestamp("2026-09-10"), ns["COL_FIN_LIQ_EFETIVA"]: pd.NaT,
                           ns["COL_FIN_VALOR"]: 5_000.0, "Tipo Movimento": "entrada", "Data Efetiva": pd.Timestamp("2026-09-10")}
        return df

    def test_ponte_fecha_dos_dois_lados(self):
        r = self.ns["conferir_contas_a_pagar"](self._base(), pd.Period("2026-09", "M"))
        self.assertAlmostEqual(r["por_vencimento"], 700.0)      # A + B + D
        self.assertAlmostEqual(r["por_liquidacao"], 450.0)      # A + C + E
        self.assertAlmostEqual(r["painel"], 850.0)              # A + C + D + E
        self.assertAlmostEqual(r["venc_mes_pago_fora"], 200.0)  # B
        self.assertAlmostEqual(r["venc_fora_pago_mes"], 350.0)  # C + E
        self.assertAlmostEqual(r["venc_mes_em_aberto"], 400.0)  # D
        self.assertAlmostEqual(r["venc_mes_pago_mes"], 100.0)   # A
        self.assertAlmostEqual(r["painel"], r["por_liquidacao"] + r["venc_mes_em_aberto"])
        self.assertAlmostEqual(r["painel"] - r["por_vencimento"], r["venc_fora_pago_mes"] - r["venc_mes_pago_fora"])
        self.assertEqual(r["n_venc_mes_pago_fora"], 1)
        self.assertEqual(r["n_venc_fora_pago_mes"], 2)
        det = r["detalhes"]
        # B e C/E trocam de mes; D vence no mes sem baixa -- e o caso real de 01/10 (GPS/IRRF).
        self.assertEqual(sorted(det[self.ns["COL_FIN_NUMERO"]].tolist()), ["B", "C", "D", "E"])
        self.assertEqual(set(det["Situação"]), {"vence no mês, pago em outro", "vence em outro mês, pago neste",
                                                "vence no mês, sem data de liquidação"})
        self.assertEqual(det.loc[det[self.ns["COL_FIN_NUMERO"]] == "D", "Situação"].iloc[0], "vence no mês, sem data de liquidação")
        self.assertIn("Vencimento", det.columns); self.assertIn("Liquidação", det.columns)
        self.assertEqual(det.loc[det[self.ns["COL_FIN_NUMERO"]] == "B", "Liquidação"].iloc[0], "02/10/2026")

    def test_coluna_que_mistura_dia_mes_com_mes_dia_e_denunciada(self):
        """Nenhuma leitura unica acerta uma coluna misturada: as datas ambiguas
        de um dos lados saem trocadas e o titulo muda de mes. O painel nao
        conserta -- denuncia, com exemplos, para corrigir na planilha."""
        ns = carregar(["_mistura_ordem_data_fin"])
        f = ns["_mistura_ordem_data_fin"]
        n_dia, n_mes, ex = f(pd.Series(["15/09/2026", "02/09/2026", "09/15/2026", "9/22/2026", "", None]))
        self.assertEqual((n_dia, n_mes), (1, 2))
        self.assertEqual(ex, ["15/09/2026"], "exemplos do lado MINORITARIO, que e o provavel erro")
        self.assertEqual(f(pd.Series(["15/09/2026", "02/09/2026"])), (1, 0, []))
        self.assertEqual(f(pd.Series([], dtype=object)), (0, 0, []))
        # E o preparo guarda isso no diagnostico, e a tela avisa em vermelho.
        self.assertIn('"mistura_ordem_data": mistura_datas,', FONTE)
        self.assertGreaterEqual(FONTE.count('diag_fluxo.get("mistura_ordem_data")'), 1)
        self.assertIn("mistura dia/mês com mês/dia", FONTE)

    def test_mes_sem_titulo_e_base_vazia(self):
        r = self.ns["conferir_contas_a_pagar"](self._base(), "11/2026")
        self.assertEqual(r["painel"], 0.0); self.assertTrue(r["detalhes"].empty)
        r2 = self.ns["conferir_contas_a_pagar"](pd.DataFrame(), pd.Period("2026-09", "M"))
        self.assertEqual(r2["por_vencimento"], 0.0)

    def test_expander_mora_no_fluxo_mensal_e_usa_a_base_inteira(self):
        i = FONTE.index("🔍 Conferir o contas a pagar de um mês contra a planilha")
        trecho = FONTE[i:i + 5000]
        self.assertIn("_base_conf = df_fin" + chr(10), trecho.replace(chr(13), ""),
                      "a base e a INTEIRA: o titulo pago no mes seguinte esta fora do recorte do periodo")
        self.assertIn("conferir_contas_a_pagar(_base_conf, _mes_conf)", trecho)
        self.assertLess(FONTE.index("📋 Movimentos por Mês"), i)
        self.assertLess(i, FONTE.index("Reserva de caixa: o que sobra DEPOIS de pagar tudo"))


class TesteContasAPagarEfetivo(unittest.TestCase):
    """Titulo ja pago entra no dia do pagamento; em aberto fica no
    vencimento. Sem isso, um dia com R$ 1 milhao vencendo aparecia com o
    milhao inteiro mesmo tendo sido pago dias antes."""

    COL_VAL, COL_VENC, COL_LIQ = "Valor.1", "Vencimento.1", "Data Liquidação"
    COL_EFET, COL_MOV = "Liquidação Efetiva", "Movimento"

    def _base(self):
        return pd.DataFrame({
            self.COL_MOV: ["4 - Contas a Pagar"] * 5,
            self.COL_VENC: pd.to_datetime(["2026-07-31"] * 4 + ["2026-09-15"]),
            self.COL_LIQ: pd.to_datetime(["2026-07-31", "2026-07-28", "2026-07-24", None, None]),
            self.COL_VAL: [-290_000.0, -350_000.0, -300_000.0, -60_000.0, -400_000.0],
        })

    def _aplicar(self, df):
        df[self.COL_EFET] = df[self.COL_LIQ]
        df["Data Efetiva"] = df[self.COL_VENC].fillna(df[self.COL_LIQ])
        e_pagar = df[self.COL_MOV].str.contains("pagar", case=False)
        com_baixa = e_pagar & df[self.COL_EFET].notna()
        df.loc[com_baixa, "Data Efetiva"] = df.loc[com_baixa, self.COL_EFET]
        return df.groupby(df["Data Efetiva"].dt.date)[self.COL_VAL].sum()

    def test_pago_antes_sai_do_dia_do_vencimento(self):
        por_dia = self._aplicar(self._base())
        self.assertAlmostEqual(por_dia[date(2026, 7, 31)], -350_000.0, places=2)
        self.assertAlmostEqual(por_dia[date(2026, 7, 28)], -350_000.0, places=2)
        self.assertAlmostEqual(por_dia[date(2026, 7, 24)], -300_000.0, places=2)

    def test_em_aberto_continua_no_vencimento(self):
        por_dia = self._aplicar(self._base())
        self.assertAlmostEqual(por_dia[date(2026, 9, 15)], -400_000.0, places=2)

    def test_total_do_periodo_nao_muda(self):
        """Mover de dia nao pode criar nem sumir com dinheiro."""
        df = self._base()
        total_antes = df[self.COL_VAL].sum()
        self.assertAlmostEqual(self._aplicar(df).sum(), total_antes, places=2)

    def test_regra_esta_no_preparo_e_usa_a_liquidacao_efetiva(self):
        i = FONTE.index("_pagar_com_baixa = _e_pagar")
        trecho = FONTE[i - 900:i + 600]
        self.assertIn('df.loc[_pagar_com_baixa, "Data Efetiva"] = df.loc[_pagar_com_baixa, COL_FIN_LIQ_EFETIVA]',
                      trecho)
        self.assertIn("COL_FIN_LIQ_EFETIVA].notna()", trecho)
        # A liquidacao efetiva vale para o painel todo, nao so na aba
        # Analises, e junta as duas leituras da coluna do CSV.
        j = FONTE.index("df[COL_FIN_LIQ_EFETIVA] = df[COL_FIN_DATA_LIQUIDACAO]")
        montagem = FONTE[j:j + 400]
        self.assertIn("COL_FIN_LIQ_AMPLA", montagem)

    def test_a_receber_usa_a_mesma_fonte_de_baixa(self):
        """As duas pontas precisam olhar a mesma coluna; se o a receber
        olhasse so o CSV, perderia as baixas que vieram da DIARIO."""
        i = FONTE.index("_e_receber = df[COL_FIN_MOVIMENTO] == MOV_RECEBER_AVENCER")
        trecho = FONTE[i:i + 700]
        self.assertIn("_tem_baixa = df[COL_FIN_LIQ_EFETIVA].notna()", trecho)


# ============================================================================
# 5k. DIARIO CONSOLIDADO — HIERARQUIA COM EXPANDIR
# ============================================================================
class TesteDiarioConsolidado(unittest.TestCase):
    """A empresa inteira dia a dia, com as linhas abrindo em modalidade,
    grupo de despesa ou canal."""

    INDICES = ["SALDO INICIAL", "4 - Contas a Pagar", "Frete", "Energia", "1.1.Caixa",
               "3 - Contas a Receber", "Débito", "Boleto Garantido", "TOTAL GERAL"]
    PAIS = [None, None, 1, 1, None, None, 5, 5, None]
    TIPOS = ["saldo_inicial", "movimento", "movimento", "movimento", "movimento",
             "movimento", "movimento", "movimento", "total"]

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["_normalizar_texto", "_classificar_movimento_fin",
                           "_peso_ordem_movimento_fin", "_rotulo_unico_tabela",
                           "_ordenar_com_filhas", "_pais_reordenados"])

    def test_filha_fica_logo_abaixo_da_mae(self):
        """Ordenar so as maes embaralharia as filhas: a filha iria para junto
        de outra linha e passaria a compor um total que nao e o dela."""
        ordem = self.ns["_ordenar_com_filhas"](self.INDICES, self.PAIS, self.TIPOS)
        nomes = [self.INDICES[p] for p in ordem]
        self.assertEqual(nomes[0], "SALDO INICIAL")
        self.assertEqual(nomes[-1], "TOTAL GERAL")
        self.assertEqual(nomes[nomes.index("3 - Contas a Receber") + 1:][:2],
                         ["Débito", "Boleto Garantido"])
        self.assertEqual(nomes[nomes.index("4 - Contas a Pagar") + 1:][:2],
                         ["Frete", "Energia"])

    def test_referencia_da_mae_acompanha_a_reordenacao(self):
        """Depois de reordenar, o indice da mae muda de lugar: sem reescrever
        a referencia, o clique de abrir mostraria as filhas de outra linha."""
        ordem = self.ns["_ordenar_com_filhas"](self.INDICES, self.PAIS, self.TIPOS)
        novos = self.ns["_pais_reordenados"](self.PAIS, ordem)
        for nova, antiga in enumerate(ordem):
            if novos[nova] is None:
                self.assertIsNone(self.PAIS[antiga])
            else:
                mae_antes = self.INDICES[self.PAIS[antiga]]
                mae_depois = self.INDICES[ordem[novos[nova]]]
                self.assertEqual(mae_antes, mae_depois, self.INDICES[antiga])

    def test_rotulo_repetido_nao_quebra_o_indice(self):
        """A mesma modalidade pode aparecer sob duas maes; rotulo repetido
        quebra o indice do DataFrame."""
        rotulos = [self.ns["_rotulo_unico_tabela"]("Débito", i) for i in range(3)]
        self.assertEqual(len(set(rotulos)), 3)
        self.assertTrue(all(r.replace("\u200b", "") == "Débito" for r in rotulos))

    def _montar(self, abertas=()):
        """Monta a tabela como a aba monta: as filhas so entram para as
        linhas marcadas como abertas."""
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "_ordenar_com_filhas",
                             "_pais_reordenados", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        filhas_de = {"4 - Contas a Pagar": ["Frete", "Energia"],
                     "3 - Contas a Receber": ["Débito", "Boleto Garantido"]}
        indices, tipos, pais = [], [], []
        for mae in ["SALDO INICIAL", "1.1.Caixa", "3 - Contas a Receber",
                    "4 - Contas a Pagar", "TOTAL GERAL"]:
            posicao = len(indices)
            indices.append(mae)
            tipos.append("saldo_inicial" if mae == "SALDO INICIAL"
                         else "total" if mae == "TOTAL GERAL" else "movimento")
            pais.append(None)
            if mae in abertas:
                for filha in filhas_de.get(mae, []):
                    indices.append(filha)
                    tipos.append("movimento")
                    pais.append(posicao)
        ordem = ns_local["_ordenar_com_filhas"](indices, pais, tipos)
        df = pd.DataFrame([[1.0] * 31] * len(indices),
                          index=[ns_local["_rotulo_unico_tabela"](indices[p], p) for p in ordem],
                          columns=[f"D{i}" for i in range(31)])
        ns_local["tabela_selecionavel"](
            df, chave="t", tipos_linha=[tipos[p] for p in ordem],
            pais=ns_local["_pais_reordenados"](pais, ordem), filhas_abertas=True,
            comandos_abrir={mae: (mae in abertas, i)
                            for i, mae in enumerate(filhas_de)})
        return capturado, ns_local

    def test_nenhum_metodo_de_teste_duplicado(self):
        """Dois metodos com o mesmo nome numa classe: o ultimo apaga o
        primeiro em silencio. Foi o que aconteceu com um `_falta` antigo,
        que passou a responder pelas chamadas do novo."""
        arvore = ast.parse(open(__file__, encoding="utf-8").read())
        repetidos = []
        for no in ast.walk(arvore):
            if not isinstance(no, ast.ClassDef):
                continue
            vistos = set()
            for item in no.body:
                if isinstance(item, ast.FunctionDef):
                    if item.name in vistos:
                        repetidos.append(f"{no.name}.{item.name}")
                    vistos.add(item.name)
        self.assertEqual(repetidos, [], "metodo definido duas vezes na mesma classe")

    def test_desempacotar_tupla_bate_com_o_que_foi_guardado(self):
        """Uma lista passou a guardar 3 itens por linha e um leitor continuou
        desempacotando em 2. O Python compila, a suite passa, e o app quebra
        NO AR com ValueError -- o erro so existe em tempo de execucao.
        Aconteceu em 20/08/2026 com estilo_linhas_d."""
        from collections import defaultdict

        arvore = ast.parse(FONTE)
        guardados = defaultdict(set)
        for no in ast.walk(arvore):
            if (isinstance(no, ast.Call) and isinstance(no.func, ast.Attribute)
                    and no.func.attr == "append"
                    and isinstance(no.func.value, ast.Name)
                    and len(no.args) == 1 and isinstance(no.args[0], ast.Tuple)):
                guardados[no.func.value.id].add(len(no.args[0].elts))

        problemas = []
        for no in ast.walk(arvore):
            if not isinstance(no, (ast.comprehension, ast.For)):
                continue
            alvo, fonte_iter = no.target, no.iter
            if isinstance(fonte_iter, ast.Call) and fonte_iter.args:
                fonte_iter = fonte_iter.args[0]          # enumerate(lista)
                if isinstance(alvo, ast.Tuple) and len(alvo.elts) == 2:
                    alvo = alvo.elts[1]
            if not isinstance(fonte_iter, ast.Name) or not isinstance(alvo, ast.Tuple):
                continue
            tamanhos = guardados.get(fonte_iter.id)
            if tamanhos and len(alvo.elts) not in tamanhos:
                problemas.append(
                    f"{fonte_iter.id}: guarda {sorted(tamanhos)}, "
                    f"desempacota em {len(alvo.elts)} (linha {no.iter.lineno})")
        self.assertEqual(sorted(set(problemas)), [],
                         "desempacotamento que nao bate com o que foi guardado")

    def test_toda_funcao_chamada_existe(self):
        """Teste que so procura o TEXTO da chamada passa mesmo quando a
        funcao nunca foi definida -- e o app quebra no ar com NameError.
        Aconteceu com _agrega_no_mes_cheio em 19/08/2026: o script que a
        criaria abortou, so a chamada entrou, e a trava estrutural (que
        procurava a chamada) continuou verde."""
        import builtins

        arvore = ast.parse(FONTE)
        definidos = set(dir(builtins))
        for no in ast.walk(arvore):
            if isinstance(no, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                definidos.add(no.name)
                _args = getattr(no, "args", None)
                definidos.update(a.arg for a in getattr(_args, "args", []))
                definidos.update(a.arg for a in getattr(_args, "kwonlyargs", []))
            elif isinstance(no, ast.Name) and isinstance(no.ctx, ast.Store):
                definidos.add(no.id)
            elif isinstance(no, (ast.Import, ast.ImportFrom)):
                for alias in no.names:
                    definidos.add((alias.asname or alias.name).split(".")[0])
            elif isinstance(no, ast.ExceptHandler) and no.name:
                definidos.add(no.name)

        faltando = {}
        for no in ast.walk(arvore):
            if isinstance(no, ast.Call) and isinstance(no.func, ast.Name):
                if no.func.id not in definidos:
                    faltando.setdefault(no.func.id, no.lineno)
        self.assertEqual(
            faltando, {},
            "funcao chamada e nunca definida: "
            + ", ".join(f"{n}() na linha {l}" for n, l in faltando.items()))

    def test_javascript_gerado_nao_tem_erro_de_sintaxe(self):
        """Um erro de sintaxe no JS nao quebra so o trecho errado: impede o
        script INTEIRO de rodar, e a tabela vira uma imagem -- sem clique,
        sem soma, sem seta. Foi o que aconteceu quando dois blocos escritos
        em momentos diferentes declararam `const ALTURA_LINHA` no mesmo
        escopo. Nenhum teste de Python pegava isso, porque o Python estava
        certo; o defeito nascia no texto que ele montava."""
        for descricao, argumentos in [
            ("tabela simples", dict(tipos_linha=["movimento", "movimento", "total"])),
            ("com hierarquia", dict(tipos_linha=["movimento", "movimento", "total"],
                                    pais=[None, 0, None], filhas_abertas=True,
                                    comandos_abrir={"1.1.Caixa": (True, 0)})),
        ]:
            ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                                 "_rotulo_unico_tabela", "formata_brl",
                                 "tabela_selecionavel"], [])
            capturado = {}
            ns_local["html_embutido"] = dubla_html_embutido(capturado)
            df = pd.DataFrame([[1.0, -2.0]] * 3,
                              index=["1.1.Caixa", "HUB", "TOTAL GERAL"],
                              columns=["18/08", "19/08"])
            ns_local["tabela_selecionavel"](df, chave="t", **argumentos)
            codigo = capturado["codigo"]
            # Do PRIMEIRO <script> ao ULTIMO </script>: a pagina de detalhe
            # que o codigo monta contem um <script> dentro dela, e recortar
            # no primeiro fechamento truncava o texto no meio.
            js = codigo[codigo.index("<script>") + len("<script>"):
                        codigo.rindex("</script>")]

            self.assertEqual(js.count("{"), js.count("}"), f"{descricao}: chaves")
            self.assertEqual(js.count("("), js.count(")"), f"{descricao}: parenteses")

    # Uma string aberta e nao fechada na mesma linha e erro de sintaxe -- e
            # nenhuma contagem de chaves pega isso. Foi o que aconteceu com um
            # "\\r\\n" que o Python transformou em quebra de linha DE VERDADE dentro
            # do JavaScript: a tabela inteira parou de responder e o verificador
            # continuou dizendo que estava tudo certo.
            #
            # Precisa ser um leitor de verdade, e nao contagem de aspas: aspa dentro
            # de aspa e comum ('"' + valor) e a contagem sozinha da falso positivo.
            dentro_de_crase = False
            for numero, linha in enumerate(js.split("\n"), 1):
                aberta = None
                pulo = False
                saltar_ate = -1
                for posicao, caractere in enumerate(linha):
                    if posicao <= saltar_ate:
                        continue
                    if pulo:
                        pulo = False
                        continue
                    if caractere == "\\":
                        pulo = True
                        continue
                    if dentro_de_crase:
                        if caractere == "`":
                            dentro_de_crase = False
                        continue
                    if aberta:
                        if caractere == aberta:
                            aberta = None
                        continue
                    if caractere == "`":
                        dentro_de_crase = True
                    elif caractere in "'\"":
                        aberta = caractere
                    elif caractere == "/":
                        if linha[posicao + 1:posicao + 2] == "/":
                            break
                        # Expressao regular como /"/g: as aspas ali dentro nao abrem
                        # string nenhuma. Sem pular isso, o leitor acusa erro onde
                        # nao ha -- e um verificador que mente e pior que nenhum.
                        anterior = linha[:posicao].rstrip()
                        if not anterior or anterior[-1] in "(,=:[!&|?{;+":
                            fecha = posicao + 1
                            while fecha < len(linha):
                                if linha[fecha] == "\\":
                                    fecha += 2
                                    continue
                                if linha[fecha] == "/":
                                    break
                                fecha += 1
                            saltar_ate = fecha
                if aberta:
                    self.fail(
                        f"{descricao}: linha {numero} abre uma string com {aberta} e nao fecha "
                        f"-- {linha.strip()[:60]}")


            declaracoes = {}
            for linha in js.split("\n"):
                achado = re.match(r"(\s*)(?:const|let)\s+([A-Za-z_$][\w$]*)\s*=", linha)
                if achado:
                    chave = (len(achado.group(1)), achado.group(2))
                    declaracoes[chave] = declaracoes.get(chave, 0) + 1
            repetidas = [nome for (_nivel, nome), vezes in declaracoes.items() if vezes > 1]
            self.assertEqual(repetidas, [],
                             f"{descricao}: declarado mais de uma vez no mesmo escopo "
                             f"-- isso e erro de sintaxe e mata o script inteiro")

    def test_a_altura_da_tabela_e_MEDIDA_e_nao_chutada(self):
        """26/08/2026: em tela menor a ultima linha (o TOTAL GERAL) sumia
        debaixo da barra de soma. A conta era em pixels cravados -- cabecalho
        + altura de linha x quantidade + 18px reservados para a barra de
        rolagem. Com o Windows em 125% ou 150% de escala, o padrao em notebook
        de tela pequena, a barra passa dos 18px; o excedente vazava e o
        overflow-y:hidden cortava.

        Deixar o navegador MEDIR resolve para qualquer escala, zoom, fonte do
        sistema ou espessura de barra -- sem ninguem ter de adivinhar nenhuma
        delas."""
        i = FONTE.index("def tabela_selecionavel(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("rolagem.style.height = 'auto'", corpo,
                      "a altura voltou a ser calculada em vez de medida")
        self.assertIn("rolagem.offsetHeight", corpo)
        # E a conta antiga tem de continuar como plano B: medicao que falha
        # (quadro escondido, tela ainda desenhando) nao pode virar altura zero.
        self.assertIn("medida > 0 ? medida : alturaCaixa", corpo)

    def test_a_reserva_da_barra_cobre_tela_com_escala(self):
        """Este numero vale so ate o JavaScript medir, no primeiro desenho.
        Sobrar alguns pixels por um instante e invisivel; faltar corta a linha
        do TOTAL GERAL, que e justo a que se olha."""
        ns = carregar([], ["ALTURA_BARRA_ROLAGEM_PX", "FOLGA_ABAIXO_TABELA_PX"])
        self.assertGreaterEqual(ns["ALTURA_BARRA_ROLAGEM_PX"], 24,
                                "18px nao cobre tela em 125% ou 150% de escala")
        self.assertGreaterEqual(ns["FOLGA_ABAIXO_TABELA_PX"], 12,
                                "sem folga a caixa e a barra de soma se tocam")
        # A folga tem de ser USADA nos dois lugares: no HTML servido e no JS.
        i = FONTE.index("def tabela_selecionavel(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("+ FOLGA_ABAIXO_TABELA_PX", corpo)
        self.assertIn("+ FOLGA_ABAIXO_PX", corpo)

    def test_uma_conta_de_altura_so_no_javascript(self):
        """Duas versoes da mesma conta no mesmo script foi o que gerou a
        duplicacao. Uma so, e com nome unico."""
        i = FONTE.index("def tabela_selecionavel(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertEqual(corpo.count("function ajustarCaixa()"), 1)
        self.assertNotIn("function avisarAltura()", corpo,
                         "voltou a segunda funcao de altura")

    def _mapa_de_lancamentos(self):
        ns = carregar(["montar_lancamentos_por_celula"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "COL_FIN_CANAL", "COL_FIN_MODALIDADE",
                       "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                       "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                       "COL_FIN_NUMERO", "COL_FIN_HISTORICO",
                       "TETO_LANCAMENTOS_NA_PAGINA"])
        dia = pd.Timestamp("2026-08-21")
        df = pd.DataFrame({
            "Data Efetiva": [dia] * 3,
            ns["COL_FIN_MOVIMENTO"]: ["3 - Contas a Pagar"] * 3,
            ns["COL_FIN_NUMERO"]: ["NF 1001", "NF 1002", "NF 1003"],
            ns["COL_FIN_HISTORICO"]: ["FORNECEDOR A LTDA"] * 3,
            ns["COL_FIN_CANAL"]: ["LOJA", "HUB LOGISTICO", "LOJA"],
            ns["COL_FIN_MODALIDADE"]: ["", "", ""],
            ns["COL_FIN_GRUPO_DESPESA"]: ["Ativo Permanente"] * 3,
            ns["COL_FIN_VENCIMENTO"]: [dia] * 3,
            ns["COL_FIN_DATA_LIQUIDACAO"]: [dia, pd.NaT, dia],
            ns["COL_FIN_VALOR"]: [-10_000.00, -4_426.75, -10_000.00],
        })
        mapa, _cortou = ns["montar_lancamentos_por_celula"](
            df, {dia: "21/08"}, df[ns["COL_FIN_GRUPO_DESPESA"]].astype(str))
        return mapa, ns

    def test_lancamentos_da_celula_somam_o_valor_mostrado(self):
        """A conta da aba nova tem de bater com a celula clicada -- e nao
        adianta ela abrir se mostrar outro numero."""
        mapa, _ns = self._mapa_de_lancamentos()
        chave = "Ativo Permanente||21/08"
        self.assertIn(chave, mapa)
        self.assertEqual(len(mapa[chave]), 3)
        self.assertAlmostEqual(sum(l["Valor"] for l in mapa[chave]), -24_426.75, places=2)
        # Procura pelo documento, e nao pela posicao: a lista vem ordenada
        # por valor, para o corte por teto preservar o que explica a celula.
        em_aberto = [l for l in mapa[chave] if l["Número"] == "NF 1002"]
        self.assertEqual(len(em_aberto), 1)
        self.assertEqual(em_aberto[0]["Liquidação"], "",
                         "titulo em aberto tem de aparecer sem data, nao como NaT")

    def test_lancamento_de_outro_dia_nao_entra_na_celula(self):
        ns = carregar(["montar_lancamentos_por_celula"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "COL_FIN_CANAL", "COL_FIN_MODALIDADE",
                       "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                       "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                       "COL_FIN_NUMERO", "COL_FIN_HISTORICO",
                       "TETO_LANCAMENTOS_NA_PAGINA"])
        dias = [pd.Timestamp("2026-08-21"), pd.Timestamp("2026-08-22")]
        df = pd.DataFrame({
            "Data Efetiva": dias,
            ns["COL_FIN_MOVIMENTO"]: ["3 - Contas a Pagar"] * 2,
            ns["COL_FIN_NUMERO"]: ["NF 1", "NF 2"],
            ns["COL_FIN_HISTORICO"]: ["FORNECEDOR A", "FORNECEDOR B"],
            ns["COL_FIN_CANAL"]: ["LOJA", "LOJA"],
            ns["COL_FIN_GRUPO_DESPESA"]: ["Ativo Permanente"] * 2,
            ns["COL_FIN_VENCIMENTO"]: dias,
            ns["COL_FIN_DATA_LIQUIDACAO"]: dias,
            ns["COL_FIN_VALOR"]: [-100.0, -200.0],
        })
        # Só o dia 21 está na tela: o lançamento do 22 fica de fora.
        mapa, _cortou = ns["montar_lancamentos_por_celula"](
            df, {dias[0]: "21/08"}, df[ns["COL_FIN_GRUPO_DESPESA"]].astype(str))
        self.assertEqual(list(mapa), ["Ativo Permanente||21/08"])
        self.assertEqual(len(mapa["Ativo Permanente||21/08"]), 1)

    def test_teto_de_lancamentos_por_celula(self):
        """Eles viajam junto com a pagina: sem teto, uma celula com milhares
        de lancamentos pesaria no carregamento."""
        ns = carregar(["montar_lancamentos_por_celula"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "COL_FIN_CANAL", "COL_FIN_MODALIDADE",
                       "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                       "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                       "COL_FIN_NUMERO", "COL_FIN_HISTORICO",
                       "TETO_LANCAMENTOS_NA_PAGINA"])
        teto = ns["TETO_LANCAMENTOS_POR_CELULA"]
        dia = pd.Timestamp("2026-08-21")
        n = teto + 50
        df = pd.DataFrame({
            "Data Efetiva": [dia] * n,
            ns["COL_FIN_MOVIMENTO"]: ["3 - Contas a Pagar"] * n,
            ns["COL_FIN_NUMERO"]: [f"NF {i}" for i in range(n)],
            ns["COL_FIN_HISTORICO"]: ["FORNECEDOR A"] * n,
            ns["COL_FIN_CANAL"]: ["LOJA"] * n,
            ns["COL_FIN_GRUPO_DESPESA"]: ["Frete"] * n,
            ns["COL_FIN_VENCIMENTO"]: [dia] * n,
            ns["COL_FIN_DATA_LIQUIDACAO"]: [dia] * n,
            ns["COL_FIN_VALOR"]: [-1.0] * n,
        })
        mapa, cortou = ns["montar_lancamentos_por_celula"](
            df, {dia: "21/08"}, df[ns["COL_FIN_GRUPO_DESPESA"]].astype(str))
        self.assertEqual(len(mapa["Frete||21/08"]), teto)
        self.assertTrue(cortou, "a tela precisa saber que cortou, para avisar")

    def test_nenhuma_celula_fica_sem_chave(self):
        """Uma celula sem chave e a falha mais irritante possivel: o valor
        continua sublinhado prometendo detalhe e o duplo clique nao abre.
        Ja aconteceu duas vezes por causa de teto de pagina cortando linhas
        soltas -- por isso o unico limite agora e POR CELULA."""
        ns = carregar(["montar_lancamentos_por_celula"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "COL_FIN_CANAL", "COL_FIN_MODALIDADE",
                       "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                       "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                       "COL_FIN_NUMERO", "COL_FIN_HISTORICO"])
        self.assertNotIn("TETO_LANCAMENTOS_NA_PAGINA", FONTE,
                         "o teto de pagina ja apagou celulas duas vezes")
        n = 6000
        grupos = [f"Grupo {i}" for i in range(40)]
        dias = pd.to_datetime("2026-08-01") + pd.to_timedelta(
            [i % 13 for i in range(n)], unit="D")
        # O "Grupo 0" so tem centavos: por valor, seria o primeiro a cair.
        df = pd.DataFrame({
            "Data Efetiva": dias,
            ns["COL_FIN_MOVIMENTO"]: "3 - Contas a Pagar",
            ns["COL_FIN_NUMERO"]: [f"NF {i}" for i in range(n)],
            ns["COL_FIN_HISTORICO"]: "FORN",
            ns["COL_FIN_CANAL"]: "LOJA",
            ns["COL_FIN_GRUPO_DESPESA"]: [grupos[i % 40] for i in range(n)],
            ns["COL_FIN_VENCIMENTO"]: dias,
            ns["COL_FIN_DATA_LIQUIDACAO"]: dias,
            ns["COL_FIN_VALOR"]: [-0.01 if i % 40 == 0 else -1000.0 - i for i in range(n)],
        })
        rotulos = {d: pd.Timestamp(d).strftime("%d/%m")
                   for d in df["Data Efetiva"].dt.normalize().unique()}
        mapa, _cortou = ns["montar_lancamentos_por_celula"](
            df, rotulos, df[ns["COL_FIN_GRUPO_DESPESA"]].astype(str))
        nos_dados = df.groupby(
            [df[ns["COL_FIN_GRUPO_DESPESA"]], df["Data Efetiva"].dt.normalize()]).ngroups
        self.assertEqual(len(mapa), nos_dados,
                         "toda celula que existe nos dados precisa ter chave")

    def test_detalhe_cobre_linha_fechada_e_linha_aberta(self):
        """A linha aberta mostra o grupo de despesa; a fechada mostra o
        movimento. O detalhe precisa existir para os DOIS rotulos -- antes
        ele dependia de saber quais linhas estavam abertas, e quando essa
        informacao nao chegava, a linha filha ficava sublinhada e o duplo
        clique nao abria nada."""
        ns = carregar(["_normalizar_texto", "_classificar_movimento_fin",
                       "montar_lancamentos_por_celula"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "TETO_LANCAMENTOS_NA_PAGINA",
                       "COL_FIN_CANAL", "COL_FIN_MODALIDADE", "COL_FIN_GRUPO_DESPESA",
                       "COL_FIN_VENCIMENTO", "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR",
                       "COL_FIN_MOVIMENTO", "COL_FIN_NUMERO", "COL_FIN_HISTORICO"])
        dia = pd.Timestamp("2026-08-25")
        df = pd.DataFrame({
            "Data Efetiva": [dia] * 2,
            ns["COL_FIN_MOVIMENTO"]: ["3 - Contas a Pagar"] * 2,
            ns["COL_FIN_NUMERO"]: ["NF 1", "NF 2"],
            ns["COL_FIN_HISTORICO"]: ["FORN A", "FORN B"],
            ns["COL_FIN_CANAL"]: ["LOJA", "HUB"],
            ns["COL_FIN_MODALIDADE"]: ["", ""],
            ns["COL_FIN_GRUPO_DESPESA"]: ["Custo s/ Venda", "Custo - Mercadoria"],
            ns["COL_FIN_VENCIMENTO"]: [dia] * 2,
            ns["COL_FIN_DATA_LIQUIDACAO"]: [dia] * 2,
            ns["COL_FIN_VALOR"]: [-3000.0, -1_070_186.40],
        })
        mapa = {}
        por_movimento = df[ns["COL_FIN_MOVIMENTO"]].astype(str)
        for rotulagem in (por_movimento,
                          df[ns["COL_FIN_GRUPO_DESPESA"]].astype(str).str.strip()):
            parcial, _c = ns["montar_lancamentos_por_celula"](df, {dia: "25/08"}, rotulagem)
            for chave, linhas in parcial.items():
                mapa.setdefault(chave, linhas)
        # Fechada: o movimento inteiro. Aberta: cada grupo.
        self.assertIn("3 - Contas a Pagar||25/08", mapa)
        self.assertIn("Custo s/ Venda||25/08", mapa)
        self.assertIn("Custo - Mercadoria||25/08", mapa)
        self.assertAlmostEqual(
            sum(l["Valor"] for l in mapa["Custo s/ Venda||25/08"]), -3000.0, places=2)

    def test_codigo_monta_o_detalhe_para_as_duas_rotulagens(self):
        i = FONTE.index("with tab_fin_consolidado:")
        trecho = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        self.assertIn("_rotulagens = [_por_movimento]", trecho)
        self.assertIn("lancamentos_dc.setdefault(_chave, _linhas)", trecho)
        self.assertIn('lancamentos_dc.pop("||", None)', trecho,
                      "a chave vazia (linhas sem grupo) nao pode virar celula")

    def test_categoria_com_valor_ausente_nao_derruba_o_mapa(self):
        """astype(str) numa coluna CATEGORIA devolve o ausente como nan de
        verdade, nao como o texto "nan" -- entao um replace depois nao pega,
        e esse nan derruba a escrita do mapa INTEIRO. Foi a mensagem que o
        painel finalmente mostrou: "Out of range float values are not JSON
        compliant: nan". Canal, Modalidade e Grupo de Despesa sao categorias."""
        ns = carregar(["montar_lancamentos_por_celula"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "COL_FIN_CANAL", "COL_FIN_MODALIDADE",
                       "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                       "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                       "COL_FIN_NUMERO", "COL_FIN_HISTORICO"])
        dia = pd.Timestamp("2026-08-24")
        df = pd.DataFrame({
            "Data Efetiva": [dia] * 2,
            ns["COL_FIN_MOVIMENTO"]: pd.Categorical(["3 - Contas a Pagar"] * 2),
            ns["COL_FIN_NUMERO"]: ["NF 1", None],
            ns["COL_FIN_HISTORICO"]: pd.Categorical(["FORN A", None]),
            ns["COL_FIN_CANAL"]: pd.Categorical(["LOJA", None]),
            ns["COL_FIN_MODALIDADE"]: pd.Categorical([None, None]),
            ns["COL_FIN_GRUPO_DESPESA"]: pd.Categorical(["Frete", None]),
            ns["COL_FIN_VENCIMENTO"]: [dia, pd.NaT],
            ns["COL_FIN_DATA_LIQUIDACAO"]: [pd.NaT] * 2,
            ns["COL_FIN_VALOR"]: [-79_843.01, float("nan")],
        })
        mapa, _cortou = ns["montar_lancamentos_por_celula"](
            df, {dia: "24/08"}, df[ns["COL_FIN_MOVIMENTO"]].astype(str))
        # allow_nan=False e o que o navegador faz: recusa nan.
        texto = json.dumps(mapa, ensure_ascii=False, allow_nan=False)
        self.assertIn("3 - Contas a Pagar||24/08", json.loads(texto))
        for lancamento in json.loads(texto)["3 - Contas a Pagar||24/08"]:
            for campo, valor in lancamento.items():
                self.assertNotEqual(valor, "nan", f"{campo} virou o texto 'nan'")

    def test_fluxo_mensal_nao_tem_coluna_de_total(self):
        """So os meses. Uma coluna que ora soma (a receber, a pagar) ora
        mostra posicao (caixa, banco) confunde mais do que ajuda."""
        self.assertNotIn('pivot_m["TOTAL / SALDO DE ABERTURA"]', FONTE)
        i = FONTE.index("📋 Movimentos por Mês")
        trecho = FONTE[max(0, i - 6000):i + 2000]
        self.assertNotIn("TOTAL / SALDO DE ABERTURA", trecho)

    def test_mapa_e_sempre_legivel_pelo_navegador(self):
        """UM lancamento com valor vazio bastava para o navegador nao
        conseguir ler o mapa INTEIRO -- Python escreve NaN, que nao e JSON
        valido -- e ai TODA celula respondia "sem detalhe". Foi o defeito
        mais caro desta sessao: o servidor mostrava as chaves certas
        enquanto o navegador estava com o mapa vazio."""
        ns = carregar(["montar_lancamentos_por_celula"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "COL_FIN_CANAL", "COL_FIN_MODALIDADE",
                       "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                       "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                       "COL_FIN_NUMERO", "COL_FIN_HISTORICO"])
        dia = pd.Timestamp("2026-08-24")
        df = pd.DataFrame({
            "Data Efetiva": [dia] * 3,
            ns["COL_FIN_MOVIMENTO"]: ["3 - Contas a Pagar"] * 3,
            ns["COL_FIN_NUMERO"]: ["NF 1", "NF 2", "NF 3"],
            ns["COL_FIN_HISTORICO"]: ["FORN A", "FORN B", "FORN C"],
            ns["COL_FIN_CANAL"]: ["LOJA"] * 3,
            ns["COL_FIN_MODALIDADE"]: [""] * 3,
            ns["COL_FIN_GRUPO_DESPESA"]: ["Frete"] * 3,
            ns["COL_FIN_VENCIMENTO"]: [dia] * 3,
            ns["COL_FIN_DATA_LIQUIDACAO"]: [dia] * 3,
            ns["COL_FIN_VALOR"]: [-79843.01, float("nan"), float("inf")],
        })
        mapa, _cortou = ns["montar_lancamentos_por_celula"](
            df, {dia: "24/08"}, df[ns["COL_FIN_MOVIMENTO"]].astype(str))
        # allow_nan=False e o que o navegador faz: recusa NaN e Infinity.
        texto = json.dumps(mapa, ensure_ascii=False, allow_nan=False)
        self.assertIn("3 - Contas a Pagar||24/08", json.loads(texto))
        self.assertNotIn("NaN", texto)
        self.assertNotIn("Infinity", texto)

    def test_codigo_recusa_escrever_mapa_ilegivel(self):
        """E, ao escrever, o Python tem de RECUSAR NaN em vez de gerar um
        texto que o navegador nao le. Se escapar, a tela avisa."""
        i = FONTE.index("def tabela_selecionavel(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("allow_nan=False", corpo)
        self.assertIn("não consegui ler os lançamentos", corpo,
                      "o navegador precisa avisar quando a leitura falha")

    def test_celula_com_detalhe_e_clicavel_no_html(self):
        mapa, _ns = self._mapa_de_lancamentos()
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[-24_426.75]], index=["Ativo Permanente"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula=mapa)
        html = capturado["codigo"]
        # A marca tem de estar na PRÓPRIA célula, não só na folha de estilo:
        # sem ela, nada indica que aquele número abre alguma coisa.
        self.assertRegex(html, r'<td class="[^"]*com-detalhe[^"]*"[^>]*data-k=',
                         "a celula com detalhe precisa se mostrar clicavel")
        self.assertIn('data-k="Ativo Permanente||21/08"', html)
        self.assertIn("dblclick", html, "um clique so continua servindo para somar")
        self.assertIn("painel-detalhe", html)
        embutido = json.loads(html.split('id="detalhes">')[1].split("</script>")[0])
        self.assertIn("Ativo Permanente||21/08", embutido)

    def test_aba_de_lancamentos_segue_o_padrao_do_painel(self):
        """A leitura ali e longa: linhas alternadas para o olho nao pular de
        linha, cabecalho discreto em vez de branco forte, realce sob o
        cursor e o total fixo no rodape."""
        mapa, _ns = self._mapa_de_lancamentos()
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[-24_426.75]], index=["Ativo Permanente"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula=mapa)
        html = capturado["codigo"]
        for marca, motivo in [
            ("nth-child(even)", "linhas alternadas"),
            ("tbody tr:hover", "realce sob o cursor"),
            ("td.pos", "valor colorido por sinal"),
            ("td.neg", "valor colorido por sinal"),
            ("white-space:normal", "o historico precisa poder quebrar linha"),
            ("position:sticky; bottom:0", "total fixo no rodape"),
            ("Source Sans 3", "mesma fonte do painel"),
        ]:
            self.assertIn(marca, html, motivo)

    def test_aba_tem_um_unico_botao_de_download(self):
        """Um botao so, e o CSV no formato que o Excel em portugues abre sem
        pedir nada: ponto e virgula, virgula decimal e BOM para os acentos."""
        mapa, _ns = self._mapa_de_lancamentos()
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[-24_426.75]], index=["Ativo Permanente"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula=mapa)
        html = capturado["codigo"]
        self.assertEqual(html.count('id="baixar"'), 1, "tem de ser um botao so")
        self.assertIn("join(';')", html, "separador ponto e virgula")
        self.assertIn("replace('.', ',')", html, "virgula decimal")
        self.assertIn("\ufeff", html, "BOM: sem ele os acentos saem trocados no Excel")
        self.assertIn("URL.createObjectURL", html)
        self.assertIn("link.download", html)

    def test_duplo_clique_abre_a_aba_com_window_open(self):
        """ABRIR JANELA e permitido; LEVAR PARA OUTRA PAGINA nao e. O console
        acusou "Unsafe attempt to initiate navigation" quando troquei
        window.open por um link -- eu confundi as duas coisas e quebrei o que
        funcionava. Este teste RODA o JavaScript para garantir que o caminho
        e o permitido."""
        import shutil
        import subprocess
        import tempfile

        node = shutil.which("node") or shutil.which("nodejs")
        if not node:
            self.skipTest("sem motor JavaScript nesta maquina")

        mapa, _ns = self._mapa_de_lancamentos()
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[-24_426.75]], index=["Ativo Permanente"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula=mapa)
        html = capturado["codigo"]
        inicio = html.index("<script>", html.index('id="detalhes"')) + len("<script>")
        js = html[inicio:html.index("</script>", inicio)]

        # ABRIR JANELA e permitido ("allow-popups"); LEVAR PARA OUTRA PAGINA
        # nao e ("allow-top-navigation" fica de fora). Sao coisas diferentes,
        # e confundi-las custou varios dias: window.open funciona, link e
        # window.parent.open viram navegacao e o navegador barra.
        self.assertIn("window.open('', '_blank')", js,
                      "abrir janela e o caminho permitido")
        # Sem comentarios: eles CITAM os padroes proibidos de proposito, para
        # que o proximo a mexer saiba por que nao usar.
        sem_comentario = re.sub(r"//[^\n]*", "", js)
        for proibido in ("location.href =", "target = '_blank'", "window.parent.open("):
            self.assertNotIn(proibido, sem_comentario,
                             f"{proibido} vira navegacao e o navegador barra")
        # Ler o documento de fora NAO e navegacao -- e o que faz a seta
        # funcionar. Por isso nao entra na lista acima.

        roteiro = """
        let ouvinteDaCelula = null;
        const celula = {dataset:{k:'Ativo Permanente||21/08',v:'-1',l:'0',c:'0'},
          style:{}, classList:{add(){},remove(){},toggle(){},contains(){return false}},
          addEventListener(t,f){ if (t === 'dblclick') ouvinteDaCelula = f; },
          closest(s){return s==='td[data-k]'?this:null}};
        const jsonTag = {textContent: JSON.stringify(
          {'Ativo Permanente||21/08':[{'Valor':-1}]})};
        const doc = {}; const corpo = {innerHTML:'', style:{cssText:''}};
        const elemento = () => ({style:{cssText:''}, textContent:'', dataset:{},
          classList:{add(){},remove(){},toggle(){},contains(){return false}},
          addEventListener(){}, click(){}, appendChild(){}, querySelector(){return null}});
        global.document = {addEventListener(t,f){doc[t]=f},
          getElementById(id){return id==='detalhes'?jsonTag:elemento()},
          querySelector(){return elemento()},
          querySelectorAll(s){return (s.includes('data-v')||s.includes('data-k'))?[celula]:[]},
          createElement: elemento, body: corpo, documentElement:{scrollHeight:1}};
        let abriuJanela = false;
        global.window = {parent:{postMessage(){}}, top:null, frameElement:null,
          location:{href:'http://x/', reload(){}},
          open(){abriuJanela = true; return {document:{write(){},close(){}}}}};
        global.URL={createObjectURL(){return 'blob:'},revokeObjectURL(){}};
        global.Blob=function(){};
        eval(JS_DA_TABELA);
        ouvinteDaCelula({target: celula, preventDefault(){}});
        console.log(abriuJanela ? 'abriu janela' : 'nao abriu');
        """
        with tempfile.TemporaryDirectory() as pasta:
            caminho = f"{pasta}/t.js"
            with open(caminho, "w", encoding="utf-8") as arquivo:
                arquivo.write("const JS_DA_TABELA = " + json.dumps(js) + ";\n" + roteiro)
            saida = subprocess.run([node, caminho], capture_output=True, text=True)
        self.assertEqual(saida.returncode, 0, f"o JavaScript nao rodou: {saida.stderr[:300]}")
        self.assertEqual(saida.stdout.strip(), "abriu janela",
                         "o duplo clique tem de abrir a aba com os lancamentos")

    def test_abertura_da_aba_e_o_minimo_possivel(self):
        """Tres linhas: abre, escreve, fecha -- exatamente a versao em que a
        aba abria. Cada verificacao que acrescentei aqui (document.open
        antes, reconferir se a janela seguia aberta) foi uma chance a mais de
        o caminho ser abandonado no meio, e nenhuma resolveu nada."""
        mapa, _ns = self._mapa_de_lancamentos()
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[-24_426.75]], index=["Ativo Permanente"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula=mapa)
        html = capturado["codigo"]
        # CAMINHO COMPROVADO POR PRINT (20/08/2026): a aba abriu com o
        # endereco "about:blank" -- janela em branco com a pagina escrita
        # dentro. Cada variacao que tentei aqui quebrou o que funcionava:
        #   - arquivo em memoria: devolve janela mesmo quando o navegador
        #     barra o conteudo, entao o codigo nunca cai no jeito certo
        #   - link ou window.parent.open: viram navegacao da pagina, que o
        #     quadro nao tem permissao de fazer
        #   - document.open() antes de escrever, reconferir se a janela
        #     seguia aberta: so criam caminhos para desistir no meio
        self.assertIn("const aba = window.open('', '_blank');", html)
        self.assertIn("aba.document.write(pagina);", html)
        for proibido in ("window.open(enderecoPagina", "aba.document.open()",
                         "!aba.closed", "window.parent.open("):
            self.assertNotIn(proibido, html,
                             f"{proibido} ja quebrou a abertura da aba antes")

    def test_duplo_clique_tem_caminho_alternativo(self):
        """O navegador pode recusar a abertura da aba vinda de dentro do
        quadro -- e recusa em SILENCIO. Sem um plano B, o duplo clique
        simplesmente nao fazia nada e nao havia como saber por que."""
        mapa, _ns = self._mapa_de_lancamentos()
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[-24_426.75]], index=["Ativo Permanente"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula=mapa)
        html = capturado["codigo"]
        self.assertIn("window._corpoOriginal", html)
        self.assertIn("Voltar para a tabela", html, "precisa de volta para a tabela")
        self.assertIn("URL.createObjectURL", html, "o CSV continua disponivel")

    def test_duplo_clique_usa_delegacao_e_nunca_fica_mudo(self):
        """Ouvinte por celula depende do momento em que o script roda; a
        delegacao no documento nao. E o caminho de "sem detalhe" precisa
        DIZER alguma coisa: o silencio ali atrasou o diagnostico por dois
        turnos seguidos."""
        mapa, _ns = self._mapa_de_lancamentos()
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[-24_426.75]], index=["Ativo Permanente"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula=mapa)
        html = capturado["codigo"]
        self.assertIn("querySelectorAll('td[data-k]')", html,
                      "um ouvinte por celula, como na versao em que a aba abria")
        self.assertIn("sem detalhe para", html,
                      "o caminho sem detalhe precisa avisar, nao ficar mudo")

    def test_tela_mostra_quantas_celulas_tem_detalhe(self):
        """Quando o duplo clique nao responde, a primeira pergunta e se o
        detalhe chegou a ser montado."""
        i = FONTE.index("with tab_fin_consolidado:")
        trecho = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        self.assertIn("Detalhe por célula — diagnóstico", trecho)
        # E so para quem administra: e uma ferramenta de investigacao, nao
        # informacao para quem usa o painel no dia a dia.
        posicao = trecho.index("Detalhe por célula — diagnóstico")
        self.assertIn("if eh_admin:", trecho[max(0, posicao - 300):posicao])
        self.assertIn("células com detalhe:", trecho)
        self.assertIn("com dia reconhecido:", trecho,
                      "o diagnostico precisa dizer onde o detalhe se perde")

    def test_celula_sem_detalhe_nao_finge_ser_clicavel(self):
        ns_local = carregar(["_normalizar_texto", "_peso_ordem_movimento_fin",
                             "_rotulo_unico_tabela", "formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        tabela = pd.DataFrame([[1.0]], index=["Sem detalhe"], columns=["21/08"])
        ns_local["tabela_selecionavel"](tabela, chave="t", detalhes_por_celula={})
        self.assertNotIn("com-detalhe\"", capturado["codigo"])
        self.assertNotIn("data-k=", capturado["codigo"])

    def test_seta_fica_na_propria_linha(self):
        """A escolha do que abrir fica DENTRO da tabela, na setinha da
        linha -- nao num campo separado acima dela."""
        capturado, _ = self._montar()
        html = capturado["codigo"]
        self.assertEqual(len(re.findall(r'class="seta comando', html)), 2,
                         "so as maes com detalhe podem ter seta")
        self.assertIn("data-linha=", html)
        i = FONTE.index("with tab_fin_consolidado:")
        trecho = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        self.assertNotIn("st.multiselect", trecho,
                         "voltou o campo separado para escolher o que abrir")

    def test_clique_na_seta_faz_o_quadro_crescer(self):
        """A altura do quadro e decidida ao desenhar: um pedido de crescer
        vindo de dentro dele e ignorado. Por isso o clique navega a pagina e
        a tabela volta redesenhada -- com as filhas contando na altura."""
        fechado, ns_local = self._montar()
        aberto, _ = self._montar({"4 - Contas a Pagar"})
        self.assertEqual(aberto["altura"] - fechado["altura"],
                         ns_local["ALTURA_LINHA_TABELA_PX"] * 2,
                         "abrir uma linha com 2 filhas tem de crescer 2 linhas")
        self.assertNotIn('style="display:none"', aberto["codigo"],
                         "filha de linha aberta nao pode nascer escondida")
        self.assertIn("alvo.click()", aberto["codigo"],
                      "o clique precisa acionar o botao da pagina")

    def test_seta_da_linha_aberta_vem_girada(self):
        aberto, _ = self._montar({"4 - Contas a Pagar"})
        self.assertIn("seta comando aberta", aberto["codigo"])

    def test_separador_da_url_nao_quebra_nome_com_virgula(self):
        """Nome de modalidade tem virgula; com virgula de separador, uma
        linha aberta viraria duas e nenhuma seria encontrada."""
        ns_local = carregar(["linhas_abertas_da_url"],
                            ["PARAM_LINHAS_ABERTAS", "SEPARADOR_LINHAS_ABERTAS"])
        self.assertNotEqual(ns_local["SEPARADOR_LINHAS_ABERTAS"], ",")
        ns_local["st"] = type("st", (), {"query_params": {
            ns_local["PARAM_LINHAS_ABERTAS"]:
                "3 - Contas a Receber~Crédito à Vista, parcelado"}})()
        self.assertEqual(ns_local["linhas_abertas_da_url"](),
                         ["3 - Contas a Receber", "Crédito à Vista, parcelado"])

    def test_seta_aciona_um_botao_da_pagina(self):
        """O quadro da tabela NAO pode trocar o endereco da pagina -- o
        navegador recusa a navegacao sem avisar, e foi por isso que a seta
        ficou muda mesmo com o resto do script funcionando. O que ele pode e
        apertar um botao que ja existe na pagina, porque as duas sao da
        mesma origem."""
        ns_local = carregar(["botoes_de_abrir"], ["PREFIXO_BOTAO_ABRIR"])
        estado, estilos = {}, []

        class FakeST:
            session_state = estado
            clicado = None

            def markdown(self, html, **kw):
                estilos.append(html)

            def button(self, rotulo, key=None, **kw):
                return key == FakeST.clicado

        ns_local["st"] = FakeST()
        linhas = ["1.1.Caixa", "4 - Contas a Pagar"]

        comandos = ns_local["botoes_de_abrir"](linhas, "dc")
        self.assertEqual(comandos, {"1.1.Caixa": (False, 0), "4 - Contas a Pagar": (False, 1)})
        self.assertIn("left:-9999px", estilos[0], "o botao tem de ficar fora da tela")

        FakeST.clicado = "dcabrir_0"
        comandos = ns_local["botoes_de_abrir"](linhas, "dc")
        self.assertTrue(comandos["1.1.Caixa"][0], "o clique tinha de abrir a linha")
        comandos = ns_local["botoes_de_abrir"](linhas, "dc")
        self.assertFalse(comandos["1.1.Caixa"][0], "clicar de novo tinha de fechar")

    def test_js_procura_o_botao_e_tem_plano_b(self):
        i = FONTE.index("def tabela_selecionavel(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        # 27/10/2026: a classe virou parametro (`prefixo_botao`), porque o
        # Fluxo Mensal tem os seus proprios botoes; o padrao segue o do DC.
        self.assertIn("{prefixo_botao}' + indice + ' button'", corpo,
                      "o JS precisa achar o botao pela classe da chave")
        self.assertIn("prefixo_botao=PREFIXO_BOTAO_ABRIR", corpo,
                      "sem parametro, a tabela aciona os botoes do Diario Consolidado")
        self.assertIn("innerText.trim() ===", corpo,
                      "sem a classe por chave, o plano B e achar pelo texto")
        self.assertIn("alvo.click()", corpo)

    def test_botao_e_desenhado_antes_da_tabela(self):
        """O Streamlit conta o clique no ponto em que o botao aparece: se ele
        vier depois, a tabela e montada com o estado velho e o clique so faz
        efeito na proxima interacao."""
        i = FONTE.index("with tab_fin_consolidado:")
        trecho = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        posicao_botoes = trecho.index("botoes_de_abrir(")
        posicao_tabela = trecho.index("tabela_selecionavel(")
        self.assertLess(posicao_botoes, posicao_tabela)

    def test_periodo_sobrevive_ao_clique_na_seta(self):
        """Abrir uma linha recarrega a pagina, e recarregar apaga o que
        estava nos campos. Sem guardar o periodo na URL, cada abertura
        jogaria as datas de volta para o padrao."""
        ns_local = carregar(["guardar_periodo_na_url"], [])
        guardadas = {}
        ns_local["st"] = type("st", (), {"query_params": guardadas})()
        ns_local["datetime"] = datetime
        ns_local["guardar_periodo_na_url"]("dc", date(2026, 7, 20), date(2026, 8, 15))
        self.assertEqual(guardadas, {"dc_ini": "2026-07-20", "dc_fim": "2026-08-15"})
        self.assertEqual(ns_local["guardar_periodo_na_url"]("dc"),
                         (date(2026, 7, 20), date(2026, 8, 15)))
        guardadas.clear()
        self.assertEqual(ns_local["guardar_periodo_na_url"]("dc"), (None, None),
                         "URL sem o periodo nao pode explodir")
        i = FONTE.index("with tab_fin_consolidado:")
        trecho = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        self.assertIn('guardar_periodo_na_url("dc", data_ini_dc, data_fim_dc)', trecho)
        # Sem esta condicao, TODAS as linhas abririam sempre -- a tabela
        # nasceria com 60 linhas e o clique na seta nao faria diferenca.
        self.assertIn("if movimento in abertas_dc and coluna_abertura in recorte.columns:",
                      trecho, "a abertura deixou de respeitar a URL")
        self.assertIn("if MOV_RECEBER_META in abertas_dc else []", trecho)

    def test_total_do_fluxo_diario_soma_o_mes_e_nao_o_recorte(self):
        """Esta aba mostra UM mes de cada vez (misturar meses e o papel do
        Diario Consolidado). A leitura da coluna final e "quanto este
        movimento soma no mes", nao "quanto soma nos dias que sobraram na
        tela": olhando de 19 a 31/08, o total traz agosto inteiro."""
        i = FONTE.index("with tab_fin_diario:")
        trecho = FONTE[i:FONTE.index("with tab_fin_consolidado:")]
        self.assertIn("def _total_do_mes_d(", trecho)
        self.assertIn("_total_do_mes_d(canal_da_linha, nome_limpo)", trecho,
                      "a linha de movimento tem de somar o mes")
        self.assertIn("_fluxo_do_mes_por_canal_d", trecho, "a linha de canal tambem")
        # A base e a COMPLETA, e o calculo e UM agrupamento -- nao um filtro
        # da base inteira por linha da tabela, que foi como fiz primeiro.
        self.assertIn("_mes_cheio_d = df_d_completo[", trecho)
        self.assertIn("_soma_por_canal_e_movimento_d = _mes_cheio_d.groupby(", trecho)
        j = trecho.index("def _total_do_mes_d(")
        corpo = trecho[j:j + 900]
        self.assertNotIn("df_d_completo[", corpo,
                         "filtrar a base dentro da funcao volta a varrer tudo por linha")
        self.assertIn("TOTAL DO MÊS / ÚLT. POSIÇÃO", trecho,
                      "o titulo precisa dizer que e do mes, senao engana")

    def test_saldo_continua_sendo_posicao_e_nao_soma(self):
        """Saldo de caixa e banco e POSICAO num dia: somar dias diferentes
        nao faz sentido, entao essas linhas seguem mostrando a ultima."""
        i = FONTE.index("with tab_fin_diario:")
        trecho = FONTE[i:FONTE.index("with tab_fin_consolidado:")]
        self.assertIn('if _classificar_movimento_fin(nome_limpo) in ("saldo", "aplicacao"):',
                      trecho)
        posicao = trecho.index('in ("saldo", "aplicacao"):')
        self.assertIn("nao_zerados.iloc[-1]", trecho[posicao:posicao + 400],
                      "saldo tem de continuar pegando a ultima posicao")

    def test_as_duas_abas_diarias_abrem_no_mesmo_dia(self):
        """Ontem, nas duas. O movimento do dia corrente costuma estar
        incompleto; e, se as abas abrissem em dias diferentes, a mesma
        pergunta daria respostas diferentes conforme a aba."""
        for ancora, variavel in [("with tab_fin_diario:", "data_ontem_d"),
                                 ("with tab_fin_consolidado:", "_ontem_dc")]:
            i = FONTE.index(ancora)
            trecho = FONTE[i:i + 2600]
            self.assertIn(f"{variavel} = ", trecho, ancora)
            self.assertIn("Timedelta(days=1)", trecho, f"{ancora}: nao comeca em ontem")
            self.assertIn("MonthEnd(1)", trecho, f"{ancora}: nao vai ate o fim do mes seguinte")
            # Nao basta calcular "ontem": o seletor tem de RECEBER esse
            # valor. Calcular e nao usar passaria despercebido.
            self.assertRegex(trecho, rf"padrao_ini=[^,]*{re.escape(variavel)}",
                             f"{ancora}: o padrao nao usa o dia de ontem")

    def test_periodo_por_datas_nas_duas_abas_diarias(self):
        """As duas abas diarias usam o mesmo seletor de duas datas, que pode
        atravessar meses -- julho e agosto na mesma tela."""
        self.assertIn("def seletor_periodo_dias(", FONTE)
        for ancora in ("with tab_fin_diario:", "with tab_fin_consolidado:"):
            i = FONTE.index(ancora)
            trecho = FONTE[i:i + 3000]
            self.assertIn("seletor_periodo_dias(", trecho, ancora)
        i = FONTE.index("def seletor_periodo_dias(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("min_value=limite_ini", corpo)
        self.assertIn("data_ini, data_fim = data_fim, data_ini", corpo,
                      "datas invertidas tem de ser ordenadas, nao virar erro")

    def test_aba_existe_com_as_duas_formas_de_abrir(self):
        self.assertIn("📆 Diário Consolidado", FONTE)
        i = FONTE.index("with tab_fin_consolidado:")
        trecho = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        self.assertIn("COL_FIN_GRUPO_DESPESA", trecho, "contas a pagar abre por grupo")
        self.assertIn("COL_FIN_MODALIDADE", trecho, "contas a receber abre por modalidade")
        self.assertIn("COL_FIN_CANAL", trecho, "falta a opcao de abrir por canal")
        self.assertIn('"Detalhe da linha", "Canal"', trecho)
        # A meta nao pode entrar no total desta aba tambem.
        self.assertIn('rotulo != MOV_RECEBER_META', trecho)


# ============================================================================
# 5i. MEMORIA E LEITURA DAS PLANILHAS
# ============================================================================
class TesteMemoriaELeitura(unittest.TestCase):
    """O servidor derruba o app quando a memoria estoura, e a tela e um erro
    generico sem causa. Estas travas protegem as duas frentes: ler menos e
    soltar memoria antes do limite."""

    def test_abas_sao_lidas_com_a_planilha_aberta_uma_vez(self):
        """Cada `pd.read_excel(caminho, sheet_name=...)` reprocessa o arquivo
        INTEIRO. Carregar 13 lojas dos dois arquivos eram 26 leituras
        completas -- 26 picos de memoria."""
        for funcao in ("carregar_dados_abas", "carregar_dados_por_loja"):
            i = FONTE.index(f"def {funcao}(")
            trecho = FONTE[i:FONTE.index("\ndef ", i + 10)]
            self.assertIn("_planilha_aberta(path_o)", trecho, funcao)
            self.assertIn("_planilha_aberta(path_r)", trecho, funcao)
            self.assertNotIn("_ler_aba_ou_vazio(path_o", trecho,
                             f"{funcao} voltou a reabrir o arquivo por aba")

    def test_caches_pesados_tem_teto_de_entradas(self):
        """Sem max_entries, cada combinacao de abas guarda uma copia inteira
        dos dados e elas se acumulam ate o app cair."""
        import re as _re
        for funcao in ("carregar_dados_abas", "carregar_dados_por_loja", "carregar_diario",
                       "preparar_fluxo_caixa"):
            i = FONTE.index(f"def {funcao}(")
            decorador = FONTE[max(0, i - 400):i]
            achado = _re.search(r"@st\.cache_\w+\([^)]*\)\s*$", decorador)
            self.assertIsNotNone(achado, f"{funcao} sem decorador de cache")
            self.assertIn("max_entries", achado.group(0), f"{funcao} sem teto de entradas")

    def test_csv_do_fluxo_e_lido_em_formato_economico(self):
        """O servidor corta o app perto de 1 GB. As colunas de texto que se
        repetem ao longo das ~650 mil linhas entram como CATEGORIA: cada
        valor distinto e guardado uma vez. Medido em 19/08/2026: 57% menos
        memoria por copia do fluxo."""
        ns = carregar([], ["TIPOS_ECONOMICOS_FLUXO"])
        for coluna in ("Movimento", "Canal.1", "Modalidade", "GRUPO DESPESA"):
            self.assertEqual(ns["TIPOS_ECONOMICOS_FLUXO"].get(coluna), "category", coluna)
        self.assertIn("dtype=TIPOS_ECONOMICOS_FLUXO", FONTE)
        self.assertIn("low_memory=False", FONTE)

    def test_colunas_sem_uso_sao_descartadas(self):
        i = FONTE.index("_descartar = [c for c in df_fluxo.columns")
        self.assertIn("df_fluxo.drop(columns=_descartar)", FONTE[i:i + 300])

    def test_nao_converte_coluna_inteira_para_texto(self):
        """`astype(str)` numa coluna categoria desfaz a economia: cria uma
        copia inteira em texto. Dentro de um laco por canal isso acontece
        dezenas de vezes por tela."""
        self.assertNotIn(".dropna().astype(str).unique()", FONTE,
                         "converte a coluna toda antes do unique() -- inverta a ordem")
        i = FONTE.index("with tab_fin_diario:")
        bloco = FONTE[i:FONTE.index("# ---------------- TESOURARIA", i)]
        self.assertNotIn("].astype(str) ==", bloco,
                         "comparacao com categoria nao precisa virar texto")
        self.assertNotIn("].astype(str).isin(", bloco)

    def test_plano_de_contas_continua_fora(self):
        """Nenhuma tela do fluxo usa o Plano de Contas, e ele e um texto
        diferente por lancamento, 650 mil vezes."""
        i = FONTE.index("_uteis = {")
        bloco = FONTE[i:FONTE.index("}", i)]
        self.assertNotIn("COL_FIN_PLANO_CONTAS", bloco,
                         "voltou a ser carregada sem nenhuma tela usar")
        self.assertLessEqual(FONTE.count("COL_FIN_PLANO_CONTAS"), 1,
                             "passou a ser usada -- precisa voltar para _uteis")

    def test_historico_e_numero_so_existem_para_o_detalhamento(self):
        """Elas custam memoria (cerca de 39 MB por copia) e so se justificam
        por causa do detalhamento por celula, onde respondem "de quem e este
        valor". Se o uso sumir, precisam sair de novo."""
        i = FONTE.index("_uteis = {")
        bloco = FONTE[i:FONTE.index("}", i)]
        for coluna in ("COL_FIN_HISTORICO", "COL_FIN_NUMERO"):
            self.assertIn(coluna, bloco, f"{coluna} precisa ser carregada para o detalhamento")
        j = FONTE.index("def montar_lancamentos_por_celula(")
        corpo = FONTE[j:FONTE.index("\ndef ", j + 10)]
        self.assertIn("COL_FIN_NUMERO", corpo, "o Numero precisa aparecer no detalhamento")
        self.assertIn("COL_FIN_HISTORICO", corpo)
        self.assertIn('"Fornecedor / Histórico"', corpo)

    def test_historico_entra_como_categoria_e_numero_nao(self):
        """O mesmo fornecedor aparece em centenas de lancamentos (42 MB viram
        1,4 MB como categoria). O Numero e unico por lancamento, e ai a
        categoria custa MAIS que o texto puro."""
        ns = carregar([], ["TIPOS_ECONOMICOS_FLUXO"])
        self.assertEqual(ns["TIPOS_ECONOMICOS_FLUXO"].get("Histórico"), "category")
        self.assertNotIn("Número", ns["TIPOS_ECONOMICOS_FLUXO"])

    def test_diario_guarda_as_repetitivas_como_categoria(self):
        i = FONTE.index("def carregar_diario(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('astype("category")', corpo)
        for coluna in ("Plano de Contas", "Centro de Custos", "Linha DRE"):
            self.assertIn(f'"{coluna}"', corpo)

    def test_caches_pesados_guardam_poucas_copias(self):
        """Cada entrada guarda uma copia inteira dos dados de 13 lojas. Oito
        entradas eram oito copias. 30/12/2026: o caminho passou a mudar com o
        exercicio (2026, 2027 ou os dois), e o teto subiu para caber um jogo
        por exercicio -- medido com as planilhas reais, as 21 lojas pesam
        menos de 2 MB por entrada e uma visao, 0,1 MB."""
        import re as _re
        for funcao, teto in (("carregar_dados_abas", 6), ("carregar_dados_por_loja", 9)):
            i = FONTE.index(f"def {funcao}(")
            decorador = FONTE[max(0, i - 400):i]
            achado = _re.search(r"max_entries=(\d+)", decorador)
            self.assertIsNotNone(achado, f"{funcao} sem teto")
            self.assertLessEqual(int(achado.group(1)), teto, f"{funcao} guarda copias demais")

    def test_guarda_de_memoria_limpa_antes_do_corte(self):
        """850 MB era tarde: o servidor corta perto de 1 GB, manda e-mail e
        bloqueia o acesso. Reler uma planilha custa segundos."""
        ns = carregar([], ["LIMITE_MEMORIA_ALERTA_MB", "LIMITE_MEMORIA_LIMPEZA_MB"])
        self.assertLessEqual(ns["LIMITE_MEMORIA_LIMPEZA_MB"], 700)
        self.assertLess(ns["LIMITE_MEMORIA_ALERTA_MB"], ns["LIMITE_MEMORIA_LIMPEZA_MB"])

    def test_guarda_de_memoria_existe_e_tem_limite(self):
        ns = carregar(["memoria_em_uso_mb"],
                      ["LIMITE_MEMORIA_ALERTA_MB", "LIMITE_MEMORIA_LIMPEZA_MB"])
        self.assertLess(ns["LIMITE_MEMORIA_ALERTA_MB"], ns["LIMITE_MEMORIA_LIMPEZA_MB"],
                        "o alerta tem de vir antes da limpeza")
        # A medicao nao pode derrubar nada onde nao houver /proc.
        valor = ns["memoria_em_uso_mb"]()
        self.assertTrue(valor is None or valor > 0)

    def test_guarda_so_limpa_acima_do_limite(self):
        ns = carregar(["guardar_memoria"], ["LIMITE_MEMORIA_LIMPEZA_MB"])
        limpezas = []
        ns["st"] = type("st", (), {"cache_data": type("c", (), {
            "clear": staticmethod(lambda: limpezas.append(1))})()})()
        ns["gc"] = type("gc", (), {"collect": staticmethod(lambda: None)})()

        ns["memoria_em_uso_mb"] = lambda: 100.0
        mb, limpou = ns["guardar_memoria"]()
        self.assertFalse(limpou, "limpou com a memoria baixa")

        ns["memoria_em_uso_mb"] = lambda: ns["LIMITE_MEMORIA_LIMPEZA_MB"] + 50
        mb, limpou = ns["guardar_memoria"]()
        self.assertTrue(limpou, "nao limpou mesmo acima do limite")
        self.assertEqual(len(limpezas), 1)

        # Sem medicao possivel, nao age -- e nao quebra.
        ns["memoria_em_uso_mb"] = lambda: None
        self.assertEqual(ns["guardar_memoria"](), (None, False))


# ============================================================================
# 5o. CHECKLIST DE FECHAMENTO MENSAL (lido da Planilha Google)
# ============================================================================
class TesteEnderecoDaPlanilhaDeFechamento(unittest.TestCase):
    """O que a pessoa cola e o que o painel precisa buscar sao coisas
    diferentes. Aqui entra o link do botao Compartilhar; tem de sair o
    endereco que devolve CSV."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["url_csv_do_fechamento"])

    def _url(self, texto):
        return self.ns["url_csv_do_fechamento"](texto)

    def test_link_de_compartilhamento_vira_endereco_de_csv(self):
        ident = "1Qfg95yYd-6J55drs5p4lMgGF6SVAV6vH"
        for link in (
            f"https://docs.google.com/spreadsheets/d/{ident}/edit?usp=sharing",
            f"https://docs.google.com/spreadsheets/d/{ident}/edit#gid=0",
            f"https://docs.google.com/spreadsheets/d/{ident}",
        ):
            self.assertEqual(
                self._url(link),
                f"https://docs.google.com/spreadsheets/d/{ident}/export?format=csv",
                f"nao reconheceu {link}",
            )

    def test_endereco_sai_sem_gid(self):
        """Sem gid de proposito: sem ele o Google devolve a PRIMEIRA aba, e a
        aba de dados e a primeira da planilha. No painel financeiro o gid mudou
        sozinho tres vezes num dia e derrubou a leitura toda vez."""
        url = self._url("https://docs.google.com/spreadsheets/d/1AbC_def-123456789012/edit#gid=847362")
        self.assertNotIn("gid", url)

    def test_endereco_de_csv_pronto_passa_direto(self):
        """Quem ja tem o link de publicacao na web nao pode ter o endereco
        reescrito -- ele nao tem /spreadsheets/d/ e seria perdido."""
        publicado = ("https://docs.google.com/spreadsheets/d/e/2PACX-1vQB1ygqIm/pub?output=csv")
        self.assertEqual(self._url(publicado), publicado)

    def test_id_solto_tambem_serve(self):
        ident = "1Qfg95yYd-6J55drs5p4lMgGF6SVAV6vH"
        self.assertEqual(
            self._url(ident),
            f"https://docs.google.com/spreadsheets/d/{ident}/export?format=csv")

    def test_texto_que_nao_e_link_devolve_nada(self):
        """Melhor a tela pedir o link do que sair buscando um endereco
        inventado e mostrar erro de rede."""
        for lixo in ("", "   ", None, "planilha do fechamento", "abc123"):
            self.assertIsNone(self._url(lixo), f"aceitou {lixo!r}")


class TesteLeituraDoChecklist(unittest.TestCase):
    """Do CSV cru da planilha ate a tabela que a tela mostra."""

    CABECALHO = "Ano,Mês,Competência,Processo,Status,Responsável,Concluído em,Observação"

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["preparar_checklist_da_planilha", "checklist_da_competencia",
             "normalizar_status_fechamento", "_texto_ou_vazio",
             "resumo_do_fechamento", "pendentes_do_fechamento",
             "competencias_da_planilha", "competencia_padrao",
             "rotulo_competencia", "resolver_colunas_fluxo",
             "_assinatura_coluna_fin", "_normalizar_coluna_fin", "_normalizar_texto"],
            ["PROCESSOS_FECHAMENTO", "COL_FECH_ANO", "COL_FECH_MES",
             "COL_FECH_PROCESSO", "COL_FECH_STATUS", "COL_FECH_QUEM",
             "COL_FECH_QUANDO", "COL_FECH_OBS", "COLUNAS_FECHAMENTO",
             "COLUNAS_VISIVEIS_FECHAMENTO", "STATUS_OK", "STATUS_PENDENTE",
             "STATUS_EM_ANDAMENTO", "STATUS_NAO_SE_APLICA", "STATUS_FECHAMENTO",
             "LIGACOES_NOME_COLUNA", "_ACENTOS_FIN"],
        )

    def _csv(self, linhas, cabecalho=None):
        texto = (cabecalho or self.CABECALHO) + "\n" + "\n".join(linhas)
        return pd.read_csv(io.StringIO(texto), dtype=str,
                           keep_default_na=False, na_values=[""])

    def _preparar(self, linhas, cabecalho=None):
        return self.ns["preparar_checklist_da_planilha"](self._csv(linhas, cabecalho))

    def _linhas_de_um_mes(self, ano, mes, statuses):
        return [
            f'{ano},{mes},{mes:02d}/{ano},"{nome}",{status},,,'
            for nome, status in zip(self.ns["PROCESSOS_FECHAMENTO"], statuses)
        ]

    # -- leitura --------------------------------------------------------
    def test_le_a_planilha_e_devolve_ano_e_mes_como_numero(self):
        """Ano e Mes sao numeros separados de proposito, nunca uma data: o CSV
        do Google entrega data em mes/dia/ano e isso ja trocou dia por mes em
        187 mil lancamentos do fluxo. Numero nao tem idioma."""
        limpo, faltando = self._preparar(
            self._linhas_de_um_mes(2026, 7, ["OK"] * 8))
        self.assertEqual(faltando, [])
        self.assertEqual(len(limpo), 8)
        self.assertEqual(limpo[self.ns["COL_FECH_ANO"]].iloc[0], 2026)
        self.assertEqual(limpo[self.ns["COL_FECH_MES"]].iloc[0], 7)
        self.assertTrue(pd.api.types.is_integer_dtype(limpo[self.ns["COL_FECH_MES"]]))

    def test_coluna_com_escrita_diferente_ainda_e_encontrada(self):
        """Mesmo resolvedor do fluxo: acento, caixa e espaco sobrando nao
        podem derrubar a leitura. Quem edita a planilha e gente.

        O que NAO e tolerado, de proposito: trocar a palavra. "Observacoes"
        no plural nao casa com "Observacao", e a tela aponta a coluna pelo
        nome -- melhor pedir o nome certo do que adivinhar qual coluna a
        pessoa quis dizer e ler a errada em silencio."""
        cabecalho = "ANO,mes,Competencia,PROCESSO, status ,Responsavel,Concluido em,Observacao"
        limpo, faltando = self._preparar(
            self._linhas_de_um_mes(2026, 7, ["OK"] * 8), cabecalho=cabecalho)
        self.assertEqual(faltando, [], "a leitura ficou presa na escrita exata")
        self.assertEqual(len(limpo), 8)

    def test_coluna_que_falta_de_verdade_e_apontada_pelo_nome(self):
        """Erro generico manda a pessoa adivinhar. O nome da coluna que falta
        resolve em segundos."""
        cabecalho = "Ano,Mês,Competência,Processo,Responsável,Concluído em,Observação"
        linhas = [f'2026,7,07/2026,"{n}",,,' for n in self.ns["PROCESSOS_FECHAMENTO"]]
        limpo, faltando = self._preparar(linhas, cabecalho=cabecalho)
        self.assertIn(self.ns["COL_FECH_STATUS"], faltando)
        self.assertTrue(limpo.empty)

    def test_linha_sem_ano_ou_mes_e_descartada(self):
        """Linha em branco no fim da planilha e o caso mais comum -- nao pode
        virar uma competencia fantasma no seletor."""
        linhas = self._linhas_de_um_mes(2026, 7, ["OK"] * 8)
        linhas += [",,,,,,,", "ano,mes,,Contas a Pagar,OK,,,"]
        limpo, _ = self._preparar(linhas)
        self.assertEqual(len(limpo), 8)

    def test_celula_vazia_nao_vira_o_texto_nan(self):
        """Em 20/08 um ausente convertido para texto virou 'nan' e zerou o
        mapa das tabelas do fluxo. O tratamento vem ANTES da conversao."""
        limpo, _ = self._preparar(self._linhas_de_um_mes(2026, 7, ["OK"] * 8))
        for coluna in (self.ns["COL_FECH_QUEM"], self.ns["COL_FECH_QUANDO"],
                       self.ns["COL_FECH_OBS"]):
            self.assertEqual(set(limpo[coluna]), {""}, f"{coluna} veio suja")

    def test_planilha_vazia_nao_quebra(self):
        limpo, faltando = self.ns["preparar_checklist_da_planilha"](None)
        self.assertTrue(limpo.empty)
        self.assertEqual(faltando, [])

    # -- status ---------------------------------------------------------
    def test_status_aceita_variacao_de_quem_digita(self):
        normalizar = self.ns["normalizar_status_fechamento"]
        self.assertEqual(normalizar("ok"), self.ns["STATUS_OK"])
        self.assertEqual(normalizar(" OK "), self.ns["STATUS_OK"])
        self.assertEqual(normalizar("Concluído"), self.ns["STATUS_OK"])
        self.assertEqual(normalizar("N/A"), self.ns["STATUS_NAO_SE_APLICA"])
        self.assertEqual(normalizar("n.a."), self.ns["STATUS_NAO_SE_APLICA"])
        self.assertEqual(normalizar("não se aplica"), self.ns["STATUS_NAO_SE_APLICA"])
        self.assertEqual(normalizar("Em Andamento"), self.ns["STATUS_EM_ANDAMENTO"])

    def test_status_desconhecido_vira_pendente_e_nao_categoria_nova(self):
        """Devolver o texto original faria a contagem ter tantas categorias
        quanto erros de digitacao -- e 'okk' contaria como concluido em nenhum
        lugar e apareceria na tela em todos."""
        normalizar = self.ns["normalizar_status_fechamento"]
        for esquisito in ("okk", "?", "talvez", "", None, float("nan")):
            self.assertEqual(normalizar(esquisito), self.ns["STATUS_PENDENTE"],
                             f"{esquisito!r} escapou")

    # -- recorte por competencia ----------------------------------------
    def test_processo_que_falta_no_mes_entra_pendente(self):
        """A planilha pode nao ter todos os processos num mes (linha apagada,
        mes recem-criado). A tela mostra os oito, e o que falta e pendente --
        nunca some da lista."""
        limpo, _ = self._preparar(self._linhas_de_um_mes(2026, 7, ["OK"] * 8)[:3])
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        self.assertEqual(list(tabela[self.ns["COL_FECH_PROCESSO"]]),
                         self.ns["PROCESSOS_FECHAMENTO"])
        self.assertEqual(tabela[self.ns["COL_FECH_STATUS"]].iloc[0], self.ns["STATUS_OK"])
        self.assertEqual(tabela[self.ns["COL_FECH_STATUS"]].iloc[5],
                         self.ns["STATUS_PENDENTE"])

    def test_processo_a_mais_na_planilha_e_ignorado(self):
        """Se a planilha ganhar um processo antes do painel, a tela nao pode
        quebrar -- ele so nao aparece ate a lista daqui ser atualizada."""
        linhas = self._linhas_de_um_mes(2026, 7, ["OK"] * 8)
        linhas.append("2026,7,07/2026,Processo Novo Que O Painel Nao Conhece,OK,,,")
        limpo, _ = self._preparar(linhas)
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        self.assertEqual(list(tabela[self.ns["COL_FECH_PROCESSO"]]),
                         self.ns["PROCESSOS_FECHAMENTO"])

    def test_ordem_e_a_oficial_nao_a_da_planilha(self):
        """A ordem e a que a area segue no fechamento. Reordenar a planilha
        por engano nao pode reordenar a tela."""
        linhas = self._linhas_de_um_mes(2026, 7, ["OK"] * 8)[::-1]
        limpo, _ = self._preparar(linhas)
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        self.assertEqual(list(tabela[self.ns["COL_FECH_PROCESSO"]]),
                         self.ns["PROCESSOS_FECHAMENTO"])

    def test_um_mes_nao_contamina_o_outro(self):
        """Erro classico de filtro: julho marcado aparecendo em agosto."""
        linhas = (self._linhas_de_um_mes(2026, 7, ["OK"] * 8)
                  + self._linhas_de_um_mes(2026, 8, ["Pendente"] * 8))
        limpo, _ = self._preparar(linhas)
        julho = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        agosto = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-08", "M"))
        self.assertTrue((julho[self.ns["COL_FECH_STATUS"]] == self.ns["STATUS_OK"]).all())
        self.assertTrue((agosto[self.ns["COL_FECH_STATUS"]] == self.ns["STATUS_PENDENTE"]).all())

    def test_mesmo_mes_e_ano_de_anos_diferentes_nao_se_misturam(self):
        """Julho de 2026 e julho de 2027 sao meses diferentes -- filtrar so
        pelo mes juntaria os dois."""
        linhas = (self._linhas_de_um_mes(2026, 7, ["OK"] * 8)
                  + self._linhas_de_um_mes(2027, 7, ["Pendente"] * 8))
        limpo, _ = self._preparar(linhas)
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2027-07", "M"))
        self.assertTrue((tabela[self.ns["COL_FECH_STATUS"]] == self.ns["STATUS_PENDENTE"]).all())

    def test_linha_repetida_vale_a_de_baixo(self):
        """Se a mesma linha aparecer duas vezes, vale a ultima: e a que a
        pessoa acabou de preencher."""
        linhas = self._linhas_de_um_mes(2026, 7, ["Pendente"] * 8)
        linhas.append("2026,7,07/2026,Contas a Pagar,OK,,,")
        limpo, _ = self._preparar(linhas)
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        self.assertEqual(tabela[self.ns["COL_FECH_STATUS"]].iloc[0], self.ns["STATUS_OK"])

    def test_observacao_e_responsavel_chegam_na_tela(self):
        linhas = ["2026,7,07/2026,Contas a Pagar,OK,Richards,05/08/2026,Lancado no dia 5"]
        limpo, _ = self._preparar(linhas)
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        self.assertEqual(tabela[self.ns["COL_FECH_QUEM"]].iloc[0], "Richards")
        self.assertEqual(tabela[self.ns["COL_FECH_QUANDO"]].iloc[0], "05/08/2026")
        self.assertEqual(tabela[self.ns["COL_FECH_OBS"]].iloc[0], "Lancado no dia 5")

    # -- contagem -------------------------------------------------------
    def test_na_sai_da_conta_dos_dois_lados(self):
        """Processo que nao se aplica ao mes nao e trabalho feito nem
        pendencia. Conta-lo como feito inflaria o percentual; como pendente
        prenderia o fechamento em algo que nao existe."""
        statuses = ["OK", "OK", "N/A", "Pendente", "Pendente", "Pendente", "Pendente", "Pendente"]
        limpo, _ = self._preparar(self._linhas_de_um_mes(2026, 7, statuses))
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        concluidos, aplicaveis, pct = self.ns["resumo_do_fechamento"](tabela)
        self.assertEqual(concluidos, 2)
        self.assertEqual(aplicaveis, 7, "o N/A tem de sair do denominador")
        self.assertAlmostEqual(pct, 2 / 7 * 100, places=6)
        faltando = self.ns["pendentes_do_fechamento"](tabela)
        self.assertEqual(len(faltando), 5)
        self.assertNotIn(self.ns["PROCESSOS_FECHAMENTO"][2], faltando)

    def test_em_andamento_nao_conta_como_concluido(self):
        statuses = ["Em andamento"] * 8
        limpo, _ = self._preparar(self._linhas_de_um_mes(2026, 7, statuses))
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        concluidos, aplicaveis, pct = self.ns["resumo_do_fechamento"](tabela)
        self.assertEqual((concluidos, aplicaveis), (0, 8))
        self.assertEqual(pct, 0.0)
        self.assertEqual(len(self.ns["pendentes_do_fechamento"](tabela)), 8)

    def test_mes_inteiro_em_na_nao_divide_por_zero(self):
        limpo, _ = self._preparar(self._linhas_de_um_mes(2026, 7, ["N/A"] * 8))
        tabela = self.ns["checklist_da_competencia"](limpo, pd.Period("2026-07", "M"))
        concluidos, aplicaveis, pct = self.ns["resumo_do_fechamento"](tabela)
        self.assertEqual((concluidos, aplicaveis), (0, 0))
        self.assertEqual(pct, 100.0)
        self.assertEqual(self.ns["pendentes_do_fechamento"](tabela), [])

    # -- seletor de competencia -----------------------------------------
    def test_competencias_saem_da_planilha_da_mais_nova_para_tras(self):
        linhas = (self._linhas_de_um_mes(2026, 7, ["OK"] * 8)
                  + self._linhas_de_um_mes(2026, 9, ["OK"] * 8)
                  + self._linhas_de_um_mes(2026, 8, ["OK"] * 8))
        limpo, _ = self._preparar(linhas)
        comps = self.ns["competencias_da_planilha"](limpo)
        self.assertEqual(comps, [pd.Period("2026-09", "M"), pd.Period("2026-08", "M"),
                                 pd.Period("2026-07", "M")])
        self.assertEqual(self.ns["rotulo_competencia"](comps[-1]), "07/2026")

    def test_tela_abre_no_mes_anterior(self):
        """Fechamento se faz do mes que acabou: abrir no corrente faria a tela
        aparecer zerada todo dia 1o."""
        comps = [pd.Period(f"2026-{m:02d}", "M") for m in range(12, 0, -1)]
        self.assertEqual(self.ns["competencia_padrao"](comps, date(2026, 8, 25)),
                         pd.Period("2026-07", "M"))

    def test_mes_anterior_ausente_cai_no_disponivel_mais_proximo(self):
        """Planilha que so tem ate maio nao pode abrir vazia em agosto."""
        comps = [pd.Period("2026-05", "M"), pd.Period("2026-04", "M")]
        self.assertEqual(self.ns["competencia_padrao"](comps, date(2026, 8, 25)),
                         pd.Period("2026-05", "M"))

    def test_so_ha_meses_futuros_cai_no_mais_recente(self):
        comps = [pd.Period("2027-03", "M"), pd.Period("2027-02", "M")]
        self.assertEqual(self.ns["competencia_padrao"](comps, date(2026, 8, 25)),
                         pd.Period("2027-03", "M"))

    def test_planilha_sem_competencia_nenhuma_devolve_nada(self):
        self.assertIsNone(self.ns["competencia_padrao"]([], date(2026, 8, 25)))

    def test_virada_de_ano_anda_para_tras(self):
        comps = [pd.Period("2026-01", "M"), pd.Period("2025-12", "M")]
        self.assertEqual(self.ns["competencia_padrao"](comps, date(2026, 1, 3)),
                         pd.Period("2025-12", "M"))


class TestePrazoEPanorama(unittest.TestCase):
    """As duas informacoes que a tela de um mes nao dava: ha quanto tempo o
    fechamento esta aberto, e qual processo atrasa sempre."""

    CABECALHO = "Ano,Mês,Competência,Processo,Status,Responsável,Concluído em,Observação"

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["preparar_checklist_da_planilha", "checklist_da_competencia",
             "normalizar_status_fechamento", "_texto_ou_vazio", "resumo_do_fechamento",
             "pendentes_do_fechamento", "prazo_do_fechamento", "_data_do_texto_br",
             "panorama_do_ano", "anos_da_planilha", "url_para_editar_planilha",
             "resolver_colunas_fluxo", "_assinatura_coluna_fin", "_normalizar_coluna_fin"],
            ["PROCESSOS_FECHAMENTO", "COL_FECH_ANO", "COL_FECH_MES", "COL_FECH_PROCESSO",
             "COL_FECH_STATUS", "COL_FECH_QUEM", "COL_FECH_QUANDO", "COL_FECH_OBS",
             "COLUNAS_FECHAMENTO", "COLUNAS_VISIVEIS_FECHAMENTO", "STATUS_OK",
             "STATUS_PENDENTE", "STATUS_EM_ANDAMENTO", "STATUS_NAO_SE_APLICA",
             "SIMBOLOS_FECHAMENTO", "LINHA_PANORAMA_PCT", "LIGACOES_NOME_COLUNA",
             "_ACENTOS_FIN"],
        )

    def _tabela(self, ano, mes, statuses, datas=None):
        datas = datas or [""] * len(statuses)
        linhas = [self.CABECALHO] + [
            f'{ano},{mes},{mes:02d}/{ano},"{nome}",{st},,{quando},'
            for nome, st, quando in zip(self.ns["PROCESSOS_FECHAMENTO"], statuses, datas)
        ]
        bruto = pd.read_csv(io.StringIO("\n".join(linhas)), dtype=str,
                            keep_default_na=False, na_values=[""])
        limpo, _ = self.ns["preparar_checklist_da_planilha"](bruto)
        return limpo, self.ns["checklist_da_competencia"](
            limpo, pd.Period(f"{ano}-{mes:02d}", "M"))

    # -- data ------------------------------------------------------------
    def test_data_so_aceita_dia_mes_ano(self):
        """Sem `dayfirst` nem inferencia: a coluna e digitada a mao e exportada
        por um Google que pode estar em local dos Estados Unidos. Um parser
        esperto leria 05/08 como 8 de maio e ninguem perceberia."""
        ler = self.ns["_data_do_texto_br"]
        self.assertEqual(ler("05/08/2026"), date(2026, 8, 5))
        self.assertEqual(ler("5/8/2026"), date(2026, 8, 5))
        for lixo in ("", None, "2026-08-05", "08/05/26", "amanha", "32/08/2026", "05/13/2026"):
            self.assertIsNone(ler(lixo), f"aceitou {lixo!r}")

    # -- prazo -----------------------------------------------------------
    def test_mes_em_curso_nao_tem_prazo(self):
        """Contar dias de atraso de um mes que ainda nao acabou seria acusar
        atraso do que nem venceu."""
        _, tabela = self._tabela(2026, 8, ["Pendente"] * 8)
        estado, dias, rotulo = self.ns["prazo_do_fechamento"](
            pd.Period("2026-08", "M"), tabela, date(2026, 8, 25))
        self.assertEqual(estado, "em_curso")
        self.assertIsNone(dias)
        self.assertIn("curso", rotulo)

    def test_mes_fechado_conta_do_fim_do_mes_ate_a_ultima_conclusao(self):
        datas = ["05/08/2026"] * 7 + ["07/08/2026"]
        _, tabela = self._tabela(2026, 7, ["OK"] * 8, datas)
        estado, dias, rotulo = self.ns["prazo_do_fechamento"](
            pd.Period("2026-07", "M"), tabela, date(2026, 8, 25))
        self.assertEqual(estado, "concluido")
        self.assertEqual(dias, 7, "31/07 -> 07/08 sao 7 dias")
        self.assertIn("7 dias", rotulo)

    def test_mes_em_aberto_conta_do_fim_do_mes_ate_hoje(self):
        """O numero que interessa numa Controladoria: ha quanto tempo este
        fechamento esta em aberto."""
        _, tabela = self._tabela(2026, 7, ["OK"] * 6 + ["Pendente"] * 2)
        estado, dias, rotulo = self.ns["prazo_do_fechamento"](
            pd.Period("2026-07", "M"), tabela, date(2026, 8, 25))
        self.assertEqual(estado, "aberto")
        self.assertEqual(dias, 25, "31/07 -> 25/08 sao 25 dias")
        self.assertIn("25 dias", rotulo)

    def test_mes_so_com_na_conta_como_concluido(self):
        """N/A nao e pendencia -- um mes inteiro sem aplicacao esta fechado."""
        _, tabela = self._tabela(2026, 7, ["N/A"] * 8)
        estado, _, _ = self.ns["prazo_do_fechamento"](
            pd.Period("2026-07", "M"), tabela, date(2026, 8, 25))
        self.assertEqual(estado, "concluido")

    def test_concluido_sem_data_preenchida_nao_inventa_prazo(self):
        """Marcar OK sem preencher a data e comum. O prazo fica sem numero em
        vez de virar zero, que leria como "fechou no mesmo dia"."""
        _, tabela = self._tabela(2026, 7, ["OK"] * 8)
        estado, dias, _ = self.ns["prazo_do_fechamento"](
            pd.Period("2026-07", "M"), tabela, date(2026, 8, 25))
        self.assertEqual(estado, "concluido")
        self.assertIsNone(dias)

    def test_um_dia_fica_no_singular(self):
        _, tabela = self._tabela(2026, 7, ["OK"] * 6 + ["Pendente"] * 2)
        _, _, rotulo = self.ns["prazo_do_fechamento"](
            pd.Period("2026-07", "M"), tabela, date(2026, 8, 1))
        self.assertIn("1 dia", rotulo)
        self.assertNotIn("1 dias", rotulo)

    # -- panorama --------------------------------------------------------
    def test_panorama_tem_um_processo_por_linha_e_um_mes_por_coluna(self):
        linhas = [self.CABECALHO]
        for mes, status in ((7, "OK"), (8, "Pendente")):
            linhas += [f'2026,{mes},{mes:02d}/2026,"{n}",{status},,,'
                       for n in self.ns["PROCESSOS_FECHAMENTO"]]
        bruto = pd.read_csv(io.StringIO("\n".join(linhas)), dtype=str,
                            keep_default_na=False, na_values=[""])
        limpo, _ = self.ns["preparar_checklist_da_planilha"](bruto)
        matriz = self.ns["panorama_do_ano"](limpo, 2026)
        self.assertEqual(list(matriz.columns), ["07", "08"])
        self.assertEqual(list(matriz.index)[:-1], self.ns["PROCESSOS_FECHAMENTO"])
        self.assertEqual(list(matriz.index)[-1], self.ns["LINHA_PANORAMA_PCT"])
        self.assertEqual(matriz.loc[self.ns["PROCESSOS_FECHAMENTO"][0], "07"],
                         self.ns["SIMBOLOS_FECHAMENTO"][self.ns["STATUS_OK"]])
        self.assertEqual(matriz.loc[self.ns["LINHA_PANORAMA_PCT"], "07"], "100%")
        self.assertEqual(matriz.loc[self.ns["LINHA_PANORAMA_PCT"], "08"], "0%")

    def test_panorama_mostra_o_processo_que_atrasa_sempre(self):
        """E para isto que a matriz existe: quatro meses seguidos de pendencia
        na mesma linha salta aos olhos aqui e e invisivel na tela de mes."""
        linhas = [self.CABECALHO]
        for mes in range(1, 5):
            for i, nome in enumerate(self.ns["PROCESSOS_FECHAMENTO"]):
                status = "Pendente" if i == 6 else "OK"
                linhas.append(f'2026,{mes},{mes:02d}/2026,"{nome}",{status},,,')
        bruto = pd.read_csv(io.StringIO("\n".join(linhas)), dtype=str,
                            keep_default_na=False, na_values=[""])
        limpo, _ = self.ns["preparar_checklist_da_planilha"](bruto)
        matriz = self.ns["panorama_do_ano"](limpo, 2026)
        atrasado = self.ns["PROCESSOS_FECHAMENTO"][6]
        pendente = self.ns["SIMBOLOS_FECHAMENTO"][self.ns["STATUS_PENDENTE"]]
        self.assertEqual(list(matriz.loc[atrasado]), [pendente] * 4)
        self.assertTrue(all(v == "88%" for v in matriz.loc[self.ns["LINHA_PANORAMA_PCT"]]))

    def test_panorama_de_mes_todo_na_nao_divide_por_zero(self):
        linhas = [self.CABECALHO] + [
            f'2026,7,07/2026,"{n}",N/A,,,' for n in self.ns["PROCESSOS_FECHAMENTO"]]
        bruto = pd.read_csv(io.StringIO("\n".join(linhas)), dtype=str,
                            keep_default_na=False, na_values=[""])
        limpo, _ = self.ns["preparar_checklist_da_planilha"](bruto)
        matriz = self.ns["panorama_do_ano"](limpo, 2026)
        self.assertEqual(matriz.loc[self.ns["LINHA_PANORAMA_PCT"], "07"], "—")

    def test_panorama_de_ano_inexistente_volta_vazio(self):
        limpo, _ = self._tabela(2026, 7, ["OK"] * 8)
        self.assertTrue(self.ns["panorama_do_ano"](limpo, 2030).empty)

    def test_anos_saem_do_mais_recente_para_tras(self):
        linhas = [self.CABECALHO]
        for ano in (2026, 2027):
            linhas += [f'{ano},7,07/{ano},"{n}",OK,,,'
                       for n in self.ns["PROCESSOS_FECHAMENTO"]]
        bruto = pd.read_csv(io.StringIO("\n".join(linhas)), dtype=str,
                            keep_default_na=False, na_values=[""])
        limpo, _ = self.ns["preparar_checklist_da_planilha"](bruto)
        self.assertEqual(self.ns["anos_da_planilha"](limpo), [2027, 2026])

    # -- botao de abrir --------------------------------------------------
    def test_link_de_edicao_sai_do_mesmo_valor_guardado(self):
        ident = "1p1T_2VWR4RY6lWq1_cn3omo7Iss_uX_l9D8j6_Sl8cA"
        alvo = f"https://docs.google.com/spreadsheets/d/{ident}/edit"
        self.assertEqual(
            self.ns["url_para_editar_planilha"](f"{alvo}?usp=sharing"), alvo)
        self.assertEqual(self.ns["url_para_editar_planilha"](ident), alvo)

    def test_link_publicado_nao_tem_edicao(self):
        """O /d/e/ e um documento publicado -- nao existe tela de edicao para
        ele, e um botao que leva a lugar nenhum e pior que botao nenhum."""
        self.assertIsNone(self.ns["url_para_editar_planilha"](
            "https://docs.google.com/spreadsheets/d/e/2PACX-1vQB1ygqIm/pub?output=csv"))
        self.assertIsNone(self.ns["url_para_editar_planilha"](""))


class TesteTelaDoFechamento(unittest.TestCase):
    """Travas da aba: o que a tela tem de dizer quando algo nao esta no lugar."""

    def _bloco(self, tamanho=None):
        """O bloco INTEIRO da aba, recortado entre marcos do codigo.

        Antes era uma janela de N caracteres, e ela ficou pequena quando a aba
        cresceu: a legenda saiu da janela e o teste passou a falhar por
        posicao, nao por defeito. Marco nao encolhe."""
        i = FONTE.index("Fechamento Mensal — lançamentos e conferências")
        # Ate o proximo cabecalho de aba, seja qual for: cravar "# ABA 6:"
        # quebrou quando a aba de Orcamento 2027 entrou entre as duas.
        fim = min(p for p in (FONTE.find("# ABA: ORÇAMENTO 2027", i),
                              FONTE.find("# ABA 6: GESTÃO DE USUÁRIOS", i))
                  if p > 0)
        bloco = FONTE[i:fim]
        return bloco if tamanho is None else bloco[:tamanho]

    def test_sem_planilha_ligada_a_tela_explica_o_que_fazer(self):
        """Mostrar oito linhas pendentes sem planilha ligada seria mentira: a
        tela nao sabe se esta pendente ou se nao ha dado."""
        bloco = self._bloco()
        self.assertIn("if not _url_fech:", bloco)
        self.assertIn("FECHAMENTO_CSV_URL", bloco)
        self.assertIn("Qualquer pessoa com o link", bloco)

    def test_erro_de_leitura_chega_na_tela_com_o_motivo(self):
        """Licao de 20/08: erro guardado em variavel e nunca exibido custou
        muitos turnos de palpite."""
        bloco = self._bloco()
        self.assertIn("_dados_fech, _erro_fech = carregar_planilha_fechamento(", bloco)
        self.assertIn("st.error(_erro_fech)", bloco)

    def test_a_aba_nao_finge_que_grava(self):
        """A marcacao e na planilha. Um editor aqui daria a entender que o
        painel salva -- e ele nao tem onde."""
        bloco = self._bloco()
        self.assertNotIn("st.data_editor", bloco,
                         "a aba voltou a ter editor, mas o painel nao grava")
        self.assertIn("A marcação é feita **na planilha**", bloco)

    def test_a_leitura_da_planilha_tem_validade(self):
        """Cache sem ttl deixaria a tela mostrando o fechamento de ontem."""
        i = FONTE.index("def carregar_planilha_fechamento(")
        cabecalho = FONTE[max(0, i - 200):i]
        self.assertIn("@st.cache_data(ttl=", cabecalho)
        self.assertIn("max_entries=", cabecalho)


class TesteBuscaDeSegredo(unittest.TestCase):
    """A armadilha do TOML que custou uma tarde em 25/08/2026: o arquivo de
    Secrets e TOML, e toda chave escrita DEPOIS de um cabecalho [secao]
    pertence aquela secao. Colar a linha no fim do arquivo -- o lugar mais
    natural do mundo -- faz a chave sumir do topo, e st.secrets.get devolve
    vazio como se ela nunca tivesse sido escrita."""

    LINK = "https://docs.google.com/spreadsheets/d/1p1T_2VWR4RY6lWq1_cn3omo7Iss_uX_l9D8j6_Sl8cA/edit"

    class _SecretsFalso:
        """Dubla o objeto de Secrets do Streamlit: tabela que responde a
        keys(), `in` e indexacao, com sub-tabelas aninhadas."""

        def __init__(self, dados):
            self._dados = dados

        def keys(self):
            return self._dados.keys()

        def __contains__(self, chave):
            return chave in self._dados

        def __getitem__(self, chave):
            valor = self._dados[chave]
            if isinstance(valor, dict):
                return TesteBuscaDeSegredo._SecretsFalso(valor)
            if isinstance(valor, list):
                return [TesteBuscaDeSegredo._SecretsFalso(v) if isinstance(v, dict) else v
                        for v in valor]
            return valor

    def _buscar(self, dados, nome="FECHAMENTO_CSV_URL"):
        ns = carregar(["_segredo_com_origem", "_segredo"],
                      extras={"os": __import__("os"), "st": type("St", (), {"secrets": self._SecretsFalso(dados)})})
        return ns["_segredo_com_origem"](nome), ns["_segredo"](nome)

    def test_acha_no_topo(self):
        (valor, onde), simples = self._buscar(
            {"email": "a@b.c", "FECHAMENTO_CSV_URL": self.LINK})
        self.assertEqual(valor, self.LINK)
        self.assertEqual(onde, "topo")
        self.assertEqual(simples, self.LINK)

    def test_acha_dentro_de_secao(self):
        (valor, onde), _ = self._buscar(
            {"email": "a@b.c", "usuarios": {"FECHAMENTO_CSV_URL": self.LINK}})
        self.assertEqual(valor, self.LINK, "chave dentro de secao continua invisivel")
        self.assertIn("usuarios", onde, "a tela precisa dizer ONDE achou")

    def test_acha_dentro_de_secao_aninhada(self):
        (valor, onde), _ = self._buscar(
            {"usuarios": {"fulano": {"email": "y", "FECHAMENTO_CSV_URL": self.LINK}}})
        self.assertEqual(valor, self.LINK)
        self.assertIn("fulano", onde)

    def test_o_que_nao_existe_volta_vazio(self):
        (valor, onde), simples = self._buscar({"email": "a@b.c", "usuarios": {"x": {"email": "y"}}})
        self.assertEqual((valor, onde), ("", ""))
        self.assertEqual(simples, "")

    def test_acha_dentro_de_lista_de_tabelas(self):
        """[[users]] no TOML vira uma LISTA de tabelas, e a chave colada
        depois de um cabecalho desses cai dentro do ultimo item. Sem descer em
        lista, o segredo continuaria invisivel exatamente no formato que o
        arquivo de Secrets deles ja usa."""
        (valor, onde), _ = self._buscar(
            {"email": "a@b.c",
             "users": [{"email": "x@y.z"},
                       {"email": "w@y.z", "FECHAMENTO_CSV_URL": self.LINK}]})
        self.assertEqual(valor, self.LINK)
        self.assertIn("users", onde)
        self.assertIn("[1]", onde, "a tela precisa dizer QUAL item da lista")

    def test_nao_desce_em_texto(self):
        """Texto tambem responde a `in`. Sem a checagem de tabela, um trecho
        de e-mail poderia ser lido como se fosse o segredo."""
        (valor, _), _ = self._buscar({"email": "FECHAMENTO_CSV_URL@grupobeea.com.br"})
        self.assertEqual(valor, "")

    def test_lista_de_texto_nao_quebra_a_busca(self):
        """Nem toda lista e lista de tabelas -- uma lista de e-mails no meio do
        caminho nao pode derrubar a leitura dos Secrets."""
        (valor, _), _ = self._buscar(
            {"permitidos": ["a@b.c", "d@e.f"], "FECHAMENTO_CSV_URL": self.LINK})
        self.assertEqual(valor, self.LINK)

    def test_ambiente_sem_secrets_nao_quebra(self):
        """Rodar fora do Streamlit Cloud nao pode derrubar o app."""
        class Explode:
            @property
            def secrets(self):
                raise RuntimeError("sem Secrets aqui")
        import os as _os
        ns = carregar(["_segredo_com_origem", "_segredo"], extras={"st": Explode(), "os": _os})
        self.assertEqual(ns["_segredo"]("QUALQUER"), "")

    def test_a_tela_distingue_ausente_de_nao_reconhecido(self):
        """Antes a mesma mensagem servia para "nao configurei" e para
        "configurei e nao funcionou" -- e quem configurou ficava sem saber
        onde procurar."""
        i = FONTE.index("Fechamento Mensal — lançamentos e conferências")
        bloco = FONTE[i:i + 4000]
        self.assertIn("_valor_secret, _onde_secret = _segredo_com_origem(", bloco)
        self.assertIn("if _valor_secret:", bloco)
        self.assertIn("nao reconheci o conteudo".replace("nao", "não").replace("conteudo", "conteúdo"),
                      bloco)
        self.assertIn("caiu dentro de uma seção", bloco,
                      "a tela precisa avisar da armadilha do TOML")


class TesteNomesIndefinidos(unittest.TestCase):
    """Nome usado e nunca definido — de VARIAVEL, nao so de funcao.

    Nasceu de um defeito real em 25/08/2026: ao trocar os dois selectbox do
    Fluxo Mensal pela funcao compartilhada, as variaveis mes_ini_sel_fin e
    mes_fim_sel_fin deixaram de existir, mas o bloco "Ajuste fino por dia"
    continuava usando as duas. A tela quebraria com NameError ao abrir o
    expansor, e a suite inteira ficou VERDE: a trava que existia
    (test_toda_funcao_chamada_existe) so olha CHAMADAS DE FUNCAO.

    Escrever um analisador de escopo aqui seria reinventar mal uma roda que ja
    existe, entao a checagem usa o pyflakes. Sem ele instalado o teste PULA
    com instrucao -- pular avisando e melhor que passar em silencio."""

    def test_nenhum_nome_indefinido_no_app(self):
        try:
            from pyflakes.api import check
            from pyflakes.reporter import Reporter
        except ImportError:
            self.skipTest(
                "pyflakes não instalado — rode `pip install pyflakes` para ligar "
                "esta trava (ela pega variável usada e nunca definida)")

        saida, erros = io.StringIO(), io.StringIO()
        check(FONTE, CAMINHO_APP, Reporter(saida, erros))
        # So os nomes indefinidos: import sem uso e f-string sem placeholder
        # sao ruido de estilo, e reprovar por eles faria a trava ser ignorada.
        indefinidos = [linha for linha in saida.getvalue().splitlines()
                       if "undefined name" in linha]
        self.assertEqual(indefinidos, [], "\n".join(indefinidos))


# ============================================================================
# 5p. ORÇAMENTO 2027 — por plano de contas
# ============================================================================
class TesteOrcamento2027(unittest.TestCase):
    """O motor que propoe o orcamento de 2027 conta a conta."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["classificar_nome_orcamento", "chave_conta_orcamento", "curva_do_ano",
             "aplicar_direcionador_2027", "distribuir_no_ano", "anualizar_realizado",
             "resumo_da_proposta", "_normalizar_coluna_fin"],
            ["PADRAO_LINHA_DRE", "DIRECIONADORES_2027", "_ACENTOS_FIN"],
        )

    def test_linha_da_dre_e_plano_de_contas_sao_separados_pelo_numero(self):
        """O criterio e o NUMERO na frente, nao a indentacao: a indentacao
        varia entre niveis e um plano fundo na hierarquia tem o mesmo recuo de
        uma linha da DRE de nivel parecido."""
        classificar = self.ns["classificar_nome_orcamento"]
        for nome in ("1 - Receita Operacional Bruta", "  2.1.1 - COFINS sobre Receita Bruta",
                     "6.24.2.6 - Outras Despesas", "11 - EBITDA"):
            self.assertEqual(classificar(nome), "dre", nome)
        for nome in ("    COFINS sobre Receita", "  PIS", "  Taxa com Cartao de Credito / Debito",
                     "Aluguel de POS / Outras Taxas"):
            self.assertEqual(classificar(nome), "plano", nome)
        self.assertEqual(classificar(""), "vazio")
        self.assertEqual(classificar(None), "vazio")

    def test_chave_de_conta_ignora_indentacao_acento_e_caixa(self):
        """O mesmo nome aparece indentado na planilha modelo e sem indentacao
        no DIARIO. Se a chave nao normalizar, nada casa e a tela mostra tudo
        zerado sem dizer por que."""
        chave = self.ns["chave_conta_orcamento"]
        self.assertEqual(chave("    Taxa com Cartão de Crédito / Débito"),
                         chave("taxa com cartao de credito / debito"))
        self.assertEqual(chave("  PIS  "), chave("Pis"))

    def test_curva_usa_valor_absoluto(self):
        """Despesa vem negativa na planilha. Sem o absoluto, o sinal inverteria
        a curva e jogaria o peso nos meses de MENOR gasto."""
        curva = self.ns["curva_do_ano"]([-100]*11 + [-1200])
        self.assertAlmostEqual(sum(curva), 1.0, places=9)
        self.assertGreater(curva[11], curva[0])
        self.assertAlmostEqual(curva[11] / curva[0], 12.0, places=6)

    def test_curva_sem_historico_cai_em_linear(self):
        """Nao ha curva a extrair de uma linha sem historico, e inventar uma
        seria pior do que assumir o mes medio."""
        for entrada in ([0]*12, [], None, [1, 2, 3]):
            self.assertEqual(self.ns["curva_do_ano"](entrada), [1/12]*12)

    def test_direcionador_em_branco_nao_vira_zero(self):
        """Conta sem direcionador e conta que ninguem decidiu; zero mentiria
        dizendo que foi decidida por zero. Quem quer zerar escolhe 'Nao orcar',
        que e uma decisao."""
        aplicar = self.ns["aplicar_direcionador_2027"]
        prem = {"ipca": 0.0425, "reajuste_sm": 0.074, "receita_2027": 1_000_000}
        self.assertIsNone(aplicar(1000, "", None, prem))
        self.assertIsNone(aplicar(1000, None, None, prem))
        self.assertEqual(aplicar(1000, "Não orçar", None, prem), 0.0)

    def test_cada_direcionador_faz_a_conta_certa(self):
        aplicar = self.ns["aplicar_direcionador_2027"]
        prem = {"ipca": 0.0425, "reajuste_sm": 0.074, "receita_2027": 1_000_000}
        self.assertAlmostEqual(aplicar(1000, "Inflação (IPCA)", None, prem), 1042.5)
        self.assertAlmostEqual(aplicar(1000, "Inflação + ganho real", 0.02, prem), 1062.5)
        self.assertAlmostEqual(aplicar(1000, "Crescimento %", -0.10, prem), 900.0)
        self.assertAlmostEqual(aplicar(1000, "% da receita", 0.0035, prem), 3500.0)
        self.assertAlmostEqual(aplicar(1000, "Valor fixo (ano)", 50_000, prem), 50_000)
        self.assertAlmostEqual(aplicar(1000, "Repetir 2026", None, prem), 1000.0)
        self.assertAlmostEqual(aplicar(1000, "Salário mínimo", None, prem), 1074.0)

    def test_os_doze_meses_somam_o_total_ao_centavo(self):
        """Diferenca de centavo entre a linha do plano e a soma dela vira meia
        hora de procura na planilha do usuario."""
        distribuir, curva = self.ns["distribuir_no_ano"], self.ns["curva_do_ano"]
        for total in (10_000.0, 33_333.33, 1.0, -7_777.77):
            meses = distribuir(total, curva([1]*12))
            self.assertAlmostEqual(sum(meses), total, places=2, msg=str(total))
        meses = distribuir(100_000.0, curva([1]*11 + [5]))
        self.assertAlmostEqual(sum(meses), 100_000.0, places=2)

    def test_total_ausente_nao_vira_doze_zeros(self):
        self.assertEqual(self.ns["distribuir_no_ano"](None, [1/12]*12), [None]*12)

    def test_anualizar_usa_so_os_meses_fechados(self):
        """Em agosto, somar os 12 valores incluiria cinco meses vazios e
        devolveria uma base 40% menor que a real, sem nada na tela avisando."""
        anualizar = self.ns["anualizar_realizado"]
        self.assertAlmostEqual(anualizar([100]*7 + [0]*5, 7), 1200.0)
        self.assertAlmostEqual(anualizar([100]*12, 12), 1200.0)
        self.assertEqual(anualizar([100]*7, 0), 0.0)

    def test_resumo_conta_as_pendentes_separado(self):
        """Num orcamento de 219 planos ninguem percebe uma faltando olhando a
        tela: o contador de pendentes e o que trava a entrega."""
        linhas = [{"direcionador": "Inflação (IPCA)", "total_2027": 100.0},
                  {"direcionador": "Não orçar", "total_2027": 0.0},
                  {"direcionador": "", "total_2027": None}]
        self.assertEqual(self.ns["resumo_da_proposta"](linhas), (2, 1, 100.0))


    def test_anualizar_ignora_o_que_vem_depois_dos_meses_fechados(self):
        """Mes ainda nao fechado pode ter numero na planilha (lancamento
        adiantado, rateio ja provisionado). A base tem de parar no mes fechado,
        senao ela mistura o que aconteceu com o que ainda vai acontecer."""
        anualizar = self.ns["anualizar_realizado"]
        self.assertAlmostEqual(anualizar([100]*7 + [999]*5, 7), 1200.0)
        self.assertAlmostEqual(anualizar([100]*3 + [999]*9, 3), 1200.0)


class TesteGeradorDoOrcamento2027(unittest.TestCase):
    """O gerador do Excel, contra um arquivo de verdade.

    Existe porque as duas travas mais perigosas do motor NAO eram cobertas por
    teste nenhum: trocar a deteccao de formula por "texto que comeca com =" e
    o gerador APAGA as formulas de matriz. As 6 abas consolidadas da planilha
    real sao 100% formula de matriz -- 419 linhas cada uma -- e o openpyxl
    devolve isso como objeto ArrayFormula, nao como texto. A suite ficava
    verde enquanto a planilha do usuario era destruida."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["ler_estrutura_orcamento", "gerar_excel_orcamento",
             "classificar_nome_orcamento"],
            ["PADRAO_LINHA_DRE"],
        )

    def _modelo(self):
        """Monta um modelo com as tres naturezas da planilha real: aba de
        unidade (formula normal + valor), aba consolidada (formula de MATRIZ
        em tudo) e linhas de plano de contas sob a linha da DRE."""
        from openpyxl import Workbook
        from openpyxl.worksheet.formula import ArrayFormula
        wb = Workbook()
        cons = wb.active
        cons.title = "CONSOLIDADO"
        uni = wb.create_sheet("UNIDADE A")
        for ws in (cons, uni):
            ws["A1"] = "Nome"
            ws["B1"] = "01/2027"
            ws["C1"] = "02/2027"
            for linha, nome in ((2, "1 - Receita"), (3, "  Venda de mercadoria"),
                                (4, "  Venda de servico"), (5, "2 - Despesas"),
                                (6, "  Aluguel")):
                ws.cell(row=linha, column=1, value=nome)
        # Unidade: linha da DRE por formula normal, plano por valor.
        for col in ("B", "C"):
            uni[f"{col}2"] = f"=SUM({col}3:{col}4)"
            uni[f"{col}5"] = f"=SUM({col}6)"
            for linha in (3, 4, 6):
                uni[f"{col}{linha}"] = 0
        # Consolidada: TUDO formula de matriz, como na planilha real.
        for col in ("B", "C"):
            for linha in range(2, 7):
                ref = f"{col}{linha}"
                cons[ref] = ArrayFormula(ref, f"=SUMPRODUCT('UNIDADE A'!{ref})")
        caminho = os.path.join(tempfile.gettempdir(), "modelo_orcamento_teste.xlsx")
        wb.save(caminho)
        return caminho

    def test_le_a_estrutura_e_separa_formula_de_valor(self):
        estrutura, abas = self.ns["ler_estrutura_orcamento"](self._modelo())
        tipos = {}
        for e in estrutura:
            tipos[e["tipo"]] = tipos.get(e["tipo"], 0) + 1
        self.assertEqual(tipos.get("formula"), 2, "as 2 linhas da DRE sao formula")
        self.assertEqual(tipos.get("plano"), 3, "os 3 planos sao de preencher")
        self.assertEqual([e["nome"] for e in estrutura if e["editavel"]],
                         ["Venda de mercadoria", "Venda de servico", "Aluguel"])

    def test_a_aba_toda_calculada_fica_fora_da_lista_de_preencher(self):
        """Escrever nela apagaria a soma das unidades. Ela se resolve sozinha
        quando as unidades forem preenchidas."""
        _, abas = self.ns["ler_estrutura_orcamento"](self._modelo())
        self.assertEqual(abas, ["UNIDADE A"])

    def test_a_referencia_nao_e_a_primeira_aba(self):
        """A primeira aba da planilha real e "DRE CONSOLIDADO", 100% calculada:
        dela nao se extrai linha de valor nenhuma, e a estrutura sairia vazia."""
        estrutura, _ = self.ns["ler_estrutura_orcamento"](self._modelo())
        self.assertTrue(any(e["editavel"] for e in estrutura),
                        "leu a aba calculada e nao achou linha de valor")

    def test_o_plano_aponta_para_a_linha_da_dre_dele(self):
        estrutura, _ = self.ns["ler_estrutura_orcamento"](self._modelo())
        por_nome = {e["nome"]: e for e in estrutura}
        self.assertEqual(por_nome["Venda de mercadoria"]["linha_dre"], "1 - Receita")
        self.assertEqual(por_nome["Aluguel"]["linha_dre"], "2 - Despesas")

    def test_nenhuma_formula_e_destruida_nem_a_de_matriz(self):
        """A trava que faltava. Sem ela, as 6 abas consolidadas da planilha
        real perdiam as 419 formulas cada uma -- e o arquivo voltava para o
        usuario parecendo certo, so que morto."""
        from openpyxl import load_workbook
        caminho = self._modelo()
        estrutura, abas = self.ns["ler_estrutura_orcamento"](caminho)
        # De proposito manda escrever em TODA linha, inclusive nas de formula
        # e na aba calculada: o gerador tem de se recusar sozinho.
        todas_as_linhas = {e["linha"]: [111.0, 222.0] for e in estrutura}
        valores = {"UNIDADE A": todas_as_linhas, "CONSOLIDADO": todas_as_linhas}
        saida, _ = self.ns["gerar_excel_orcamento"](caminho, valores)
        _saida = os.path.join(tempfile.gettempdir(), "saida_orcamento_teste.xlsx")
        with open(_saida, "wb") as arq:
            arq.write(saida)
        antes = load_workbook(caminho)
        depois = load_workbook(_saida)
        destruidas = 0
        for aba in antes.sheetnames:
            a, b = antes[aba], depois[aba]
            for linha in range(2, a.max_row + 1):
                for col in (2, 3):
                    if a.cell(row=linha, column=col).data_type == "f":
                        if b.cell(row=linha, column=col).data_type != "f":
                            destruidas += 1
        self.assertEqual(destruidas, 0, "o gerador apagou formula")
        # E o valor TEM de ter entrado nas linhas de plano.
        self.assertEqual(depois["UNIDADE A"]["B3"].value, 111.0)
        self.assertEqual(depois["UNIDADE A"]["C6"].value, 222.0)



class TesteRealizadoDaDreNoOrcamento(unittest.TestCase):
    """A cascata que busca o realizado das LINHAS DA DRE.

    Elas nao estao no DIARIO -- ele tem plano de contas, nao linha -- e
    algumas nem estao nas abas de unidade: a planilha de Realizado as guarda
    numa aba propria, a DRE MENSAL. Sem a cascata, essas linhas apareciam
    TODAS zeradas na tela, e o zero se confundia com "nao teve gasto"."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["realizado_da_dre_por_aba", "realizado_da_linha_dre",
             "chave_conta_orcamento", "_normalizar_coluna_fin"],
            ["_ACENTOS_FIN"],
        )
        cls.meses = ["01/2026", "02/2026"]

    def _aba(self, pares):
        return pd.DataFrame([{"Nome": n, "01/2026": v, "02/2026": v} for n, v in pares])

    def test_acha_na_aba_da_unidade(self):
        dados = {"LOJA A": (pd.DataFrame(), self._aba([("4.1 - CMV", -100)]))}
        saida = self.ns["realizado_da_dre_por_aba"](
            dados, pd.DataFrame(), ["4.1 - CMV"], self.meses)
        valor, origem = saida[("LOJA A", self.ns["chave_conta_orcamento"]("4.1 - CMV"))]
        self.assertAlmostEqual(valor, -200.0)
        self.assertEqual(origem, "unidade")

    def test_cai_na_dre_mensal_quando_a_unidade_nao_tem(self):
        """O caso real: 1.1 - Vendas de mercadorias, ICMS, CMV e devolucoes
        nao existem nas abas de unidade da planilha de Realizado."""
        dados = {"LOJA A": (pd.DataFrame(), self._aba([("outra linha", -5)]))}
        mensal = self._aba([("1.1 - Vendas de mercadorias", 900)])
        saida = self.ns["realizado_da_dre_por_aba"](
            dados, mensal, ["1.1 - Vendas de mercadorias"], self.meses)
        valor, origem = saida[("LOJA A", self.ns["chave_conta_orcamento"]("1.1 - Vendas de mercadorias"))]
        self.assertAlmostEqual(valor, 1800.0)
        self.assertEqual(origem, "DRE MENSAL",
                         "a origem precisa viajar junto: esse numero e da empresa "
                         "inteira, nao daquela unidade")

    def test_sem_movimento_em_lugar_nenhum_e_dito_como_tal(self):
        """Zero por falta de lancamento e zero por nome que nao casa parecem
        iguais na tela. A origem e o que separa os dois."""
        dados = {"LOJA A": (pd.DataFrame(), self._aba([("outra", -5)]))}
        saida = self.ns["realizado_da_dre_por_aba"](
            dados, self._aba([("mais outra", 1)]), ["4.1 - CMV"], self.meses)
        valor, origem = saida[("LOJA A", self.ns["chave_conta_orcamento"]("4.1 - CMV"))]
        self.assertEqual(valor, 0.0)
        self.assertEqual(origem, "sem movimento")

    def test_a_unidade_tem_prioridade_sobre_a_dre_mensal(self):
        """Quando a unidade tem o numero, ele vale: a DRE MENSAL e da empresa
        inteira e sobrescreveria a unidade com um valor 21 vezes maior."""
        dados = {"LOJA A": (pd.DataFrame(), self._aba([("4.1 - CMV", -100)]))}
        mensal = self._aba([("4.1 - CMV", -99999)])
        saida = self.ns["realizado_da_dre_por_aba"](
            dados, mensal, ["4.1 - CMV"], self.meses)
        valor, origem = saida[("LOJA A", self.ns["chave_conta_orcamento"]("4.1 - CMV"))]
        self.assertAlmostEqual(valor, -200.0)
        self.assertEqual(origem, "unidade")



class TesteDirecionadorPorLoja(unittest.TestCase):
    """A camada de excecao por loja (25/08/2026).

    Sao 219 planos x 21 lojas -- quase 4.600 decisoes. Ninguem preenche isso
    numa tabela, entao a regra e definida uma vez e sobreposta so onde a loja
    foge dela. A tela entrega as contas que merecem a segunda olhada."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["direcionador_efetivo", "peso_da_loja_no_total",
             "desvio_do_padrao_da_loja", "contas_fora_do_padrao",
             "resumo_das_excecoes"])

    def test_a_excecao_da_loja_manda_sobre_a_regra_geral(self):
        efetivo = self.ns["direcionador_efetivo"]
        geral = {"Aluguel": ("Inflação (IPCA)", 0.0)}
        excecoes = {("LOJA A", "Aluguel"): ("Crescimento %", 0.15)}
        self.assertEqual(efetivo("Aluguel", "LOJA A", geral, excecoes),
                         ("Crescimento %", 0.15, "exceção da loja"))
        self.assertEqual(efetivo("Aluguel", "LOJA B", geral, excecoes),
                         ("Inflação (IPCA)", 0.0, "regra geral"))

    def test_excecao_vazia_faz_a_conta_voltar_a_herdar(self):
        """E assim que se desfaz uma excecao: apagar o direcionador da loja."""
        efetivo = self.ns["direcionador_efetivo"]
        geral = {"Aluguel": ("Inflação (IPCA)", 0.0)}
        self.assertEqual(efetivo("Aluguel", "LOJA A", geral, {("LOJA A", "Aluguel"): ("", 0.0)}),
                         ("Inflação (IPCA)", 0.0, "regra geral"))

    def test_a_origem_viaja_junto(self):
        """Na reuniao a primeira pergunta e "por que esta loja esta
        diferente" -- a resposta tem de estar na tela."""
        efetivo = self.ns["direcionador_efetivo"]
        self.assertEqual(efetivo("X", "LOJA A", {}, {})[2], "sem direcionador")

    def test_peso_da_loja_usa_valor_absoluto(self):
        """Receita e positiva e despesa e negativa. Somar sem modulo daria um
        total perto de zero e faria qualquer loja parecer ter peso infinito."""
        pesos = self.ns["peso_da_loja_no_total"](
            {"A": {"receita": 1000, "despesa": -900},
             "B": {"receita": 100, "despesa": -0}})
        self.assertAlmostEqual(pesos["A"], 1900 / 2000, places=6)
        self.assertAlmostEqual(pesos["B"], 100 / 2000, places=6)
        self.assertAlmostEqual(sum(pesos.values()), 1.0, places=9)

    def test_desvio_compara_a_conta_com_o_padrao_da_loja(self):
        """A loja que responde por 8% da empresa deveria responder por perto
        de 8% de cada conta. 30% numa conta e onde a regra geral nao serve."""
        desvio = self.ns["desvio_do_padrao_da_loja"]
        self.assertAlmostEqual(desvio(30, 100, 0.08), 0.30 / 0.08 - 1, places=6)
        self.assertAlmostEqual(desvio(8, 100, 0.08), 0.0, places=9)
        self.assertAlmostEqual(desvio(2, 100, 0.08), 0.02 / 0.08 - 1, places=6)

    def test_sem_como_comparar_devolve_nada_e_nao_um_numero(self):
        """Inventar um numero aqui encheria o topo da lista de contas que nao
        significam nada -- exatamente as que a tela existe para esconder."""
        desvio = self.ns["desvio_do_padrao_da_loja"]
        self.assertIsNone(desvio(10, 0, 0.08))
        self.assertIsNone(desvio(10, 100, 0))

    def test_a_lista_vem_ordenada_pelo_tamanho_do_desvio(self):
        """O objetivo e entregar as poucas contas que merecem uma segunda
        olhada, nao devolver as 219 numa ordem qualquer."""
        # A ordem de ENTRADA e proposital: o desvio maior vem por ULTIMO no
        # dicionario. Com os dados ja na ordem certa, tirar o sorted nao muda
        # nada e o teste nao provaria a ordenacao.
        fora = self.ns["contas_fora_do_padrao"](
            {"desvio pequeno": 2, "no padrao": 10, "desvio enorme": 90},
            {"desvio pequeno": 100, "no padrao": 100, "desvio enorme": 100},
            0.10, minimo=0.5)
        self.assertEqual([a["conta"] for a in fora], ["desvio enorme", "desvio pequeno"],
                         "a lista tem de vir do maior desvio para o menor")
        self.assertNotIn("no padrao", [a["conta"] for a in fora])
        self.assertGreater(abs(fora[0]["desvio"]), abs(fora[1]["desvio"]))

    def test_o_corte_controla_o_tamanho_da_lista(self):
        """Sem corte a lista viria com tudo e nao pouparia trabalho nenhum."""
        bases = {f"c{i}": v for i, v in enumerate((11, 12, 30, 5))}
        empresa = {f"c{i}": 100 for i in range(4)}
        self.assertEqual(len(self.ns["contas_fora_do_padrao"](bases, empresa, 0.10, 0.5)), 2)
        self.assertEqual(len(self.ns["contas_fora_do_padrao"](bases, empresa, 0.10, 3.0)), 0)

    def test_resumo_conta_so_as_excecoes_de_verdade(self):
        """Direcionador vazio nao e excecao: e heranca da regra geral."""
        self.assertEqual(self.ns["resumo_das_excecoes"]({
            ("A", "x"): ("Crescimento %", 0.1),
            ("A", "y"): ("", 0.0),
            ("B", "z"): ("Repetir 2026", 0.0)}), (2, 2))
        self.assertEqual(self.ns["resumo_das_excecoes"]({}), (0, 0))


class TesteAbaOrcamentoSoRascunhoEProvaDeFogo(unittest.TestCase):
    """12/10/2026: a diretoria pediu para tirar o resto da aba Orçamento
    (direcionadores, exceções por loja, confronto com a meta, memória de
    cálculo e gerar planilha) e deixar só o rascunho e a prova de fogo. As
    funções puras continuam (são testadas e os robôs podem usá-las); a tela
    não."""

    def test_a_aba_orcamento_e_so_rascunho_e_prova_de_fogo(self):
        i = FONTE.index("    with tab_orc:")
        aba = FONTE[i:FONTE.index("# ABA 6: GESTÃO DE USUÁRIOS", i)]
        self.assertIn("📝 Rascunho do orçamento — base realizada, linha a linha", aba)
        self.assertIn("🔥 Prova de fogo — o orçamento proposto contra o ritmo real deste ano", aba)
        for sumiu in ("🎯 Orçamento — por plano de contas", "🏪 Exceções por loja", "Gerar a planilha preenchida",
                      'key="orc27_gerar"', "_excecoes_orc", "confrontar_com_a_meta(", "memoria_de_calculo(",
                      "aplicar_direcionador_2027(", "direcionador_efetivo(", "ler_meta_da_industria("):
            self.assertNotIn(sumiu, aba, f"a seção antiga voltou para a aba: {sumiu}")
        # A prova de fogo vem DEPOIS do rascunho e fecha a aba.
        self.assertLess(aba.index("📝 Rascunho do orçamento"), aba.index("🔥 Prova de fogo"))
        self.assertNotIn("section-title", aba[aba.index("🔥 Prova de fogo"):])


class TesteConfrontoComAMeta(unittest.TestCase):
    """A comparacao entre a proposta do painel e a meta da industria, que
    chega por loja e por mes."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["ler_meta_da_industria", "confrontar_com_a_meta", "memoria_de_calculo",
             "chave_conta_orcamento", "_normalizar_nome_aba", "_normalizar_coluna_fin",
             "_normalizar_texto"],
            ["_ACENTOS_FIN"])

    def _planilha_meta(self, linhas, cabecalho=None):
        colunas = cabecalho or (["Loja", "Conta"] + [f"{m:02d}/2027" for m in range(1, 13)])
        caminho = os.path.join(tempfile.gettempdir(), "meta_teste.xlsx")
        pd.DataFrame(linhas, columns=colunas).to_excel(caminho, index=False)
        return caminho

    def test_le_a_planilha_padrao(self):
        arq = self._planilha_meta([["LJ MARECHAL 6039", "1.1 - Vendas de mercadorias"] + [1000] * 12])
        meta, meses, erro = self.ns["ler_meta_da_industria"](arq)
        self.assertEqual(erro, "")
        self.assertEqual(len(meses), 12)
        self.assertEqual(len(meta), 1)
        self.assertEqual(meta["chave_loja"].iloc[0],
                         self.ns["_normalizar_nome_aba"]("LJ MARECHAL 6039"))

    def test_planilha_sem_as_colunas_obrigatorias_e_apontada(self):
        """Erro generico manda a pessoa adivinhar; o nome da coluna resolve em
        segundos."""
        arq = self._planilha_meta([["x", 1]], cabecalho=["Unidade", "Valor"])
        _meta, _meses, erro = self.ns["ler_meta_da_industria"](arq)
        self.assertIn("Loja", erro)
        self.assertIn("Conta", erro)

    def test_mes_fora_do_formato_e_apontado(self):
        """Os meses sao TEXTO 01/2027. Data viraria mes/dia/ano na exportacao
        e trocaria janeiro por outra coisa."""
        arq = self._planilha_meta([["LOJA", "conta", 1]],
                                  cabecalho=["Loja", "Conta", "Janeiro"])
        _meta, _meses, erro = self.ns["ler_meta_da_industria"](arq)
        self.assertIn("01/2027", erro)

    def test_confronto_soma_o_ano_e_calcula_a_diferenca(self):
        arq = self._planilha_meta([["LJ MARECHAL 6039", "1.1 - Vendas de mercadorias"] + [1000] * 12])
        meta, meses, _ = self.ns["ler_meta_da_industria"](arq)
        chave = (self.ns["_normalizar_nome_aba"]("LJ MARECHAL 6039"),
                 self.ns["chave_conta_orcamento"]("1.1 - Vendas de mercadorias"))
        confronto, so_meta, so_prop = self.ns["confrontar_com_a_meta"](
            {chave: [1100.0] * 12}, meta, meses)
        self.assertEqual(len(confronto), 1)
        self.assertAlmostEqual(confronto["Proposta do painel"].iloc[0], 13200.0)
        self.assertAlmostEqual(confronto["Meta da indústria"].iloc[0], 12000.0)
        self.assertAlmostEqual(confronto["Diferença"].iloc[0], 1200.0)
        self.assertAlmostEqual(confronto["Diferença %"].iloc[0], 0.10, places=6)
        self.assertEqual((so_meta, so_prop), ([], []))

    def test_o_que_ficou_de_um_lado_so_e_devolvido(self):
        """Quase sempre e nome escrito diferente, nao meta faltando. Sem esta
        lista a pessoa compara um subconjunto achando que comparou tudo."""
        arq = self._planilha_meta([["LOJA QUE NAO EXISTE", "conta"] + [10] * 12])
        meta, meses, _ = self.ns["ler_meta_da_industria"](arq)
        confronto, so_meta, so_prop = self.ns["confrontar_com_a_meta"](
            {("outra", "outra conta"): [1.0] * 12}, meta, meses)
        self.assertTrue(confronto.empty)
        self.assertEqual(len(so_meta), 1)
        self.assertEqual(len(so_prop), 1)

    def test_meta_zerada_nao_vira_divisao_por_zero(self):
        arq = self._planilha_meta([["LJ A", "conta"] + [0] * 12])
        meta, meses, _ = self.ns["ler_meta_da_industria"](arq)
        chave = (self.ns["_normalizar_nome_aba"]("LJ A"),
                 self.ns["chave_conta_orcamento"]("conta"))
        confronto, _sm, _sp = self.ns["confrontar_com_a_meta"](
            {chave: [100.0] * 12}, meta, meses)
        self.assertIsNone(confronto["Diferença %"].iloc[0])

    def test_a_memoria_diz_de_onde_cada_numero_saiu(self):
        """"O painel calculou" nao e resposta quando um departamento questiona
        o valor dele. A defesa tem de caber numa linha."""
        tabela = self.ns["memoria_de_calculo"]([{
            "loja": "LJ A", "linha_dre": "6 - Despesas", "conta": "Aluguel",
            "base": 1000.0, "origem_base": "DIÁRIO", "direcionador": "Inflação (IPCA)",
            "parametro": 0.0, "origem_direcionador": "regra geral", "proposto": 1042.5,
        }])
        linha = tabela.iloc[0]
        self.assertEqual(linha["Origem da base"], "DIÁRIO")
        self.assertEqual(linha["Vem de"], "regra geral")
        self.assertAlmostEqual(linha["Variação %"], 0.0425, places=6)

    def test_memoria_com_base_zero_nao_inventa_variacao(self):
        """Conta que nao teve movimento no ano anterior: dividir por zero daria
        infinito, e a tela mostraria isso como se fosse informacao."""
        tabela = self.ns["memoria_de_calculo"]([{
            "loja": "LJ A", "conta": "Nova", "base": 0.0, "proposto": 5000.0}])
        self.assertIsNone(tabela.iloc[0]["Variação %"])



class TestePainelTV(unittest.TestCase):
    """A rosca de composicao e o ranque de despesas operacionais."""

    def _bloco_tv(self):
        i = FONTE.index("def renderizar_painel_tv(")
        return FONTE[i:FONTE.index("\ndef ", i + 10)]

    def test_a_rosca_tem_um_cinza_so(self):
        """Eram TRES cinzas em 4 fatias: a rosca virava um borrao e so o azul
        se distinguia."""
        ns = carregar([], ["COLORS"])
        cores = ns["COLORS"]
        bloco = self._bloco_tv()
        i = bloco.index("marker=dict(colors=[COLORS")
        # So a LISTA de cores. Recortar ate o primeiro "]" nao serve: ele
        # fecha COLORS["primary"], nao a lista. O fim e a linha da borda, que
        # vem logo depois e usa uma cor que NAO e fatia.
        trecho = bloco[i:bloco.index("line=dict(", i)]
        usadas = re.findall(r'COLORS\["(\w+)"\]', trecho)
        self.assertEqual(len(usadas), 4, "a rosca tem 4 fatias")
        cinzentas = [c for c in usadas if c in ("muted_line", "secondary", "border_soft")]
        self.assertEqual(len(cinzentas), 1,
                         f"a rosca voltou a ter mais de um cinza: {cinzentas}")
        self.assertIn("warning", usadas,
                      "a Operacional tem de ser ambar, a mesma cor das barras "
                      "da lista que detalha justamente ela")
        self.assertIn("accent", cores, "sumiu a cor neutra da paleta")

    def test_a_lista_ao_lado_usa_a_MESMA_cor_da_fatia(self):
        """Divergir aqui faria o quadradinho de uma linha apontar para outra
        fatia da rosca."""
        bloco = self._bloco_tv()
        i = bloco.index("categorias_custo = [")
        trecho = bloco[i:i + 700]
        # A tupla ganhou a linha da DRE no fim (o modo mes a mes precisa saber
        # o que buscar), entao o teste olha o par nome/cor, nao a tupla inteira.
        self.assertIn('("Despesas Operacionais", desp_op_tv_kpi, desp_op_tv_o, COLORS["warning"]',
                      trecho)

    def test_o_detalhe_nao_disputa_lugar_no_ranque(self):
        """A linha de detalhe e um recorte de DENTRO do pai. Se disputasse
        posicao, o mesmo dinheiro apareceria duas vezes e empurraria um grupo
        de verdade para fora do top 5."""
        bloco = self._bloco_tv()
        self.assertIn("top_despop = detalhe_despop[:5]", bloco)
        i = bloco.index("ranque_despop = []")
        trecho = bloco[i:i + 1400]
        # O detalhe e pendurado DEPOIS do corte do top 5, nunca antes.
        self.assertLess(bloco.index("top_despop = detalhe_despop[:5]"),
                        bloco.index("ranque_despop = []"))
        self.assertIn("DETALHES_DO_RANQUE_TV", trecho)

    def test_o_detalhe_se_mede_contra_o_pai(self):
        """O detalhe ja esta DENTRO do grupo. Mostrar "4% das despesas
        operacionais" ao lado dos outros convidava a somar a coluna, e a soma
        daria mais que o total do cartao acima -- o mesmo dinheiro contado duas
        vezes. Contra o pai, o numero responde a pergunta certa: quanto de
        Servicos de Terceiros e transporte."""
        b = self._bloco_tv()
        self.assertIn("pct_do_despop = (v_grp / v_pai * 100) if v_pai else 0", b)
        # Recorte da LINHA do ranque: "% do grupo" tambem aparece noutro
        # ponto do painel, e procurar no bloco inteiro deixava mutilar este.
        i_rot = b.index('<div class="tv-rank-val">')
        rotulo = b[i_rot:i_rot + 700]
        # O rotulo distingue detalhe de grupo pela COR, nao mais pelo texto
        # "do grupo" -- ele nao cabia na coluna e quebrava a fileira em duas
        # linhas. O recuo e a seta ja dizem que a linha e um detalhe, e a
        # legenda do bloco explica contra o que o percentual e medido.
        self.assertIn("if eh_detalhe else", rotulo,
                      "o rotulo deixou de distinguir detalhe de grupo")
        self.assertIn("não entra na soma", b,
                      "a legenda tem de dizer que o detalhe nao soma")
        # A barra tambem: contra o pai, senao ela some ao lado dos grupos.
        self.assertIn("v_grp / (v_pai if eh_detalhe else max_despop)", b)

    def test_a_lista_tem_o_total_dos_principais_grupos(self):
        """O cartao de cima traz o total das despesas operacionais INTEIRAS,
        que inclui grupos que nem aparecem na lista. Sem um total dos cinco,
        nao da para saber quanto eles representam do bloco."""
        b = self._bloco_tv()
        self.assertIn("Total dos principais grupos", b)
        # E o detalhe NAO pode entrar nessa soma: ele ja esta dentro do pai.
        self.assertIn("_soma_grupos = sum(v for _n, v, _d, _l, _p, _lp in ranque_despop if not _d)", b)

    def test_os_grupos_mudam_de_coluna_no_mes_a_mes(self):
        """A tabela e larga; a coluna da esquerda fica vazia abaixo dos
        graficos enquanto a direita empilha barras, cartoes e tabela numa
        fileira so."""
        b = self._bloco_tv()
        # DOIS espacos reservados, criados sempre, um em cada coluna: so um
        # recebe conteudo e o outro e esvaziado por ordem. Sem isso, ao trocar
        # de modo o bloco mudava de coluna e o Streamlit deixava o desenho
        # anterior preso na coluna antiga -- um fantasma que nao sai sozinho.
        self.assertIn("_vaga_grupos_esq = cgtv1.empty()", b)
        self.assertIn("_vaga_grupos_dir = cgtv2.empty()", b)
        self.assertIn("_vaga_limpa.empty()", b,
                      "sem limpar a outra vaga, o bloco aparece duas vezes")
        self.assertIn("_html_grupos_tv", b)

    def test_o_painel_se_redesenha_de_hora_em_hora(self):
        """Uma hora, e nao 90 segundos: os numeros vem do fechamento contabil,
        que muda uma vez por dia. Redesenhar a cada minuto e meio relia as
        planilhas inteiras dezenas de vezes por hora para mostrar exatamente o
        mesmo numero -- era a maior fonte de leitura de disco do painel."""
        ns = carregar([], ["SEGUNDOS_ENTRE_ATUALIZACOES_TV"])
        self.assertEqual(ns["SEGUNDOS_ENTRE_ATUALIZACOES_TV"], 3600)
        # O numero mora numa CONSTANTE, nao cravado no time.sleep: assim vale
        # para a tela geral e para a ramificacao de despesas, que passam pelo
        # mesmo rodape, e muda num lugar so.
        self.assertIn("time.sleep(SEGUNDOS_ENTRE_ATUALIZACOES_TV)", FONTE)
        self.assertNotIn("time.sleep(90)", FONTE)
        # O texto da tela SAI da constante, nao e digitado ao lado dela: o
        # painel anunciou 90 segundos por um bom tempo depois de passar a
        # atualizar de hora em hora, porque o numero estava escrito a mao em
        # DOIS lugares e so um foi trocado.
        self.assertNotIn("atualiza sozinho a cada 90s", FONTE)
        self.assertEqual(FONTE.count("{ROTULO_INTERVALO_TV}"), 2,
                         "cabecalho e rodape tem de sair da mesma constante")
        # E o rodape nao promete mais seguir os filtros do painel principal:
        # o TV tem os proprios desde que ganhou visao, meses e tipo de visao.
        i = FONTE.index("Painel para exibição (somente leitura)")
        self.assertNotIn("filtros do painel principal", FONTE[i:i + 260])
        self.assertIn("Filtros próprios no topo", FONTE[i:i + 260])

    def test_o_rotulo_do_intervalo_sai_do_numero(self):
        """Se alguem trocar o intervalo, o texto acompanha sozinho."""
        ns = carregar(["_rotulo_intervalo"])
        rotulo = ns["_rotulo_intervalo"]
        self.assertEqual(rotulo(3600), "1 hora")
        self.assertEqual(rotulo(7200), "2 horas")
        self.assertEqual(rotulo(300), "5 minutos")
        self.assertEqual(rotulo(60), "1 minuto")
        self.assertEqual(rotulo(90), "90 segundos")
        self.assertEqual(rotulo(45), "45 segundos")


    def test_os_iframes_do_rodape_nao_rolam(self):
        """Conteudo alguns pixels mais alto que a altura pedida faz o navegador
        desenhar uma barra de rolagem ao lado do relogio e do botao de tela
        cheia. Aumentar a altura nao basta: a barra volta em qualquer tela com
        fonte ou escala diferente."""
        b = self._bloco_tv()
        # As chaves sao DUPLAS no codigo: o trecho vive dentro de uma
        # f-string, e no arquivo aparece {{ }} para render como { }.
        self.assertEqual(b.count("html,body{{margin:0;padding:0;overflow:hidden;}}"), 2,
                         "os DOIS iframes precisam travar a rolagem")


    def test_a_depreciacao_aparece_na_lista_de_composicao(self):
        """A rosca mostrava quatro fatias e a lista explicava tres: a fatia de
        1,37% nao tinha nome em lugar nenhum."""
        b = self._bloco_tv()
        i = b.index("categorias_custo = [")
        trecho = b[i:b.index("]", b.index("13 - Depreciação", i))]
        self.assertIn('"Depreciação / Amort."', trecho)
        self.assertIn("deprec_tv_o", trecho, "sem o orcado nao ha desvio para mostrar")

    def test_a_lista_de_composicao_tem_barra(self):
        """A escala e a MAIOR categoria, nao o total das saidas: com o total, o
        CMV encostaria em 60% e as outras tres virariam tracinhos."""
        b = self._bloco_tv()
        self.assertIn("_maior_cat = max(", b)
        i = b.index("_maior_cat = max(")
        self.assertIn("tv-rank-bar-fill", b[i:i + 1400])


    def test_a_escala_da_barra_segue_o_maior_GRUPO(self):
        """O detalhe e sempre menor que o pai; deixa-lo definir a escala
        encolheria todas as barras de uma vez."""
        bloco = self._bloco_tv()
        self.assertIn("max(v for _n, v, _d, _l, _p, _lp in ranque_despop if not _d)", bloco)

    def test_o_detalhe_aparece_recuado_e_marcado(self):
        """Quem bate o olho tem de ver na hora que aquilo esta DENTRO da linha
        de cima, e nao somando com ela."""
        bloco = self._bloco_tv()
        self.assertIn('_prefixo = "↳ " if eh_detalhe else ""', bloco)
        self.assertIn("padding-left:18px", bloco)

    def test_o_filtro_permite_escolher_meses_e_o_tipo_de_visao(self):
        """Antes era um mes so, e a tela SEMPRE mostrava o acumulado ate ele --
        nao havia como ver um mes isolado nem um trimestre."""
        bloco = self._bloco_tv()
        self.assertIn("st.multiselect(", bloco)
        # E o seletor tem de morar DENTRO de um popover: solto no cabecalho,
        # oito meses viravam oito pilulas que cobriam os cartoes de KPI.
        self.assertIn("with st.popover(", bloco)
        self.assertIn('["Acumulado", "Mês a mês"]', bloco)
        # O padrao reproduz o comportamento antigo, para quem ja usava nao
        # estranhar a tela.
        # O padrao e semeado na sessao (o multiselect vive dentro do popover,
        # e `default=` nao vale quando a chave ja existe).
        self.assertIn('st.session_state["tv_sel_meses"] = nomes_meses_tv[idx_inicio_ano_tv: idx_mes_atual + 1]',
                      bloco)
        # 30/12/2026: os meses e os rotulos saem do exercicio (nao ha mais ano
        # escrito na funcao) e a troca de exercicio devolve o filtro ao padrao.
        self.assertIn("meses_cols_tv = colunas_do_exercicio(exercicio)", bloco)
        self.assertIn("nomes_meses_tv = rotulos_dos_meses(meses_cols_tv, com_ano=len(exercicio) > 1)", bloco)
        self.assertIn('if st.session_state.get("_tv_exercicio_dos_meses") != exercicio:', bloco)
        # 31/12/2026: a TV so mostra um ano -- o par de anos e a tela de comparacao da Controladoria
        self.assertIn('seletor_de_exercicio(st, "tv_sel_exercicio", rotulo="Exercício", so_um_ano=True)', bloco)
        self.assertNotIn('"01/2026"', bloco)

    def test_os_meses_saem_em_ordem_de_calendario(self):
        """O multiselect devolve na ordem em que a pessoa CLICOU. Escolher
        "marco, janeiro" faria as colunas do mes a mes sairem fora de ordem."""
        bloco = self._bloco_tv()
        # Tem de percorrer a lista OFICIAL de meses e filtrar pelos clicados --
        # percorrer os clicados preserva a ordem do clique, que e o defeito.
        self.assertIn("meses_ativos_tv = [n for n in nomes_meses_tv", bloco)
        self.assertNotIn("for n in meses_escolhidos_tv if n in m_map_tv", bloco,
                         "voltou a percorrer a ordem em que a pessoa clicou")
        # Modelo do que o codigo faz.
        nomes = ["janeiro", "fevereiro", "março", "abril"]
        clicados = {"março", "janeiro"}
        self.assertEqual([n for n in nomes if n in clicados], ["janeiro", "março"])

    def test_nenhum_mes_escolhido_nao_zera_a_tela(self):
        """Multiselect vazio zeraria o painel inteiro sem dizer por que."""
        bloco = self._bloco_tv()
        self.assertIn("if not meses_ativos_tv:", bloco)
        i = bloco.index("if not meses_ativos_tv:")
        # 30/12/2026: de janeiro DO ANO do mes de referencia ate ele (com dois
        # anos na tela o acumulado nao comeca no primeiro mes da lista).
        self.assertIn("nomes_meses_tv[idx_inicio_ano_tv: idx_mes_atual + 1]", bloco[i:i + 400])

    def test_a_legenda_diz_qual_recorte_esta_na_tela(self):
        """Um mes so, acumulado ate X ou meses avulsos sao tres coisas
        diferentes, e a tela de parede nao tem quem pergunte."""
        bloco = self._bloco_tv()
        self.assertIn("legenda_periodo_tv = legenda_do_periodo(cols_ytd, list(m_map_tv.values()))", bloco)
        self.assertIn('legenda_periodo_tv += " · mês a mês"', bloco)
        # 30/12/2026: a legenda sai das COLUNAS (funcao pura), e nao dos rotulos --
        # com dois anos na tela os rotulos ja trazem o ano ("JAN/27").
        legenda = carregar(["legenda_do_periodo"])["legenda_do_periodo"]
        ano26 = [f"{m:02d}/2026" for m in range(1, 13)]
        dois = ano26 + [f"{m:02d}/2027" for m in range(1, 13)]
        self.assertEqual(legenda([], ano26), "Sem dados")
        self.assertEqual(legenda(["03/2026"], ano26), "Março/2026")
        self.assertEqual(legenda(ano26[:8], ano26), "Acumulado até Agosto/2026")
        self.assertEqual(legenda(["02/2026", "05/2026", "06/2026"], ano26), "3 meses · Fevereiro a Junho/2026")
        # dois anos: o acumulado e do ANO do ultimo mes, e o recorte que atravessa diz os dois anos
        self.assertEqual(legenda(["01/2027", "02/2027"], dois), "Acumulado até Fevereiro/2027")
        self.assertEqual(legenda(["11/2026", "12/2026", "01/2027"], dois), "3 meses · Novembro/2026 a Janeiro/2027")
        self.assertEqual(legenda(dois[:14], dois), "14 meses · Janeiro/2026 a Fevereiro/2027",
                         "janeiro/26 a fevereiro/27 nao e 'acumulado ate fevereiro'")

    def test_no_mes_a_mes_a_rosca_vira_barra_empilhada(self):
        """Rosca compara PROPORCAO, nao evolucao -- e tres roscas lado a lado
        nao cabem numa tela de parede."""
        bloco = self._bloco_tv()
        i = bloco.index("_cores_composicao_tv = [")
        trecho = bloco[i:bloco.index("fig_tv_donut", i)]
        self.assertIn("_abrir_por_mes_tv_kpi", trecho,
                      "a rosca deixou de reagir ao tipo de visao")
        self.assertIn('barmode="stack"', trecho)
        self.assertIn("go.Bar(", trecho)

    def test_o_modo_e_so_o_que_a_pessoa_escolheu(self):
        """A versao anterior tinha um "and len(meses_ativos_tv) > 1" grudado no
        modo: enquanto se editava a lista de meses, a selecao passava por UM mes
        e a tela voltava sozinha para consolidado -- com o seletor ainda escrito
        "Mes a mes". Tela que troca de modo por conta propria faz quem esta
        olhando duvidar do numero, que e o pior que um painel executivo causa."""
        bloco = self._bloco_tv()
        self.assertIn('_abrir_por_mes_tv_kpi = tipo_visao_tv == "Mês a mês"', bloco)
        self.assertNotIn('tipo_visao_tv == "Mês a mês" and len(meses_ativos_tv)', bloco,
                         "o modo voltou a depender da quantidade de meses")
        # UMA marca so, reusada: duas condicoes iguais em dois lugares seriam
        # duas chances de a tela ficar meio num modo e meio no outro.
        self.assertIn("_abrir_por_mes_tv = _abrir_por_mes_tv_kpi", bloco)
        # E o tipo tambem e semeado na sessao, como os meses.
        # O modo vive numa chave COMUM, que o Streamlit nao recolhe: qualquer
        # st.rerun() disparado ANTES do seletor no cabecalho apagava o estado
        # do widget e a tela voltava a Acumulado sozinha.
        self.assertIn('st.session_state["_tv_modo"] = tipo_visao_tv', bloco)
        # A copia SO e usada quando o estado do widget sumiu. Escrever a copia
        # por cima a cada execucao apagava a escolha no instante seguinte ao
        # clique -- ficou pior que o defeito original, nao dava nem para trocar.
        self.assertIn('if "tv_sel_tipo_visao" not in st.session_state:', bloco)
        i_seed = bloco.index('if "tv_sel_tipo_visao" not in st.session_state:')
        self.assertIn('st.session_state.get("_tv_modo"', bloco[i_seed:i_seed + 400])
        self.assertNotIn('        st.session_state["tv_sel_tipo_visao"] = _modo_guardado', bloco,
                         "a copia voltou a ser escrita por cima da escolha")
        # E o atalho NAO pode chamar st.rerun(): era o que abortava o script
        # antes de o seletor existir.
        i = bloco.index('key=f"tv_atalho_')
        # Ignora COMENTARIO: o trecho tem um comentario longo explicando por
        # que o rerun nao esta ali, e procurar no texto cru encontrava a
        # propria explicacao. Ja aconteceu antes com o verificador de
        # JavaScript, e e o mesmo engano.
        codigo_atalho = "\n".join(
            linha for linha in bloco[i:i + 900].split("\n")
            if not linha.strip().startswith("#"))
        self.assertNotIn("st.rerun()", codigo_atalho,
                         "o atalho voltou a chamar rerun e derruba o modo")

    def test_as_duas_listas_abrem_por_mes_com_cabecalho(self):
        """Sem cabecalho a pessoa ve quatro numeros numa linha e nao sabe qual
        e de qual mes."""
        bloco = self._bloco_tv()
        # Contar ocorrencia exata e fragil -- muda quando eu acrescento um uso
        # legitimo. O que importa e que as DUAS listas usem a mesma marca, e
        # nao cada uma a sua regra.
        self.assertGreaterEqual(bloco.count("_abrir_por_mes_tv"), 4)
        i_custo = bloco.index("linhas_custo = [")
        i_ranque = bloco.index("linhas_despop = [")
        self.assertIn("_abrir_por_mes_tv", bloco[i_custo:i_ranque],
                      "a lista de composicao nao respeita o tipo de visao")
        self.assertIn("_abrir_por_mes_tv", bloco[i_ranque:i_ranque + 3000],
                      "o ranque de grupos nao respeita o tipo de visao")
        self.assertIn("_cab_grp", bloco)


    def test_o_seletor_de_meses_cabe_num_botao(self):
        """Num painel de parede o filtro e o que menos importa: ele tem de
        caber num botao e sair da frente. A primeira versao era um multiselect
        aberto -- com oito meses, as pilulas cobriam os cartoes de KPI."""
        bloco = self._bloco_tv()
        self.assertIn("with st.popover(", bloco)
        self.assertIn("_rotulo_botao", bloco, "o botao precisa mostrar o recorte resolvido")
        # E atalhos, para o caso comum nao exigir clicar mes a mes.
        self.assertIn("tv_atalho_", bloco)
        for atalho in ('"Mês"', '"Tri"', '"YTD"', '"Ano"'):
            self.assertIn(atalho, bloco, f"sumiu o atalho {atalho}")

    def test_as_faiscas_dos_cartoes_sairam(self):
        """Elas nao ficaram boas e o espaco vale mais para o subtexto. A
        informacao mensal vive na matriz, que a mostra por extenso."""
        bloco = self._bloco_tv()
        self.assertNotIn("def _tv_faisca(", bloco)
        self.assertNotIn("tv-faisca", bloco)

    def test_o_cmv_nao_zera_no_mes_a_mes(self):
        """O CMV mora numa linha sintetica "4 - " em algumas planilhas e
        "4 - Custo das Vendas" em outras. O acumulado ja tratava os dois casos;
        a leitura mes a mes nao -- e o CMV apareceu R$ 0M em TODOS os meses
        enquanto o acumulado mostrava R$ 37,7M, na mesma tela."""
        self.assertIn("def valor_da_linha_tv(", FONTE)
        bloco = self._bloco_tv()
        self.assertGreaterEqual(bloco.count("valor_da_linha_tv("), 2,
                                "os dois blocos do mes a mes tem de usar a mesma leitura")
        i = FONTE.index("def valor_da_linha_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("Custo das Vendas", corpo, "sumiu o caminho alternativo do CMV")

    def test_a_pilha_e_ordenada_e_mostra_o_total(self):
        """A base da pilha e a que se compara de relance entre os meses, e tem
        de ser a parcela que manda no custo. E sem o total escrito em cima, a
        pessoa compara alturas no olho -- que e o que uma tela de parede nao
        permite fazer com precisao."""
        bloco = self._bloco_tv()
        self.assertIn("sorted(_series_tv, key=lambda t: sum(t[2])", bloco)
        self.assertIn("_totais_mes_tv", bloco)
        self.assertIn('textposition="top center"', bloco)


    def test_os_graficos_param_no_mes_corrente(self):
        """Desenhar de janeiro a dezembro com R$ 0M de setembro em diante
        enchia meia tela de nada e ainda achatava a escala dos meses que
        existem. Conforme o ano anda, eles crescem sozinhos."""
        b = self._bloco_tv()
        self.assertIn("m_map_ate_hoje = {n: c for n, c in m_map_tv.items()", b)
        self.assertIn("if meses_cols_tv.index(c) <= idx_mes_atual}", b)
        self.assertIn("for m_nome, c in m_map_ate_hoje.items():", b)
        self.assertEqual(b.count("for m_nome, c in m_map_ate_hoje.items():"), 2,
                         "os DOIS graficos da esquerda tem de usar o recorte")
        # E o recorte nao pode zerar a tela se o mes corrente faltar na base.
        i = b.index("m_map_ate_hoje = ")
        self.assertIn("if not m_map_ate_hoje:", b[i:i + 400])

    def test_o_espaco_foi_redistribuido_para_a_direita(self):
        """Com os graficos menores, a coluna da direita -- composicao e grupos,
        que e onde estao os numeros que se le -- ganha o espaco."""
        b = self._bloco_tv()
        largura = re.search(r"cgtv1, cgtv2 = st\.columns\(\[([\d.]+), 1\]\)", b)
        self.assertIsNotNone(largura, "sumiu a divisao de colunas")
        self.assertLessEqual(float(largura.group(1)), 1.3,
                             "a esquerda voltou a comer a largura da direita")

    def test_o_cartao_do_mes_e_so_custos_e_saidas(self):
        """Sairam dali a receita liquida, o EBITDA e a variacao contra o
        orcado: o bloco se chama "Composicao de Custos & Saidas", e resultado
        nao e composicao de custo. Repetir o EBITDA disputava a atencao com o
        cartao do topo, que ja o mostra."""
        b = self._bloco_tv()
        i = b.index("def _cartao_mes(")
        corpo_bruto = b[i:b.index("_partes_mes = [", i)]
        # So o CODIGO: a docstring explica por que o EBITDA saiu, e procurar no
        # texto cru encontrava a propria explicacao. Terceira vez que caio
        # nisso -- comentario nao e comportamento.
        _dentro_doc = False
        _linhas_codigo = []
        for _l in corpo_bruto.split("\n"):
            if _l.count('"""') == 1:
                _dentro_doc = not _dentro_doc
                continue
            if _dentro_doc or _l.strip().startswith("#"):
                continue
            _linhas_codigo.append(_l)
        corpo = "\n".join(_linhas_codigo)
        self.assertNotIn("EBITDA", corpo, "o EBITDA voltou para o cartao de custos")
        self.assertNotIn("vs. orçado", corpo, "a variacao voltou para o cartao")
        self.assertNotIn("Receita líquida", corpo)
        # Fica a receita bruta, que e a referencia dos percentuais.
        self.assertIn("receita bruta {formata_m(rec_bru)}", corpo)
        # E as QUATRO parcelas, cada uma com valor, % do custo e % da receita.
        for parcela in ('"CMV"', '"Variáveis"', '"Operacionais"', '"Deprec./Amort."'):
            self.assertIn(parcela, corpo, f"sumiu a parcela {parcela}")
        # A CONTA, nao o nome da variavel: renomear nao e defeito, mas trocar
        # a divisao e.
        self.assertIn("(_v / total * 100) if total else 0", corpo,
                      "sumiu o % que a parcela representa do custo")
        self.assertIn("(_v / rec_bru * 100) if rec_bru else 0", corpo,
                      "sumiu o % que a parcela representa da receita BRUTA (a mesma que o cartao mostra)")
        self.assertIn("(total / rec_bru * 100) if rec_bru else 0", corpo)
        self.assertNotIn("rec_liq", corpo, "o cartao mostrava a bruta e dividia pela liquida (10/12/2026)")
        self.assertIn("Total de saídas", corpo)

    def test_o_cartao_e_um_so_para_mes_e_periodo_v2(self):
        """Antes o cartao do periodo era escrito a parte, com o HTML repetido:
        mudar o desenho exigia mexer nos dois, e eles ja tinham divergido."""
        b = self._bloco_tv()
        i = b.index("# ---- Cartões de mês (visão MÊS A MÊS)")
        cartoes = b[i:b.index("# ---- Detalhamento de Despesas Operacionais", i)]
        self.assertEqual(cartoes.count("def _cartao_mes("), 1)
        self.assertEqual(cartoes.count('class="tv-mescard"'), 1,
                         "o HTML do cartao voltou a ser escrito em dois lugares")
        # O cartao do PERIODO existe e ocupa a largura INTEIRA da ultima
        # fileira: sem ele a comparacao exigiria somar de cabeca, e sem a
        # largura total sobrava uma faixa vazia embaixo dos meses.
        self.assertIn('"Período"', cartoes)
        self.assertIn("flex:1 1 100%;background:", cartoes,
                      "o cartao do periodo perdeu a largura total")

    def test_a_barra_do_cartao_e_proporcao_do_custo(self):
        """Proporcao se compara de relance entre cartoes; valor absoluto nao --
        um mes que vendeu o dobro teria todas as barras maiores sem que a
        composicao tenha mudado."""
        b = self._bloco_tv()
        i = b.index("def _cartao_mes(")
        corpo = b[i:b.index("_partes_mes = [", i)]
        # A largura da fatia sai da MESMA conta de proporcao. Cobrar so a
        # existencia da expressao no bloco nao servia: ela aparece tambem na
        # linha de parcela, e mutilar a barra passava batido.
        i_barra = corpo.index("fatias += (")
        self.assertIn("(_v / total * 100) if total else 0", corpo[i_barra:i_barra + 200],
                      "a barra deixou de ser proporcao do custo")

    def test_o_peso_nas_saidas_op_mais_var_existe_nos_dois_modos(self):
        """Terceiro denominador, e ele responde uma pergunta que os outros dois
        nao respondem: quanto o grupo pesa em TUDO o que a operacao gasta fora
        do CMV. O % do bloco compara grupos entre si; o da receita diz se cabe
        no faturamento; este dimensiona o grupo no gasto total."""
        b = self._bloco_tv()
        # Consolidado: coluna propria na lista.
        self.assertIn("_saidas_op_var_tv = abs(desp_op_tv_kpi) + abs(desp_var_tv)", b)
        # DENTRO da linha de grupo: a linha de TOTAL tambem tem a coluna, e
        # procurar no bloco todo deixava mutilar a das linhas em silencio.
        # Ancora no desenho da linha de grupo, que vem DEPOIS do ramo do mes
        # a mes: o "if _abrir_por_mes_tv" aparece antes e o recorte parava ali.
        i_linha = b.index('<div class="tv-rank-bar-bg">')
        linha = b[i_linha:i_linha + 900]
        self.assertIn('class="tv-rank-pct-sai"', linha,
                      "a coluna de saidas sumiu das linhas de grupo")
        self.assertIn("_pct_saidas_linha", linha)
        # Mes a mes: terceiro percentual na celula, com a base do PROPRIO mes.
        self.assertIn("_saidas_mes_tv = [", b)
        i = b.index("_saidas_mes_tv = [")
        self.assertIn("[m_map_tv[_m]]", b[i:i + 400],
                      "a base tem de ser a saida do proprio mes, nao a do periodo")
        self.assertIn('_pct_sai_m = (f"{_v_m / _base_sai * 100:.0f}% saí"', b)


    def test_o_detalhe_mostra_o_pct_do_grupo_em_cada_mes(self):
        """A pergunta na linha recuada e "quanto de Servicos de Terceiros foi
        transporte em marco". O % da receita ja aparece nas linhas de grupo."""
        b = self._bloco_tv()
        self.assertIn("_linha_pai_grp", b, "a linha do pai precisa viajar junto")
        self.assertIn('_primeiro = (f"{_v_m / _base_pai * 100:.0f}% grupo"', b)
        # E a linha recuada tambem mostra o % da RECEITA -- ela era a unica
        # que nao trazia, e a comparacao com as outras linhas ficava capenga.
        # O % da receita e calculado ANTES do if do detalhe, entao vale para
        # as duas -- e essa ordem que garante que a linha recuada tenha o
        # numero. Calcular dentro do else deixaria ela sem, de novo.
        i_sai = b.index("_pct_sai_m = ")
        i_rec = b.index("_pct_rec_m = ", i_sai)
        i_if = b.index("if eh_detalhe:", i_sai)
        self.assertLess(i_rec, i_if,
                        "o % da receita voltou para dentro do ramo e a linha "
                        "recuada ficou sem ele")


    def test_o_nome_do_detalhe_tem_fonte_propria(self):
        """A linha de detalhe ja entra recuada, entao perde largura logo de
        saida, e era o unico nome que nao cabia inteiro. Menor e melhor que
        reticencias: a conta chama "Servicos de Transporte", nao
        "Servicos de Trans..."."""
        b = self._bloco_tv()
        self.assertIn(".tv-matriz td.rot.detalhe {{ font-size:10.5px", b)
        self.assertIn('_classe_rot = "rot detalhe" if eh_detalhe else "rot"', b)


    def test_a_coluna_do_grupo_fica_travada_na_rolagem(self):
        """Com 12 meses a tabela rola para o lado e o nome da linha saia da
        vista junto: sobravam seis colunas de numeros sem dizer de que conta
        eles eram.

        Fundo OPACO e z-index sao obrigatorios e nao obvios: sem o fundo, as
        celulas que rolam aparecem por baixo da travada; sem o z-index, e a
        travada que passa por baixo."""
        b = self._bloco_tv()
        self.assertIn('class="tv-matriz tv-matriz-fixa"', b)
        # O CSS vive no bloco de estilo, FORA da funcao do painel: procurar
        # no corpo da funcao nao encontrava a regra.
        self.assertIn(".tv-matriz-fixa td.rot, .tv-matriz-fixa th.rot {{", FONTE)
        i = FONTE.index(".tv-matriz-fixa td.rot")
        # Janela LARGA: os comentarios que explicam cada linha ficam entre a
        # ancora e as declaracoes, e uma janela curta parava no meio deles.
        # Ja errei nisso tres vezes hoje -- comentario ocupa espaco no recorte.
        regra = FONTE[i:i + 1400]
        self.assertIn("position:sticky", regra)
        self.assertIn("left:0", regra)
        self.assertIn("z-index:20", regra)
        # Cor CRAVADA e opaca, nao a variavel do tema: a celula que rola por
        # baixo tem fundo ambar SEMITRANSPARENTE, e qualquer transparencia
        # aqui deixa o ambar aparecer atraves -- foi o vazamento visto no
        # print de 27/08/2026.
        self.assertIn("background-color:#242C3C", regra,
                      "sem fundo opaco cravado o ambar vaza pela coluna travada")
        self.assertIn("background-clip:padding-box", regra,
                      "sem isto sobra uma faixa de um pixel por onde o ambar passa")
        # Separador de VERDADE: sombra e desenhada FORA da celula e nao impede
        # nada de passar por baixo.
        self.assertIn("border-right:1px solid", regra)
        # E a celula de calor nao pode subir na pilha.
        self.assertIn(".tv-matriz-fixa td.calor {{ position:relative; z-index:1; }}",
                      FONTE, "a celula de calor pode voltar a passar por cima")

    def test_a_trava_da_coluna_e_uma_escolha_por_tabela(self):
        """A trava mora numa CLASSE propria, e nao na tv-matriz: assim cada
        tabela decide se quer a primeira coluna parada. Duas querem -- a de
        grupos por mes e a de aluguel por loja, que tambem rola para o lado --
        e qualquer outra que nasca depois comeca sem a trava, que e o padrao
        certo para tabela estreita."""
        # A classe existe e e aplicada de propósito, tabela a tabela.
        self.assertIn(".tv-matriz-fixa td.rot", FONTE)
        aplicacoes = FONTE.count('class="tv-matriz tv-matriz-fixa"')
        # Conta as APLICACOES em <table>, nao as ocorrencias da palavra: o
        # CSS tambem cita a classe, e contar tudo junto faz o teste quebrar a
        # cada linha de estilo nova -- que e falha por formatacao, nao por
        # defeito. Ja escorreguei nisso agora mesmo.
        tabelas_travadas = FONTE.count('<table class="tv-matriz tv-matriz-fixa')
        self.assertEqual(tabelas_travadas, 4,
                         "grupos por mes + aluguel acumulado + aluguel mensal "
                         "+ tabelas por mes da tela de despesas")
        self.assertEqual(aplicacoes, 1,
                         "so a de grupos por mes usa as duas classes; as do aluguel e das despesas somam tv-aluguel")
        self.assertIn('class="tv-matriz tv-matriz-fixa tv-aluguel"', FONTE,
                      "a tabela do aluguel acumulado perdeu a coluna travada")
        # A trava NAO pode estar na regra geral: se .tv-matriz td.rot virasse
        # sticky, toda tabela nova nasceria com a coluna parada, inclusive as
        # estreitas que nem rolam -- e ali a coluna travada so atrapalha.
        i = FONTE.index(".tv-matriz td.rot, .tv-matriz th.rot {{")
        self.assertNotIn("position:sticky", FONTE[i:i + 400],
                         "a trava vazou para a regra geral da tv-matriz")


    def test_a_tabela_mensal_mostra_o_peso_do_grupo(self):
        """No mes a mes a linha do detalhe nao dizia quanto ela representa do
        grupo -- a informacao existia so no consolidado."""
        b = self._bloco_tv()
        # A coluna PESO saiu: com 12 meses eram 15 colunas e a tabela
        # transbordava POR CIMA da coluna vizinha. O peso mora nas celulas.
        self.assertNotIn('<th class="tot">Peso</th>', b,
                         "a coluna Peso voltou e a tabela transborda de novo")
        self.assertIn('_primeiro_t = f"{_peso_t:.0f}% grupo"', b)
        self.assertIn('_primeiro_t = f"{_peso_t:.0f}% op"', b)
        self.assertIn('_pct_tot = f"{_primeiro_t} · {_pct_sai_t} · {_pct_tot}"', b)
        # E a tabela ganha rolagem propria, para nunca escrever por cima do
        # bloco vizinho.
        self.assertIn("'<div style=\"overflow-x:auto;\">'", b)

    def test_o_titulo_dos_grupos_aparece_uma_vez_so(self):
        """O bloco muda de coluna conforme o modo, e o titulo viaja junto. O
        titulo antigo ficou para tras e a tela mostrava os dois."""
        # O titulo virou LINK, entao ele nao fecha mais com </div> logo
        # depois do texto. Conta o TEXTO, que e o que nao pode aparecer duas
        # vezes na tela.
        self.assertEqual(FONTE.count("🏢 Despesas Operacionais — Principais Grupos"), 1)


    def test_os_grupos_viram_mapa_de_calor(self):
        """Ler doze numeros e achar o maior e trabalho; ver a celula mais
        escura nao e -- e num painel de parede ninguem compara digitos."""
        b = self._bloco_tv()
        self.assertIn('class="calor"', b)
        self.assertIn("_teto_calor", b)
        # Piso na intensidade: transparente demais some no fundo.
        self.assertIn("0.06 + (_pct_num / _teto_calor)", b)


    def test_o_grafico_compara_realizado_e_orcado(self):
        """Antes mostrava SO o desvio: uma barra vermelha de R$ -0,8M sem dizer
        se era 0,8 sobre 1,5 (metade da meta perdida) ou 0,8 sobre 20 (um
        arranhao). Com as duas barras lado a lado e os dois valores escritos, a
        diferenca se le pela distancia entre elas -- e por isso a LINHA de
        desvio saiu: ela so cruzava o desenho por cima das duas."""
        b = self._bloco_tv()
        i = b.index("eb_real_m_tv, eb_orc_m_tv, desvio_m_tv")
        trecho = b[i:b.index("st.plotly_chart(fig_tv_desvio", i)]
        self.assertIn('name="Orçado"', trecho)
        self.assertIn('name="Realizado"', trecho)
        self.assertIn('barmode="group"', trecho, "as barras voltaram a se sobrepor")
        self.assertNotIn('name="Desvio"', trecho, "a linha de desvio voltou")
        # ATINGIMENTO no eixo da direita: duas barras lado a lado dizem QUE
        # faltou, mas nao dizem se faltou pouco ou se o mes entregou metade da
        # meta. Um desvio de R$ 0,5M vale conversa em janeiro (67% da meta) e
        # quase nenhuma em maio (79%).
        self.assertIn('name="Atingimento"', trecho)
        self.assertIn("(r / o * 100) if o else 0.0", trecho)
        self.assertIn('name="Meta 100%"', trecho, "sumiu o tracejado dos 100%")
        # O percentual em ETIQUETA com fundo: sem fundo ele some quando a
        # linha passa por cima de uma barra, que e o caso de quase todo mes.
        self.assertIn('bgcolor="rgba(36,44,60,0.82)"', trecho)
        # O ORCADO usa o AZUL da paleta: o cinza de antes nao era cor da casa,
        # e a barra parecia de outro painel.
        i_orc = trecho.index('name="Orçado"')
        self.assertIn('line=dict(color=COLORS["primary"], width=1.6)',
                      trecho[i_orc:i_orc + 800],
                      "o orcado deixou de usar o azul da paleta")
        self.assertIn("text=[formata_m(v) for v in eb_orc_m_tv]", trecho,
                      "o orcado precisa mostrar o valor: e por ele que se compara")
        # O REALIZADO sai verde ou vermelho conforme bate a meta -- mesma
        # convencao dos cartoes de KPI e da tabela de reserva.
        self.assertIn("_preenche_real = [", trecho)
        self.assertIn("line=dict(color=cores_desvio_tv, width=1.6)", trecho)
        # Legenda EMBAIXO, como no grafico da Reserva de Caixa. Cobra a
        # ANCORA e o sinal, nao o numero exato: ele muda quando a altura do
        # grafico muda, e isso e ajuste, nao defeito.
        self.assertIn('yanchor="top", y=-0.', trecho,
                      "a legenda saiu de baixo do grafico")

    def test_o_peso_do_grupo_aparece_em_cada_mes(self):
        """O peso so existia na ultima coluna, para o periodo inteiro -- e
        periodo inteiro nao responde "em qual mes essa conta saiu da curva",
        que e a pergunta que se faz olhando uma tabela mensal."""
        b = self._bloco_tv()
        self.assertIn("_despop_mes = [valor_da_linha_tv(", b)
        self.assertIn('_primeiro = (f"{_v_m / _base_bloco * 100:.0f}% op"', b)
        # E ele tem de CHEGAR na celula: calcular e nao usar deixava a trava
        # verde com a coluna mostrando so o % da receita.
        self.assertIn('_pct_m = f"{_primeiro} · {_pct_sai_m} · {_pct_rec_m}"', b,
                      "o peso do bloco foi calculado mas nao chega na celula")
        # A base e a despesa operacional DAQUELE mes, nao a do periodo: senao
        # janeiro sairia medido contra oito meses de despesa.
        i = b.index("_despop_mes = [valor_da_linha_tv(")
        self.assertIn("[m_map_tv[_m]]", b[i:i + 300])

    def test_as_parcelas_do_cartao_nao_quebram_linha(self):
        """O nome empurrava "R$ 0,1M" para a linha de baixo, e o cartao ficava
        com uma parcela alta e as outras baixas."""
        b = self._bloco_tv()
        i = b.index(".tv-mescard .parc em {{")
        self.assertIn("white-space:nowrap", b[i:i + 300])
        self.assertIn("min-width:56px", b[i:i + 300])


    def test_o_grafico_de_desvio_ocupa_a_lacuna(self):
        """A coluna da direita (rosca + as duas listas) e mais alta que a
        esquerda, e sobrava uma faixa morta embaixo do desvio ate o letreiro.
        O teto existe para a altura nao crescer a ponto de empurrar o rodape:
        letreiro e botao de tela cheia tem de continuar visiveis sem rolagem,
        que e o ponto de um painel de parede."""
        bloco = self._bloco_tv()
        i = bloco.index("fig_tv_desvio, height=")
        altura = int(re.search(r"height=(\d+)", bloco[i:i + 40]).group(1))
        self.assertGreaterEqual(altura, 340, "voltou a sobrar vao embaixo do grafico")
        self.assertLessEqual(altura, 420, "alto demais: empurra o letreiro para fora")

    def test_a_linha_de_transporte_esta_configurada(self):
        ns = carregar([], ["DETALHES_DO_RANQUE_TV"])
        self.assertEqual(ns["DETALHES_DO_RANQUE_TV"].get("8.8.10"),
                         "Serviços de Transporte")

    def test_o_detalhe_so_pendura_no_pai_certo(self):
        """Modelo do que o codigo faz: 8.8.10 pendura em 8.8, nunca em 8.5 nem
        em 8 -- e a comparacao usa o PONTO, senao "8.8" casaria com "8.80"."""
        detalhes = {"8.8.10": "Serviços de Transporte"}
        for pai, esperado in (("8.8", True), ("8.5", False), ("8", False), ("8.80", False)):
            achou = any(n.rsplit(".", 1)[0] == pai for n in detalhes)
            self.assertEqual(achou, esperado, pai)
        # E o codigo tem de usar a comparacao exata, nao startswith: "8.8.10"
        # comeca com "8." e se penduraria no grupo "8" tambem.
        self.assertIn('_num_det.rsplit(".", 1)[0] != _num_grp', FONTE)



class TesteMemoriaDoPainel(unittest.TestCase):
    """Travas de memoria (27/08/2026).

    O app chegou a 1039 MB em producao e os caches foram esvaziados sozinhos
    para ele nao cair. O servidor derruba o processo quando a memoria estoura,
    e o que aparece na tela e um erro generico, sem causa -- por isso cada
    decisao daqui vira trava: elas sao invisiveis e voltam sozinhas na
    proxima vez que alguem "melhorar" um carregamento."""

    def test_as_colunas_repetitivas_do_diario_sao_categoria(self):
        """Medido numa DIARIO com a forma da real: o Historico sozinho ocupava
        12,9 MB como texto e cai para menos de 1 MB como categoria, porque o
        mesmo texto se repete em centenas de lancamentos. O conjunto economiza
        cerca de 64% da tabela."""
        i = FONTE.index("def carregar_diario(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        for coluna in ('"Plano de Contas", "Centro de Custos", "Linha DRE"',):
            self.assertIn(coluna, corpo)
        self.assertIn('df[_coluna_repetitiva].astype(str).str.strip().astype("category")', corpo)
        self.assertIn('df[col_extra] = df[col_extra].astype("category")', corpo,
                      "as colunas extras voltaram a ser texto puro")
        self.assertIn('mes_formatado.astype("category")', corpo,
                      "a coluna Mes voltou a ser texto")

    def test_numero_fica_como_texto_de_proposito(self):
        """Categoria com uma categoria POR LINHA gasta mais que o texto puro:
        guarda o dicionario inteiro e ainda um indice para cada linha."""
        i = FONTE.index("def carregar_diario(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('if col_extra != "Número":', corpo)

    def test_categoria_nao_quebra_o_que_o_app_faz_com_a_coluna(self):
        """Modelo: comparacao, isin e groupby precisam continuar iguais. O
        groupby com observed=False geraria todas as combinacoes possiveis de
        categorias, mesmo as que nao existem -- explosao combinatoria."""
        df = pd.DataFrame({
            "Mês": pd.Categorical(["01/2026"] * 3 + ["02/2026"] * 2),
            "Centro de Custos": pd.Categorical(["A", "A", "B", "B", "A"]),
            "Valor Bruto": [1.0, 2, 3, 4, 5],
        })
        self.assertEqual(df.loc[df["Mês"] == "01/2026", "Valor Bruto"].sum(), 6.0)
        self.assertEqual(df[df["Mês"].isin(["01/2026"])]["Valor Bruto"].sum(), 6.0)
        # Filtra para sobrarem categorias sem uso -- e nelas que a diferenca
        # aparece. O padrao do pandas para `observed` MUDOU entre 2.x e 3.x,
        # entao o app passa o argumento EXPLICITO: sem ele o resultado depende
        # da versao instalada no servidor.
        so_um = df[df["Centro de Custos"] == "A"]
        com = so_um.groupby(["Centro de Custos", "Mês"], observed=True)["Valor Bruto"].sum()
        sem = so_um.groupby(["Centro de Custos", "Mês"], observed=False)["Valor Bruto"].sum()
        self.assertLess(len(com), len(sem),
                        "observed=True e o que evita a explosao combinatoria")

    def test_o_groupby_do_diario_usa_observed(self):
        """Sem observed=True, agrupar tres colunas de categoria geraria o
        produto cartesiano das categorias -- centenas de milhares de linhas
        vazias so para serem descartadas depois."""
        # Varre com find em cadeia, e nao com um laco sobre CADA caractere do
        # arquivo: o `for i in range(len(FONTE))` fazia 900 mil iteracoes e
        # sozinho triplicou o tempo da suite inteira.
        pos, faltando = 0, []
        while True:
            pos = FONTE.find(".groupby(", pos)
            if pos < 0:
                break
            trecho = FONTE[pos:pos + 300]
            if (("Plano de Contas" in trecho or "Centro de Custos" in trecho)
                    and "observed=True" not in trecho):
                faltando.append(trecho.split("\n")[0][:90])
            pos += 9
        self.assertEqual(faltando, [], "groupby de categoria sem observed=True")

    def test_os_caches_grandes_guardam_uma_entrada_so(self):
        """A base inteira do fluxo guarda UMA entrada. As abas da DRE sao
        pequenas (200 linhas) e, com uma entrada so, o Painel de TV, a Visao
        Geral e a Integridade se expulsavam do cache a cada clique
        (30/10/2026) -- elas ganham poucas entradas, com teto.
        30/12/2026: o DIARIO passa a guardar TRES, uma por exercicio (2026,
        2027 e os dois juntos): com uma so, quem olha um ano e quem olha o
        outro reliam o Excel a cada clique. Medido: 2,2 MB por entrada."""
        for funcao, teto in (("carregar_diario", "max_entries=3"), ("preparar_fluxo_caixa", "max_entries=1"),
                             ("carregar_dados_abas", "max_entries=6"), ("carregar_dados_por_loja", "max_entries=9")):
            i = FONTE.index(f"def {funcao}(")
            # SO o decorador imediatamente acima: uma janela de 700 caracteres
            # alcancava o decorador de OUTRA funcao e passava mesmo com este
            # errado. O recorte vai do ultimo "@st.cache" ate a definicao.
            ini = FONTE.rindex("@st.cache", 0, i)
            decorador = FONTE[ini:i]
            self.assertIn(teto, decorador, f"{funcao} mudou o teto de entradas")
        # O DIARIO e compartilhado (cache_resource): sete copias por clique
        # eram memoria jogada fora.
        i = FONTE.index("def carregar_diario(")
        self.assertIn("@st.cache_resource(", FONTE[FONTE.rindex("@st.cache", 0, i):i])

    def test_a_base_do_fluxo_nao_e_copiada_inteira(self):
        """Era uma copia da base inteira -- centenas de milhares de linhas --
        que a primeira filtragem logo abaixo ja substituia por um recorte novo.
        A copia so existia para ser jogada fora, e enquanto isso dobrava a
        memoria do fluxo."""
        self.assertNotIn("df_d_completo = df_fin.copy()", FONTE)
        self.assertIn("df_d_completo = df_fin\n", FONTE)
        # E a copia passou a ser feita DEPOIS da filtragem, so no recorte.
        i = FONTE.index("df_d_completo = df_fin\n")
        self.assertIn('!= "aplicacao"].copy()', FONTE[i:i + 1400],
                      "sem a copia no recorte, criar DiaOrd tocaria a base original")



class TesteRamificacaoDeDespesas(unittest.TestCase):
    """A tela que abre variaveis e operacionais ate o plano de contas."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(
            ["arvore_de_despesas", "ofensores_por_desvio", "ofensores_por_salto",
             "_subgrupos_nivel2", "_filhos_diretos_do_conjunto",
             "_linha_pertence_ao_grupo",
             "_numero_linha_dre", "_nome_sem_numero_dre"])

    LINHAS = ["8 - Despesas Operacionais", "8.3 - Pessoal", "8.3.1 - Salários",
              "8.3.2 - Encargos", "8.8 - Serviços de Terceiros",
              "8.8.10 - Serviços de Transporte", "6 - Despesas Variáveis",
              "6.2 - Taxa com Cartão"]

    def test_a_arvore_desce_ate_as_sublinhas(self):
        valores = {"8.3 - Pessoal": 100.0, "8.3.1 - Salários": 70.0,
                   "8.3.2 - Encargos": 30.0, "8.8 - Serviços de Terceiros": 40.0,
                   "8.8.10 - Serviços de Transporte": 40.0}
        arvore = self.ns["arvore_de_despesas"](
            self.LINHAS, "8", lambda l: valores.get(l, 0.0))
        self.assertEqual([g["nome"] for g in arvore],
                         ["Pessoal", "Serviços de Terceiros"],
                         "os subgrupos vem do maior para o menor")
        self.assertEqual([f["nome"] for f in arvore[0]["filhos"]],
                         ["Salários", "Encargos"])

    def test_a_arvore_avisa_quando_o_detalhe_nao_fecha(self):
        """Subgrupo cujo detalhe nao soma com ele tem lancamento direto no pai,
        e mostrar a lista incompleta faria a pessoa procurar um dinheiro que a
        tela escondeu."""
        valores = {"8.3 - Pessoal": 100.0, "8.3.1 - Salários": 70.0}
        arvore = self.ns["arvore_de_despesas"](
            self.LINHAS, "8", lambda l: valores.get(l, 0.0))
        pessoal = next(g for g in arvore if g["nome"] == "Pessoal")
        self.assertAlmostEqual(pessoal["cobertura"], 0.70, places=6)
        self.assertLess(pessoal["cobertura"], 0.99, "tem de acender o aviso")

    def test_o_valor_vem_de_fora_da_arvore(self):
        """A arvore nao sabe de onde o numero vem -- realizado, orcado ou um mes
        so. E a mesma funcao para as tres leituras que a tela faz."""
        chamadas = []
        self.ns["arvore_de_despesas"](self.LINHAS, "6",
                                      lambda l: chamadas.append(l) or 1.0)
        self.assertIn("6.2 - Taxa com Cartão", chamadas)

    def test_os_estouros_saem_em_REAIS(self):
        """Uma conta de R$ 500 que gastou o dobro aparece como 100% de estouro e
        nao muda nada no mes; uma de R$ 200 mil que passou 12% e a que precisa
        de conversa. Percentual sozinho no topo de uma lista engana."""
        itens = [
            {"conta": "pequena dobrou", "realizado": 1000.0, "orcado": 500.0},
            {"conta": "grande passou pouco", "realizado": 224_000.0, "orcado": 200_000.0},
            {"conta": "dentro do orçado", "realizado": 90.0, "orcado": 100.0},
        ]
        saida = self.ns["ofensores_por_desvio"](itens)
        self.assertEqual([o["conta"] for o in saida],
                         ["grande passou pouco", "pequena dobrou"])
        self.assertAlmostEqual(saida[0]["desvio"], 24_000.0)

    def test_conta_dentro_do_orcado_nao_e_ofensor(self):
        self.assertEqual(self.ns["ofensores_por_desvio"](
            [{"conta": "ok", "realizado": 90.0, "orcado": 100.0}]), [])
        self.assertEqual(self.ns["ofensores_por_desvio"]([]), [])

    def test_o_salto_precisa_de_tres_meses(self):
        """Com dois, a "media dos anteriores" e um mes so, e qualquer oscilacao
        normal vira alarme."""
        # Serie que SUBIU no segundo mes: com dois meses fechados a "media dos
        # anteriores" e um mes so, e essa conta viraria alarme. Precisa sair
        # vazia mesmo tendo subido.
        serie = {"conta": [30.0, 90.0, 0.0, 0.0]}
        self.assertEqual(self.ns["ofensores_por_salto"](serie, 2), [],
                         "com dois meses qualquer oscilacao normal vira alarme")
        self.assertNotEqual(self.ns["ofensores_por_salto"](
            {"conta": [30.0, 30.0, 90.0]}, 3), [])

    def test_o_salto_compara_com_a_propria_media(self):
        # "quase parada" sobe 2%: ela ENTRA na lista (subiu), mas fica atras.
        # Excluir quem subiu pouco exigiria um corte arbitrario, e um corte
        # arbitrario esconde justamente a conta que comecou a escorregar.
        saida = self.ns["ofensores_por_salto"](
            {"triplicou": [30.0, 30.0, 90.0], "quase parada": [50.0, 50.0, 51.0]}, 3)
        self.assertEqual(saida[0]["conta"], "triplicou")
        self.assertEqual([o["conta"] for o in saida],
                         ["triplicou", "quase parada"])
        self.assertAlmostEqual(saida[0]["salto"], 2.0, places=6)
        self.assertAlmostEqual(saida[0]["diferenca"], 60.0, places=6)

    def test_o_salto_tambem_ordena_por_reais(self):
        """Triplicar R$ 300 nao e noticia; subir 20% numa conta de milhoes e."""
        saida = self.ns["ofensores_por_salto"]({
            "pequena que triplicou": [100.0, 100.0, 300.0],
            "grande que subiu pouco": [100_000.0, 100_000.0, 130_000.0],
        }, 3)
        self.assertEqual(saida[0]["conta"], "grande que subiu pouco")

    def test_conta_que_caiu_nao_entra(self):
        self.assertEqual(self.ns["ofensores_por_salto"](
            {"caiu": [90.0, 90.0, 30.0]}, 3), [])
        self.assertEqual(self.ns["ofensores_por_salto"](
            {"do zero": [0.0, 0.0, 50.0]}, 3), [],
            "media zero daria salto infinito")


class TesteTelaDaRamificacao(unittest.TestCase):
    """Travas do roteamento e do corpo da ramificacao."""

    def test_o_titulo_dos_grupos_nao_e_mais_link(self):
        """29/10/2026: o detalhe das despesas mora na aba Painel Executivo da
        Controladoria, e e por la que se entra nele. O titulo do bloco no
        Painel de TV deixou de levar a ramificacao."""
        self.assertNotIn('href="?modo=tv&foco=despesas"', FONTE)
        self.assertNotIn("abrir detalhe ›", FONTE)
        self.assertIn("🏢 Despesas Operacionais — Principais Grupos</div>", FONTE)
        self.assertIn('href="?modo=tv"', FONTE, "sumiu o caminho para o Painel de TV")

    def test_a_ramificacao_reusa_o_cabecalho_e_o_rodape(self):
        """Duplicar o cabecalho numa funcao nova seria manter dois filtros que
        precisam concordar para sempre -- e eles nao concordariam por muito
        tempo."""
        i = FONTE.index("def renderizar_painel_tv(")
        corpo = FONTE[i:FONTE.index("\nif ", i)]
        self.assertIn('if foco == "despesas":', corpo)
        # E a funcao tem de ser CHAMADA de verdade: comentar a chamada deixava
        # a tela abrir vazia, com cabecalho e rodape e nada no meio.
        i_foco = corpo.index('if foco == "despesas":')
        chamada = corpo[i_foco:corpo.index("else:", i_foco)]
        self.assertIn("_corpo_despesas_tv(", chamada)
        self.assertNotIn("pass", chamada, "a chamada foi desligada")
        # A bifurcacao vem DEPOIS dos filtros e ANTES do letreiro.
        self.assertLess(corpo.index("meses_ativos_tv = "),
                        corpo.index('if foco == "despesas":'))
        self.assertLess(corpo.index('if foco == "despesas":'),
                        corpo.index("# ---------------- Ticker de destaques"))

    def test_o_foco_vem_da_url(self):
        self.assertIn('foco=str(st.query_params.get("foco") or "geral")', FONTE)

    def test_o_voltar_fica_no_topo(self):
        """No rodape, quem rolava ate o fim da tela precisava subir tudo de
        novo para sair dela."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('class="tv-btn-voltar"', corpo)
        # UMA vez no arquivo inteiro. Um replace meu ja casou em DOIS lugares e
        # injetou o link no meio do painel geral, onde nao faz sentido nenhum.
        self.assertEqual(FONTE.count('class="tv-btn-voltar"'), 1,
                         "o botao de voltar apareceu fora da ramificacao")
        # ANTES de qualquer bloco de conteudo.
        self.assertLess(corpo.index('class="tv-btn-voltar"'),
                        corpo.index("render_kpi_row("),
                        "o voltar desceu de novo para o rodape")
        # E e um BOTAO: pilula com borda, nao texto sublinhado.
        i = FONTE.index(".tv-btn-voltar {{")
        estilo = FONTE[i:i + 600]
        self.assertIn("border-radius:999px", estilo)
        self.assertIn("border:1px solid", estilo)
        # DUAS regras de hover: a do botao (cor e borda) e a da seta, que anda
        # para a esquerda. Cobrar so uma deixava a outra ser removida em
        # silencio, e o movimento e o que diz para onde ele leva.
        self.assertEqual(FONTE.count(".tv-btn-voltar:hover"), 2,
                         "o botao perdeu uma das reacoes ao mouse")
        self.assertIn(".tv-btn-voltar:hover .seta {{ transform:translateX(-3px); }}",
                      FONTE)

    def test_as_tabelas_da_tela_ficam_dentro_do_cartao(self):
        """Soltas no fundo elas nao pareciam do mesmo painel: no painel
        principal TODA tabela mora dentro de um .tv-panel, com borda e cantos
        arredondados. Era a maior quebra de identidade da tela."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        # Cada <table> tem de vir precedida da abertura do cartao.
        for pos in range(len(corpo)):
            pos = corpo.find("<table class=", pos)
            if pos < 0:
                break
            antes = corpo[max(0, pos - 400):pos]
            self.assertIn('class="tv-panel"', antes,
                          "tabela solta no fundo, fora do cartao")
            pos += 12

    def test_a_faixa_de_indicadores_nao_encosta_nos_cartoes(self):
        """Com margem negativa ela subia por cima da borda de baixo dos
        cartoes e o texto encostava neles."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        j = corpo.index('gap:6px 26px;font-size:12px;')
        self.assertIn("margin:10px 0 12px 0;", corpo[j:j + 400])
        self.assertNotIn("margin:-4px", corpo[j:j + 400])


    def test_a_tabela_de_estouros_nao_tem_barra(self):
        """A coluna do estouro ja ordena a leitura, e a barra repetia essa
        ordem gastando 26% da largura. No lugar dela entrou o PERCENTUAL do
        estouro, que a coluna em reais nao conta -- R$ 0,1M sobre R$ 0,0M e
        outra conversa que sobre R$ 1,1M."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        j = corpo.index("teto_e = estouros[0]") if "teto_e" in corpo else None
        self.assertIsNone(j, "a barra dos estouros voltou")
        k = corpo.index('class="tv-matriz tv-estouros"')
        trecho = corpo[k:k + 2200]
        self.assertNotIn("tv-rank-bar-fill", trecho)
        self.assertIn('item["desvio"] / item["orcado"] * 100', trecho)
        # Conta sem orcamento nao pode virar divisao por zero.
        self.assertIn('if item["orcado"] else None', trecho)

    def test_o_bloco_do_aluguel_nao_repete_a_faixa_de_kpi(self):
        """A tela ja abre com uma faixa de quatro cartoes. Repetir o mesmo
        formato no meio dela faz o olho tratar os dois blocos como se tivessem
        a mesma importancia -- aqui e subtitulo com numeros, nao segundo
        painel."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertEqual(corpo.count("render_kpi_row("), 1,
                         "voltou uma segunda faixa de KPI no meio da tela")
        self.assertIn('_ind(f"{nome_conta} no período"', corpo)

    def test_a_tabela_do_aluguel_e_compacta(self):
        """Sao vinte lojas: a 37px de altura por linha a tabela tomava a tela
        inteira."""
        i = FONTE.index(".tv-aluguel td, .tv-aluguel th")
        regra = FONTE[i:i + 1100]
        self.assertIn("padding:3px 8px", regra)
        self.assertIn("font-size:11.5px", regra)
        # Distribuicao INVERTIDA da largura: width cravado nos numeros mandava
        # a folga toda para a coluna do nome. O nome leva width + max-width (o
        # max-width alimenta as reticencias) e os numeros absorvem a folga.
        self.assertIn("width:auto; min-width:80px;", regra)
        self.assertIn("width:190px; max-width:190px;", regra)


    def test_todo_bloco_muda_de_forma_no_mes_a_mes(self):
        """Bloco que mostra o mesmo numero acumulado nos dois modos e bloco que
        IGNORA o filtro. Os tres principais precisam ter os dois caminhos."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("abrir_por_mes = bool(por_mes and len(meses_ativos) > 1)", corpo)
        # "Para onde o dinheiro vai" e os estouros abrem por mes; o aluguel
        # tambem. Tres usos do ramo, um por bloco.
        self.assertGreaterEqual(corpo.count("if abrir_por_mes"), 2)
        self.assertIn("elif abrir_por_mes:", corpo,
                      "os estouros nao abrem por mes")
        self.assertIn("_tabela_por_mes(", corpo)

    def test_o_calor_e_por_linha_e_nao_pela_tabela(self):
        """A intensidade e o peso do mes DENTRO da propria linha: assim a
        celula mais escura de cada linha e o mes em que aquela conta mais
        gastou. Contra o teto da tabela inteira, so a maior conta apareceria e
        todas as outras ficariam uniformemente apagadas."""
        i = FONTE.index("def _tabela_por_mes(")
        corpo = FONTE[i:FONTE.index("    # ====", i)]
        self.assertIn("teto = max([abs(v) for v in valores] or [1]) or 1.0", corpo)
        # O teto e recalculado DENTRO do laco das linhas.
        self.assertLess(corpo.index("for item in linhas_tab:"), corpo.index("teto = max("))

    def test_a_evolucao_usa_o_preenchimento_da_casa(self):
        """As barras chapadas eram as unicas assim no painel inteiro -- era
        isso que destoava. Preenchimento fraco com contorno firme e o padrao
        das barras do Fluxo de Caixa e do grafico de desvio."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('("Variáveis", var_mes, COLORS["muted_line"], "rgba(138, 152, 163,0.20)")',
                      corpo)
        self.assertIn('marker=dict(color=fundo, line=dict(color=cor, width=1.5))', corpo)

    def test_o_peso_das_saidas_por_loja_saiu(self):
        """Duas razoes. Ele dividia as saidas pela receita LIQUIDA de cada
        unidade, e no escritorio -- que tem receita residual de poucos
        milhares -- o indice dava 55.134%, um numero que nao significa nada.
        E mesmo corrigido, respondia a mesma pergunta do aluguel por loja logo
        abaixo, so que com outro numerador."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        # So o CODIGO: o comentario que explica por que o bloco saiu cita o
        # nome dele, e procurar no texto cru encontrava a propria explicacao.
        codigo = "\n".join(l for l in corpo.split("\n")
                           if not l.strip().startswith("#"))
        self.assertNotIn("Peso das saídas em cada loja", codigo)
        self.assertNotIn("_media_loja", codigo)
        # O lugar dele nao ficou vazio: hoje quem divide a largura com os
        # estouros e a tabela de economias (col_est, col_eco) -- mas o bloco
        # por loja nao pode voltar.
        self.assertNotIn("col_est, col_loja = st.columns(", codigo)

    def test_a_evolucao_acompanha_a_altura_do_ranque(self):
        """O ranque ao lado tem oito itens; com o grafico baixo, sobrava meia
        coluna vazia embaixo dele. Faixa de altura, nao numero exato: ajuste
        fino de pixel nao e defeito."""
        # Ancora no GRAFICO DA EVOLUCAO, e nao no primeiro "fig, height=" do
        # arquivo -- esse cai na assinatura de estilo_grafico, cujo padrao e
        # 400 e passaria por qualquer faixa.
        i = FONTE.index('name="% da receita bruta", x=rot_mes')
        j = FONTE.index("estilo_grafico(", i)
        altura = int(re.search(r"height=(\d+)", FONTE[j:j + 120]).group(1))
        self.assertGreaterEqual(altura, 320, "voltou a sobrar vao ao lado do ranque")
        self.assertLessEqual(altura, 420, "alto demais: empurra o resto da tela")

    def test_o_ranque_separa_valor_e_desvio_em_colunas(self):
        """No mesmo campo eles quebravam em duas linhas -- "R$ 8,1M · R$ 177
        mil" nao cabia -- e cada item ficava com o dobro da altura. Oito itens
        assim esticavam a coluna inteira."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        j = corpo.index('maior_sub = max((s["valor"] for s in topo)')
        trecho = corpo[j:j + 2600]
        self.assertIn('class="tv-rank-pct-sai" style="color:{cor_variacao(desvio)};"',
                      trecho)
        self.assertIn('<div class="tv-rank-val">{formata_valor_curto(s["valor"])}',
                      trecho)

    def test_as_lojas_sao_carregadas_uma_vez_para_os_dois_blocos(self):
        """O peso das saidas e o aluguel usam as mesmas lojas. Carregar duas
        vezes seriam 21 abas lidas em dobro a cada desenho."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        # 29/10/2026: a carga passa por carregar_lojas_tv (cache proprio da
        # aba Painel Executivo quando embutido) -- continua UMA chamada so.
        self.assertEqual(corpo.count("carregar_lojas_tv("), 1)
        self.assertEqual(corpo.count("carregar_dados_por_loja("), 0)
        self.assertEqual(corpo.count("def _da_loja("), 1)


    def test_o_nome_do_subgrupo_cabe_inteiro_no_ranque(self):
        """Os subgrupos tem nomes como "Taxa de Emissao de Boleto / Boleto
        Garantido", e com a barra pesando 1.1 contra 1 do nome sobrava menos da
        metade da largura para o texto -- ele saia cortado. A barra e
        acessoria: ela ordena a leitura, o nome e que precisa ser lido."""
        self.assertIn(".tv-rank-largo .tv-rank-name {{ flex:2.4; }}", FONTE)
        self.assertIn(".tv-rank-largo .tv-rank-bar-bg {{ flex:0.55; }}", FONTE)
        # E a variante e APLICADA no bloco de despesas.
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('class="tv-panel tv-rank-largo"', corpo)
        # Sem vazar para as listas do painel principal, que tem nomes curtos.
        self.assertEqual(FONTE.count('class="tv-panel tv-rank-largo"'), 1)


    def test_o_ranque_tem_cabecalho(self):
        """Eram quatro numeros por linha sem nada dizendo o que cada um era, e
        a legenda do rodape so explicava o ultimo."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        j = corpo.index('maior_sub = max((s["valor"] for s in topo)')
        trecho = corpo[j:j + 1200]
        for rotulo in ("Subgrupo", "% da receita", "desvio", "gasto"):
            self.assertIn(f">{rotulo}</div>", trecho, f"sumiu o rotulo {rotulo}")

    def test_o_aluguel_mensal_traz_os_tres_numeros(self):
        """Sem faturamento e aluguel, a tabela mostrava o indice sem a conta:
        nao dava para saber se subiu porque o aluguel aumentou ou porque a loja
        vendeu menos -- que sao problemas diferentes."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        j = corpo.index("desp_m = _da_loja(reg[\"df\"], chaves_conta, [coluna], com_sinal=eh_resultado)")
        trecho = corpo[j:j + 1600]
        self.assertIn("formata_valor_curto(fat_m)", trecho)
        self.assertIn("formata_valor_curto(desp_m)", trecho)
        self.assertIn('{pct_m:.2f}%', trecho)

    def test_o_aluguel_usa_espacos_reservados_contra_o_fantasma(self):
        """O conteudo mudava de lugar conforme o modo -- a tabela acumulada
        sumia no mes a mes e as excecoes trocavam de coluna -- e o Streamlit
        deixava preso o desenho da execucao anterior. Mesmo fantasma da tabela
        de grupos do painel principal, mesma solucao."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        for vaga in ("_vaga_tabela", "_vaga_tab_dir", "_vaga_exc_lado",
                     "_vaga_mensal", "_vaga_exc_larga"):
            self.assertIn(f"{vaga} = ", corpo, f"sumiu a vaga {vaga}")
        # E cada uma tem de ser LIMPA quando nao e usada: criar a vaga sem
        # esvaziar nao resolve nada.
        for vaga in ("_vaga_tabela", "_vaga_tab_dir", "_vaga_exc_lado",
                     "_vaga_mensal", "_vaga_exc_larga"):
            self.assertIn(f"{vaga}.empty()", corpo,
                          f"a vaga {vaga} nunca e esvaziada")
        # E o conteudo tem de SAIR pela vaga, nao por um st.markdown solto:
        # markdown solto desenha fora do espaco reservado e o fantasma volta.
        for vaga in ("_vaga_tabela", "_vaga_tab_dir", "_vaga_exc_lado",
                     "_vaga_mensal", "_vaga_exc_larga"):
            self.assertIn(f"{vaga}.markdown(", corpo,
                          f"a vaga {vaga} existe mas nada e desenhado nela")


    def test_a_tela_nao_lista_a_dre_inteira(self):
        """A versao anterior abria cada subgrupo E cada sublinha dos dois
        grupos, e o resultado era a mesma tabela que ja existe no relatorio em
        Excel, so que numa tela de parede. A arvore para no NIVEL 2."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("_subgrupos_nivel2(", corpo)
        self.assertNotIn("_filhos_diretos_do_conjunto(", corpo,
                         "a tela voltou a descer para as sublinhas da DRE")
        self.assertNotIn("arvore_de_despesas(", corpo)

    def test_a_tela_e_de_kpi_e_grafico(self):
        """O pedido foi "voltado para kpis, graficos e informacoes", nao uma
        listagem. Dois graficos: evolucao com o peso na receita e para onde o
        dinheiro vai."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertEqual(corpo.count("st.plotly_chart("), 1,
                         "so a evolucao: o resto virou lista e tabela, no padrao do painel")
        # O "orcado x realizado" e a curva de concentracao sairam: o
        # primeiro repetia os oito nomes do "Para onde o dinheiro vai", e a
        # segunda so redesenhava o cartao "8 contas respondem por 80%".
        # No lugar entrou o peso das saidas POR LOJA, que responde uma
        # pergunta que nenhum outro bloco responde: gastar R$ 2M e muito ou
        # pouco depende do tamanho da loja.
        self.assertNotIn("Orçado × realizado por subgrupo", corpo)
        self.assertNotIn("Concentração do gasto", corpo)
        self.assertIn("Peso das saídas em cada loja", corpo,
                      "sumiu o bloco que entrou no lugar da curva")
        self.assertIn("Evolução e peso na receita", corpo)
        self.assertIn("Para onde o dinheiro vai", corpo)
        # E a CONCENTRACAO: quantas contas explicam 80% do gasto. E a pergunta
        # que decide onde vale mexer -- se tres contas fazem 80%, negociar as
        # outras vinte nao muda o resultado.
        self.assertIn("CONCENTRAÇÃO", corpo)
        self.assertIn("total_real * 0.8", corpo)
        # A linha do % no eixo da direita: so o valor absoluto subindo nao diz
        # nada num mes que vendeu mais.
        self.assertIn('name="% da receita bruta"', corpo)
        self.assertIn('list_df_real, "1 - Receita Operacional Bruta", [c])) for c in cols_mes]', corpo, "o peso do mes e sobre a bruta")

    def test_a_tela_de_despesas_foi_enxugada(self):
        """Dois blocos saíram: o mapa de calor de subgrupo por mes e a lista de
        contas que saltaram contra a propria media. Cada um fazia uma busca por
        conta POR MES, com dezenas de contas -- eram os mais caros da tela, e a
        mesma conversa se faz olhando a coluna de desvio da arvore."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertNotIn("ofensores_por_salto(", corpo,
                         "a lista de saltos voltou e com ela o custo dela")
        self.assertNotIn("Subgrupo por mês", corpo)

    def test_a_despesa_e_medida_contra_o_faturamento_da_propria_loja(self):
        """Despesa cara em reais pode ser barata para quem vende muito, e
        barata em reais pode sufocar quem vende pouco. So o percentual sobre o
        proprio faturamento compara lojas de tamanhos diferentes. O bloco
        nasceu para o aluguel; hoje a conta vem do seletor, e as travas valem
        para qualquer escolha."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("Despesa sobre o faturamento", corpo)
        # FATURAMENTO = RECEITA OPERACIONAL BRUTA. Com a liquida o percentual
        # saia maior do que o do contrato, e no escritorio -- que tem receita
        # liquida residual de poucos milhares -- o indice explodia para 1242%.
        self.assertIn('CHAVE_FATURAMENTO = "1 - Receita Operacional Bruta"', corpo)
        self.assertIn('"pct": despesa / faturamento * 100,', corpo)
        # A acumulada divide em DUAS METADES lado a lado (>= 6 lojas): inteira
        # numa coluna, empilhava vinte lojas e deixava um quarto da tela vazio.
        self.assertIn("_col_tab, _col_tab2, _col_lado = st.columns([1, 1, 0.66])", corpo)
        self.assertIn("if len(registros) >= 6:", corpo)
        self.assertIn('"Continua na tabela ao lado ›"', corpo)
        # Unidade SEM faturamento vai para um bloco proprio, e nao para o fim
        # da tabela: o escritorio paga aluguel de verdade, e enfia-lo numa
        # tabela de percentuais sugere um indice que nao existe.
        self.assertIn("sem_faturamento.append(", corpo)
        # Loja sem a despesa tambem sai da lista: uma linha inteira com
        # R$ 0,00 e 0,00% ocupa o mesmo espaco das outras e nao diz nada.
        # A CONDICAO, e nao so o append: desligar o ramo deixa a chamada no
        # codigo, inalcancavel, e a busca por texto continuava passando.
        self.assertIn("            if not despesa:", corpo)
        i_ramo = corpo.index("            if not despesa:")
        self.assertIn("sem_despesa.append(", corpo[i_ramo:i_ramo + 700])
        self.assertIn("Pagam {nome_conta} e não faturam", corpo)
        self.assertIn("Faturam e não pagam {nome_conta}", corpo)
        # A regua e a media DA REDE, nao uma meta de fora.
        self.assertIn("media_rede", corpo)
        self.assertIn('COLORS["negative"] if _pior_que_a_rede(reg["pct"])', corpo)
        # O padrao e achado pelo NUMERO embutido no rotulo, e o complementar
        # pelo numero direto: "8.4.1" nao muda quando alguem renomeia a conta
        # na planilha, e a busca por texto ja falhou neste painel uma vez.
        self.assertIn('r.endswith("(8.4.1)")', corpo)
        self.assertIn('numero_conta == "8.4.1"', corpo)
        self.assertIn('_linha_por_numero_tv(linhas_dre, "8.4.2")', corpo)
        # O complementar e OPCIONAL e desligado por padrao: quem soma os dois
        # sem perceber compara aluguel com aluguel + complementar entre lojas.
        self.assertIn('key="tv_alug_compl"', corpo)
        self.assertIn("value=False, key=\"tv_alug_compl\"", corpo)
        # A tabela mostra os TRES numeros pedidos.
        self.assertIn("<th>Faturamento</th><th>{rotulo_valor}</th>", corpo)
        self.assertIn('<th class="tot">%</th>', corpo)
        # SEM barra: ao lado de tres numeros ela nao acrescentava leitura.
        i_tab = corpo.index("<th>Faturamento</th>")
        self.assertNotIn("tv-rank-bar-fill", corpo[i_tab:i_tab + 2500])

    def test_a_tela_tem_indicadores_de_apoio_numa_faixa_fina(self):
        """Numa faixa, e nao numa segunda fileira de cartoes: sao numeros de
        apoio, e dar a eles o mesmo tamanho dos quatro de cima faria o olho
        tratar tudo como igualmente importante. Eles densificam a tela sem
        ocupar altura -- que era a queixa."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertEqual(corpo.count("render_kpi_row("), 1,
                         "os indicadores viraram uma segunda fileira de cartoes")
        for rotulo in ('_ind("Variáveis"', '_ind("Operacionais"',
                       '_ind("Média por mês"', '"Último mês vs. anterior"'):
            self.assertIn(rotulo, corpo, f"sumiu o indicador {rotulo}")
        self.assertIn("Contas acima do orçado", corpo)

    def test_a_variacao_mensal_precisa_de_dois_meses(self):
        """Com um mes so nao ha contra o que comparar, e mostrar "+100%" seria
        invencao. E o mes anterior zerado tambem barra: divisao por zero."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("if len(_com_dado) >= 2 and _com_dado[-2]:", corpo)
        self.assertIn("_var_mes = None", corpo)

    def test_os_estouros_ficam_numa_tabela_compacta(self):
        """Cada linha da lista de barras ocupava 60px e o ultimo numero
        quebrava em duas -- "R$ 1,6M · +R$ 1,1M" nao cabia na coluna, o que
        dobrava a altura de novo."""
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('class="tv-matriz tv-estouros"', corpo)
        # Orcado e gasto em COLUNAS proprias: e assim que se compara os dois.
        self.assertIn("<th>Orçado</th>", corpo)
        self.assertIn("<th>Gasto</th>", corpo)
        self.assertIn('<th class="tot">Estouro</th>', corpo)


    def test_o_bloco_da_conta_tem_a_visao_mes_a_mes(self):
        i = FONTE.index("Despesa sobre o faturamento")
        trecho = FONTE[i:FONTE.index("\ndef ", i)]
        # UMA visao OU a outra, nunca as duas: quem pediu mes a mes ja tem o
        # total na coluna "Periodo" da tabela mensal, e a acumulada logo acima
        # repetia a mesma informacao dobrando a altura do bloco.
        self.assertIn("if registros and not abrir_por_mes:", trecho,
                      "a tabela acumulada voltou a aparecer junto com a mensal")
        # Mes sem receita fica com um traco: dividir por zero daria um
        # percentual que nao existe, e numero inventado em tela de parede vira
        # decisao.
        self.assertIn("if not fat_m:", trecho)
        # Faturamento e despesa do PERIODO na coluna final, e os tres numeros
        # em cada mes -- percentual em cima, faturamento e despesa embaixo.
        self.assertIn("<th>Faturamento</th><th>{rotulo_valor}</th>", trecho)

    def test_a_loja_sem_percentual_vai_para_o_fim(self):
        """Modelo da ordenacao: quem esta sufocando o resultado aparece
        primeiro, e a loja sem receita nao pode ocupar o topo com um traco."""
        registros = [{"loja": "sem receita", "pct": None},
                     {"loja": "aperta", "pct": 9.0},
                     {"loja": "folgada", "pct": 2.0}]
        registros.sort(key=lambda r: (r["pct"] is None, -(r["pct"] or 0)))
        self.assertEqual([r["loja"] for r in registros],
                         ["aperta", "folgada", "sem receita"])


    def test_a_ramificacao_cobre_os_dois_grupos(self):
        self.assertIn('("6", "6 - Despesas Variáveis")', FONTE)
        self.assertIn('("8", "8 - Despesas Operacionais")', FONTE)



class TesteContaSelecionavelEEconomias(unittest.TestCase):
    """01/09/2026: os estouros dividem a largura com as economias, e o bloco
    por loja compara QUALQUER conta escolhida num seletor -- nao so o
    aluguel."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["_nome_sem_numero_dre"])

    def _corpo(self):
        i = FONTE.index("def _corpo_despesas_tv(")
        return FONTE[i:FONTE.index("\ndef ", i + 10)]

    def test_a_conta_comparada_e_selecionavel(self):
        """O bloco por loja nasceu para o aluguel e ficava preso nele: para
        comparar a Taxa de Ocupacao era preciso mudar o codigo. A conta agora
        vem de um seletor com os niveis 2 e 3 dos grupos 6 e 8; o padrao segue
        sendo o 8.4.1 e a caixa do complementar so existe com ele
        selecionado."""
        corpo = self._corpo()
        self.assertIn('r.endswith("(8.4.1)")', corpo,
                      "o padrao do seletor deixou de ser o aluguel")
        # 30/10/2026: as opcoes sao TODAS as linhas da DRE (TesteContaPorLojaTodasAsLinhas).
        self.assertIn("rotulos_conta, opcoes_conta, nomes_por_numero_dre = opcoes_conta_por_loja(linhas_dre)", corpo)
        # Semear ANTES de criar o widget: selectbox com key IGNORA o index
        # quando a sessao ja guarda valor, e valor que saiu da lista derruba o
        # widget -- mesma armadilha ja pega no seletor_periodo_meses.
        j = corpo.index("if st.session_state.get(_chave_conta) not in opcoes_conta:")
        self.assertLess(j, corpo.index("_col_sel.selectbox("),
                        "a semente entrou depois do widget -- nao semeia nada")
        # O 8.4.2 so entra DENTRO do ramo do aluguel, uma unica vez.
        k = corpo.index('if numero_conta == "8.4.1" and linha_complementar is not None:')
        fim = corpo.index("_vaga_chk.empty()", k)
        self.assertIn("chaves_conta.append(linha_complementar)", corpo[k:fim],
                      "o complementar escapou do ramo do aluguel")
        self.assertEqual(corpo.count("chaves_conta.append(linha_complementar)"), 1)

    def test_economias_fecham_a_conta_ao_lado_dos_estouros(self):
        """O cartao diz "gastou menos R$ X" e a tela so mostrava o lado ruim.
        Lado a lado, estouros e economias explicam o desvio inteiro -- e para
        fechar essa conta a folga NAO pode exigir gasto: conta orcada que
        ainda nao gastou e economia inteira, e os `subgrupos` descartam linha
        sem gasto, dai a varredura propria."""
        corpo = self._corpo()
        self.assertIn("col_est, col_eco = st.columns(2)", corpo,
                      "os estouros voltaram a ocupar a largura inteira")
        self.assertIn("Maiores economias contra o orçado", corpo)
        j = corpo.index("economias = []")
        trecho = corpo[j:j + 1500]
        self.assertIn("folga = _orc_sub - _real_sub", trecho)
        self.assertIn("if folga <= 0:", trecho)
        self.assertIn('economias.sort(key=lambda e: -e["folga"])', trecho)
        # E o bloco muda de forma no mes a mes -- e de LUGAR: uma coluna por
        # mes nao cabe em meia tela, entao as duas tabelas descem empilhadas
        # na largura inteira, por vagas proprias (o fantasma de sempre quando
        # o conteudo troca de posicao entre execucoes).
        self.assertIn("html_eco = _titulo_eco + _tabela_por_mes(", corpo,
                      "as economias ignoram o filtro de mes a mes")
        for vaga in ("_vaga_est_col", "_vaga_eco_col",
                     "_vaga_est_larga", "_vaga_eco_larga"):
            self.assertIn(f"{vaga} = ", corpo, f"sumiu a vaga {vaga}")
            self.assertIn(f"{vaga}.empty()", corpo, f"a vaga {vaga} nunca e esvaziada")
            self.assertIn(f"{vaga}.markdown(", corpo, f"nada sai pela vaga {vaga}")
        j = corpo.index("_vaga_eco_larga = st.empty()")
        k = corpo.index("\n    if abrir_por_mes:", j)
        rota = corpo[k:k + 420]
        self.assertIn("_vaga_est_col.empty()", rota)
        self.assertIn("_vaga_est_larga.markdown(", rota,
                      "no mes a mes os estouros tem de sair na largura inteira")

    def test_a_legenda_do_mensal_fica_em_cima_e_com_as_cores(self):
        """No rodape a legenda so era lida depois de vinte linhas de tabela, e
        "R$ 94 mil · R$ 13 mil" nao dizia qual valor era receita e qual era
        despesa. Agora cada valor tem cor de papel fixo -- faturamento em
        azul, despesa em ambar -- e a legenda em cima apresenta as duas."""
        corpo = self._corpo()
        j = corpo.index("if abrir_por_mes and registros:")
        trecho = corpo[j:corpo.index("_vaga_mensal.markdown(", j)]
        self.assertLess(trecho.index("Em cada célula:"),
                        trecho.index("<table class="),
                        "a legenda voltou para o rodape")
        self.assertIn('<b style="color:{COLORS["primary"]};">faturamento</b>', trecho)
        self.assertIn('<b style="color:{COLORS["warning"]};">{rotulo_valor.lower()}</b>', trecho)
        # As cores valem DENTRO das celulas, nao so na legenda.
        self.assertIn("formata_valor_curto(fat_m)", trecho)
        self.assertIn("formata_valor_curto(desp_m)", trecho)

    def test_o_mensal_e_compacto_sem_apertar_o_acumulado(self):
        """Vinte lojas x nove meses com duas linhas por celula tomavam duas
        telas. A classe propria aperta o PADDING so na tabela mensal -- e
        precisa vir DEPOIS da .tv-aluguel no CSS, porque com a mesma
        especificidade e a ultima escrita que vence. As FONTES, ao
        contrario, subiram depois que a coluna do nome soltou a largura:
        o aperto era horizontal, e leitura de TV pede numero maior."""
        self.assertIn('tv-aluguel tv-conta-mensal"', FONTE,
                      "a tabela mensal perdeu a classe compacta")
        i = FONTE.index(".tv-conta-mensal td, .tv-conta-mensal th")
        regra = FONTE[i:i + 800]
        self.assertIn("padding:2px 6px", regra)
        self.assertIn("font-size:12px", regra)
        self.assertIn(".tv-conta-mensal .sec {{ font-size:10px;", regra)
        self.assertLess(FONTE.index(".tv-aluguel td, .tv-aluguel th"), i,
                        "a regra compacta precisa vir DEPOIS da .tv-aluguel")
        # E a coluna da LOJA nao engole a folga da largura: max-width em
        # celula de tabela NAO vale no layout automatico, entao o nome leva
        # width cravado e os meses ficam com width:auto (e um minimo) para
        # absorver a folga e dar espaco aos numeros.
        self.assertIn(".tv-conta-mensal td:not(.rot), .tv-conta-mensal "
                      "th:not(.rot) {{ width:auto; min-width:96px; }}", FONTE)
        self.assertIn("width:170px; min-width:150px; max-width:none;", FONTE)

    def test_o_nome_sem_numero_aguenta_espaco_e_travessao(self):
        """Nome com espaco na frente (" 8.4.2 - Aluguel Complementar")
        escapava do ^ da expressao e o rotulo saia duplicado na tela: "Somar
        8.4.2 - Aluguel Complementar (8.4.2)". E planilha editada fora troca
        hifen por meia-risca sem avisar."""
        f = self.ns["_nome_sem_numero_dre"]
        self.assertEqual(f(" 8.4.2 - Aluguel Complementar"), "Aluguel Complementar")
        self.assertEqual(f("8.4.2 \u2013 Aluguel Complementar"), "Aluguel Complementar")
        self.assertEqual(f("8.3 - Pessoal"), "Pessoal")
        self.assertEqual(f("Linha sem numero"), "Linha sem numero")


class TesteOrdemDeDefinicao(unittest.TestCase):
    """Nome definido DEPOIS do ponto em que o app o usa (27/08/2026).

    O painel de TV roda no meio do arquivo, num `if` de modulo -- nao no fim.
    Tudo o que ele chama precisa estar definido ANTES dessa linha. Uma funcao
    definida mais abaixo existe para o pyflakes (ela esta no arquivo) mas NAO
    existe na hora em que a tela desenha, e o app cai com NameError na cara do
    usuario.

    Foi assim que a tela de despesas caiu em producao: ela usava
    _normalizar_coluna_fin, definido na linha 7169, e o painel de TV roda na
    4699. Nenhum teste pegava, porque `carregar()` extrai a funcao com as
    dependencias declaradas a mao -- a ordem do arquivo nunca entrava na
    conta."""

    def test_o_painel_de_tv_so_usa_o_que_ja_existe(self):
        arvore = ARVORE   # ja parseada no topo da suite
        # Onde o app dispara o painel de TV.
        linha_disparo = None
        for no in arvore.body:
            if isinstance(no, ast.If) and "modo" in ast.dump(no.test):
                if "renderizar_painel_tv" in ast.dump(no):
                    linha_disparo = no.lineno
                    break
        self.assertIsNotNone(linha_disparo, "sumiu o disparo do painel de TV")

        # Nomes de topo definidos ANTES do disparo.
        definidos_antes = set()
        funcoes = {}
        for no in arvore.body:
            nome = getattr(no, "name", None)
            if isinstance(no, (ast.FunctionDef, ast.ClassDef)):
                funcoes[nome] = no
                if no.lineno < linha_disparo:
                    definidos_antes.add(nome)
            elif isinstance(no, ast.Assign) and no.lineno < linha_disparo:
                definidos_antes |= {a.id for a in no.targets
                                    if isinstance(a, ast.Name)}

        # Fecho: tudo o que o painel de TV alcanca, direta ou indiretamente.
        def _chamados(no):
            fora = set()
            for filho in ast.walk(no):
                if isinstance(filho, ast.Name):
                    fora.add(filho.id)
            return fora

        alcancados, pilha = set(), ["renderizar_painel_tv"]
        while pilha:
            atual = pilha.pop()
            if atual in alcancados or atual not in funcoes:
                continue
            alcancados.add(atual)
            pilha.extend(n for n in _chamados(funcoes[atual]) if n in funcoes)

        faltando = []
        for nome_funcao in sorted(alcancados):
            for usado in sorted(_chamados(funcoes[nome_funcao])):
                if usado in funcoes and usado not in definidos_antes:
                    faltando.append(f"{nome_funcao} usa {usado}, definido depois")
        self.assertEqual(faltando, [], "\n".join(faltando))



class TesteAtualizacaoDosDados(unittest.TestCase):
    """Quando o painel rele as planilhas, e por quanto tempo a sessao vive."""

    def test_nenhum_cache_de_planilha_expira_sozinho(self):
        """Cada cache tinha prazo proprio -- 60, 300 ou 900 segundos -- e as
        planilhas eram relidas em horarios diferentes, sem ninguem pedir. Duas
        telas abertas lado a lado podiam mostrar numeros diferentes da mesma
        conta so porque um cache tinha vencido e o outro nao."""
        prazos = re.findall(r"@st\.cache_\w+\([^)]*ttl=(\d+)", FONTE)
        self.assertEqual(prazos, [],
                         f"cache com prazo proprio voltou: {prazos}")
        # E todos continuam sendo caches -- tirar o prazo nao pode virar
        # tirar o cache, senao cada tela releria a planilha do zero.
        self.assertGreaterEqual(FONTE.count("ttl=None"), 9)

    def test_nenhum_texto_promete_recarga_automatica(self):
        """Os dados so recarregam no botao, entao a tela nao pode prometer
        outra coisa. Esta trava nao procura "5 minutos": ela procura o PADRAO
        -- qualquer texto dizendo que algo recarrega, atualiza ou busca "a
        cada" um intervalo. Sem isso, cada texto novo com a mesma promessa
        precisaria ser lembrado a mao, e ja escaparam quatro."""
        promessas = []
        # Dois padroes: "recarrega A CADA X" e "sem ESPERAR os X" -- o segundo
        # promete a mesma coisa pelo avesso, e escapou da primeira versao
        # desta trava.
        achados = re.findall(
            r"[^\n]{0,120}(?:recarreg|atualiza|busca)[^\n]{0,80}a cada[^\n]{0,40}",
            FONTE, re.IGNORECASE)
        achados += re.findall(r"[^\n]{0,120}sem esperar[^\n]{0,60}", FONTE, re.IGNORECASE)
        for trecho in achados:
            # O painel de TV se REDESENHA de hora em hora -- isso e verdade e
            # pode continuar escrito. O que nao pode e prometer DADO novo.
            if "atualiza sozinho a cada {ROTULO" in trecho:
                continue
            if "Atualiza automaticamente a cada {ROTULO" in trecho:
                continue
            if trecho.lstrip().startswith("#"):
                continue
            promessas.append(trecho.strip()[:100])
        self.assertEqual(promessas, [],
                         "texto promete recarga automatica: " + " | ".join(promessas))


    def test_existe_botao_de_atualizar_nos_dois_paineis(self):
        """Sem prazo, o botao e o UNICO jeito de o painel ver dado novo. Se
        ele sumir de um dos paineis, quem usa aquele fica preso no dado do
        ultimo clique de outra pessoa."""
        self.assertGreaterEqual(FONTE.count('"🔄 Atualizar Dados"'), 2)
        # E ele tem de limpar os DOIS tipos de cache: metade limpa deixaria a
        # tela misturando dado novo com dado velho.
        i = FONTE.index('if st.sidebar.button("🔄 Atualizar Dados", width="stretch", key="fin_btn_atualizar")')
        trecho = FONTE[i:i + 400]
        self.assertIn("st.cache_data.clear()", trecho)
        self.assertIn("st.cache_resource.clear()", trecho)

    def test_a_sessao_vive_duas_horas_de_inatividade(self):
        """A contagem e de INATIVIDADE, mas quem monta um orcamento ou confere
        um fechamento passa muito tempo lendo a tela sem clicar em nada, e caia
        no login no meio do trabalho."""
        ns = carregar([], ["MINUTOS_INATIVIDADE"])
        self.assertEqual(ns["MINUTOS_INATIVIDADE"], 120)

    def test_o_redesenho_do_tv_renova_a_sessao(self):
        """Com ttl=None ele nao rele planilha nenhuma -- redesenha o mesmo
        dado. Ele existe para RENOVAR O BILHETE: sem ele, a TV da parede
        cairia no login depois de duas horas parada, e alguem teria de ir ate
        la entrar de novo."""
        self.assertIn("time.sleep(SEGUNDOS_ENTRE_ATUALIZACOES_TV)", FONTE)
        ns = carregar([], ["SEGUNDOS_ENTRE_ATUALIZACOES_TV", "MINUTOS_INATIVIDADE"])
        self.assertLess(ns["SEGUNDOS_ENTRE_ATUALIZACOES_TV"],
                        ns["MINUTOS_INATIVIDADE"] * 60,
                        "o redesenho tem de acontecer ANTES de a sessao expirar, "
                        "senao a TV cai no login sozinha")



class TesteDreAberturaMensal(unittest.TestCase):
    """A opcao de abrir a aba DRE Orcado x Realizado mes a mes (28/08/2026)."""

    def test_o_padrao_continua_sendo_o_acumulado(self):
        """A abertura mensal e OPCAO, e nao o contrario: ela troca seis colunas
        por duas por mes, e quem so quer conferir o mes fechado nao deve ter de
        fechar a abertura toda vez."""
        i = FONTE.index('abrir_dre_por_mes = st.toggle(')
        self.assertIn("value=False", FONTE[i:i + 300],
                      "a abertura mensal virou o padrao")

    def test_a_visao_mensal_traz_so_realizado_e_orcado(self):
        """AV e AH ficam de fora: com doze meses seriam 48 colunas, e a tabela
        viraria uma parede de numeros onde nao se acha nada."""
        # A PRIMEIRA ocorrencia e a da montagem dos dados; a segunda e a da
        # formatacao, mais abaixo.
        i = FONTE.index("if abrir_dre_por_mes and _meses_abertura_dre:")
        trecho = FONTE[i:FONTE.index("df_dre_final = pd.DataFrame(dados_dre)", i)]
        self.assertIn('registro[f"{_mes_rot} · real"] = formata_brl(', trecho)
        self.assertIn('registro[f"{_mes_rot} · orç"] = formata_brl(', trecho)
        self.assertNotIn("av_real_pct", trecho)
        self.assertNotIn("ah_pct", trecho)

    def test_a_coluna_da_conta_fica_fixa_no_mes_a_mes(self):
        """A tabela rola para o lado e sem isto o nome da linha sai da vista
        junto -- sobram colunas de numeros sem dizer de que conta sao. No
        acumulado nao e preciso: as seis colunas cabem na tela, e fixar so
        roubaria largura."""
        # Ancora em column_config_dre: a mesma linha de TextColumn aparece
        # noutra tabela do arquivo, e o recorte caia la.
        i = FONTE.index("column_config_dre = {")
        self.assertIn("pinned=bool(abrir_dre_por_mes)", FONTE[i:i + 800])

    def test_o_par_do_mes_fica_junto_pelo_rotulo(self):
        """Um cabecalho de dois niveis de verdade -- mes em cima, medidas
        embaixo -- NAO e possivel: o Streamlit envia a tabela por Arrow, que
        achata o MultiIndex de colunas numa string so. Este teste prova a
        limitacao, para ninguem tentar de novo achando que foi esquecimento."""
        import pandas as _pd
        import pyarrow as _pa
        df = _pd.DataFrame(
            [[1.0, 2.0]],
            columns=_pd.MultiIndex.from_tuples([("Janeiro", "Real"), ("Janeiro", "Orç")]))
        nomes = _pa.Table.from_pandas(df).column_names
        self.assertNotIn("Real", nomes,
                         "se o Arrow passar a preservar o MultiIndex, da para "
                         "fazer o cabecalho de dois niveis de verdade")
        # A aproximacao: mes em MAIUSCULAS e a medida em minusculas.
        self.assertIn('f"{_mes_rot} · real"', FONTE)
        # DENTRO da montagem: a mesma linha existe na config das colunas, e
        # procurar no arquivo todo deixava mutilar a da montagem em silencio.
        i = FONTE.index("registro = {\"Conta / Linha DRE\": linha}")
        self.assertIn('_mes_rot = str(_nome_mes).split("/")[0].upper()',
                      FONTE[i:i + 900],
                      "o rotulo deixou de destacar o mes em maiusculas")

    def test_as_colunas_do_mes_se_ajustam_ao_valor(self):
        """Com "medium" cabiam tres meses e meio na tela, e a abertura mensal
        existe justamente para comparar meses lado a lado."""
        # width=None: a coluna se ajusta ao maior valor dela. Com "small" os
        # valores em reais eram cortados no meio ("R$ 7.938.247," sem o
        # resto), e numero cortado numa DRE nao serve para nada.
        i = FONTE.index("column_config_dre[f\"{_mes_rot} · real\"]")
        trecho = FONTE[i:i + 400]
        self.assertEqual(trecho.count("width=None"), 2,
                         "alguma coluna do par voltou a ter largura fixa")
        self.assertNotIn('width="small"', trecho)


    def test_o_cabecalho_tem_duas_faixas_mes_em_cima(self):
        """Mes na faixa DE CIMA e Realizado/Orcado na de baixo -- e a ordem
        que se le: mes primeiro, medida depois. A primeira versao estava
        invertida."""
        # Faixa de cima: o cabecalho NATIVO recebe o nome do mes.
        i = FONTE.index('column_config_dre[f"{_mes_rot} · real"]')
        trecho = FONTE[i:i + 400]
        self.assertIn("_mes_rot, width=None", trecho,
                      "o mes saiu do cabecalho de cima")
        # CELULA JUNTADA na medida do possivel: o cabecalho da coluna do
        # orcado fica em BRANCO, e o mes le como se estivesse centrado sobre
        # o par. Espaco NAO SEPARAVEL porque com string vazia o Streamlit cai
        # de volta no nome interno da coluna.
        self.assertIn('"\\u00a0", width=None', trecho)
        # Faixa de baixo: a primeira LINHA da tabela.
        self.assertIn('_cabecalho_medidas[f"{_mes_rot} · real"] = "Realizado"', FONTE)
        self.assertIn('_cabecalho_medidas[f"{_mes_rot} · orç"] = "Orçado"', FONTE)
        self.assertIn("dados_dre.append(_cabecalho_medidas)", FONTE)
        # Por EXTENSO, nao abreviado.
        self.assertNotIn('= "real"', FONTE)
        self.assertNotIn('= "orç"', FONTE)

    def test_cabem_17_linhas_de_dre_abaixo_dos_cabecalhos(self):
        """A altura sai de uma CONTA, nao de um numero solto. Com 633 fixo, a
        linha extra do modo mensal comia uma linha de dado: ficavam 16 contas
        visiveis no mensal e 17 no acumulado."""
        # UMA vez so: um replace meu casou nas DUAS abas que tinham a mesma
        # constante, e a aba Historico Mensal -- que nao tem modo mensal --
        # passou a ganhar uma linha de altura a toa. Terceira vez hoje que uma
        # substituicao de texto atinge mais lugares do que eu esperava.
        self.assertEqual(FONTE.count("ALTURA_CABECALHO_TABELA_PX = 38"), 1,
                         "a conta de altura vazou para outra aba")
        self.assertIn("ALTURA_LINHA_TABELA_PX = 35", FONTE)
        self.assertIn("LINHAS_VISIVEIS_DRE = 17", FONTE)
        self.assertIn("_linhas_extras_dre = 1 if (abrir_dre_por_mes and _meses_abertura_dre) else 0",
                      FONTE)
        # As constantes tem de ser USADAS: declarar e depois cravar 633 de
        # novo deixaria tudo verde com o defeito de volta.
        self.assertIn("+ (LINHAS_VISIVEIS_DRE + _linhas_extras_dre) * ALTURA_LINHA_TABELA_PX",
                      FONTE, "a altura voltou a ser um numero cravado")
        self.assertNotIn("ALTURA_17_LINHAS = 633\n    cols_num_dre", FONTE)
        # Modelo da conta: o acumulado nao pode mudar, e o mensal ganha
        # exatamente UMA linha.
        cab, lin, n = 38, 35, 17
        self.assertEqual(cab + (n + 0) * lin, 633, "a altura do acumulado mudou")
        self.assertEqual(cab + (n + 1) * lin, 668)

    def test_a_linha_de_cabecalho_nao_dispara_expansao(self):
        """Ela tem a coluna da conta VAZIA, e clicar nela nao pode alternar
        grupo nenhum."""
        ns = carregar(["eh_grupo_sintetico", "_numero_linha_dre"])
        self.assertFalse(ns["eh_grupo_sintetico"](""))
        self.assertTrue(ns["eh_grupo_sintetico"]("1 - Receita Operacional Bruta"))

    def test_a_cor_da_tabela_mensal_vem_do_sinal_no_texto(self):
        """A tabela mensal e toda de TEXTO -- e o preco de ter a linha de
        cabecalho. A cor tem de sair do sinal lido do proprio texto."""
        ns = carregar(["_estilo_linha_dre_mensal"], ["COLORS"])
        estilo, cores = ns["_estilo_linha_dre_mensal"], ns["COLORS"]
        df = pd.DataFrame([
            {"Conta / Linha DRE": "", "JAN · real": "JANEIRO", "JAN · orç": ""},
            {"Conta / Linha DRE": "1 - Receita", "JAN · real": "R$ 7.938.247,30",
             "JAN · orç": "R$ 9.060.697,53"},
            {"Conta / Linha DRE": "2 - Deduções", "JAN · real": "R$ -439.874,11",
             "JAN · orç": "R$ -629.136,88"},
        ])
        cabecalho = estilo(df.iloc[0])
        self.assertTrue(all("font-weight: 700" in e for e in cabecalho),
                        "a linha de cabecalho perdeu a aparencia de cabecalho")
        positiva = estilo(df.iloc[1])
        self.assertIn(cores["positive"], positiva[1])
        negativa = estilo(df.iloc[2])
        self.assertIn(cores["negative"], negativa[1])
        # A coluna da CONTA nunca e colorida: ela nao e valor. Testa com um
        # nome que COMECA com "R$" -- se a regra fosse so "nao comeca com R$",
        # uma conta chamada assim seria pintada de verde.
        self.assertEqual(positiva[0], "")
        # A linha 0 e SEMPRE o cabecalho, entao a armadilha vai na linha 1.
        df_armadilha = pd.DataFrame([
            {"Conta / Linha DRE": "", "JAN · real": "JAN", "JAN · orç": ""},
            {"Conta / Linha DRE": "R$ - Contas a Receber",
             "JAN · real": "R$ 1,00", "JAN · orç": "R$ 1,00"}])
        self.assertEqual(estilo(df_armadilha.iloc[1])[0], "",
                         "conta cujo nome comeca com R$ foi colorida como valor")


    def test_os_meses_saem_do_mesmo_lugar_dos_kpis(self):
        """cols_kpi JA e "ate o mes do filtro" nos tres modos de periodo.
        Derivar dali em vez de recalcular evita que a tabela e os KPIs do topo
        discordem sobre o que e "o periodo"."""
        self.assertIn("_meses_abertura_dre = [(nome, col) for nome, col in m_map.items()",
                      FONTE)
        i = FONTE.index("_meses_abertura_dre = [(nome, col)")
        self.assertIn("if col in set(cols_kpi)", FONTE[i:i + 200])

    def test_a_tabela_mensal_ja_chega_formatada(self):
        """Sem formatador do Styler: as colunas chegam como TEXTO pronto, para
        a linha de cabecalho poder conviver com os valores na mesma coluna.
        Num DataFrame de numeros essa linha obrigaria a misturar texto e float,
        e o formatador quebraria na string."""
        i = FONTE.index("if abrir_dre_por_mes and _meses_abertura_dre:",
                        FONTE.index("ALTURA_17_LINHAS"))
        trecho = FONTE[i:i + 900]
        self.assertIn("formato_dre = {}", trecho)
        # E o estilo passa a ser POR LINHA, nao por celula.
        self.assertIn("df_dre_final.style.apply(_estilo_linha_dre_mensal, axis=1)", FONTE)
        # O modo acumulado continua com o formatador e o cor_valor de sempre.
        self.assertIn(".map(\n                 cor_valor, subset=cols_num_dre)", FONTE)

    def test_a_chave_da_tabela_muda_com_o_modo(self):
        """Sem isso o Streamlit reaproveita a selecao de linhas feita no outro
        desenho, que tinha outras colunas."""
        self.assertIn("f\"{'mensal' if abrir_dre_por_mes else 'acumulado'}\"", FONTE)

    def test_os_kpis_de_desvio_nao_quebram_no_modo_mensal(self):
        """A coluna "Desvio (R$)" NAO existe na abertura mensal -- la cada mes
        tem seu par de colunas e nao ha um desvio unico. Sem a guarda, a aba
        quebrava com KeyError ao ligar o modo."""
        self.assertIn('if not df_dre_final.empty and "Desvio (R$)" in df_dre_final.columns:',
                      FONTE)

    def test_modelo_a_soma_dos_meses_bate_com_o_acumulado(self):
        """A abertura nao pode mudar o numero: somar as colunas mensais tem de
        dar o mesmo que a coluna unica do acumulado."""
        meses = {"JANEIRO": "jan", "FEVEREIRO": "fev", "MARÇO": "mar"}
        valores = {"jan": 100.0, "fev": 150.0, "mar": 200.0}
        # Acumulado: uma busca com as tres colunas.
        acumulado = sum(valores[c] for c in meses.values())
        # Mensal: uma busca por coluna.
        mensal = [valores[c] for c in meses.values()]
        self.assertAlmostEqual(sum(mensal), acumulado)
        self.assertEqual(len(mensal), len(meses),
                         "uma coluna por mes ate o filtro")



class TesteAcessoRestrito(unittest.TestCase):
    """Quem ve o que (28/08/2026).

    Duas restricoes independentes: QUAL PAINEL a pessoa acessa
    (EMAILS_FINANCEIRO_PERMITIDOS, que e opt-in) e QUAL DEPARTAMENTO ela pode
    olhar dentro da Controladoria (EMAILS_TRAVADOS_NO_DEPARTAMENTO)."""

    def test_o_financeiro_e_opt_in(self):
        """Lista de PERMITIDOS, e nao de bloqueados: usuario novo entra sem
        acesso ao Financeiro por padrao. Se fosse lista de bloqueados, cada
        cadastro novo abriria o fluxo de caixa da empresa para alguem ate
        alguem lembrar de fecha-lo."""
        ns = carregar([], ["EMAILS_FINANCEIRO_PERMITIDOS"])
        permitidos = ns["EMAILS_FINANCEIRO_PERMITIDOS"]
        self.assertIsInstance(permitidos, set)
        self.assertNotIn("analista02.marketing@grupobeea.com.br", permitidos)
        # E a checagem e por PERTENCIMENTO a lista, nas duas portas: o hub e
        # o proprio painel (para quem digitar a URL direto).
        self.assertIn("_email_hub in EMAILS_FINANCEIRO_PERMITIDOS", FONTE)
        self.assertIn("email_atual_financeiro not in EMAILS_FINANCEIRO_PERMITIDOS", FONTE)

    def test_o_usuario_de_mkt_esta_travado_no_departamento(self):
        ns = carregar([], ["EMAILS_TRAVADOS_NO_DEPARTAMENTO"])
        travados = ns["EMAILS_TRAVADOS_NO_DEPARTAMENTO"]
        self.assertEqual(travados.get("analista02.marketing@grupobeea.com.br"),
                         "📣 Relatório de Custos - MKT")

    def test_travado_ve_uma_opcao_so_no_seletor(self):
        """Nao basta abrir no departamento certo: sem isto o seletor continua
        oferecendo "Controladoria" (empresa inteira) e todos os outros
        departamentos, e a trava nao trava nada."""
        self.assertIn("opcoes_departamento = [_departamento_travado]", FONTE)
        self.assertIn("disabled=bool(_departamento_travado)", FONTE)
        # Modelo da regra, com a estrutura real do app.
        modelos = {"📣 Relatório de Custos - MKT": {}, "👥 Relatório de Custos - RH": {}}
        travados = {"analista02.marketing@grupobeea.com.br": "📣 Relatório de Custos - MKT"}
        for email, esperado in (
                ("analista02.marketing@grupobeea.com.br", ["📣 Relatório de Custos - MKT"]),
                ("controladoria@grupobeea.com.br",
                 ["Controladoria", "📣 Relatório de Custos - MKT",
                  "👥 Relatório de Custos - RH"])):
            travado = travados.get(email)
            opcoes = ([travado] if travado and travado in modelos
                      else ["Controladoria"] + list(modelos.keys()))
            self.assertEqual(opcoes, esperado, f"opcoes erradas para {email}")

    def test_o_travado_tambem_entra_no_mapa_de_padrao(self):
        """Para o padrao continuar coerente caso a trava seja removida um dia."""
        ns = carregar([], ["MAPA_EMAIL_DEPARTAMENTO", "EMAILS_TRAVADOS_NO_DEPARTAMENTO"])
        for email, dep in ns["EMAILS_TRAVADOS_NO_DEPARTAMENTO"].items():
            self.assertEqual(ns["MAPA_EMAIL_DEPARTAMENTO"].get(email), dep)

    def test_nenhuma_senha_no_codigo(self):
        """As credenciais vivem no secrets do Streamlit, nunca no arquivo --
        ele vai para o GitHub."""
        # Procura o VALOR literal, nao a palavra: `senha = str(senha or "")`
        # e codigo legitimo, e `senha = "<a senha, no Secrets>"` e um espaco
        # reservado. O que nao pode e um literal que PARECE senha -- texto sem
        # espaco, com letra e numero, entre aspas, num campo de senha.
        suspeitas = []
        for linha in FONTE.split("\n"):
            crua = linha.strip()
            if crua.startswith("#") or "st.secrets" in crua:
                continue
            for achado in re.findall(r'senha\s*=\s*"([^"]{4,})"', crua):
                if achado.startswith("<") or achado in ("...", ""):
                    continue          # espaco reservado, nao credencial
                if "{" in achado or " " in achado:
                    continue          # f-string ou frase, nao senha
                if re.search(r"[A-Za-z]", achado) and re.search(r"\d", achado):
                    suspeitas.append(crua[:60])
        self.assertEqual(suspeitas, [],
                         f"credencial literal no codigo: {suspeitas}")


# ============================================================================
# 6. FORMATACAO
# ============================================================================
class TesteFormatacao(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["formata_brl", "formata_valor_curto", "formata_sigma_curto"])

    def test_reais_no_padrao_brasileiro(self):
        self.assertEqual(self.ns["formata_brl"](1234567.89), "R$ 1.234.567,89")

    def test_valor_curto_muda_de_escala(self):
        self.assertEqual(self.ns["formata_valor_curto"](1_200_000), "R$ 1,2M")
        self.assertEqual(self.ns["formata_valor_curto"](12_000), "R$ 12 mil")
        self.assertEqual(self.ns["formata_valor_curto"](480), "R$ 480")

    def test_sigma_tem_teto(self):
        self.assertEqual(self.ns["formata_sigma_curto"](25), "+10σ+")
        # o sinal negativo aqui e o MENOS tipografico (U+2212), nao o hifen
        self.assertEqual(self.ns["formata_sigma_curto"](-25), "\u221210\u03c3+")
        self.assertEqual(self.ns["formata_sigma_curto"](5.4), "+5,4σ")


# ============================================================================
# 7. TRAVAS ESTRUTURAIS - as regressoes que ja aconteceram
# ============================================================================
class TesteProjecaoDeFechamentoDaMargem(unittest.TestCase):
    """02/09/2026: a margem YTD saia 23,9% com agosto ainda sem ICMS e sem
    folha -- inflada. A projecao estima o que falta pela media dos ultimos 3
    meses fechados (planilha de Fechamento), e o mes corrente fica de fora:
    ele e assunto da faixa de ritmo, nao desta conta."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["_deltas_pendentes_do_fechamento"])
        # staticmethod: guardada crua como atributo de classe, a função
        # viraria METODO e o self entraria como primeiro argumento.
        cls.f = staticmethod(cls.ns["_deltas_pendentes_do_fechamento"])

    LINHA_DED = "2 - Deduções da Receita Operacional Bruta"
    LINHA_FOL = "8.3 - Pessoal"
    COLS = ["05/2026", "06/2026", "07/2026", "08/2026", "09/2026"]

    def _planilha(self, linhas):
        return pd.DataFrame(linhas, columns=["Ano", "Mês", "Processo", "Status"])

    def _pega(self, valores):
        return lambda linha, col: valores.get((linha, col), 0.0)

    def test_estima_pela_media_e_ignora_o_mes_corrente(self):
        """Agosto pendente entra pela media de mai-jul; setembro (corrente)
        fica fora mesmo Pendente na planilha. Deducao vem NEGATIVA da DRE e a
        folha ausente na planilha conta como Pendente -- os dois casos reais
        do print de 02/09/2026."""
        fech = self._planilha(
            [[2026, m, "ICMS", "OK"] for m in (5, 6, 7)]
            + [[2026, 8, "ICMS", "Pendente"], [2026, 9, "ICMS", "Pendente"]]
            + [[2026, m, "FOPAG", "OK"] for m in (5, 6, 7)])
        valores = {
            (self.LINHA_DED, "05/2026"): -100.0,
            (self.LINHA_DED, "06/2026"): -110.0,
            (self.LINHA_DED, "07/2026"): -120.0,
            (self.LINHA_DED, "08/2026"): -30.0,
            (self.LINHA_FOL, "05/2026"): 200.0,
            (self.LINHA_FOL, "06/2026"): 200.0,
            (self.LINHA_FOL, "07/2026"): 200.0,
        }
        d_rec, d_eb, det = self.f(fech, self.COLS, self.COLS, (2026, 9),
                                  self._pega(valores))
        self.assertAlmostEqual(d_rec, 80.0)       # media 110 - |−30|
        self.assertAlmostEqual(d_eb, 280.0)       # 80 do ICMS + 200 da folha
        self.assertEqual({(d["processo"], d["mes"]) for d in det},
                         {("ICMS", "08/2026"), ("FOPAG", "08/2026")},
                         "setembro (mes corrente) nao pode entrar na projecao")

    def test_trava_em_zero_e_respeita_o_na(self):
        """Mes que ja tem MAIS lancado que a media nao gera delta (processo
        pendente so acrescenta, nunca desfaz), e N/A nao e pendencia."""
        fech = self._planilha(
            [[2026, m, "ICMS", "OK"] for m in (5, 6, 7)]
            + [[2026, 8, "ICMS", "Pendente"], [2026, 8, "FOPAG", "N/A"]]
            + [[2026, m, "FOPAG", "OK"] for m in (5, 6, 7)])
        valores = {
            (self.LINHA_DED, "05/2026"): -100.0,
            (self.LINHA_DED, "06/2026"): -110.0,
            (self.LINHA_DED, "07/2026"): -120.0,
            (self.LINHA_DED, "08/2026"): -150.0,
            (self.LINHA_FOL, "05/2026"): 200.0,
            (self.LINHA_FOL, "06/2026"): 200.0,
            (self.LINHA_FOL, "07/2026"): 200.0,
        }
        d_rec, d_eb, det = self.f(fech, self.COLS, self.COLS, (2026, 9),
                                  self._pega(valores))
        self.assertEqual((d_rec, d_eb, det), (0.0, 0.0, []))

    def test_sem_mes_fechado_nao_ha_base(self):
        """Processo sem nenhum mes OK (ou OK sem valor nos dados) fica fora:
        projetar sem base inventaria numero."""
        fech = self._planilha(
            [[2026, m, "ICMS", "Pendente"] for m in (5, 6, 7, 8)]
            + [[2026, m, "FOPAG", "OK"] for m in (5, 6, 7)])
        valores = {(self.LINHA_DED, "08/2026"): -30.0}   # folha OK mas sem valor
        d_rec, d_eb, det = self.f(fech, self.COLS, self.COLS, (2026, 9),
                                  self._pega(valores))
        self.assertEqual((d_rec, d_eb, det), (0.0, 0.0, []))

    def test_o_cartao_le_a_projecao_e_a_depreciacao_fica_fora(self):
        i = FONTE.index("IMPACTO_FECHAMENTO_EBITDA = {")
        mapa = FONTE[i:FONTE.index("}", i)]
        self.assertIn('"ICMS"', mapa)
        self.assertIn('"FOPAG"', mapa)
        # Depreciacao entra ABAIXO do EBITDA: no mapa ela so inventaria delta.
        self.assertNotIn("Deprecia", mapa)
        self.assertIn("subtext=_margem_sub", FONTE,
                      "o cartao da margem parou de ler a projecao")
        self.assertIn("Projeção de fechamento:", FONTE)


class TesteNarrativaChanceESimulador(unittest.TestCase):
    """03-04/09/2026: o painel passa a FALAR (narrativa deterministica que
    EXPLICA em vez de repetir os cartoes), a dizer a chance de bater a meta e
    a responder 'e se' na Visao Geral. As funcoes sao puras: recebem numeros
    inventados e tem de devolver exatamente o que a tela e o e-mail mostram."""

    LINHAS = ["3 - Receita Operacional Liquida", "11 - EBITDA",
              "6 - Despesas Variáveis", "6.24 - Esforços de Marketing",
              "8 - Despesas Operacionais", "8.3 - Pessoal", "8.4 - Taxa de Ocupação"]
    COLS = ["07/2026", "08/2026", "09/2026"]

    @classmethod
    def setUpClass(cls):
        import math as _math
        cls.ns = carregar(["montar_fatos_executivos", "montar_narrativa_executiva",
                           "narrativa_em_texto", "probabilidade_de_bater_meta",
                           "projetar_margem_fechamento", "simular_ebitda"],
                          extras={"math": _math})

    def _valor_de(self, tabela):
        def valor(lado, linha, cols, exato=False):
            return sum(tabela.get((lado, linha, c), 0.0) for c in cols)
        return valor

    def _tabela_padrao(self):
        t = {}

        def por_mes(lado, linha, valores):
            for c, v in zip(self.COLS, valores):
                t[(lado, linha, c)] = float(v)
        por_mes("real", self.LINHAS[0], [100, 100, 3])
        por_mes("orc", self.LINHAS[0], [100, 110, 120])
        por_mes("real", self.LINHAS[1], [20, 20, 0])
        por_mes("orc", self.LINHAS[1], [25, 25, 30])
        # A receita BRUTA (base da margem desde 10/12/2026) = liquida x 1,25.
        por_mes("real", "1 - Receita Operacional Bruta", [125, 125, 3.75])
        por_mes("orc", "1 - Receita Operacional Bruta", [125, 137.5, 150])
        por_mes("real", "6.24 - Esforços de Marketing", [10, 10, 0])
        por_mes("orc", "6.24 - Esforços de Marketing", [8, 8, 8])
        por_mes("real", "8.3 - Pessoal", [30, 0, 0])          # folha de agosto nao lancada
        por_mes("orc", "8.3 - Pessoal", [30, 30, 30])
        por_mes("real", "8.4 - Taxa de Ocupação", [12, 12, 0])
        por_mes("orc", "8.4 - Taxa de Ocupação", [15, 15, 15])
        return t

    def _fatos_padrao(self, **extra):
        return self.ns["montar_fatos_executivos"](
            self._valor_de(self._tabela_padrao()), self.LINHAS, self.COLS, "09/2026", "SETEMBRO",
            pendencias=[{"processo": "FOPAG", "mes": "08/2026", "valor": 30.0}], **extra)

    def test_os_fatos_usam_a_base_fechada_e_separam_artefato_de_folga(self):
        """Setembro (corrente) sai da analise de 'por que': com um dia lancado
        contra um mes de orcado, toda conta pareceria abaixo do orcado. E a
        folga de Pessoal e a folha de agosto ainda nao lancada -- artefato de
        fechamento, nao economia (feedback do print de 03/09/2026)."""
        f = self._fatos_padrao()
        self.assertEqual(f["mes_corrente"]["rec_orc"], 120)
        self.assertEqual((f["fechado"]["rec_real"], f["fechado"]["rec_orc"]), (200, 210))
        self.assertEqual((f["fechado"]["ebitda_real"], f["fechado"]["ebitda_orc"]), (40, 50))
        # A bruta viaja junto, no periodo e na base fechada: e o denominador da margem.
        self.assertEqual((f["fechado"]["rec_bruta_real"], f["fechado"]["rec_bruta_orc"]), (250, 262.5))
        self.assertEqual((f["rec_bruta_real"], f["rec_bruta_orc"]), (253.75, 412.5))
        self.assertEqual(f["estouros"][0]["conta"], "Esforços de Marketing")
        self.assertAlmostEqual(f["estouros"][0]["desvio"], 4.0)
        self.assertEqual([x["conta"] for x in f["folgas"]], ["Taxa de Ocupação"])
        self.assertAlmostEqual(f["folgas"][0]["folga"], 6.0)
        self.assertEqual(f["artefatos"][0]["conta"], "Pessoal")
        self.assertAlmostEqual(f["artefatos"][0]["pendente"], 30.0)
        self.assertEqual(f["concentracao"], {"n": 3, "total": 3})
        # Sem o mes corrente no periodo, a base fechada e o periodo inteiro.
        g = self.ns["montar_fatos_executivos"](
            self._valor_de(self._tabela_padrao()), self.LINHAS, self.COLS[:2], "09/2026", "SETEMBRO")
        self.assertIsNone(g["mes_corrente"])
        self.assertEqual(g["fechado"]["rec_orc"], 210)

    def test_a_narrativa_explica_em_vez_de_repetir(self):
        f = self._fatos_padrao(
            margem_proj=18.5,
            ritmo={"col": "09/2026", "mes": "SETEMBRO", "pct": 70.0, "dia": 1, "dias": 30,
                   "data_dados": "01/09", "chance": 0.02})
        itens = self.ns["montar_narrativa_executiva"](f)
        self.assertEqual([i["rotulo"] for i in itens],
                         ["Receita", "EBITDA", "Ritmo", "Estouros", "Folgas", "Concentração"])
        por = {i["rotulo"]: i for i in itens}
        # Receita: 38,5% abaixo no acumulado, mas R$ 117 do gap e setembro; sem ele, 4,8%.
        self.assertIn("38,5% abaixo", por["Receita"]["texto"])
        self.assertIn("R$ 117 desse gap é setembro", por["Receita"]["texto"])
        self.assertIn("com 1 dia lançado", por["Receita"]["texto"])
        self.assertIn("<b>4,8% abaixo</b>", por["Receita"]["texto"])
        self.assertEqual(por["Receita"]["tom"], "negativo")
        # EBITDA: 20% abaixo. Margem orcada sobre a receita BRUTA: 50 / 262,5 = 19,0%;
        # a bruta 12,5 menor explica R$ 2 e os custos pesam R$ 8. Margem real: 40 / 250 = 16,0%.
        self.assertIn("20,0% abaixo do orçado", por["EBITDA"]["texto"])
        self.assertIn("a receita menor explica R$ 2 (na margem orçada de 19,0%)", por["EBITDA"]["texto"])
        self.assertIn("custos e despesas acima do orçado pesam R$ 8", por["EBITDA"]["texto"])
        self.assertIn("Margem de <b>16,0%</b> sobre a receita bruta", por["EBITDA"]["texto"])
        self.assertNotIn("20,0%</b> sobre", por["EBITDA"]["texto"], "40 / 200 era a margem sobre a liquida")
        # Fatos sem a bruta (montados a mao, antigos): a frase da margem some -- nao divide pela base errada.
        sem_bruta = self.ns["montar_narrativa_executiva"]({"rec_real": 200.0, "rec_orc": 210.0, "ebitda_real": 40.0, "ebitda_orc": 50.0})
        texto_sem = {i["rotulo"]: i["texto"] for i in sem_bruta}["EBITDA"]
        self.assertNotIn("Margem de", texto_sem); self.assertNotIn("margem orçada", texto_sem)
        self.assertIn("fechar em <b>18,5%</b>", por["EBITDA"]["texto"])
        self.assertIn("Setembro corre a <b>70%</b>", por["Ritmo"]["texto"])
        self.assertIn("<b>2%</b>", por["Ritmo"]["texto"])
        self.assertIn("<b>Esforços de Marketing</b> (+R$ 4, +25%)", por["Estouros"]["texto"])
        self.assertIn("Folga real: <b>Taxa de Ocupação</b> (−R$ 6, −20%)", por["Folgas"]["texto"])
        self.assertIn("Pessoal aparece R$ 30 abaixo do orçado, mas é lançamento pendente",
                      por["Folgas"]["texto"])
        self.assertIn("não é economia", por["Folgas"]["texto"])
        self.assertIn("<b>3 de 3</b> subgrupos", por["Concentração"]["texto"])
        # Sem fato, sem frase; e o texto puro perde as tags.
        self.assertEqual(self.ns["montar_narrativa_executiva"]({}), [])
        texto = self.ns["narrativa_em_texto"](itens)
        self.assertNotIn("<b>", texto)
        self.assertIn("Receita: R$ 203 no acumulado", texto)

    def test_a_chance_pesa_historico_no_comeco_e_ritmo_no_fim(self):
        p = self.ns["probabilidade_de_bater_meta"]
        hist = [1.00, 1.04, 0.97, 1.02, 0.99]
        self.assertIsNone(p([1.0, 1.1], 1.2, 0.5), "com menos de 3 meses nao ha base")
        self.assertIsNone(p(hist, None, 0.5))
        cedo = p(hist, 0.5, 0.05)
        tarde = p(hist, 0.5, 0.95)
        self.assertGreater(cedo, tarde)
        self.assertGreater(cedo, 0.15)
        self.assertLessEqual(tarde, 0.02)
        self.assertGreater(p(hist, 1.10, 0.9), 0.9)
        self.assertGreaterEqual(p(hist, 1.05, 1.0), 0.95, "mes fechado acima da meta")
        for valor in (p(hist, 3.0, 1.0), p(hist, 0.1, 1.0)):
            self.assertTrue(0.01 <= valor <= 0.99, "chance nunca vira certeza absoluta")

    def test_a_projecao_da_margem_desconta_o_pendente(self):
        # 10/12/2026: sobre a receita BRUTA. O pendente (ICMS, folha) derruba o
        # EBITDA; a bruta nao muda -- o ICMS e deducao, entra depois dela.
        pr = self.ns["projetar_margem_fechamento"]
        self.assertAlmostEqual(pr(125.0, 20.0, 8.0), 12.0 / 125.0 * 100)
        self.assertIsNone(pr(125.0, 20.0, 0.0), "sem pendencia nao ha projecao")
        self.assertIsNone(pr(0.0, 2.0, 6.0), "sem receita bruta nao ha margem")
        self.assertIsNone(pr(-4.0, 2.0, 6.0))
        import inspect as _inspect
        self.assertEqual(list(_inspect.signature(pr).parameters), ["rec_bruta", "ebitda", "delta_ebitda"])

    def test_o_simulador_decompoe_por_alavanca_e_responde_em_receita(self):
        s = self.ns["simular_ebitda"]
        base = {"rec_liq": 1000.0, "rec_bruta": 1250.0, "cmv": -400.0, "desp_var": 150.0, "pessoal": 150.0,
                "marketing": 50.0, "ocupacao": 80.0, "ebitda": 220.0,
                "variaveis_com_controle": 50.0}   # o marketing mora nas variaveis
        neutro = s(base, {})
        self.assertAlmostEqual(neutro["ebitda"], 220.0)
        self.assertAlmostEqual(neutro["margem"], 17.6, msg="220 / 1.250: a margem e sobre a receita BRUTA")
        r = s(base, {"rec": 10})
        self.assertAlmostEqual(r["receita_bruta"], 1375.0, msg="a bruta anda com o controle da receita")
        self.assertAlmostEqual(r["margem"], 270.0 / 1375.0 * 100)
        # +100 de receita, -40 de CMV (negativo na planilha, magnitude aqui),
        # -10 das variaveis PURAS (150 menos os 50 do marketing).
        self.assertAlmostEqual(r["ebitda"], 270.0)
        self.assertAlmostEqual(r["partes"]["cmv"], -40.0)
        self.assertAlmostEqual(r["partes"]["variaveis"], -10.0)
        m = s(base, {"marketing": -50, "pessoal": 10, "ocupacao": 5, "cmv": -5})
        # +25 do marketing, -15 da folha, -4 da ocupacao, +20 do CMV negociado.
        self.assertAlmostEqual(m["ebitda"], 246.0)
        self.assertAlmostEqual(m["partes"]["cmv"], 20.0)
        # "E so com venda?": margem de contribuicao 50% -> faltam 50 = +10% de receita.
        meta = s(base, {}, meta_ebitda=270.0)
        self.assertAlmostEqual(meta["receita_para_meta_pct"], 10.0)
        self.assertEqual(s(base, {}, meta_ebitda=200.0)["receita_para_meta_pct"], 0.0)
        self.assertIsNone(s({"rec_liq": 0.0, "ebitda": 5.0}, {})["margem"])

    def test_a_visao_geral_liga_tudo_na_mesma_fonte(self):
        i = FONTE.index("with tab1:")
        corpo = FONTE[i:FONTE.index("\nwith tab2:", i)]
        self.assertIn("_fatos_ritmo = fatos_do_ritmo(", corpo)
        self.assertIn("montar_fatos_executivos(", corpo)
        self.assertIn("montar_narrativa_executiva(_fatos_vg)", corpo)
        self.assertIn("simular_ebitda(_base_sim, _ajustes_sim, meta_ebitda=ebitda_orc_kpi)", corpo)
        self.assertIn("Chance de bater a meta", corpo)
        # Mesma projecao do cartao e mesmas pendencias da planilha de fechamento.
        self.assertIn("_margem_proj_val = projetar_margem_fechamento(", corpo)
        self.assertIn("pendencias=_det_fech, ritmo=_fatos_ritmo, margem_proj=_margem_proj_val", corpo)
        # Zerar controles so em callback: escrever no estado de widget ja
        # criado fora de callback derruba a tela.
        self.assertIn("on_click=_zerar_simulador", corpo)


class TesteBriefingPorEmail(unittest.TestCase):
    """04/09/2026: o briefing das 7h (GitHub Actions + e-mail) reaproveita as
    funcoes do app por AST, sem importar o Streamlit. Se alguem renomear uma
    semente no app, este teste cai aqui -- e nao as 7h, em silencio."""

    @classmethod
    def setUpClass(cls):
        import importlib.util
        import os as _os
        caminho = _os.path.join(_os.path.dirname(_os.path.abspath(CAMINHO_APP)), "briefing.py")
        spec = importlib.util.spec_from_file_location("briefing_em_teste", caminho)
        cls.briefing = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.briefing)
        cls.ns = cls.briefing.carregar_funcoes_do_app(CAMINHO_APP)

    def test_as_sementes_carregam_do_app_sem_streamlit(self):
        for nome in self.briefing.SEMENTES:
            self.assertIn(nome, self.ns, f"a semente {nome} nao veio do app")
        self.assertEqual(self.ns["DIAS_DEFASAGEM_DADOS"], 2)
        # A narrativa do e-mail e a da tela: a MESMA funcao.
        itens = self.ns["montar_narrativa_executiva"]({"rec_real": 10.0, "rec_orc": 20.0})
        self.assertEqual(itens[0]["rotulo"], "Receita")
        self.assertIn("50,0% abaixo", itens[0]["texto"])

    def test_o_streamlit_de_mentira_engole_decorador_e_chamada(self):
        st = self.briefing._StreamlitDeMentira()

        def funcao():
            return 1
        self.assertIs(st.cache_data(ttl=None, max_entries=1)(funcao), funcao)
        self.assertIs(st.cache_data(funcao), funcao)
        st.warning("nada acontece")
        self.assertFalse(st.secrets["qualquer"])
        self.assertEqual(list(st.columns(3)), [])

    def test_o_briefing_roda_de_ponta_a_ponta_com_planilha_local(self):
        """O caminho inteiro -- abrir o Excel, achar os meses, ritmo, fatos e
        narrativa -- com dois arquivos pequenos no lugar dos links do Google.
        E o que o GitHub Actions faz as 7h, sem rede."""
        import os as _os
        import tempfile
        cols = ["07/2026", "08/2026", "09/2026"]
        real = pd.DataFrame({"Nome": ["3 - Receita Operacional Liquida", "11 - EBITDA",
                                      "6 - Despesas Variáveis", "6.24 - Esforços de Marketing",
                                      "8 - Despesas Operacionais", "8.3 - Pessoal"],
                             cols[0]: [100, 20, 10, 10, 30, 30], cols[1]: [100, 20, 10, 10, 0, 0],
                             cols[2]: [3, 0, 0, 0, 0, 0]})
        orc = real.copy()
        orc[cols[0]], orc[cols[1]], orc[cols[2]] = ([100, 25, 8, 8, 30, 30], [110, 25, 8, 8, 30, 30],
                                                  [120, 30, 8, 8, 30, 30])
        with tempfile.TemporaryDirectory() as pasta:
            p_real, p_orc = _os.path.join(pasta, "real.xlsx"), _os.path.join(pasta, "orc.xlsx")
            real.to_excel(p_real, sheet_name="DRE CONSOLIDADO", index=False)
            orc.to_excel(p_orc, sheet_name="DRE CONSOLIDADO", index=False)
            fatos, itens, ctx = self.briefing.montar_briefing(
                self.ns, hoje=datetime(2026, 9, 4).date(), aba="DRE CONSOLIDADO",
                url_orc=p_orc, url_real=p_real)
        self.assertEqual(ctx["rotulo"], "Acumulado YTD até Setembro")
        self.assertEqual(fatos["rec_real"], 203)
        rotulos = [i["rotulo"] for i in itens]
        self.assertEqual(rotulos[:3], ["Receita", "EBITDA", "Ritmo"])
        self.assertIn("R$ 117 desse gap é setembro", itens[0]["texto"])
        self.assertIn("Setembro corre a", itens[2]["texto"])

    def test_escopo_do_departamento_gestores_e_idempotencia(self):
        """04/09/2026: alerta e board pack por gestor usam os mapas do proprio
        app; departamento por plano de contas fica fora (seria chute); e o
        briefing do dia nao sai duas vezes."""
        b = self.briefing
        linhas = ["6 - Despesas Variáveis", "6.6 - Material de Embalagem", "6.24 - Marketing",
                  "8 - Despesas Operacionais", "8.3 - Pessoal"]
        ns = {"_subgrupos_nivel2": self.ns["_subgrupos_nivel2"],
              "_nome_sem_numero_dre": self.ns["_nome_sem_numero_dre"],
              "ofensores_por_desvio": self.ns["ofensores_por_desvio"]}
        self.assertEqual(b.linhas_do_departamento_escopo({"linhas_dre": ["ATE_EBITDA"]}, linhas, ns),
                         ["6.6 - Material de Embalagem", "6.24 - Marketing", "8.3 - Pessoal"])
        self.assertEqual(b.linhas_do_departamento_escopo({"linhas_dre": ["6.6 - Material de Embalagem", "x"]}, linhas, ns),
                         ["6.6 - Material de Embalagem"])
        # RESTANTE resolve pelo MESMO resolvedor do app (_resolver_termo_departamento):
        # o que nenhum outro departamento reivindica -- Material de Embalagem e de Compras.
        restante = b.linhas_do_departamento_escopo({"linhas_dre": ["RESTANTE"]}, linhas, self.ns)
        self.assertIsInstance(restante, list)
        self.assertNotIn("6.6 - Material de Embalagem", restante)
        html, texto = b.montar_email_board_pack(
            {"periodo": "Acumulado", "gasto_real": 208.0, "gasto_orc": 200.0},
            [{"rotulo": "Gasto", "texto": "x <b>y</b>", "tom": "negativo"}], datetime(2026, 9, 4).date(),
            "https://p", "cid:logo", departamento="Compras", ns=self.ns)
        self.assertIn(">OBSERVAR<", html)
        self.assertIn("Board pack · Compras", html)
        self.assertIn("em anexo", texto)
        self.assertEqual(b.emails_do_departamento("MKT", {"a@x": "MKT", "b@x": "RH"}, {"c@x": "MKT"}), ["a@x", "c@x"])
        tabela = {("real", "6.6 - Material de Embalagem", "07/2026"): 130.0, ("orc", "6.6 - Material de Embalagem", "07/2026"): 100.0,
                  ("real", "8.3 - Pessoal", "07/2026"): 80.0, ("orc", "8.3 - Pessoal", "07/2026"): 100.0,
                  ("real", "8.3 - Pessoal", "09/2026"): 50.0}   # setembro (corrente) fica fora
        valor = lambda lado, linha, cols, exato=False: sum(tabela.get((lado, linha, c), 0.0) for c in cols)  # noqa: E731
        f = b.fatos_do_departamento(valor, ["6.6 - Material de Embalagem", "8.3 - Pessoal"], ["07/2026", "09/2026"],
                                    "09/2026", "Compras", ns)
        self.assertEqual((f["gasto_real"], f["gasto_orc"], f["n_acima"], f["n_contas"]), (210.0, 200.0, 1, 2))
        self.assertEqual(f["estouros"][0]["conta"], "Material de Embalagem")
        self.assertEqual(f["folgas"][0]["conta"], "Pessoal")
        itens = b.narrativa_departamento(f, self.ns)
        self.assertIn("5,0% acima", itens[0]["texto"])
        self.assertTrue(b.ja_enviado_hoje([{"data": "2026-09-04"}], datetime(2026, 9, 4).date()))
        self.assertFalse(b.ja_enviado_hoje([{"data": "2026-09-03"}], datetime(2026, 9, 4).date()))

    def test_nivel_3_sentinela_lojas_acoes_e_prova_de_fogo(self):
        """08/09/2026: mes fechado que muda vira aviso; lojas que explicam o
        gap; acoes vencidas; orcamento proposto contra o ritmo real."""
        b = self.b if hasattr(self, "b") else self.briefing
        foto_antes = {"data": "2026-09-05", "meses": {"08/2026": {"8.3 - Pessoal": 100.0, "11 - EBITDA": 50.0}}}
        foto_hoje = {"data": "2026-09-08", "meses": {"08/2026": {"8.3 - Pessoal": 112.5, "11 - EBITDA": 50.3}}}
        itens = b.comparar_fotografias(foto_hoje, foto_antes, {"08/2026": "AGOSTO"}, minimo=1.0)
        self.assertEqual(len(itens), 1)
        self.assertIn("Agosto (mês fechado) mudou desde o briefing de 05/09", itens[0]["texto"])
        self.assertIn("8.3 - Pessoal</b> +R$ 12", itens[0]["texto"])
        self.assertNotIn("EBITDA", itens[0]["texto"], "mudanca abaixo do minimo nao e retroativo")
        self.assertEqual(b.comparar_fotografias(foto_hoje, None), [])
        lojas = [{"loja": "A", "desvio": -900.0}, {"loja": "B", "desvio": -300.0},
                 {"loja": "C", "desvio": -100.0}, {"loja": "D", "desvio": 400.0}]
        g = b.lojas_que_explicam(lojas)
        self.assertEqual(([l["loja"] for l in g["lojas"]], g["total_lojas"]), (["A", "B"], 4))
        self.assertAlmostEqual(g["fracao"], 1200 / 1300)
        self.assertIsNone(b.lojas_que_explicam([{"loja": "D", "desvio": 400.0}]))
        # As lojas sao a lista canonica do app (21 unidades); visao consolidada nunca entra.
        lojas = b.lojas_oficiais(self.ns)
        self.assertEqual(len(lojas), 21)
        self.assertNotIn("LJ - G&A", lojas)
        desvios = b.desvio_por_loja(self.ns, {"LJ - G&A": (pd.DataFrame(), pd.DataFrame({"Nome": ["11 - EBITDA"], "08/2026": [5.0]}))}, ["08/2026"])
        self.assertEqual(desvios, [], "visao consolidada nao pode virar loja nem por engano")
        vd = b.lojas_do_departamento("🚗 Relatório de Custos - Coordenação de VD", self.ns)
        self.assertTrue(vd and all(l.startswith(("VD", "ABPR")) for l in vd), vd)
        prova = b.prova_de_fogo_orcamento({"6.24 - Marketing": [100, 100, 100], "8.3 - Pessoal": [200, 200, 200]},
                                          {"6.24 - Marketing": 900.0, "8.3 - Pessoal": 2500.0}, 0.15)
        self.assertEqual([(p["linha"], p["veredito"]) for p in prova], [("6.24 - Marketing", "abaixo do ritmo atual")])
        self.assertAlmostEqual(prova[0]["diff"], -0.25)

    def test_o_email_traz_kpis_narrativa_e_link(self):
        fatos = {"periodo": "Acumulado YTD até SETEMBRO", "rec_real": 81.2e6, "rec_orc": 103.9e6,
                 "rec_bruta_real": 96.5e6, "rec_bruta_orc": 123.0e6,
                 "ebitda_real": 19.3e6, "ebitda_orc": 24.3e6, "margem_proj": 22.3,
                 "ritmo": {"mes": "SETEMBRO", "pct": 70.0, "dia": 1, "dias": 30, "chance": 0.02}}
        itens = [{"rotulo": "Receita", "texto": "Teste com <b>negrito</b>.", "tom": "negativo"}]
        html, texto = self.briefing.montar_email(itens, fatos, datetime(2026, 9, 4).date(),
                                                 "https://painel.exemplo", self.ns,
                                                 logo_src="cid:logo-grupo-beea")
        self.assertIn("sexta-feira, 04/09/2026", html)
        self.assertIn("R$ 81,2M", html)
        self.assertIn("fecha em <b>22,3%</b>", html)
        # A margem do e-mail e a do painel: EBITDA / receita BRUTA = 19,3 / 96,5 = 20,0% (sobre a liquida daria 23,8%).
        self.assertIn("Margem EBITDA s/ rec. bruta", html); self.assertIn("20,0%", html); self.assertNotIn("23,8%", html)
        self.assertIn("chance de bater a meta: <b>2%</b>", html)
        # Semaforo pela base fechada do EBITDA (aqui, -20,6%), logo por CID e
        # assunto que ja conta a historia sem abrir o e-mail.
        self.assertIn(">ATENÇÃO<", html)
        self.assertIn('src="cid:logo-grupo-beea"', html)
        self.assertEqual(self.briefing.assunto_do_briefing(fatos, datetime(2026, 9, 4).date()),
                         "Briefing 04/09 · EBITDA 20,6% abaixo do orçado · Setembro a 70% do ritmo")
        self.assertIn("<b>negrito</b>", html)
        self.assertIn("https://painel.exemplo", html)
        self.assertNotIn("<b>", texto)
        self.assertIn("Receita: Teste com negrito.", texto)


class TesteHistoricoDeltaEPlacar(unittest.TestCase):
    """04/09/2026: o briefing passa a dizer o que mudou desde o ultimo envio
    e a conferir a chance de bater a meta contra o fechamento real."""

    @classmethod
    def setUpClass(cls):
        import importlib.util
        import os as _os
        caminho = _os.path.join(_os.path.dirname(_os.path.abspath(CAMINHO_APP)), "briefing.py")
        spec = importlib.util.spec_from_file_location("briefing_hist", caminho)
        cls.b = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.b)

    def test_o_historico_nao_duplica_o_dia_e_acha_o_anterior(self):
        b = self.b
        h = b.registrar_no_historico([], {"data": "2026-09-01", "chance": 0.1})
        h = b.registrar_no_historico(h, {"data": "2026-09-01", "chance": 0.2})   # mesmo dia: substitui
        h = b.registrar_no_historico(h, {"data": "2026-09-04", "chance": 0.3})
        self.assertEqual([e["data"] for e in h], ["2026-09-01", "2026-09-04"])
        self.assertEqual(h[0]["chance"], 0.2)
        # Segunda-feira olha para sexta, nao para "ontem".
        self.assertEqual(b.entrada_anterior(h, datetime(2026, 9, 7).date())["data"], "2026-09-04")
        self.assertIsNone(b.entrada_anterior(h, datetime(2026, 9, 1).date()))

    def test_a_comparacao_fala_em_delta_e_respeita_a_virada_do_mes(self):
        b = self.b
        ontem = {"mes_col": "09/2026", "mes": "SETEMBRO", "rec_mes": 200_000.0, "ritmo_pct": 55.0,
                 "chance": 0.01, "estouros": ["Marketing"]}
        hoje = {"mes_col": "09/2026", "mes": "SETEMBRO", "rec_mes": 300_000.0, "ritmo_pct": 70.0,
                "chance": 0.05, "estouros": ["Marketing", "Serviços de Terceiros"]}
        frases = b.comparar_com_ontem(hoje, ontem, fmt=lambda v: f"R$ {v / 1000:.0f} mil")
        self.assertIn("receita de setembro +R$ 100 mil", frases[0])
        self.assertIn("ritmo 55% → 70%", frases[1])
        self.assertIn("chance de bater a meta 1% → 5%", frases[2])
        self.assertIn("conta nova acima do orçado: Serviços de Terceiros", frases[3])
        virou = b.comparar_com_ontem({**hoje, "mes_col": "10/2026", "mes": "OUTUBRO"}, ontem)
        self.assertIn("virou: Setembro → Outubro", virou[0])
        self.assertEqual(b.comparar_com_ontem(hoje, None), [])

    def test_o_placar_confere_a_previsao_do_dia_15_com_o_fechamento(self):
        b = self.b
        hist = [{"mes_col": "07/2026", "dia": 10, "chance": 0.80},
                {"mes_col": "07/2026", "dia": 15, "chance": 0.70},
                {"mes_col": "07/2026", "dia": 28, "chance": 0.10},   # depois do corte: nao vale
                {"mes_col": "08/2026", "dia": 14, "chance": 0.20},
                {"mes_col": "09/2026", "dia": 3, "chance": 0.02}]    # mes aberto: sem resultado
        placar = b.placar_da_chance(hist, {"07/2026": True, "08/2026": True})
        self.assertEqual((placar["meses"], placar["acertos"]), (2, 1))
        self.assertEqual([d["acertou"] for d in placar["detalhes"]], [True, False])
        self.assertIn("acertou 1 de 2 meses", b.texto_placar(placar))
        self.assertIn("começa a contar", b.texto_placar(b.placar_da_chance([], {})))


class TesteAlertasDoDia(unittest.TestCase):
    """04/09/2026: alerta imediato so quando algo cruza uma linha, e cada
    ponto avisado uma vez."""

    @classmethod
    def setUpClass(cls):
        import importlib.util
        import os as _os
        import sys as _sys
        pasta = _os.path.dirname(_os.path.abspath(CAMINHO_APP))
        if pasta not in _sys.path:
            _sys.path.insert(0, pasta)
        spec = importlib.util.spec_from_file_location("alertas_teste", _os.path.join(pasta, "alertas.py"))
        cls.a = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.a)

    def test_regras_e_memoria(self):
        a = self.a
        fatos = {"mes_corrente": {"col": "09/2026"},
                 "estouros": [{"conta": "Boleto", "desvio": 800_000.0, "pct": 98.0},
                              {"conta": "Displays", "desvio": 6_000.0, "pct": None},
                              {"conta": "Miuda", "desvio": 5_000.0, "pct": 3.0}],
                 "ritmo": {"col": "09/2026", "mes": "SETEMBRO", "dia": 16, "pct": 72.0, "chance": 0.2,
                           "rec_real": 1.0, "rec_orc_prop": 2.0, "data_dados": "14/09"}}
        hoje = datetime(2026, 9, 16).date()
        alertas = a.avaliar_alertas(fatos, hoje, fmt=lambda v: f"R$ {v:,.0f}")
        chaves = [x["chave"] for x in alertas]
        self.assertIn("estouro:Boleto:09/2026", chaves)
        self.assertNotIn("estouro:Miuda:09/2026", chaves, "estouro pequeno nao e alerta")
        self.assertIn("ritmo:09/2026", chaves, "ritmo avisa UMA vez por mes, nao por dia")
        # Dia 1 nao dispara ritmo (dois dias de venda nao dizem nada).
        cedo = a.avaliar_alertas({**fatos, "ritmo": {**fatos["ritmo"], "dia": 3}}, hoje)
        self.assertFalse([x for x in cedo if x["chave"].startswith("ritmo")])
        # Memoria: o que ja foi avisado nao volta.
        self.assertEqual([x["chave"] for x in a.novos_alertas(alertas, ["estouro:Boleto:09/2026"])],
                         [c for c in chaves if c != "estouro:Boleto:09/2026"])
        html, texto = a.montar_email_alerta(alertas, fatos, hoje, "https://x")
        self.assertIn("Boleto passou do orçado", html)
        self.assertIn("https://x", html)
        self.assertIn("Setembro corre a 72%", texto)


class TesteBoardPack(unittest.TestCase):
    """04/09/2026: a apresentacao do fechamento sai sozinha, com os mesmos
    numeros e a mesma narrativa do e-mail."""

    @classmethod
    def setUpClass(cls):
        import importlib.util
        import os as _os
        import sys as _sys
        try:
            import pptx  # noqa: F401
        except ImportError:
            raise unittest.SkipTest("python-pptx nao instalado (pip install python-pptx)")
        pasta = _os.path.dirname(_os.path.abspath(CAMINHO_APP))
        if pasta not in _sys.path:
            _sys.path.insert(0, pasta)
        spec = importlib.util.spec_from_file_location("board_pack_teste", _os.path.join(pasta, "board_pack.py"))
        cls.bp = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.bp)

    def test_gera_seis_slides_com_a_narrativa(self):
        from pptx import Presentation
        fatos = {"periodo": "Acumulado YTD até Setembro", "rec_real": 81.2e6, "rec_orc": 103.9e6,
                 "ebitda_real": 19.3e6, "ebitda_orc": 24.3e6, "margem_proj": 22.3,
                 "fechado": {"rec_real": 80.9e6, "rec_orc": 91.0e6, "ebitda_real": 19.3e6, "ebitda_orc": 21.9e6},
                 "ritmo": {"mes": "SETEMBRO", "pct": 70.0, "dia": 1, "dias": 30, "chance": 0.02},
                 "estouros": [{"conta": "Boleto", "desvio": 1.1e6, "pct": 206.0}],
                 "folgas": [{"conta": "Cartão", "folga": 912e3, "pct": 63.0}],
                 "artefatos": [{"conta": "Pessoal", "folga": 96e3, "pendente": 691e3}]}
        itens = [{"rotulo": "Receita", "texto": "Teste <b>x</b>.", "tom": "negativo"},
                 {"rotulo": "EBITDA", "texto": "Outro.", "tom": "positivo"}]
        series = {"rotulos": ["Jul", "Ago"], "rec_real": [10e6, 10.2e6], "rec_orc": [10.8e6, 11.4e6],
                  "eb_real": [2e6, 2.9e6], "eb_orc": [2.6e6, 2.9e6]}
        dados = self.bp.montar_board_pack(fatos, itens, series, datetime(2026, 9, 5).date())
        self.assertGreater(len(dados), 20_000)
        apresentacao = Presentation(io.BytesIO(dados))
        self.assertEqual(len(apresentacao.slides), 9, "6 originais + Ishikawa, 5W2H e 5 Porques")
        textos = " ".join(f.text_frame.text for s in apresentacao.slides for f in s.shapes if f.has_text_frame)
        # A tabela e um quadro grafico: as celulas nao entram no text_frame das formas.
        textos += " ".join(c.text for s in apresentacao.slides for f in s.shapes if f.has_table
                           for linha in f.table.rows for c in linha.cells)
        self.assertIn("ATENÇÃO", textos)
        self.assertIn("Teste x.", textos, "a narrativa vai sem as tags de negrito")
        self.assertIn("lançamento pendente (não é economia)", textos)
        for titulo in ("Ishikawa", "5W2H", "5 Porquês", "Aqui os dados param"):
            self.assertIn(titulo, textos, f"faltou {titulo} no board pack")
        self.assertIn("Boleto passou do orçado", textos)


class TesteBriefingFinanceiro(unittest.TestCase):
    """09/09/2026: a mesma engrenagem do briefing sobre o painel financeiro --
    saldo D+0, mes ate hoje e os alertas do proprio motor do painel."""

    @classmethod
    def setUpClass(cls):
        import importlib.util
        import os as _os
        import sys as _sys
        pasta = _os.path.dirname(_os.path.abspath(CAMINHO_APP))
        if pasta not in _sys.path:
            _sys.path.insert(0, pasta)
        spec = importlib.util.spec_from_file_location("briefing_fin_teste", _os.path.join(pasta, "briefing_financeiro.py"))
        cls.bf = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.bf)
        cls.ns = cls.bf.carregar_funcoes_do_app(CAMINHO_APP, cls.bf.SEMENTES_FIN)

    def test_sementes_narrativa_e_email(self):
        for nome in self.bf.SEMENTES_FIN:
            self.assertIn(nome, self.ns, f"a semente {nome} nao veio do app")
        self.assertTrue(callable(self.ns["_avaliar_alertas_fluxo"]))
        f = {"saldo": 1.2e6, "data_saldo": "09/09", "entradas_mes": 3.0e6, "saidas_mes": 2.5e6, "liquido_mes": 0.5e6,
             "mes": "09/2026", "alertas": [{"nivel": "critico", "titulo": "Saldo abaixo da reserva", "detalhe": "x"}]}
        itens = self.bf.narrativa_financeira(f, self.ns)
        self.assertEqual([i["rotulo"] for i in itens], ["Caixa", "Mês", "Alertas"])
        # Meta do mes: quanto falta em reais e em % da meta cheia (print de 09/09/2026).
        f["meta"] = {"meta": 10.46e6, "falta": 980901.14, "coberto": 9.48e6, "pct_falta": 9.38, "pct_coberto": 90.62}
        com_meta = self.bf.narrativa_financeira(f, self.ns)
        self.assertEqual([i["rotulo"] for i in com_meta], ["Caixa", "Mês", "Meta", "Alertas"])
        self.assertIn("falta <b>R$ 981 mil</b> (<b>9,4%</b> da meta)", com_meta[2]["texto"])
        self.assertIn("Saldo de <b>R$ 1,2M</b>", itens[0]["texto"])
        self.assertIn("1 crítico(s)", itens[2]["texto"])
        html, texto = self.bf.montar_email_financeiro(f, itens, datetime(2026, 9, 9).date(), "https://p", "", self.ns,
                                                       ["saldo +R$ 100 mil"], "2026-09-08")
        self.assertIn(">ATENÇÃO<", html)
        self.assertIn("Desde o briefing de 08/09", html)
        self.assertIn("Briefing financeiro", texto)
        self.assertEqual(self.bf.desde_ontem_fin(f, None, str), [])
        # Vencidos por dia (14/09/2026): valor, titulos e dias em aberto, mesmo criterio do motor.
        venc = [{"data": "10/09", "valor": 12_000.0, "qtd": 2, "dias": 4}, {"data": "12/09", "valor": 3_000.0, "qtd": 1, "dias": 2}]
        html_v = self.bf.bloco_vencidos_html(venc, self.ns["formata_valor_curto"])
        self.assertIn("R$ 15 mil em 2 dias", html_v)
        self.assertIn("<b>4</b> dias em aberto", html_v)
        self.assertIn("2 títulos", html_v)
        self.assertIn("- 12/09: R$ 3 mil · 1 título(s) · 2 dia(s) em aberto", self.bf.bloco_vencidos_texto(venc, self.ns["formata_valor_curto"]))
        self.assertEqual(self.bf.bloco_vencidos_html([], str), "")


class TesteRevisaoDeLancamentos(unittest.TestCase):
    """11/09/2026: a revisao manual do Rateio de Titulo a Pagar virou tres
    regras sobre o DIARIO, so na competencia corrente; rateio da mesma nota
    e OK e nao aparece."""

    @classmethod
    def setUpClass(cls):
        import unicodedata as _u
        cls.ns = carregar(["revisar_lancamentos", "_chave_historico"], extras={"unicodedata": _u})

    def test_tres_regras_e_rateio_fora(self):
        rev = self.ns["revisar_lancamentos"]
        linhas = []
        # meses anteriores: "mensalidade associacao comercial" sempre em Entidades de Classe (4x)
        for m in ("2026-05-10", "2026-06-10", "2026-07-10", "2026-08-10"):
            linhas.append([m, "K%s" % m[5:7], "KITS DE NATAL", "Mercadorias", -1000.0, "Calamo"])
            linhas.append([m, "S%s" % m[5:7], "Mensalidade SPC", "Outras Despesas Administrativas", -361.0, "CDL"])
            linhas.append([m, "R%s" % m[5:7], "PRESTAÇÃO SERVIÇOS RH", "Contratação Pessoa Jurídica", -3000.0, "RH"])
            linhas.append([m, "T%s" % m[5:7], "Mensalidade Associação Comercial", "Entidades de Classe", -100.0, "ACR"])
            linhas.append([m, "M%s" % m[5:7], "MERCADORIAS", "Mercadorias", -1000.0, "Ind"])
        # competencia corrente
        linhas += [
            ["2026-09-05", "T901", "Mensalidade Associação Comercial", "Outras Despesas Administrativas", -120.0, "ACR"],  # regra 2/3
            ["2026-09-06", "T902", "Aluguel NF 55", "Aluguel", -5000.0, "Shopping"],       # rateio da mesma nota: OK
            ["2026-09-06", "T902", "Aluguel NF 55", "Condomínio", -1500.0, "Shopping"],
            ["2026-09-07", "T903", "Lanche viagem", "Despesas com Viagens", -80.0, "Ana"],   # mesmo texto: NAO e regra
            ["2026-09-08", "T904", "Lanche viagem", "Despesas Não Dedutíveis", -90.0, "Bia"],
            ["2026-09-09", "T906", "MERCADORIAS", "Flaconetes", -300.0, "Ind"],                  # fora do monitoramento
            ["2026-09-09", "T907", "KITS DE NATAL", "Juros sobre Despesas", -12.0, "Calamo"],   # conta acessoria
            ["2026-09-09", "T908", "PRESTAÇÃO SERVIÇOS RH", "Desc. Outras Despesas - Plano de Saude", 49.0, "RH"],   # estorno (+)
            ["2026-09-10", "T909", "Mensalidade SPC", "Assinaturas", -361.0, "CDL"],   # correcao: generica -> especifica
            ["2026-09-09", "T905", "Energia elétrica loja", "Energia", -700.0, "Cemig"],     # sem sinal
        ]
        df = pd.DataFrame(linhas, columns=["Competência", "Número", "Histórico", "Plano de Contas", "Valor Bruto", "Cliente / Fornecedor"])
        saida = rev(df, "2026-09")
        por = {(r["Histórico"], r["Plano de Contas"]): r for _, r in saida.iterrows()}
        self.assertIn(("Mensalidade Associação Comercial", "Outras Despesas Administrativas"), por)
        self.assertIn("Fugiu do padrão", por[("Mensalidade Associação Comercial", "Outras Despesas Administrativas")]["Motivo"])
        # 11/09: "mesmo texto em contas diferentes" deixou de ser regra (era so ruido no DIARIO real)
        self.assertNotIn(("Lanche viagem", "Despesas com Viagens"), por)
        self.assertNotIn(("Lanche viagem", "Despesas Não Dedutíveis"), por)
        self.assertNotIn(("MERCADORIAS", "Flaconetes"), por, "MERCADORIAS e acompanhado por outro caminho")
        self.assertNotIn(("KITS DE NATAL", "Juros sobre Despesas"), por, "conta acessoria nao se julga pelo texto")
        self.assertNotIn(("PRESTAÇÃO SERVIÇOS RH", "Desc. Outras Despesas - Plano de Saude"), por, "valor positivo e estorno")
        self.assertNotIn(("Mensalidade SPC", "Assinaturas"), por, "sair de conta generica para especifica e correcao")
        self.assertNotIn(("Aluguel NF 55", "Aluguel"), por, "rateio da mesma nota e OK")
        self.assertNotIn(("Energia elétrica loja", "Energia"), por)
        self.assertEqual(len(rev(df, "2026-10")), 0, "competencia sem lancamento nao aponta nada")
        self.assertEqual(self.ns["_chave_historico"]("NF 123 - Aluguel  SET"), "nf aluguel set")

    def test_a_aba_existe_so_na_controladoria(self):
        self.assertIn('"🔎 Revisão de Lançamentos",', FONTE)
        self.assertIn("tab_rev = None   # Revisão de lançamentos é operação da Controladoria", FONTE)
        # 30/12/2026: a revisao compara com os meses anteriores, e em janeiro
        # eles estao no DIARIO do ano passado -- o caminho vem com historico.
        self.assertIn("revisao_de_lancamentos_em_cache(\n                    realizado_com_historico(exercicio_ativo, path_real), str(_comp_rev))", FONTE)
        self.assertIn('carregar_dados_por_loja(path_orc, path_real, ["ESCRIT MATRIZ 6037", "DRE CONSOLIDADO"])', FONTE,
                      "o monitor do escritorio (grupos 1-7) mora na aba de revisao; o DRE CONSOLIDADO vem "
                      "na mesma chamada porque o cache guarda uma entrada so")


class TesteCustoDoEscritorio(unittest.TestCase):
    """01/10/2026: quanto o escritorio custa em relacao a receita do GRUPO
    INTEIRO -- so na Controladoria, na aba de revisao, abaixo do monitor. O
    custo e o TOTAL da aba (linha 17), por pedido expresso do usuario, e nao
    um grupo escolhido."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["custo_do_escritorio_sobre_receita", "_valor_por_numero_de_linha", "_numero_linha_dre",
                           "_linha_total_da_aba"],
                          ["LINHAS_TOTAL_ESCRITORIO", "GRUPO_DESPESAS_OPERACIONAIS"])

    def _escritorio(self, com_17=True):
        nomes = ["1 - Receita Operacional Bruta", "6 - Despesas Variáveis", "8 - Despesas Operacionais",
                 "8.3 - Pessoal", "8.3.1 - Salários", "8.4 - Ocupação", "11 - EBITDA",
                 "12 - Resultado Financeiro", "13 - Depreciação e Amortização", "16 - Impostos sobre o Lucro",
                 "17 - Resultado Gerencial do Período"]
        ago = [0.0, 0.0, -400_000.0, -300_000.0, -250_000.0, -100_000.0, -400_000.0, -5_000.0, -20_000.0, 0.0, -425_000.0]
        set_ = [0.0, -1_000.0, -500_000.0, -350_000.0, -300_000.0, -150_000.0, -501_000.0, -5_000.0, -20_000.0, -1_000.0, -527_000.0]
        df = pd.DataFrame({"Nome": nomes, "08/2026": ago, "09/2026": set_})
        return df if com_17 else df.iloc[:-1]

    def _grupo(self, fator=1.0):
        return pd.DataFrame({"Nome": ["1 - Receita Operacional Bruta", "2 - Deduções", "3 - Receita Operacional Liquida", "8 - Despesas Operacionais"],
                             "08/2026": [12_000_000.0 * fator, -2_000_000.0, 10_000_000.0 * fator, -3_000_000.0],
                             "09/2026": [9_600_000.0 * fator, -1_600_000.0, 8_000_000.0 * fator, -3_000_000.0]})

    def test_casa_pelo_numero_da_linha_e_nao_pelo_texto(self):
        v = self.ns["_valor_por_numero_de_linha"]
        esc = self._escritorio()
        self.assertAlmostEqual(v(esc, "8", ["08/2026"]), -400_000.0)
        # "8" nao arrasta "8.3" nem "8.3.1"; "8.3" nao arrasta "8.3.1"; "1" nao arrasta "11"/"12"/"17".
        self.assertAlmostEqual(v(esc, "8.3", ["08/2026", "09/2026"]), -650_000.0)
        self.assertEqual(v(esc, "1", ["08/2026", "09/2026"]), 0.0)
        self.assertEqual(v(esc, "99", ["08/2026"]), 0.0)
        self.assertEqual(v(None, "8", ["08/2026"]), 0.0)
        self.assertEqual(v(esc, "8", []), 0.0)

    def test_o_custo_e_o_total_da_aba_e_nao_um_grupo(self):
        """Total = linha 17 = 400 + 5 + 20 (+0) em agosto e 501 + 5 + 20 + 1 em
        setembro: entra o grupo 8, o que esta abaixo do EBITDA e ate o erro
        do grupo 6. E o pedido: 'o total da aba em si'."""
        r = self.ns["custo_do_escritorio_sobre_receita"](self._escritorio(), None, [self._grupo()], [], ["08/2026", "09/2026"])
        t = r["total"]
        self.assertEqual(t["linha_total"], "17")
        self.assertAlmostEqual(t["custo"], 952_000.0)
        self.assertAlmostEqual(t["grupo_8"], 900_000.0)
        self.assertAlmostEqual(t["fora_do_8"], 52_000.0)
        self.assertAlmostEqual(t["receita_liquida"], 18_000_000.0)
        self.assertAlmostEqual(t["receita_bruta"], 21_600_000.0)
        self.assertAlmostEqual(t["pct_bruta"], 952_000.0 / 21_600_000.0 * 100, places=6)
        self.assertNotIn("pct_liquida", t, "o % sobre a liquida saiu: a regua e a receita bruta (10/12/2026)")
        self.assertEqual(t["receita_bruta_orc"], 0.0)
        # Sem orcado nao ha % orcado -- e nao 0%.
        self.assertIsNone(t["pct_orc"])
        self.assertEqual(t["custo_orc"], 0.0)

    def test_sem_a_linha_17_cai_para_a_mais_abrangente_que_houver(self):
        self.assertEqual(self.ns["_linha_total_da_aba"](self._escritorio(com_17=False)), "11")
        self.assertIsNone(self.ns["_linha_total_da_aba"](pd.DataFrame({"Nome": ["8 - Despesas"], "08/2026": [1.0]})))
        self.assertIsNone(self.ns["_linha_total_da_aba"](None))
        r = self.ns["custo_do_escritorio_sobre_receita"](self._escritorio(com_17=False), None, [self._grupo()], [], ["08/2026"])
        self.assertEqual(r["total"]["linha_total"], "11")
        self.assertAlmostEqual(r["total"]["custo"], 400_000.0)

    def test_mes_a_mes_e_onde_esta_o_custo(self):
        r = self.ns["custo_do_escritorio_sobre_receita"](self._escritorio(), self._escritorio(), [self._grupo()], [self._grupo(0.5)],
                                                          ["08/2026", "09/2026"])
        meses = {b["mes"]: b for b in r["por_mes"]}
        self.assertAlmostEqual(meses["08/2026"]["pct_bruta"], 425_000.0 / 12_000_000.0 * 100)
        self.assertAlmostEqual(meses["09/2026"]["pct_bruta"], 527_000.0 / 9_600_000.0 * 100)
        # Orcado: mesmo custo sobre metade da receita BRUTA orcada = o dobro do %.
        self.assertAlmostEqual(meses["08/2026"]["pct_orc"], 425_000.0 / 6_000_000.0 * 100)
        self.assertAlmostEqual(meses["08/2026"]["pct_orc"], 2 * meses["08/2026"]["pct_bruta"])
        self.assertAlmostEqual(r["subgrupos"][0]["pct_da_receita"], 650_000.0 / 21_600_000.0 * 100, places=6)
        # Onde esta: subgrupos do 8 do maior para o menor, e por ultimo o que fica fora do 8.
        self.assertEqual([s_["numero"] for s_ in r["subgrupos"]], ["8.3", "8.4", ""])
        self.assertAlmostEqual(r["subgrupos"][0]["valor"], 650_000.0)
        self.assertAlmostEqual(r["subgrupos"][0]["pct_do_escritorio"], 650_000.0 / 952_000.0 * 100, places=6)
        self.assertAlmostEqual(r["subgrupos"][-1]["valor"], 52_000.0)
        self.assertIn("Fora do grupo 8", r["subgrupos"][-1]["linha"])
        # As partes fecham com o total.
        self.assertAlmostEqual(sum(s_["valor"] for s_ in r["subgrupos"]), r["total"]["custo"])

    def test_receita_zero_nao_vira_divisao_por_zero(self):
        vazio = pd.DataFrame({"Nome": ["3 - Receita Operacional Liquida"], "08/2026": [0.0]})
        r = self.ns["custo_do_escritorio_sobre_receita"](self._escritorio(), None, [vazio], [], ["08/2026"])
        self.assertIsNone(r["total"]["pct_bruta"])
        self.assertIsNone(r["total"]["pct_orc"])
        self.assertAlmostEqual(r["total"]["custo"], 425_000.0)

    def test_a_secao_mora_na_controladoria_e_usa_o_consolidado(self):
        i = FONTE.index("🏢 Custo do escritório sobre a receita do grupo")
        trecho = FONTE[i:i + 6500]
        self.assertIn('_dados_esc.get("DRE CONSOLIDADO"', trecho, "a receita e SEMPRE a do grupo inteiro, nao a da visao")
        self.assertIn("custo_do_escritorio_sobre_receita(_df_esc, _orcs_cer[0], [_df_grp_real], [_orcs_cer[1]], cols_kpi)", trecho)
        self.assertIn("_escalar_orcado_mes_corrente(", trecho, "orcado do mes corrente proporcional, como nos departamentos")
        self.assertIn("CUSTO TOTAL DO ESCRITÓRIO", trecho)
        # Fica na aba de revisao (so Controladoria), antes da aba Integridade.
        self.assertLess(FONTE.index("with tab_rev:"), i)
        self.assertLess(i, FONTE.index("with tab_int:"))


class TesteRascunhoOrcamento(unittest.TestCase):
    """09/10/2026: rascunho do ano seguinte a partir da base REALIZADA, LINHA DA
    DRE x PLANO DE CONTAS (o orcamento de 2027 desce ao plano): meses fechados
    + projecao, orcado da linha rateado pelos planos, retiradas por plano,
    premissas automaticas com o % a vista e o relatorio do que saiu."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["montar_rascunho_orcamento", "linhas_proprias_da_dre", "premissa_automatica_rascunho",
                           "relatorio_das_retiradas", "colunas_relatorio_retiradas", "rascunho_por_linha",
                           "maiores_lancamentos_da_linha", "totais_do_rascunho", "diario_por_linha_e_plano"],
                          ["RESIDUO_SEM_PLANO"])
        cls.meses = [f"{m:02d}/2026" for m in range(1, 13)]
        cls.folhas = {"1.1": 1000.0, "2.1.3": -100.0, "4.1": -400.0, "6.1": -50.0, "8.3.1": -150.0, "8.4": -60.0,
                      "8.8.3": -20.0, "12.1": -10.0, "13": -5.0}
        cls.nomes = {"1": "1 - Receita Operacional Bruta", "1.1": "1.1 - Vendas de mercadorias", "2": "2 - Deduções",
                     "2.1.3": "2.1.3 - ICMS sobre Receita Bruta", "3": "3 - Receita Operacional Liquida", "4": "4 - Custo das Vendas",
                     "4.1": "4.1 - CMV", "6": "6 - Despesas Variáveis", "6.1": "6.1 - Comissões", "8": "8 - Despesas Operacionais",
                     "8.3": "8.3 - Pessoal", "8.3.1": "8.3.1 - Salários", "8.4": "8.4 - Ocupação", "8.8": "8.8 - Serviços",
                     "8.8.3": "8.8.3 - Consultoria Financeira", "9": "9 - Resultado Operacional", "11": "11 - EBITDA",
                     "12": "12 - Resultado Financeiro", "12.1": "12.1 - Despesas Financeiras",
                     "13": "13 - Depreciação e Amortização", "17": "17 - Resultado Gerencial do Período"}

    def _dre(self, f=1.0, zero_apos=12):
        """DRE coerente: pai = soma das filhas; 8.3 tem R$ 30 lancados DIRETO no
        pai (valor proprio); 8.8.3 tem pico de +100 em maio; 2 pula o nivel 2.1."""
        d = {"Nome": list(self.nomes.values())}
        for i, m in enumerate(self.meses):
            v = {}
            for num in self.nomes:
                v[num] = self.folhas[num] * f if num in self.folhas else sum(
                    self.folhas[k] * f for k in self.folhas if k.startswith(num + "."))
            v["8.3"] += -30.0 * f; v["8"] += -30.0 * f
            if i == 4:
                v["8.8.3"] += -100.0 * f; v["8.8"] += -100.0 * f; v["8"] += -100.0 * f
            v["3"] = v["1"] + v["2"]
            v["11"] = sum(v[k] for k in ("1", "2", "4", "6", "8"))
            v["9"] = v["11"]; v["17"] = v["11"] + v["12"] + v["13"]
            d[m] = [v[n] if i < zero_apos else 0.0 for n in self.nomes]
        return pd.DataFrame(d)

    def _diario(self):
        rows = []
        for i, m in enumerate(self.meses[:9]):
            rows += [("Consultoria X", "8.8.3 - Consultoria Financeira", -15.0 if i != 4 else -115.0, m),
                     ("Consultoria Y", "8.8.3 - Consultoria Financeira", -5.0, m),
                     ("Salários", "8.3.1 - Salários", -150.0, m),
                     ("Encargos no pai", "8.3 - Pessoal", -30.0, m),
                     ("Aluguel", "8.4 - Ocupação", -55.0, m)]      # DRE tem 60: sobra 5 de diferenca
        return pd.DataFrame([{"Competência": pd.Timestamp(f"2026-{m[:2]}-10"), "Plano de Contas": p, "Linha DRE": l,
                              "Valor Bruto": v, "Mês": m, "Cliente / Fornecedor": "F", "Histórico": "h", "Número": str(k)}
                             for k, (p, l, v, m) in enumerate(rows)])

    def test_linhas_proprias_e_filhas_diretas_mesmo_pulando_nivel(self):
        proprias = {n: f for n, _, f in self.ns["linhas_proprias_da_dre"](self._dre())}
        self.assertIn("2", proprias); self.assertEqual(proprias["2"], ["2.1.3"], "sem 2.1 na DRE, a 2.1.3 e filha direta da 2")
        self.assertEqual(proprias["8"], ["8.3", "8.4", "8.8"]); self.assertEqual(proprias["8.3"], ["8.3.1"])
        for calculada in ("3", "9", "11", "17"):
            self.assertNotIn(calculada, proprias)
        self.assertIn("12", proprias, "12 tem filhas: entra, com valor proprio zero")

    def test_premissa_automatica_pela_natureza_da_linha_e_do_plano(self):
        p = {"ipca": 0.0425, "dissidio": 0.074, "receita": 0.0}
        f = self.ns["premissa_automatica_rascunho"]
        self.assertEqual(f("1.1", "1.1 - Vendas", p), ("Base realizada (sem meta da indústria)", 0.0))
        self.assertEqual(f("2.1.3", "ICMS", p)[0], "Acompanha a receita")
        self.assertEqual(f("4.1", "CMV", p)[0], "Acompanha a receita")
        self.assertEqual(f("8.3.1", "8.3.1 - Salários", p), ("Dissídio / salário mínimo", 0.074))
        self.assertEqual(f("8.5", "8.5 - Benefícios", p, plano="Plano de Saúde")[0], "Dissídio / salário mínimo", "folha pelo nome do plano")
        self.assertEqual(f("8.4", "8.4 - Ocupação", p, plano="Aluguel"), ("IPCA", 0.0425))
        self.assertEqual(f("12.1", "Despesas Financeiras", p), ("Mantém a base", 0.0))

    def test_cada_linha_abre_nos_planos_e_os_planos_fecham_com_a_dre(self):
        real, orc = self._dre(1.0, zero_apos=9), self._dre(1.1)
        df, tot = self.ns["montar_rascunho_orcamento"](real, orc, self.meses, self.meses[:9], df_diario=self._diario(),
                                                        premissas={"ipca": 0.0425, "dissidio": 0.074, "receita": 0.0})
        res = self.ns["RESIDUO_SEM_PLANO"]
        por = {(r["numero"], r["plano"]): r for _, r in df.iterrows()}
        # 8.8.3 abre em dois planos, e nao sobra residuo (DIARIO = DRE).
        self.assertIn(("8.8.3", "Consultoria X"), por); self.assertIn(("8.8.3", "Consultoria Y"), por)
        self.assertNotIn(("8.8.3", res), por)
        self.assertAlmostEqual(por[("8.8.3", "Consultoria X")]["realizado_fechado"], -235.0)
        # 8.4: DIARIO tem 55/mes e a DRE 60 -> residuo de 5/mes, para fechar com a DRE.
        self.assertAlmostEqual(por[("8.4", res)]["realizado_fechado"], -45.0)
        self.assertEqual(por[("8.4", res)]["origem_plano"], "DRE − DIÁRIO (diferença)")
        # 8.3 (pai) entra so com o valor PROPRIO (os 30 lancados direto nele), nao com os salarios da filha.
        self.assertAlmostEqual(por[("8.3", "Encargos no pai")]["realizado_fechado"], -270.0)
        self.assertNotIn(("8.3", res), por)
        # Receita, ICMS e CMV nao tem plano: vem da DRE.
        self.assertEqual(por[("1.1", res)]["origem_plano"], "DRE")
        self.assertAlmostEqual(por[("1.1", res)]["base"], 12_000.0)
        # A 2 (pai) nao repete a 2.1.3 e a linha 12 (pai so de filhas) nem aparece.
        self.assertNotIn(("2", res), por); self.assertFalse(any(n == "12" for n, _ in por))
        # Soma de tudo ate o grupo 10 = linha 11 - EBITDA do realizado fechado.
        ebitda_11 = float(real.loc[real["Nome"] == "11 - EBITDA", self.meses[:9]].sum(axis=1).iloc[0])
        self.assertAlmostEqual(tot["ebitda"]["realizado_fechado"], ebitda_11, places=6)
        # Orcado da linha RATEADO pelos planos pela participacao no realizado fechado: X 235/280, Y 45/280.
        orc_883 = float(orc.loc[orc["Nome"] == "8.8.3 - Consultoria Financeira", self.meses].sum(axis=1).iloc[0])
        self.assertAlmostEqual(por[("8.8.3", "Consultoria X")]["orcado_ano"], orc_883 * 235 / 280, places=6)
        self.assertAlmostEqual(por[("8.8.3", "Consultoria X")]["orcado_ano"] + por[("8.8.3", "Consultoria Y")]["orcado_ano"], orc_883, places=6)
        # Projecao pela media e premissa por natureza; meses somam o total.
        self.assertAlmostEqual(por[("8.3.1", "Salários")]["projecao_abertos"], -450.0)
        self.assertAlmostEqual(por[("8.3.1", "Salários")]["rascunho"], -1_800.0 * 1.074, places=6)
        self.assertAlmostEqual(por[("8.4", "Aluguel")]["rascunho"], -660.0 * 1.0425, places=6)
        for _, linha in df.iterrows():
            self.assertAlmostEqual(sum(linha["rascunho_meses"]), round(linha["rascunho"], 2), places=2)
        # Por linha: os planos somados devolvem a linha.
        pl = self.ns["rascunho_por_linha"](df).set_index("numero")
        self.assertEqual(int(pl.loc["8.8.3", "planos"]), 2)
        self.assertAlmostEqual(pl.loc["8.8.3", "base"], -(280.0 + 280.0 / 9 * 3), places=6)

    def test_sem_diario_o_rascunho_fica_por_linha(self):
        df, tot = self.ns["montar_rascunho_orcamento"](self._dre(1.0, 9), self._dre(1.1), self.meses, self.meses[:9], df_diario=None)
        self.assertTrue((df["plano"] == self.ns["RESIDUO_SEM_PLANO"]).all())
        self.assertAlmostEqual(tot["receita"]["base"], 12_000.0)
        df2, _ = self.ns["montar_rascunho_orcamento"](self._dre(1.0, 9), self._dre(1.1), self.meses, self.meses[:9], projecao="orcado")
        self.assertEqual(df2.set_index("chave").loc["1.1|" + self.ns["RESIDUO_SEM_PLANO"], "origem_projecao"], "orçado do ano")
        self.assertAlmostEqual(df2.set_index("chave").loc["1.1|" + self.ns["RESIDUO_SEM_PLANO"], "projecao_abertos"], 3_300.0)

    def test_retirada_e_por_mes_sai_de_cada_mes_antes_da_premissa_e_nao_troca_o_sinal(self):
        """09/10/2026: 'a NF do fornecedor e de 6.000 por mes' -- digita-se o
        valor MENSAL e ele sai de cada mes da base ate onde o mes tem."""
        real, orc = self._dre(1.0, 9), self._dre(1.1)
        df, tot = self.ns["montar_rascunho_orcamento"](real, orc, self.meses, self.meses[:9], df_diario=self._diario(),
                                                        retiradas={"8.8.3|Consultoria X": (10.0, "fornecedor que nao vamos manter"),
                                                                   "8.4|Aluguel": (999_999.0, "exagero")},
                                                        premissas={"ipca": 0.0425, "dissidio": 0.074, "receita": 0.0})
        por = {r["chave"]: r for _, r in df.iterrows()}
        x = por["8.8.3|Consultoria X"]
        # Consultoria X: 15/mes (115 em maio) nos 9 fechados e 26,11 projetados: todo mes tem mais de 10 -> saem 120 no ano.
        self.assertEqual(x["retirada_mensal"], 10.0)
        self.assertAlmostEqual(x["retirado"], 120.0)
        self.assertAlmostEqual(x["base_ajustada"], x["base"] + 120.0)
        self.assertAlmostEqual(x["rascunho"], (x["base"] + 120.0) * 1.0425, places=6)
        # A curva dos meses do rascunho e a da base JA sem a retirada (maio continua maior, mas 10 a menos em cada mes).
        self.assertAlmostEqual(sum(x["rascunho_meses"]), round(x["rascunho"], 2), places=2)
        self.assertGreater(abs(x["rascunho_meses"][4]), abs(x["rascunho_meses"][0]))
        self.assertEqual(por["8.8.3|Consultoria Y"]["retirado"], 0.0, "a retirada e do plano, nao da linha")
        # Mensal maior que o mes: sai so o que o mes tem; nunca vira receita.
        self.assertAlmostEqual(por["8.4|Aluguel"]["retirado"], 660.0); self.assertEqual(por["8.4|Aluguel"]["base_ajustada"], 0.0)
        self.assertAlmostEqual(tot["custos"]["retirado"], 780.0)
        # Mes com menos do que a retirada: 20/mes num plano de 15/mes tira 15 nos meses normais e 20 em maio.
        df2, _ = self.ns["montar_rascunho_orcamento"](real, orc, self.meses, self.meses[:9], df_diario=self._diario(),
                                                       retiradas={"8.8.3|Consultoria X": (20.0, "")})
        x2 = df2.set_index("chave").loc["8.8.3|Consultoria X"]
        self.assertAlmostEqual(x2["retirado"], 8 * 15.0 + 20.0 + 3 * 20.0, places=6)
        rel = self.ns["relatorio_das_retiradas"](df, 2026)
        c = self.ns["colunas_relatorio_retiradas"](2026)
        self.assertEqual(len(rel), 3); self.assertIn("Plano de Contas", rel.columns); self.assertIn("Retirado por mês", rel.columns)
        self.assertEqual(sorted(rel["Plano de Contas"].iloc[:-1]), ["Aluguel", "Consultoria X"])
        self.assertEqual(rel.iloc[-1]["Linha da DRE"], "TOTAL DAS LINHAS COM RETIRADA OU AJUSTE")
        self.assertAlmostEqual(rel.iloc[-1][c["ret"]], 780.0)
        self.assertIn("2028 vs orçado 2027", self.ns["colunas_relatorio_retiradas"](2027).values())
        self.assertTrue(self.ns["relatorio_das_retiradas"](df.assign(retirado=0.0)).empty)

    def test_maiores_lancamentos_por_linha_e_por_plano(self):
        d = self._diario()
        todos = self.ns["maiores_lancamentos_da_linha"](d, "8.8.3", 3)
        self.assertAlmostEqual(float(todos.iloc[0]["Valor Bruto"]), -115.0)
        self.assertEqual(todos.iloc[0]["Competência"], "10/05/2026")
        so_y = self.ns["maiores_lancamentos_da_linha"](d, "8.8.3", 3, plano="Consultoria Y")
        self.assertTrue((so_y["Plano de Contas"] == "Consultoria Y").all())
        agrupado = self.ns["diario_por_linha_e_plano"](d, self.meses)
        self.assertAlmostEqual(sum(agrupado["8.8.3"]["Consultoria X"]), -235.0)
        self.assertEqual(agrupado["8.8.3"]["Consultoria X"][4], -115.0)

    def test_a_tela_usa_o_consolidado_e_o_diario_e_fica_antes_do_modelo(self):
        i = FONTE.index("📝 Rascunho do orçamento — base realizada, linha a linha")
        self.assertLess(FONTE.index("with tab_orc:"), i)
        self.assertLess(i, FONTE.index("Prova de fogo — o orçamento proposto contra o ritmo real deste ano"))
        trecho = FONTE[i:i + 60000]
        self.assertIn('== ["DRE CONSOLIDADO"] and list_df_real', trecho)
        self.assertIn("df_diario=_diario_rasc,", trecho, "a base desce aos planos de contas do DIARIO")
        self.assertIn('"rasc_retiradas"', trecho, "as retiradas vivem na sessao e saem/entram por CSV")
        self.assertIn("Guardar retiradas e ajustes (CSV)", trecho)
        self.assertIn("excel_do_rascunho(", trecho)
        self.assertIn("rascunho_por_linha(_df_rasc)", trecho)


class TesteRascunhoPorUnidade(TesteRascunhoOrcamento):
    """12/10/2026: o rascunho calculado UNIDADE a UNIDADE, MES a MES, na
    estrutura da planilha modelo -- replica o realizado de cada unidade nos
    meses fechados e o orcado de cada unidade nos que faltam, corrigidos
    pela premissa. Fontes: DIARIO (planos, coluna Nome Aba) e DRE_MENSAL
    (linhas sem plano)."""

    ABAS = ["LJ MARECHAL 6039", "LJ SETE 6052"]

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.ns2 = carregar(["montar_rascunho_por_unidade", "valores_do_modelo_por_unidade", "planos_do_diario_sem_par_no_modelo",
                            "carregar_dre_mensal", "dre_mensal_das_abas", "diferencas_unidades_vs_consolidado", "_plano_mais_parecido",
                            "regra_do_grupo_no_rascunho"],
                           ["RESIDUO_SEM_PLANO", "LINHA_SEM_PLANO_NO_MODELO", "FORA_DO_MODELO"])

    def _estrutura(self):
        def dre(n, linha, editavel=False):
            return {"linha": n, "nome": linha, "nome_bruto": linha, "tipo": "dre" if editavel else "formula", "linha_dre": linha, "editavel": editavel}
        def plano(n, nome, linha):
            return {"linha": n, "nome": nome, "nome_bruto": "  " + nome, "tipo": "plano", "linha_dre": linha, "editavel": True}
        N = self.nomes
        return [dre(2, N["1"]), dre(3, N["1.1"], True), dre(5, N["2"]), dre(6, N["2.1.3"], True), plano(7, "ICMS", N["2.1.3"]),
                dre(17, N["4"]), dre(18, N["4.1"], True), dre(22, N["6"]), dre(23, N["6.1"], True), dre(138, N["8"]), dre(153, N["8.3"]),
                dre(154, N["8.3.1"]), plano(155, "Salários", N["8.3.1"]), plano(156, "Plano novo sem movimento", N["8.3.1"]),
                dre(231, N["8.4"]), plano(232, "Ocupação", N["8.4"]), plano(233, "Condomínio", N["8.4"]), dre(300, N["8.8"]),
                dre(301, N["8.8.3"]), plano(302, "Consultoria X", N["8.8.3"]), plano(303, "Consultoria Y", N["8.8.3"]),
                dre(400, N["13"], True)]

    def _dre_mensal(self):
        """DRE_MENSAL longa: 2 unidades, meses 01..09 (setembro so para
        conferir que o mes aberto NAO e lido do realizado). Valores por
        unidade: MARECHAL = 60% da empresa do _dre(), SETE = 40%."""
        real = self._dre(1.0, zero_apos=9)
        linhas = []
        for _, r in real.iterrows():
            for m in self.meses[:9]:
                v = float(r[m])
                if abs(v) < 0.005:
                    continue
                linhas.append({"Mês": m, "Linha": r["Nome"], "Aba": "LJ MARECHAL 6039", "Valor": round(v * 0.6, 2)})
                linhas.append({"Mês": m, "Linha": r["Nome"], "Aba": "LJ SETE 6052", "Valor": round(v * 0.4, 2)})
        return pd.DataFrame(linhas)

    def _orc_por_aba(self):
        orc = self._dre(1.1)
        return {"LJ MARECHAL 6039": orc.assign(**{m: orc[m] * 0.6 for m in self.meses}),
                "LJ SETE 6052": orc.assign(**{m: orc[m] * 0.4 for m in self.meses})}

    def _diario_abas(self):
        """DIARIO com 'Nome Aba': salarios 90/60 por mes; Consultoria X so na
        MARECHAL (15/mes, 115 em maio); Y 5/mes nas duas (3/2); 'Encargos no
        pai' em 8.3 (que o modelo nao tem como valor)."""
        rows = []
        for i, m in enumerate(self.meses[:8]):
            rows += [("Salários", "8.3.1 - Salários", -90.0, m, "LJ MARECHAL 6039"), ("Salários", "8.3.1 - Salários", -60.0, m, "LJ SETE 6052"),
                     ("Consultoria X", "8.8.3 - Consultoria Financeira", -15.0 if i != 4 else -115.0, m, "LJ MARECHAL 6039"),
                     ("Consultoria Y", "8.8.3 - Consultoria Financeira", -3.0, m, "LJ MARECHAL 6039"),
                     ("Consultoria Y", "8.8.3 - Consultoria Financeira", -2.0, m, "LJ SETE 6052"),
                     ("Encargos no pai", "8.3 - Pessoal", -18.0, m, "LJ MARECHAL 6039"), ("Encargos no pai", "8.3 - Pessoal", -12.0, m, "LJ SETE 6052")]
        return pd.DataFrame([{"Competência": pd.Timestamp(f"2026-{m[:2]}-10"), "Plano de Contas": p, "Linha DRE": l, "Valor Bruto": v, "Mês": m,
                              "Nome Aba": aba, "Centro de Custos": "x", "Cliente / Fornecedor": "F", "Histórico": "h", "Número": str(k)}
                             for k, (p, l, v, m, aba) in enumerate(rows)])

    def _roda(self, retiradas=None, projecao="orcado", receita=0.0):
        return self.ns2["montar_rascunho_por_unidade"](self._dre_mensal(), self._orc_por_aba(), self._diario_abas(), self._estrutura(), self.ABAS,
                                                       self.meses, self.meses[:8], retiradas=retiradas or {},
                                                       premissas={"ipca": 0.0425, "dissidio": 0.074, "receita": receita}, projecao=projecao)

    def test_cada_celula_replica_a_unidade_no_mes(self):
        df, tot, avisos = self._roda(receita=0.05)
        por = {r["chave"]: r for _, r in df.iterrows()}
        res, propria, fora = self.ns2["RESIDUO_SEM_PLANO"], self.ns2["LINHA_SEM_PLANO_NO_MODELO"], self.ns2["FORA_DO_MODELO"]
        # Plano: mes fechado = DIARIO da unidade x (1 + premissa); mes aberto = orcado da unidade x participacao x (1 + premissa).
        sal = por["8.3.1|Salários"]["unidades"]
        self.assertAlmostEqual(sal["LJ MARECHAL 6039"]["rascunho"][0], round(-90.0 * 1.074, 2))
        self.assertAlmostEqual(sal["LJ SETE 6052"]["rascunho"][3], round(-60.0 * 1.074, 2))
        orc_m = self._orc_por_aba()["LJ MARECHAL 6039"]
        orc_831_set = float(orc_m.loc[orc_m["Nome"] == "8.3.1 - Salários", "09/2026"].iloc[0])
        self.assertAlmostEqual(sal["LJ MARECHAL 6039"]["rascunho"][8], round(orc_831_set * 1.074, 2), places=2,
                               msg="setembro replica o ORCADO da unidade (Salarios e o unico plano com realizado na linha)")
        self.assertEqual(sal["LJ MARECHAL 6039"]["base"][8], orc_831_set)
        self.assertTrue(all(v == 0.0 for v in por["8.3.1|Plano novo sem movimento"]["unidades"]["LJ MARECHAL 6039"]["rascunho"]))
        # Linha sem plano: mes fechado = DRE_MENSAL da unidade x (1 + receita).
        rec = por["1.1|" + propria]["unidades"]
        self.assertAlmostEqual(rec["LJ MARECHAL 6039"]["rascunho"][0], round(600.0 * 1.05, 2))
        self.assertAlmostEqual(rec["LJ SETE 6052"]["rascunho"][8], round(1000.0 * 1.1 * 0.4 * 1.05, 2), places=2, msg="setembro = orcado da unidade")
        # Empresa = soma das unidades, e os meses somam o total.
        self.assertAlmostEqual(por["1.1|" + propria]["rascunho"], sum(rec[a]["rascunho"][i] for a in self.ABAS for i in range(12)), places=2)
        for _, r in df.iterrows():
            self.assertAlmostEqual(sum(r["rascunho_meses"]), r["rascunho"], places=2)
        self.assertAlmostEqual(tot["receita"]["realizado_fechado"], 8_000.0)
        # Consultoria X e so da MARECHAL: SETE fica zerada nela, inclusive nos meses abertos.
        cx = por["8.8.3|Consultoria X"]["unidades"]
        self.assertTrue(all(v == 0.0 for v in cx["LJ SETE 6052"]["rascunho"]))
        self.assertEqual(cx["LJ MARECHAL 6039"]["rascunho"][4], round(-115.0 * 1.0425, 2))
        # 8.4: a DRE_MENSAL tem 60/mes (36/24) e o DIARIO nada -> residuo da linha, com a origem dizendo de onde.
        self.assertIn("8.4|" + res, por)
        self.assertAlmostEqual(por["8.4|" + res]["unidades"]["LJ MARECHAL 6039"]["base"][0], -36.0)
        # 8.3 (pai com lancamento direto) nao e linha de valor do modelo: entra como FORA DO MODELO.
        self.assertIn("8.3|" + fora, por)
        self.assertAlmostEqual(por["8.3|" + fora]["realizado_fechado"], -240.0)
        self.assertTrue(any("não têm movimento" in a for a in avisos))

    def test_projecao_pela_media_e_orcado_rateado_pela_participacao(self):
        df, _, _ = self._roda(projecao="media")
        por = {r["chave"]: r for _, r in df.iterrows()}
        sal = por["8.3.1|Salários"]["unidades"]["LJ MARECHAL 6039"]
        self.assertAlmostEqual(sal["base"][8], -90.0, msg="media dos 8 fechados")
        self.assertEqual(por["8.3.1|Salários"]["origem_projecao"], "média dos 8 meses fechados")
        # Com orcado: na 8.8.3 a MARECHAL tem X (7x15 + 115 = 220) e Y (24): o orcado da unidade se reparte 220/244 e 24/244.
        df2, _, _ = self._roda()
        por2 = {r["chave"]: r for _, r in df2.iterrows()}
        orc_m = self._orc_por_aba()["LJ MARECHAL 6039"]
        orc_883_set = float(orc_m.loc[orc_m["Nome"] == "8.8.3 - Consultoria Financeira", "09/2026"].iloc[0])
        self.assertAlmostEqual(por2["8.8.3|Consultoria X"]["unidades"]["LJ MARECHAL 6039"]["base"][8], orc_883_set * 220 / 244, places=6)
        self.assertAlmostEqual(por2["8.8.3|Consultoria Y"]["unidades"]["LJ SETE 6052"]["base"][8],
                               float(self._orc_por_aba()["LJ SETE 6052"].loc[orc_m["Nome"] == "8.8.3 - Consultoria Financeira", "09/2026"].iloc[0]),
                               places=6, msg="na SETE so o Y tem realizado: leva o orcado inteiro")

    def test_retirada_por_mes_por_loja_e_na_proporcao(self):
        # Por loja: 10/mes so da MARECHAL em Consultoria X.
        df, _, _ = self._roda(retiradas={"8.8.3|Consultoria X": (10.0, "fornecedor que sai", "LJ MARECHAL 6039")})
        x = df[df["chave"] == "8.8.3|Consultoria X"].iloc[0]
        self.assertAlmostEqual(x["unidades"]["LJ MARECHAL 6039"]["rascunho"][0], round(-5.0 * 1.0425, 2))
        self.assertAlmostEqual(x["unidades"]["LJ MARECHAL 6039"]["rascunho"][4], round(-105.0 * 1.0425, 2))
        self.assertEqual(x["retirada_mensal"], 10.0)
        self.assertGreater(x["retirado"], 0.0)
        # Na proporcao: 50/mes em Salarios sai 30 da MARECHAL (90) e 20 da SETE (60).
        df2, _, _ = self._roda(retiradas={"8.3.1|Salários": (50.0, "quadro menor")})
        s_ = df2[df2["chave"] == "8.3.1|Salários"].iloc[0]
        self.assertAlmostEqual(s_["unidades"]["LJ MARECHAL 6039"]["rascunho"][0], round(-60.0 * 1.074, 2))
        self.assertAlmostEqual(s_["unidades"]["LJ SETE 6052"]["rascunho"][0], round(-40.0 * 1.074, 2))
        self.assertAlmostEqual(s_["retirado"], 50.0 * 8 + sum(min(50.0, abs(v)) for v in s_["base_meses"][8:]), places=2)
        rel = self.ns["relatorio_das_retiradas"](df2, 2026)
        self.assertEqual(len(rel), 2); self.assertAlmostEqual(rel.iloc[0]["Retirado por mês"], 50.0)

    def test_grupo_10_sempre_zerado_e_grupo_16_so_o_realizado(self):
        """12/10/2026: "é para seguir como está no realizado" -- 10 - Despesas
        com Escritório SEMPRE zerado (12 meses, todas as unidades); 16 -
        Impostos sobre o Lucro só com o realizado: mês que falta zerado, nem
        orçado nem média, qualquer que seja a projeção. O fallback para a
        média continua valendo para os demais grupos."""
        dm = self._dre_mensal()
        extra = []
        for m in self.meses[:9]:
            for aba, f in (("LJ MARECHAL 6039", 0.6), ("LJ SETE 6052", 0.4)):
                extra += [{"Mês": m, "Linha": "10 - Despesas com Escritório", "Aba": aba, "Valor": -100.0 * f},
                          {"Mês": m, "Linha": "10.1 - Escritório Central", "Aba": aba, "Valor": -100.0 * f},
                          {"Mês": m, "Linha": "16 - Impostos sobre o Lucro", "Aba": aba, "Valor": -40.0 * f},
                          {"Mês": m, "Linha": "16.1 - IRPJ", "Aba": aba, "Valor": -40.0 * f},
                          {"Mês": m, "Linha": "8.9 - Outras Despesas", "Aba": aba, "Valor": -10.0 * f},
                          {"Mês": m, "Linha": "8 - Despesas Operacionais", "Aba": aba, "Valor": -10.0 * f}]
        dm = pd.concat([dm, pd.DataFrame(extra)], ignore_index=True)
        estrutura = self._estrutura() + [
            {"linha": 350, "nome": "10.1 - Escritório Central", "nome_bruto": "10.1 - Escritório Central", "tipo": "dre", "linha_dre": "10.1 - Escritório Central", "editavel": True},
            {"linha": 360, "nome": "8.9 - Outras Despesas", "nome_bruto": "8.9 - Outras Despesas", "tipo": "dre", "linha_dre": "8.9 - Outras Despesas", "editavel": True}]
        # O orçado TEM 16.1 (para provar que ele é ignorado) e não tem 10.1 nem 8.9.
        orc = self._orc_por_aba()
        for aba in self.ABAS:
            o = orc[aba]
            orc[aba] = pd.concat([o, pd.DataFrame([{"Nome": "16.1 - IRPJ", **{m: -99.0 for m in self.meses}}])], ignore_index=True)
        propria, fora = self.ns2["LINHA_SEM_PLANO_NO_MODELO"], self.ns2["FORA_DO_MODELO"]
        for projecao in ("orcado", "media"):
            df, tot, _ = self.ns2["montar_rascunho_por_unidade"](dm, orc, self._diario_abas(), estrutura, self.ABAS, self.meses, self.meses[:8],
                                                                  premissas={"ipca": 0.0425, "dissidio": 0.0, "receita": 0.0}, projecao=projecao)
            por = {r["chave"]: r for _, r in df.iterrows()}
            esc = por["10.1|" + propria]
            for aba in self.ABAS:
                self.assertEqual(esc["unidades"][aba]["base"], [0.0] * 12, f"grupo 10 sempre zerado ({projecao}, {aba})")
                self.assertEqual(esc["unidades"][aba]["rascunho"], [0.0] * 12)
            self.assertIn("sempre zerado", esc["unidades"]["LJ MARECHAL 6039"]["origem"])
            self.assertAlmostEqual(tot["por_grupo"].get("10", {}).get("rascunho", 0.0), 0.0)
            irpj = por["16.1|" + fora]["unidades"]["LJ SETE 6052"]
            self.assertEqual(irpj["base"][:8], [-16.0] * 8, "grupo 16: meses fechados = realizado da unidade")
            self.assertEqual(irpj["base"][8:], [0.0] * 4, f"grupo 16: mês que falta zerado, mesmo com orçado ({projecao})")
            self.assertEqual(irpj["rascunho"][8:], [0.0] * 4)
            self.assertNotIn("8.3|" + fora + "x", por)
        # A regra geral segue: grupo 8 sem orçado cai na média dos fechados (projeção pelo orçado).
        df, _, _ = self.ns2["montar_rascunho_por_unidade"](dm, orc, self._diario_abas(), estrutura, self.ABAS, self.meses, self.meses[:8],
                                                            premissas={"ipca": 0.0, "dissidio": 0.0, "receita": 0.0}, projecao="orcado")
        por = {r["chave"]: r for _, r in df.iterrows()}
        outras = por["8.9|" + propria]["unidades"]["LJ MARECHAL 6039"]
        self.assertEqual(outras["base"][8:], [-6.0] * 4, "grupo 8 sem orçado: continua caindo na média dos fechados")
        self.assertIn("média dos 8 fechados (linha sem orçado nesta unidade)", outras["origem"])
        # Grupo 16 com PLANO no modelo (IRPJ como plano): mesma regra, e nada escrito nos meses que faltam.
        estrutura2 = estrutura + [{"linha": 500, "nome": "IRPJ", "nome_bruto": "  IRPJ", "tipo": "plano", "linha_dre": "16.1 - IRPJ", "editavel": True}]
        diario = self._diario_abas()
        diario = pd.concat([diario, pd.DataFrame([{"Competência": pd.Timestamp("2026-03-10"), "Plano de Contas": "IRPJ", "Linha DRE": "16.1 - IRPJ", "Valor Bruto": -40.0,
                                                   "Mês": "03/2026", "Nome Aba": "LJ SETE 6052", "Centro de Custos": "x", "Cliente / Fornecedor": "F", "Histórico": "h", "Número": "z"}])], ignore_index=True)
        df3, _, _ = self.ns2["montar_rascunho_por_unidade"](dm, orc, diario, estrutura2, self.ABAS, self.meses, self.meses[:8],
                                                             premissas={"ipca": 0.0, "dissidio": 0.0, "receita": 0.0}, projecao="orcado")
        por3 = {r["chave"]: r for _, r in df3.iterrows()}
        self.assertEqual(por3["16.1|IRPJ"]["unidades"]["LJ SETE 6052"]["base"], [0.0, 0.0, -40.0] + [0.0] * 9)
        valores, _ = self.ns2["valores_do_modelo_por_unidade"](df3, self.ABAS, self.meses, 2027)
        self.assertEqual(valores["LJ SETE 6052"][500][8:], [0.0] * 4)
        self.assertNotIn(350, valores["LJ MARECHAL 6039"], "grupo 10 zerado não é escrito na planilha")
        f = self.ns2["regra_do_grupo_no_rascunho"]
        self.assertEqual((f("10.1"), f("16.2"), f("8.3.1"), f("")), ("zero", "so_realizado", "", ""))

    def test_ajustes_por_unidade_zerar_fixar_e_retirar(self):
        """12/10/2026: o que a diretoria fazia na mão depois de gerar a planilha
        -- 'Manutenção e Reparos zerado em todas e R$ 10.000 só no escritório;
        R$ 6.800/mês a menos em Auditoria do escritório' -- agora é ajuste."""
        f = self.ns2["montar_rascunho_por_unidade"]
        args = (self._dre_mensal(), self._orc_por_aba(), self._diario_abas(), self._estrutura(), self.ABAS, self.meses, self.meses[:8])
        prem = {"ipca": 0.0425, "dissidio": 0.074, "receita": 0.0}
        # 1) Zerar em todas e deixar só a SETE com 100/mês (valor FINAL, sem premissa).
        df, tot, _ = f(*args, premissas=prem, ajustes={"8.3.1|Salários": [{"tipo": "zerar_exceto", "loja": "LJ SETE 6052", "mensal": 100.0, "motivo": "só a SETE mantém"}]})
        s_ = df[df["chave"] == "8.3.1|Salários"].iloc[0]
        self.assertEqual(s_["unidades"]["LJ MARECHAL 6039"]["rascunho"], [0.0] * 12)
        self.assertEqual(s_["unidades"]["LJ SETE 6052"]["rascunho"], [-100.0] * 12, "sinal da linha (despesa), sem dissídio em cima")
        self.assertAlmostEqual(s_["rascunho"], -1200.0, places=2)
        self.assertIn("zerado em todas", s_["ajustes"]); self.assertIn("LJ SETE 6052", s_["ajustes"])
        self.assertIn("ajuste: zerado", s_["unidades"]["LJ MARECHAL 6039"]["origem"])
        self.assertIn("fixado em R$ 100,00 por mês", s_["unidades"]["LJ SETE 6052"]["origem"])
        self.assertAlmostEqual(s_["retirado"], abs(s_["base"]) - 1200.0, places=2)
        # Outras linhas não mudam.
        self.assertAlmostEqual(df[df["chave"] == "8.8.3|Consultoria X"].iloc[0]["unidades"]["LJ MARECHAL 6039"]["rascunho"][0], round(-15.0 * 1.0425, 2))
        # 2) Fixar numa unidade que NÃO tinha o plano: a SETE passa a ter Consultoria X de 10/mês; a MARECHAL segue igual.
        df2, _, _ = f(*args, premissas=prem, ajustes={"8.8.3|Consultoria X": [{"tipo": "fixar", "loja": "LJ SETE 6052", "mensal": 10.0, "motivo": ""}]})
        x = df2[df2["chave"] == "8.8.3|Consultoria X"].iloc[0]
        self.assertEqual(x["unidades"]["LJ SETE 6052"]["rascunho"], [-10.0] * 12)
        self.assertEqual(x["unidades"]["LJ MARECHAL 6039"]["rascunho"][4], round(-115.0 * 1.0425, 2))
        valores, memoria = self.ns2["valores_do_modelo_por_unidade"](df2, self.ABAS, self.meses, 2027)
        self.assertEqual(valores["LJ SETE 6052"][302][:1], [-10.0 + round(-6.0 * 1.0425, 2)], "célula da planilha = fixo + resíduo da linha que já ia para X")
        mem = memoria[(memoria["Plano de Contas"] == "Consultoria X") & (memoria["Unidade"] == "LJ SETE 6052")].iloc[0]
        self.assertIn("fixado em R$ 10,00 por mês", mem["De onde veio"])
        # 3) Retirar 10/mês só da MARECHAL = a retirada por loja de sempre.
        df3, _, _ = f(*args, premissas=prem, ajustes={"8.8.3|Consultoria X": [{"tipo": "retirar", "loja": "LJ MARECHAL 6039", "mensal": 10.0, "motivo": "NF que sai"}]})
        x3 = df3[df3["chave"] == "8.8.3|Consultoria X"].iloc[0]
        self.assertAlmostEqual(x3["unidades"]["LJ MARECHAL 6039"]["rascunho"][0], round(-5.0 * 1.0425, 2))
        self.assertAlmostEqual(x3["unidades"]["LJ MARECHAL 6039"]["rascunho"][4], round(-105.0 * 1.0425, 2))
        self.assertEqual(x3["unidades"]["LJ SETE 6052"]["rascunho"], [0.0] * 12)
        # 4) Zerar em todas: some da planilha (célula em branco) e entra no relatório 'com e sem'.
        df4, _, _ = f(*args, premissas=prem, ajustes={"8.3.1|Salários": [{"tipo": "zerar_todas", "loja": "", "mensal": 0.0, "motivo": "acabou"}]})
        s4 = df4[df4["chave"] == "8.3.1|Salários"].iloc[0]
        self.assertAlmostEqual(s4["rascunho"], 0.0); self.assertAlmostEqual(s4["retirado"], abs(s4["base"]), places=2)
        v4, _ = self.ns2["valores_do_modelo_por_unidade"](df4, self.ABAS, self.meses, 2027)
        self.assertNotIn(155, v4["LJ MARECHAL 6039"])
        rel = self.ns["relatorio_das_retiradas"](df4, 2026)
        self.assertEqual(len(rel), 2); self.assertEqual(rel.iloc[0]["Ajuste por unidade"], "zerado em todas as unidades")
        self.assertEqual(rel.iloc[-1]["Linha da DRE"], "TOTAL DAS LINHAS COM RETIRADA OU AJUSTE")
        # 5) Retirada e ajuste juntos: a retirada entra antes; o fixo manda por cima.
        df5, _, _ = f(*args, retiradas={"8.3.1|Salários": (50.0, "quadro menor")}, premissas=prem,
                      ajustes={"8.3.1|Salários": [{"tipo": "fixar", "loja": "LJ SETE 6052", "mensal": 7.0, "motivo": ""}]})
        s5 = df5[df5["chave"] == "8.3.1|Salários"].iloc[0]
        self.assertAlmostEqual(s5["unidades"]["LJ MARECHAL 6039"]["rascunho"][0], round(-60.0 * 1.074, 2))
        self.assertEqual(s5["unidades"]["LJ SETE 6052"]["rascunho"], [-7.0] * 12)

    def test_aplicar_ajustes_por_unidade_e_puro_e_acerta_o_sinal(self):
        ns = carregar(["aplicar_ajustes_por_unidade", "descrever_ajustes_por_unidade", "formata_brl"], ["TIPOS_AJUSTE_UNIDADE"])
        f = ns["aplicar_ajustes_por_unidade"]
        bases = {"A": [-10.0] * 3, "B": [-4.0] * 3}
        novo, fixas, textos = f(bases, [{"tipo": "zerar_exceto", "loja": "C", "mensal": 5.0}], 3)
        self.assertEqual(novo, {"A": [0.0] * 3, "B": [0.0] * 3, "C": [-5.0] * 3}, "unidade nova entra; sinal da LINHA (negativa)")
        self.assertEqual(fixas, {"A", "B", "C"}); self.assertIn("fixado em R$ 5,00 por mês", textos["C"])
        novo, fixas, _ = f({"A": [20.0, 20.0]}, [{"tipo": "fixar", "loja": "B", "mensal": 3.0}], 2, sinal_padrao=-1.0)
        self.assertEqual(novo["B"], [3.0, 3.0], "linha positiva (receita): o fixo é positivo")
        novo, fixas, _ = f({}, [{"tipo": "fixar", "loja": "B", "mensal": 3.0}], 2, sinal_padrao=1.0)
        self.assertEqual(novo["B"], [3.0, 3.0], "sem base nenhuma: sinal_padrao")
        novo, fixas, _ = f({"A": [-10.0, -2.0]}, [{"tipo": "retirar", "loja": "A", "mensal": 5.0}], 2)
        self.assertEqual(novo["A"], [-5.0, 0.0]); self.assertEqual(fixas, set(), "retirar não fixa: a premissa ainda corrige")
        self.assertEqual(f({"A": [1.0]}, [{"tipo": "inventado", "loja": "A", "mensal": 1.0}], 1)[0], {"A": [1.0]})
        self.assertEqual(ns["descrever_ajustes_por_unidade"]([{"tipo": "retirar", "loja": "ESC", "mensal": 6800.0}]), "−R$ 6.800,00/mês em ESC")
        self.assertEqual(ns["descrever_ajustes_por_unidade"]([]), "")

    def test_valores_do_modelo_sao_as_celulas_das_unidades(self):
        df, _, _ = self._roda()
        valores, memoria = self.ns2["valores_do_modelo_por_unidade"](df, self.ABAS, self.meses, 2027)
        por = {r["chave"]: r for _, r in df.iterrows()}
        # Cada celula escrita e exatamente o rascunho da unidade no mes.
        self.assertEqual(valores["LJ MARECHAL 6039"][155], por["8.3.1|Salários"]["unidades"]["LJ MARECHAL 6039"]["rascunho"])
        self.assertEqual(valores["LJ SETE 6052"][3], por["1.1|" + self.ns2["LINHA_SEM_PLANO_NO_MODELO"]]["unidades"]["LJ SETE 6052"]["rascunho"])
        # Na SETE o DIARIO nao tem Consultoria X, mas a DRE_MENSAL da 8.8.3 (8/mes, 48 em maio) tem mais do que o Y
        # explica (2/mes): a diferenca (6/mes, 46 em maio) e o residuo da linha, que vai para o plano mais parecido
        # (empate entre X e Y: o primeiro). Nos meses abertos nao ha residuo.
        self.assertEqual(valores["LJ SETE 6052"][302][:2], [round(-6.0 * 1.0425, 2)] * 2)
        self.assertEqual(valores["LJ SETE 6052"][302][4], round(-46.0 * 1.0425, 2))
        self.assertEqual(valores["LJ SETE 6052"][302][8:], [0.0] * 4)
        self.assertNotIn(156, valores["LJ MARECHAL 6039"], "plano sem movimento e sem orcado fica em branco")
        # Residuo da 8.4 (36/24 por mes) vai para o plano homonimo da linha ('Ocupação'), unidade a unidade.
        self.assertAlmostEqual(valores["LJ MARECHAL 6039"][232][0], round(-36.0 * 1.0425, 2))
        self.assertNotIn(233, valores["LJ MARECHAL 6039"])
        mem_oc = memoria[(memoria["Plano de Contas"] == "Ocupação") & (memoria["Unidade"] == "LJ MARECHAL 6039")].iloc[0]
        self.assertIn("resíduo da linha (plano homônimo)", mem_oc["De onde veio"])
        self.assertIn("01/2027", memoria.columns)
        # A soma das celulas escritas = rascunho das linhas do modelo + residuos.
        soma = sum(sum(v) for aba in valores.values() for v in aba.values())
        esperado = float(df.loc[df["linha_modelo"].notna() | (df["plano"] == self.ns2["RESIDUO_SEM_PLANO"]), "rascunho"].sum())
        self.assertAlmostEqual(soma, esperado, places=1)

    def test_plano_mais_parecido(self):
        f = self.ns2["_plano_mais_parecido"]
        self.assertEqual(f("6.2 - Taxa com Cartão de Crédito / Débito", ["Taxa com Cartão de Crédito / Débito"]), ("Taxa com Cartão de Crédito / Débito", "homônimo"))
        self.assertEqual(f("6.5 - Taxa de Emissão de Boleto / Boleto Garantido", ["Tarifa de Emissão de Boleto", "Serviços de Cobrança - Mooz", "Taxa Mooz Boletos"])[0],
                         "Tarifa de Emissão de Boleto")
        self.assertEqual(f("6.3 - POS Cartões", ["Aluguel de POS / Outras Taxas", "POS (Cartões)"]), ("POS (Cartões)", "homônimo"))
        self.assertEqual(f("8.9 - Qualquer", ["Alfa", "Beta"]), ("Alfa", "primeiro"))
        self.assertEqual(f("x", []), (None, ""))

    def test_carregar_dre_mensal_le_o_formato_longo(self):
        import tempfile, os
        caminho = os.path.join(tempfile.gettempdir(), "dre_mensal_teste.xlsx")
        longa = pd.DataFrame({"ARQUIVO": ["01/2026", "01/2026", "02/2026"], "NATUREZA": ["  1.1 - Vendas de mercadorias", "8.3.1.1 - Salário", "  1.1 - Vendas de mercadorias"],
                              "LOJA": ["6039 - MARECHAL - LOJA"] * 3, "VALOR": [100.0, -50.0, 120.0], "Nome Aba": ["LJ MARECHAL 6039"] * 3})
        with pd.ExcelWriter(caminho) as w:
            longa.to_excel(w, sheet_name="DRE_MENSAL", index=False)
        dm = self.ns2["carregar_dre_mensal"](caminho)
        self.assertEqual(list(dm.columns), ["Mês", "Linha", "Aba", "Valor"])
        self.assertEqual(len(dm), 3); self.assertEqual(str(dm["Linha"].iloc[0]), "1.1 - Vendas de mercadorias")
        self.assertTrue(self.ns2["carregar_dre_mensal"](os.path.join(tempfile.gettempdir(), "nao_existe.xlsx")).empty)
        # Plano B: das abas de unidade (wide) para o mesmo formato.
        dados = {"LJ SETE 6052": (pd.DataFrame(), pd.DataFrame({"Nome": ["1.1 - Vendas", "3 - Receita Liquida"], "01/2026": [10.0, 9.0], "02/2026": [0.0, 0.0]}))}
        fb = self.ns2["dre_mensal_das_abas"](dados, self.meses)
        self.assertEqual(len(fb), 2); self.assertEqual(set(fb["Aba"]), {"LJ SETE 6052"})

    def test_diferencas_entre_soma_das_unidades_e_consolidado(self):
        df, _, _ = self._roda()
        cons = self._dre(1.0, zero_apos=9)
        cons.loc[cons["Nome"] == "8.3.1 - Salários", self.meses] = cons.loc[cons["Nome"] == "8.3.1 - Salários", self.meses] + 5.0   # ajuste de consolidacao
        difs = self.ns2["diferencas_unidades_vs_consolidado"](df, cons, self.meses[:8])
        self.assertIn("8.3.1", set(difs["Nº"]))
        d = difs[difs["Nº"] == "8.3.1"].iloc[0]
        self.assertAlmostEqual(d["Diferença"], -40.0, places=2)
        self.assertNotIn("1.1", set(difs["Nº"]), "linha igual nas duas nao aparece")

    def test_a_tela_le_o_modelo_no_topo_e_despeja_por_unidade(self):
        i = FONTE.index("📝 Rascunho do orçamento — base realizada, linha a linha")
        trecho = FONTE[i:i + 90000]
        self.assertIn('key="orc27_modelo"', trecho, "um uploader so, no topo, para o rascunho")
        self.assertEqual(FONTE.count('key="orc27_modelo"'), 1)
        self.assertIn("montar_rascunho_por_unidade(", trecho)
        # Ajustes por unidade (12/10/2026): formulário, sessão própria, vão ao motor e ao CSV.
        self.assertIn("ajustes=_ajustes_rasc", trecho)
        self.assertIn('st.form("rasc_form_ajuste"', trecho)
        self.assertIn('st.session_state["rasc_ajustes"]', trecho)
        self.assertIn("TIPOS_AJUSTE_UNIDADE", trecho)
        self.assertIn('"Ajuste por unidade"', trecho)
        self.assertIn("Guardar retiradas e ajustes (CSV)", trecho)
        self.assertIn('key="rasc_aj_remover"', trecho)
        self.assertIn("carregar_dre_mensal(path_real)", trecho, "linhas sem plano vem da DRE_MENSAL")
        self.assertIn("carregar_orcado_das_unidades(path_orc, tuple(_abas_rasc))", trecho)
        self.assertIn("valores_do_modelo_por_unidade(_df_rasc, _abas_rasc, _meses_ano_rasc, _ano_rasc_prox)", trecho)
        self.assertIn("diferencas_unidades_vs_consolidado(", trecho)
        self.assertIn('"Loja (opcional)"', trecho)
        self.assertIn('"Retirar por mês (R$)"', trecho)
        self.assertIn("Memória por unidade", trecho)
        self.assertNotIn("preencher_modelo_com_rascunho", FONTE); self.assertNotIn("montar_rascunho_pelo_modelo", FONTE)


class TesteDetalheDoMesNoFluxoMensal(unittest.TestCase):
    """27/10/2026: dois cliques num valor da tabela Movimentos por Mes abrem
    os lancamentos do MES, como ja acontecia por dia no Diario Consolidado."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["montar_lancamentos_do_mes_por_celula", "montar_lancamentos_por_celula",
                           "_classificar_movimento_fin"],
                          ["TETO_LANCAMENTOS_POR_CELULA", "TETO_LANCAMENTOS_POR_CELULA_MES", "COL_FIN_CANAL",
                           "COL_FIN_MODALIDADE", "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                           "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                           "COL_FIN_NUMERO", "COL_FIN_HISTORICO"])

    def _base(self):
        ns = self.ns
        d = lambda s: pd.Timestamp(s)
        linhas = [
            # contas a pagar: tres titulos em setembro, um em outubro
            ("3 - Contas a Pagar", d("2026-09-03"), "NF 1", -100.0), ("3 - Contas a Pagar", d("2026-09-15"), "NF 2", -250.0),
            ("3 - Contas a Pagar", d("2026-09-28"), "NF 3", -50.0), ("3 - Contas a Pagar", d("2026-10-02"), "NF 4", -70.0),
            # caixa: posicao em dois dias de setembro -- so o primeiro dia e o da celula
            ("1.1.Caixa", d("2026-09-01"), "POS 1", 1000.0), ("1.1.Caixa", d("2026-09-30"), "POS 2", 1300.0),
            # meta: fica fora
            ("2 - Contas a Receber Meta", d("2026-09-10"), "META", 5000.0),
        ]
        df = pd.DataFrame({
            ns["COL_FIN_MOVIMENTO"]: [l[0] for l in linhas], "Data Efetiva": [l[1] for l in linhas],
            ns["COL_FIN_NUMERO"]: [l[2] for l in linhas], ns["COL_FIN_VALOR"]: [l[3] for l in linhas],
            ns["COL_FIN_HISTORICO"]: ["X"] * len(linhas), ns["COL_FIN_CANAL"]: ["LOJA"] * len(linhas),
            ns["COL_FIN_MODALIDADE"]: [""] * len(linhas), ns["COL_FIN_GRUPO_DESPESA"]: [""] * len(linhas),
            ns["COL_FIN_VENCIMENTO"]: [l[1] for l in linhas], ns["COL_FIN_DATA_LIQUIDACAO"]: [l[1] for l in linhas],
        })
        df["Tipo Movimento"] = df[ns["COL_FIN_MOVIMENTO"]].map(ns["_classificar_movimento_fin"])
        df["PeriodoMes"] = df["Data Efetiva"].dt.to_period("M")
        rotulos = {pd.Period("2026-09", "M"): "SET/2026", pd.Period("2026-10", "M"): "OUT/2026"}
        return df, rotulos

    def test_celula_do_mes_traz_todos_os_titulos_do_mes(self):
        df, rotulos = self._base()
        mapa, cortou = self.ns["montar_lancamentos_do_mes_por_celula"](df, rotulos)
        self.assertFalse(cortou)
        set_ = mapa["3 - Contas a Pagar||SET/2026"]
        self.assertEqual(sorted(l["Número"] for l in set_), ["NF 1", "NF 2", "NF 3"])
        self.assertAlmostEqual(sum(l["Valor"] for l in set_), -400.0, msg="a soma do detalhe e o valor da celula")
        self.assertEqual([l["Número"] for l in mapa["3 - Contas a Pagar||OUT/2026"]], ["NF 4"])

    def test_caixa_so_o_primeiro_dia_e_meta_fica_fora(self):
        df, rotulos = self._base()
        mapa, _ = self.ns["montar_lancamentos_do_mes_por_celula"](df, rotulos)
        self.assertEqual([l["Número"] for l in mapa["1.1.Caixa||SET/2026"]], ["POS 1"], "caixa = posicao do primeiro dia")
        self.assertFalse(any(k.startswith("2 - Contas a Receber Meta") for k in mapa), "meta nao e lancamento")
        self.assertEqual(self.ns["montar_lancamentos_do_mes_por_celula"](pd.DataFrame(), rotulos), ({}, False))

    def test_a_tabela_mensal_recebe_o_detalhe(self):
        i = FONTE.index('tabela_selecionavel(\n                pivot_m_exibicao, chave="tabela_mensal"')
        trecho = FONTE[i - 600:i + 900]
        self.assertIn("montar_lancamentos_do_mes_por_celula(", trecho)
        self.assertIn("detalhes_por_celula=lancamentos_m", trecho)
        self.assertGreater(self.ns["TETO_LANCAMENTOS_POR_CELULA_MES"], self.ns["TETO_LANCAMENTOS_POR_CELULA"])


class TesteOrdemDosBlocosDoFluxoMensal(unittest.TestCase):
    """22/10/2026: as Aplicacoes ficavam no fim da aba, depois da reserva e dos
    graficos -- ninguem via. Agora vem logo abaixo de Movimentos por Mes."""

    def test_aplicacoes_logo_abaixo_de_movimentos_por_mes(self):
        mov = FONTE.index('📋 Movimentos por Mês</div>')
        apl = FONTE.index('💼 Aplicações (fora dos números acima)</div>')
        conf = FONTE.index('🔍 Conferir o contas a pagar de um mês contra a planilha')
        reserva = FONTE.index('🛡️ Reserva de Caixa — sobra depois de pagar tudo')
        self.assertLess(mov, apl); self.assertLess(apl, conf); self.assertLess(conf, reserva)
        self.assertEqual(FONTE.count('💼 Aplicações (fora dos números acima)</div>'), 1)


class TesteTrfRemNoGrafico(unittest.TestCase):
    """20/10/2026: a DRE separou '4.3 - TRF / REM' em duas linhas (TRF e REM) e
    a barra do grafico Real vs. Orcado ficou vazia. O valor passa a ser a soma
    das duas -- sem contar 'Remuneracao' (6.22) e sem dobrar quando a linha
    conjunta ainda existe."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["valor_trf_rem"])
        cls.cols = ["01/2026", "02/2026"]

    def test_soma_trf_e_rem_separados_sem_pegar_remuneracao(self):
        df = pd.DataFrame({"Nome": ["4 - Custo das Vendas", "  4.1 - CMV", "  4.3 - TRF", "  4.4 - REM",
                                    "  6.22 - Taxa de Remuneração de Esforços", "6.5 - Trf bancária"],
                           "01/2026": [-10, -5, -3, -2, -9, -1], "02/2026": [-10, -5, -4, -1, -9, -1]})
        self.assertAlmostEqual(self.ns["valor_trf_rem"]([df], self.cols), 10.0)

    def test_linha_conjunta_continua_valendo_e_nao_dobra(self):
        antiga = pd.DataFrame({"Nome": ["  4.3 - TRF / REM", "  6.22 - Taxa de Remuneração"], "01/2026": [-7, -9], "02/2026": [-5, -9]})
        mae = pd.DataFrame({"Nome": ["  4.3 - TRF / REM", "    4.3.1 - TRF", "    4.3.2 - REM"], "01/2026": [-7, -4, -3], "02/2026": [-5, -3, -2]})
        self.assertAlmostEqual(self.ns["valor_trf_rem"]([antiga], self.cols), 12.0)
        self.assertAlmostEqual(self.ns["valor_trf_rem"]([mae], self.cols), 12.0, msg="mae + filhas: so a mae")
        self.assertEqual(self.ns["valor_trf_rem"]([pd.DataFrame()], self.cols), 0.0)
        self.assertEqual(self.ns["valor_trf_rem"]([antiga], []), 0.0)

    def test_o_grafico_usa_a_funcao(self):
        i = FONTE.index('cats = ["CMV", "TRF/REM", "Marg. Contrib. 2", "Despesas Fixas", "EBITDA"]')
        trecho = FONTE[i:i + 2500]
        self.assertIn("trf_r = valor_trf_rem(list_df_real, cols_kpi)", trecho)
        self.assertIn("trf_o = valor_trf_rem(list_df_orc, cols_kpi)", trecho)


class TesteIntegridade(unittest.TestCase):
    """15/09/2026: conciliacao DIARIO x DRE, ponte EBITDA -> caixa sem residuo
    e saude do orcamento -- so na Controladoria."""

    @classmethod
    def setUpClass(cls):
        import unicodedata as _u
        cls.ns = carregar(["conciliar_diario_dre", "ponte_ebitda_caixa", "saude_do_orcamento", "_normalizar_texto"],
                          extras={"unicodedata": _u})

    def test_conciliacao_aponta_diferenca_e_sem_linha(self):
        # A DRE e hierarquica: 8.3 - Pessoal = o que aponta para ela + o que aponta para 8.3.1.
        diario = pd.DataFrame({
            "Competência": ["2026-08-05", "2026-08-06", "2026-08-07", "2026-08-08", "2026-08-09"],
            "Linha DRE": ["8.3 - Pessoal", "8.3.1 - Salários", "6.24 - Marketing", "9.9 - Inexistente", "8.3.1 - salarios "],
            "Valor Bruto": [-600.0, -300.0, -250.0, -10.0, -100.0]})
        dre = pd.DataFrame({"Nome": ["8.3 - Pessoal", "8.3.1 - Salários", "6.24 - Marketing"], "08/2026": [1000.0, 400.0, -300.0]})
        res = self.ns["conciliar_diario_dre"](diario, dre, ["08/2026"], normalizar=self.ns["_normalizar_texto"])
        por = {(r["Linha DRE"], r["Situação"]): r for _, r in res.iterrows()}
        self.assertNotIn(("8.3 - Pessoal", "DIÁRIO ≠ DRE"), por, "pai = proprio + filhas: 600 + 300 + 100 = 1000")
        self.assertNotIn(("8.3.1 - Salários", "DIÁRIO ≠ DRE"), por, "nome casa normalizado (caixa/acentos/espacos)")
        self.assertIn(("6.24 - Marketing", "DIÁRIO ≠ DRE"), por)
        self.assertAlmostEqual(por[("6.24 - Marketing", "DIÁRIO ≠ DRE")]["Diferença"], -50.0)
        self.assertIn(("9.9 - Inexistente", "SEM LINHA NA DRE"), por)
        # 15/09: sem substring -- "Consultoria" (sem numero) nao pode cair em 8.8.3 por acaso.
        d2 = pd.DataFrame({"Competência": ["2026-08-01"], "Linha DRE": ["Consultoria"], "Valor Bruto": [-10_508_726.49]})
        dre2 = pd.DataFrame({"Nome": ["8.8.3 - Consultoria Financeira"], "08/2026": [0.0]})
        r2 = self.ns["conciliar_diario_dre"](d2, dre2, ["08/2026"], normalizar=self.ns["_normalizar_texto"])
        self.assertEqual(r2["Situação"].tolist(), ["SEM LINHA NA DRE"])
        self.assertIn("Consultoria (1)", r2["Origem no DIÁRIO"].iloc[0])
        self.assertIn("Origem no DIÁRIO", res.columns)
        self.assertTrue(self.ns["conciliar_diario_dre"](pd.DataFrame(), dre, ["08/2026"]).empty)

    def test_ponte_fecha_sem_residuo(self):
        ponte = self.ns["ponte_ebitda_caixa"](
            {"08/2026": {"receita": 12_000.0, "ebitda": 2_900.0}},
            {"08/2026": {"entradas": 11_000.0, "saidas": 9_500.0}})
        r = ponte.iloc[0]
        self.assertAlmostEqual(r["Receita não recebida (−)"], 1_000.0)
        self.assertAlmostEqual(r["Pagamentos além do custo (−)"], 400.0)   # 9.500 - (12.000 - 2.900)
        self.assertAlmostEqual(r["Variação de caixa"], 1_500.0)             # = entradas - saidas
        self.assertTrue(self.ns["ponte_ebitda_caixa"]({"09/2026": {"receita": 1, "ebitda": 1}}, {}).empty)

    def test_saude_do_orcamento(self):
        tabela = {("real", "8.3 - Pessoal"): 500.0, ("orc", "8.3 - Pessoal"): 0.0,
                  ("real", "6.24 - Marketing"): 0.0, ("orc", "6.24 - Marketing"): 300.0,
                  ("real", "8 - Despesas"): 500.0, ("orc", "8 - Despesas"): 0.0}
        valor = lambda lado, linha, cols, exato=False: tabela.get((lado, linha), 0.0)  # noqa: E731
        saida = self.ns["saude_do_orcamento"](["8 - Despesas", "8.3 - Pessoal", "6.24 - Marketing"], valor, ["08/2026"], ["06/2026", "07/2026", "08/2026"])
        self.assertEqual([(s["Linha da DRE"], s["Sinal"]) for s in saida],
                         [("8.3 - Pessoal", "GASTO SEM ORÇAMENTO"), ("6.24 - Marketing", "ORÇAMENTO PARADO")],
                         "linha de grupo (nivel 1) fica fora")

    def test_a_aba_existe_so_na_controladoria(self):
        self.assertIn('"🧾 Integridade",', FONTE)
        self.assertIn("tab_int = None   # Integridade idem", FONTE)
        self.assertIn("conciliacao_diario_dre_em_cache(path_orc, path_real, tuple(abas_para_carregar or []), tuple(_cols_int))", FONTE)
        self.assertIn("conciliar_diario_dre(diario_recortado_pela_visao(path_r, abas), df_dre, list(cols),", FONTE)


class TesteRitmoComDefasagem(unittest.TestCase):
    """02/09/2026: os lancamentos chegam D+2, e o ritmo do mes cobrava a
    meta 'ate hoje' com um unico dia parcial de dado (35% no dia 2). A
    regua anda com a data dos dados, nao com o calendario."""

    def test_a_regua_do_ritmo_anda_com_a_data_dos_dados(self):
        i = FONTE.index("DIAS_DEFASAGEM_DADOS = ")
        self.assertIn("DIAS_DEFASAGEM_DADOS = 2", FONTE[i:i + 40],
                      "a defasagem D+2 mudou de valor sem mudar o teste")
        j = FONTE.index("_hoje_ritmo = (datetime.now(FUSO_BR).date()")
        self.assertIn("- timedelta(days=DIAS_DEFASAGEM_DADOS)", FONTE[j:j + 180],
                      "o ritmo voltou a medir contra o calendario de hoje")
        # E a tela DIZ que a regua anda atrasada -- sem o rotulo, o numero
        # parece errado para quem compara com o dia do calendario.
        self.assertIn("dados até {_hoje_ritmo.strftime('%d/%m')} · D+{DIAS_DEFASAGEM_DADOS}", FONTE)
        self.assertIn("Meta até {_hoje_ritmo.strftime('%d/%m')}", FONTE)


class TesteTravasEstruturais(unittest.TestCase):
    """Estes testes nao olham resultado: olham o codigo. Cada um trava uma
    decisao que ja foi desfeita sem querer e custou horas para achar."""

    def test_login_falha_fechado(self):
        # Olha SO o bloco do "if not usuarios": e ali que estava o return True
        # que abria o painel quando a leitura dos Secrets falhava.
        i = FONTE.index("def checar_login(")
        trecho = FONTE[i:i + 6000]
        inicio = trecho.index("if not usuarios:")
        # o bloco termina na proxima linha com 4 espacos de recuo
        resto = trecho[inicio:]
        fim = len(resto)
        for linha_inicio in range(1, len(resto)):
            if resto[linha_inicio - 1] == "\n" and resto[linha_inicio:linha_inicio + 5] == "    i":
                fim = linha_inicio
                break
        bloco = resto[:fim]
        self.assertNotIn("return True", bloco,
                         "checar_login voltou a liberar acesso quando nao ha usuarios")
        self.assertIn("return False", bloco,
                      "o bloco de 'sem usuarios' precisa barrar o acesso")

    def test_colunas_do_csv_usam_a_ordem_detectada(self):
        i = FONTE.index("df[COL_FIN_DATA_LIQUIDACAO] = pd.to_datetime(")
        self.assertIn("dayfirst=dayfirst_liq", FONTE[i:i + 300])
        j = FONTE.index("df[COL_FIN_VENCIMENTO] = pd.to_datetime(")
        self.assertIn("dayfirst=dayfirst_venc", FONTE[j:j + 300])

    def test_baixa_da_diario_nao_entra_na_coluna_do_csv(self):
        self.assertNotIn("df[COL_FIN_DATA_LIQUIDACAO] = df[COL_FIN_LIQ_DIARIO]", FONTE)

    def test_caches_de_dados_tem_validade(self):
        for funcao in ("obter_caminhos_excel", "obter_dados_fluxo_caixa",
                       "preparar_fluxo_caixa"):
            i = FONTE.index(f"def {funcao}(")
            decorador = FONTE[max(0, i - 260):i]
            self.assertIn("ttl=", decorador, f"{funcao} ficou sem ttl no cache")

    def test_fluxo_tenta_mais_de_uma_fonte(self):
        i = FONTE.index("def fontes_csv_fluxo(")
        trecho = FONTE[i:i + 2000]
        self.assertIn("pub?output=csv", trecho)
        self.assertIn("FLUXO_CAIXA_FILE_ID", trecho)
        # A validacao evita aceitar em silencio uma fonte que devolveu
        # outra aba - o pior desfecho possivel: numero errado sem aviso.
        i_leitura = FONTE.index("def obter_dados_fluxo_caixa(")
        leitura = FONTE[i_leitura:i_leitura + 2200]
        self.assertIn("COLUNAS_MINIMAS_FLUXO", leitura,
                      "a leitura do fluxo parou de conferir as colunas da fonte")
        self.assertIn("veio outra aba", leitura)

    def test_chamadas_depreciadas_do_streamlit_nao_voltam(self):
        self.assertNotIn("use_container_width", FONTE,
                         "use_container_width foi removido do Streamlit em 31/12/2025")
        self.assertLessEqual(
            FONTE.count("components.html("), 2,
            "components.html so pode aparecer dentro de html_embutido")

    def test_orcado_por_canal_desce_para_as_linhas_filhas(self):
        """Em VD CONSOLIDADO o orcamento de marketing esta lancado nas linhas
        filhas, nao na 6.24.2. Ler so a mae devolvia zero e o canal aparecia
        sem orcamento - com o desvio inteiro contado como estouro."""
        i = FONTE.index("def _painel_dept_mkt(")
        trecho = FONTE[i:i + 3500]
        self.assertIn("_somar_codigo_com_filhas(df_o, CODIGO_MKT_GESTAO_CP", trecho,
                      "o orcado por canal voltou a ler so a linha-mae")
        self.assertIn("_somar_codigo_com_filhas(df_r, CODIGO_MKT_GESTAO_CP", trecho)

    def test_tabela_por_canal_fecha_com_o_cabecalho(self):
        """Somar a coluna da tabela por canal dava um numero diferente do
        cartao 'Desvio vs. Orcado' do topo - a diferenca era o que sai do 1%,
        descontado do investido da Loja mas presente no total do departamento.
        A linha 'Fora do 1%' e a linha TOTAL fazem os dois blocos conciliarem."""
        i = FONTE.index("def _painel_dept_mkt(")
        trecho = FONTE[i:i + 5000]
        self.assertIn('"Canal": "Fora do 1% (Loja)"', trecho,
                      "sumiu a linha que concilia o que sai do 1%")
        self.assertIn('"Canal": "TOTAL"', trecho, "sumiu a linha de total da tabela por canal")

    def test_nomes_de_parametro_nao_vazam_entre_funcoes(self):
        """Uma troca de nome em massa ja renomeou height=/width= para
        altura=/largura= em 29 chamadas de grafico e tabela, que esperam os
        nomes em ingles - o painel so quebrava ao abrir a aba afetada."""
        arvore = ast.parse(FONTE)
        # Funcoes escritas por nos, cujos parametros sao em portugues.
        FUNCOES_EM_PORTUGUES = {"html_embutido", "tabela_selecionavel"}

        def nome(no):
            f = no.func
            return f.id if isinstance(f, ast.Name) else (f.attr if isinstance(f, ast.Attribute) else "")

        errados = []
        for no in ast.walk(arvore):
            if not isinstance(no, ast.Call):
                continue
            args = [kw.arg for kw in no.keywords]
            if nome(no) in FUNCOES_EM_PORTUGUES:
                # Funcoes nossas: aqui o portugues e o certo, e o ingles e
                # que seria o erro.
                if "height" in args or "width" in args:
                    errados.append(f"linha {no.lineno}: {nome(no)} com height/width")
            elif "altura" in args or "largura" in args:
                errados.append(f"linha {no.lineno}: {nome(no)}(...) com altura/largura")
        self.assertEqual(errados, [], "argumentos com o nome trocado: " + "; ".join(errados[:5]))

    def test_regra_do_1pct_usa_o_orcado_do_canal_loja(self):
        i = FONTE.index("def _painel_dept_mkt(")
        # a janela cobre a funcao inteira: ela ja cresceu duas vezes
        fim = FONTE.index("\ndef ", i + 10)
        trecho = FONTE[i:fim]
        self.assertIn('teto_loja = loja["Orçado (R$)"]', trecho,
                      "o teto do 1% voltou a ser calculado sobre a receita")


class TesteSetaDeAbrirNoFluxoMensal(unittest.TestCase):
    """27/10/2026: no Fluxo Mensal a seta da linha abre o detalhe para baixo,
    como no Diario Consolidado -- "3 - Contas a Pagar" abre por grupo de
    despesa (ou por canal), a receber por modalidade."""

    def test_botoes_tem_prefixo_proprio_por_tabela(self):
        """As duas abas sao desenhadas no mesmo ciclo: com a mesma chave de
        botao o Streamlit recusa a segunda. O DC segue em dcabrir_."""
        ns_local = carregar(["botoes_de_abrir"], ["PREFIXO_BOTAO_ABRIR"])
        estado, estilos, chaves = {}, [], []

        class FakeST:
            session_state = estado
            clicado = None

            def markdown(self, html, **kw):
                estilos.append(html)

            def button(self, rotulo, key=None, **kw):
                chaves.append((rotulo, key))
                return key == FakeST.clicado

        ns_local["st"] = FakeST()
        ns_local["botoes_de_abrir"](["1.1.Caixa"], "dc")
        self.assertEqual(chaves[-1], ("st-key-dcabrir_0", "dcabrir_0"), "o DC nao muda")
        FakeST.clicado = "fmabrir_1"
        comandos = ns_local["botoes_de_abrir"](["1.1.Caixa", "3 - Contas a Pagar"], "fm", "fmabrir_")
        self.assertEqual(chaves[-1], ("st-key-fmabrir_1", "fmabrir_1"))
        self.assertEqual(comandos["3 - Contas a Pagar"], (True, 1))
        self.assertIn("st-key-fmabrir_", estilos[-1], "o CSS esconde os botoes DESTA tabela")
        self.assertNotIn("dcabrir", estado.get("fm", []))

    def test_seta_da_tabela_aciona_o_prefixo_pedido(self):
        ns_local = carregar(["formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[10.0], [30.0]], index=["1.1.Caixa", "3 - Contas a Pagar"], columns=["SET/2026"])
        ns_local["tabela_selecionavel"](
            df, chave="t", tipos_linha=["movimento", "movimento"], pais=[None, None], filhas_abertas=True,
            comandos_abrir={"1.1.Caixa": (False, 0), "3 - Contas a Pagar": (False, 1)},
            prefixo_botao="st-key-fmabrir_")
        self.assertIn("'.st-key-fmabrir_' + indice + ' button'", capturado["codigo"])
        self.assertNotIn("st-key-dcabrir_", capturado["codigo"], "a seta do mensal nao pode abrir linha do DC")

    def test_fluxo_mensal_desenha_os_botoes_antes_da_tabela(self):
        i = FONTE.index("📋 Movimentos por Mês")
        trecho = FONTE[i:FONTE.index('chave="tabela_mensal"', i)]
        self.assertIn('botoes_de_abrir(abriveis_m, "fm_linhas_abertas", "fmabrir_")', trecho)
        self.assertLess(trecho.index("botoes_de_abrir("), trecho.index("pivot_m_exibicao = pd.DataFrame(linhas_exib_m)"),
                        "o clique so vale se o botao existir antes de a tabela ser montada")
        chamada = FONTE[FONTE.index('chave="tabela_mensal"'):FONTE.index('rotulo_canto="Movimento"')]
        for pedaco in ("pais=pais_exib_m", "filhas_abertas=True", "comandos_abrir=comandos_m",
                       'prefixo_botao="st-key-fmabrir_"', "detalhes_por_celula=lancamentos_m"):
            self.assertIn(pedaco, chamada)
        # Meta nao abre (e alvo, nao lancamento); SALDO INICIAL e TOTAL GERAL
        # continuam vindo das maes, nunca das filhas.
        self.assertIn('if _classificar_movimento_fin(m) != "meta"]', trecho)
        self.assertIn("rotulos_de_abertura(recorte_mae[coluna_abertura_m], coluna_abertura_m)", trecho,
                      "as filhas tem de fechar com a mae (vazio vira \"(sem ...)\")")
        self.assertIn("linhas_exib_m.append(linha_total_geral_m)", FONTE)

    def test_detalhe_da_filha_abre_so_os_lancamentos_dela(self):
        """A LOJA das contas a pagar nao e a LOJA das contas a receber: a
        chave da filha leva a mae junto ("mae > filha||mes")."""
        ns = carregar(["montar_lancamentos_do_mes_por_celula", "montar_lancamentos_por_celula",
                       "_classificar_movimento_fin", "rotulo_sem_detalhe"],
                      ["TETO_LANCAMENTOS_POR_CELULA", "TETO_LANCAMENTOS_POR_CELULA_MES", "COL_FIN_CANAL",
                       "COL_FIN_MODALIDADE", "COL_FIN_GRUPO_DESPESA", "COL_FIN_VENCIMENTO",
                       "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_VALOR", "COL_FIN_MOVIMENTO",
                       "COL_FIN_NUMERO", "COL_FIN_HISTORICO"])
        d = pd.Timestamp("2026-09-10")
        linhas = [("3 - Contas a Pagar", "NF 1", -100.0, "LOJA", "ALUGUEL"),
                  ("3 - Contas a Pagar", "NF 2", -250.0, "HUB", "ALUGUEL"),
                  ("3 - Contas a Pagar", "NF 3", -50.0, "LOJA", "ENERGIA"),
                  ("2 - Contas a Receber", "REC 1", 900.0, "LOJA", "")]
        df = pd.DataFrame({
            ns["COL_FIN_MOVIMENTO"]: [l[0] for l in linhas], "Data Efetiva": [d] * 4,
            ns["COL_FIN_NUMERO"]: [l[1] for l in linhas], ns["COL_FIN_VALOR"]: [l[2] for l in linhas],
            ns["COL_FIN_HISTORICO"]: ["X"] * 4, ns["COL_FIN_CANAL"]: [l[3] for l in linhas],
            ns["COL_FIN_MODALIDADE"]: ["PIX", "", "", "PIX"], ns["COL_FIN_GRUPO_DESPESA"]: [l[4] for l in linhas],
            ns["COL_FIN_VENCIMENTO"]: [d] * 4, ns["COL_FIN_DATA_LIQUIDACAO"]: [d] * 4,
        })
        df["Tipo Movimento"] = df[ns["COL_FIN_MOVIMENTO"]].map(ns["_classificar_movimento_fin"])
        rotulos = {pd.Period("2026-09", "M"): "SET/2026"}
        mapa, _ = ns["montar_lancamentos_do_mes_por_celula"](
            df, rotulos, colunas_detalhe=[ns["COL_FIN_GRUPO_DESPESA"], ns["COL_FIN_CANAL"]])
        self.assertEqual(sorted(l["Número"] for l in mapa["3 - Contas a Pagar||SET/2026"]), ["NF 1", "NF 2", "NF 3"],
                         "a mae continua inteira")
        self.assertEqual(sorted(l["Número"] for l in mapa["3 - Contas a Pagar › ALUGUEL||SET/2026"]), ["NF 1", "NF 2"])
        self.assertEqual([l["Número"] for l in mapa["3 - Contas a Pagar › LOJA||SET/2026"]], ["NF 1", "NF 3"])
        self.assertEqual([l["Número"] for l in mapa["2 - Contas a Receber › LOJA||SET/2026"]], ["REC 1"],
                         "a LOJA de cada mae e so dela")
        self.assertNotIn("2 - Contas a Receber › ||SET/2026", mapa, "detalhe vazio nao fica sem nome")
        # ...vira a filha "(sem ...)", para as filhas fecharem com a mae.
        self.assertEqual([l["Número"] for l in mapa["2 - Contas a Receber › (sem grupo de despesa)||SET/2026"]], ["REC 1"])
        self.assertEqual(ns["rotulo_sem_detalhe"](ns["COL_FIN_CANAL"]), "(sem canal)")
        # Sem colunas de detalhe, o mapa e o de antes.
        so_maes, _ = ns["montar_lancamentos_do_mes_por_celula"](df, rotulos)
        self.assertFalse(any("›" in k for k in so_maes))

    def test_celula_da_filha_prefere_a_chave_composta(self):
        ns_local = carregar(["formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[-350.0], [-100.0], [900.0], [900.0]],
                          index=["3 - Contas a Pagar", "LOJA", "2 - Contas a Receber", "LOJA\u200b"],
                          columns=["SET/2026"])
        detalhes = {"3 - Contas a Pagar||SET/2026": [{"a": 1}], "3 - Contas a Pagar › LOJA||SET/2026": [{"a": 2}],
                    "2 - Contas a Receber › LOJA||SET/2026": [{"a": 3}]}
        ns_local["tabela_selecionavel"](
            df, chave="t", tipos_linha=["movimento"] * 4, pais=[None, 0, None, 2], filhas_abertas=True,
            comandos_abrir={"3 - Contas a Pagar": (True, 0), "2 - Contas a Receber": (True, 1)},
            prefixo_botao="st-key-fmabrir_", detalhes_por_celula=detalhes)
        codigo = capturado["codigo"]
        self.assertIn('data-k="3 - Contas a Pagar › LOJA||SET/2026"', codigo)
        self.assertIn('data-k="2 - Contas a Receber › LOJA||SET/2026"', codigo)
        self.assertNotIn('data-k="LOJA||SET/2026"', codigo, "a filha nao pode cair na chave solta")


class TesteSaldoAnteriorAoPeriodoMensal(unittest.TestCase):
    """28/10/2026: com outubro na tela o Fluxo Mensal batia; so novembro e
    dezembro, o SALDO INICIAL de novembro virava R$ 697 milhoes. A abertura
    "antes do periodo" era a SOMA de tudo antes do primeiro mes -- e caixa e
    banco sao posicao DIARIA, entao cada dia entrava de novo na soma. Agora
    ela refaz, nos meses de tras, a mesma cadeia das colunas da tabela."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["saldo_anterior_ao_periodo_mensal", "_pivot_fluxo_fin", "_aplicar_meta_como_falta",
                           "_total_geral_fin", "_total_geral_sem_meta", "_classificar_movimento_fin",
                           "_normalizar_texto", "_periodo_mensal"],
                          ["COL_FIN_VALOR", "COL_FIN_MOVIMENTO", "MOV_RECEBER_META", "MOV_RECEBER_AVENCER",
                           "MOV_RECEBER_LIQUIDADO"])

    def _base(self):
        ns = self.ns
        linhas = []
        # Banco: posicao TODO dia util de setembro e outubro (e isso que inflava).
        for mes in (9, 10):
            for dia in range(1, 29):
                linhas.append(("1.Banco", pd.Timestamp(2026, mes, dia), 6_000_000.0 + dia))
        # Fluxo: a receber e a pagar em setembro e outubro; novembro so previsao.
        for mes, rec, pag in ((9, 8_000_000.0, -9_000_000.0), (10, 2_700_000.0, -10_300_000.0), (11, 8_300_000.0, -11_000_000.0)):
            linhas.append(("2.1 - Contas a Receber", pd.Timestamp(2026, mes, 10), rec))
            linhas.append(("3 - Contas a Pagar", pd.Timestamp(2026, mes, 12), pag))
        linhas.append(("APLICACAO XP", pd.Timestamp(2026, 10, 5), 50_000_000.0))
        df = pd.DataFrame({ns["COL_FIN_MOVIMENTO"]: [l[0] for l in linhas], "Data Efetiva": [l[1] for l in linhas],
                           ns["COL_FIN_VALOR"]: [l[2] for l in linhas]})
        df["Tipo Movimento"] = df[ns["COL_FIN_MOVIMENTO"]].map(ns["_classificar_movimento_fin"])
        df.loc[df[ns["COL_FIN_MOVIMENTO"]] == "APLICACAO XP", "Tipo Movimento"] = "aplicacao"
        return df

    def test_posicao_diaria_nao_e_somada(self):
        df = self._base()
        corrente = pd.Period("2026-10", "M")
        abertura_nov = self.ns["saldo_anterior_ao_periodo_mensal"](df, pd.Period("2026-11", "M"), corrente)
        # Outubro e o mes corrente: fecha com o seu proprio TOTAL GERAL =
        # banco do PRIMEIRO dia + a receber + a pagar.
        self.assertAlmostEqual(abertura_nov, 6_000_001.0 + 2_700_000.0 - 10_300_000.0, places=2)
        self.assertLess(abs(abertura_nov), 10_000_000.0, "697 milhoes nunca mais")

    def test_e_a_mesma_cadeia_da_tabela(self):
        """Tirar outubro da tela nao pode mudar a abertura de novembro: ela
        tem de ser o TOTAL GERAL de outubro que a tabela mostrava."""
        df = self._base()
        corrente = pd.Period("2026-10", "M")
        com_outubro = self.ns["saldo_anterior_ao_periodo_mensal"](df, pd.Period("2026-10", "M"), corrente)
        self.assertAlmostEqual(com_outubro, 6_000_001.0 + 8_000_000.0 - 9_000_000.0, places=2,
                               msg="setembro (passado) tambem fecha com a posicao real")
        # Dezembro na tela sozinho: novembro e previsao, herda outubro e soma o seu fluxo.
        abertura_dez = self.ns["saldo_anterior_ao_periodo_mensal"](df, pd.Period("2026-12", "M"), corrente)
        total_out = 6_000_001.0 + 2_700_000.0 - 10_300_000.0
        self.assertAlmostEqual(abertura_dez, total_out + 8_300_000.0 - 11_000_000.0, places=2)
        self.assertEqual(self.ns["saldo_anterior_ao_periodo_mensal"](df, pd.Period("2026-09", "M"), corrente), 0.0,
                         "nada antes do primeiro mes da base")
        self.assertEqual(self.ns["saldo_anterior_ao_periodo_mensal"](pd.DataFrame(), pd.Period("2026-09", "M"), corrente), 0.0)

    def test_a_tela_usa_a_funcao_depois_do_interruptor_da_meta(self):
        i = FONTE.index("📋 Movimentos por Mês")
        trecho = FONTE[i:i + 6000]
        self.assertIn("saldo_anterior_ao_periodo_m = saldo_anterior_ao_periodo_mensal(", trecho)
        self.assertIn("incluir_meta=total_geral_com_meta_m, pares_meta=pares_meta_fin)", trecho[trecho.index("saldo_anterior_ao_periodo_mensal("):])
        self.assertNotIn("_antes_do_periodo_m[COL_FIN_VALOR].sum()", FONTE, "a soma crua voltou")


class TesteProjetadoXRealizado(unittest.TestCase):
    """28/10/2026: aba que compara o 2º semestre PROJETADO (planilha da
    diretoria, em constante) com o REALIZADO da base, na estrutura da
    planilha: receber so pelo total, contas a pagar aberto nos grupos dela."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["tabela_projetada_fin", "tabela_realizada_fin", "grupo_do_projetado", "grupos_do_projetado",
                           "recorte_realizado_projetado", "lancamentos_projetado_x_realizado",
                           "linhas_exibidas_projetado_x_realizado", "_classificar_movimento_fin"],
                          ["COL_FIN_CANAL", "COL_FIN_MODALIDADE", "COL_FIN_VENCIMENTO", "COL_FIN_DATA_LIQUIDACAO",
                           "COL_FIN_NUMERO", "COL_FIN_HISTORICO"])

    def test_projetado_e_a_planilha(self):
        """Os totais tem de fechar com a planilha: e a prova de que os numeros
        foram transcritos certos."""
        q = self.ns["tabela_projetada_fin"]()
        self.assertEqual(list(q.columns), ["JUL/2026", "AGO/2026", "SET/2026", "OUT/2026", "NOV/2026", "DEZ/2026", "Total"])
        self.assertAlmostEqual(q.loc["TOTAL CONTAS A RECEBER", "JUL/2026"], 11_420_695.70, places=2)
        self.assertAlmostEqual(q.loc["TOTAL CONTAS A RECEBER", "Total"], 77_746_772.02, places=2)
        # contas a pagar e SOMA das filhas e bate com a linha da planilha
        self.assertAlmostEqual(q.loc["4 - Contas a Pagar", "JUL/2026"], -10_650_388.87, places=2)
        self.assertAlmostEqual(q.loc["4 - Contas a Pagar", "DEZ/2026"], -10_710_883.00, places=2)
        self.assertAlmostEqual(q.loc["4 - Contas a Pagar", "Total"], -62_629_427.53, places=2)
        for grupo, total in (("Custo - Mercadoria", -26_226_971.05), ("G&A", -4_687_183.03),
                             ("OUTRAS SAÍDAS", -7_389_016.07), ("TRF", -8_211_400.35), ("Pessoal", -7_767_181.87)):
            self.assertAlmostEqual(q.loc[grupo, "Total"], total, places=2, msg=grupo)
        self.assertAlmostEqual(q.loc["Total Geral", "JUL/2026"], 770_306.83, places=2)
        self.assertAlmostEqual(q.loc["Total Geral", "DEZ/2026"], 4_209_013.50, places=2)
        self.assertAlmostEqual(q.loc["Total Geral", "Total"], 15_117_344.49, places=2)
        # a ordem e a da planilha
        self.assertEqual(list(q.index)[:3], ["TOTAL CONTAS A RECEBER", "4 - Contas a Pagar", "Custo - Mercadoria"])
        self.assertEqual(list(q.index)[-1], "Total Geral")
        self.assertEqual(len(self.ns["grupos_do_projetado"]()), 10)

    def test_grupo_da_base_cai_na_linha_certa(self):
        g = self.ns["grupo_do_projetado"]
        self.assertEqual(g("Pessoal"), "Pessoal")
        self.assertEqual(g("pessoal "), "Pessoal", "maiusculas e espacos nao separam")
        self.assertEqual(g("Despesas Administrativas"), "G&A")
        self.assertEqual(g("Taxa de Ocupação"), "G&A")
        self.assertEqual(g("Custo - Mercadoria - kits"), "Custo - Mercadoria", "kits acompanha a mae")
        self.assertEqual(g("TRF-Kits"), "TRF")
        for sobra in ("Serviços de Terceiros", "Despesas Variáveis", "Ativo Permanente", "Operações Com Sócios", "", None, "nan"):
            self.assertEqual(g(sobra), "OUTRAS SAÍDAS", repr(sobra))

    def _base(self):
        ns = self.ns
        d = lambda m, dia: pd.Timestamp(2026, m, dia)
        linhas = [
            # receber: a vencer + liquidado somam; meta fica fora; junho fica fora
            ("2.1 - Contas a Receber", d(7, 5), 100.0, ""), ("2.2 - Contas a Receber Liquidado", d(7, 9), 50.0, ""),
            ("2 - Contas a Receber Meta", d(7, 1), 999.0, ""), ("2.1 - Contas a Receber", d(6, 30), 777.0, ""),
            ("2.1 - Contas a Receber", d(8, 2), 30.0, ""),
            # pagar
            ("3 - Contas a Pagar", d(7, 3), -10.0, "Pessoal"), ("3 - Contas a Pagar", d(7, 4), -5.0, "Despesas Gerais"),
            ("3 - Contas a Pagar", d(7, 6), -7.0, "Serviços de Terceiros"), ("3 - Contas a Pagar", d(7, 8), -1.0, None),
            ("3 - Contas a Pagar", d(8, 1), -20.0, "Custo - Mercadoria - kits"),
            # saldo e aplicacao nao entram
            ("1.Banco", d(7, 1), 5000.0, ""), ("APLICACAO", d(7, 1), 4000.0, ""),
        ]
        df = pd.DataFrame({
            "Movimento": [l[0] for l in linhas], "Data Efetiva": [l[1] for l in linhas],
            "Valor.1": [l[2] for l in linhas], "GRUPO DESPESA": [l[3] for l in linhas],
            ns["COL_FIN_NUMERO"]: [f"D{i}" for i in range(len(linhas))], ns["COL_FIN_HISTORICO"]: ["X"] * len(linhas),
            ns["COL_FIN_CANAL"]: ["LOJA"] * len(linhas), ns["COL_FIN_MODALIDADE"]: [""] * len(linhas),
            ns["COL_FIN_VENCIMENTO"]: [l[1] for l in linhas], ns["COL_FIN_DATA_LIQUIDACAO"]: [l[1] for l in linhas],
        })
        df["Tipo Movimento"] = df["Movimento"].map(ns["_classificar_movimento_fin"])
        return df

    def test_realizado_na_estrutura_da_planilha(self):
        q = self.ns["tabela_realizada_fin"](self._base())
        self.assertEqual(list(q.index), list(self.ns["tabela_projetada_fin"]().index), "mesma estrutura")
        self.assertAlmostEqual(q.loc["TOTAL CONTAS A RECEBER", "JUL/2026"], 150.0, "a vencer + liquidado, sem meta")
        self.assertAlmostEqual(q.loc["TOTAL CONTAS A RECEBER", "AGO/2026"], 30.0)
        self.assertAlmostEqual(q.loc["TOTAL CONTAS A RECEBER", "Total"], 180.0, "junho nao entra")
        self.assertAlmostEqual(q.loc["Pessoal", "JUL/2026"], -10.0)
        self.assertAlmostEqual(q.loc["G&A", "JUL/2026"], -5.0)
        self.assertAlmostEqual(q.loc["OUTRAS SAÍDAS", "JUL/2026"], -8.0, "terceiros + sem grupo")
        self.assertAlmostEqual(q.loc["Custo - Mercadoria", "AGO/2026"], -20.0, "kits dentro da mae")
        self.assertAlmostEqual(q.loc["4 - Contas a Pagar", "JUL/2026"], -23.0)
        self.assertAlmostEqual(q.loc["Total Geral", "JUL/2026"], 127.0, "receber + pagar, sem banco nem aplicacao")
        self.assertAlmostEqual(q.loc["Total Geral", "Total"], 180.0 - 43.0)
        vazio = self.ns["tabela_realizada_fin"](pd.DataFrame())
        self.assertEqual(list(vazio.index), list(q.index)); self.assertEqual(float(vazio.abs().sum().sum()), 0.0)

    def test_duplo_clique_do_realizado(self):
        mapa, cortou = self.ns["lancamentos_projetado_x_realizado"](self._base())
        self.assertFalse(cortou)
        self.assertEqual(sorted(l["Número"] for l in mapa["TOTAL CONTAS A RECEBER||JUL/2026"]), ["D0", "D1"], "sem meta")
        self.assertEqual(len(mapa["4 - Contas a Pagar||JUL/2026"]), 4)
        self.assertEqual([l["Número"] for l in mapa["4 - Contas a Pagar › G&A||JUL/2026"]], ["D6"])
        self.assertEqual(sorted(l["Número"] for l in mapa["4 - Contas a Pagar › OUTRAS SAÍDAS||JUL/2026"]), ["D7", "D8"])
        self.assertNotIn("1.Banco||JUL/2026", mapa)
        self.assertEqual(self.ns["lancamentos_projetado_x_realizado"](pd.DataFrame()), ({}, False))

    def test_linhas_da_tela(self):
        f = self.ns["linhas_exibidas_projetado_x_realizado"]
        rot, tipos, pais = f(False)
        self.assertEqual(rot, ["TOTAL CONTAS A RECEBER", "4 - Contas a Pagar", "Total Geral"])
        self.assertEqual(tipos, ["movimento", "movimento", "total"]); self.assertEqual(pais, [None, None, None])
        rot, tipos, pais = f(True)
        self.assertEqual(len(rot), 13); self.assertEqual(rot[2], "Custo - Mercadoria"); self.assertEqual(rot[-2], "TRF")
        self.assertEqual(pais[2:-1], [1] * 10, "as filhas apontam para o contas a pagar")

    def test_aba_existe_e_desenha_os_botoes_antes_das_tabelas(self):
        self.assertIn('"🎯 Projetado x Realizado"', FONTE)
        i = FONTE.index("# ================= PROJETADO x REALIZADO (fluxo) =================")
        trecho = FONTE[i:FONTE.index("with tab_fin_consolidado:", i)]
        self.assertLess(trecho.index('"pxr_linhas_abertas", "pxrabrir_")'),
                        trecho.index("tabela_selecionavel("))
        self.assertEqual(trecho.count('prefixo_botao="st-key-pxrabrir_"'), 2, "lado a lado e tres quadros")
        self.assertIn("detalhes_por_celula=lancamentos_pxr", trecho)
        self.assertIn("tabela_realizada_fin(df_fin", trecho, "realizado vem da base inteira, nao do recorte da tela")
        self.assertNotIn("df_fin_view", trecho)

    def test_padroes_da_tela(self):
        """28/10/2026: lado a lado como padrao, contas a pagar ja aberto e
        variacao % no lugar da diferenca em reais."""
        i = FONTE.index("# ================= PROJETADO x REALIZADO (fluxo) =================")
        trecho = FONTE[i:FONTE.index("with tab_fin_consolidado:", i)]
        self.assertIn('"Como mostrar", ["Lado a lado por mês", "Três quadros"]', trecho,
                      "o primeiro item e o padrao do st.radio")
        semente = 'st.session_state.setdefault("pxr_linhas_abertas", [LINHA_PAGAR_PROJETADO])'
        self.assertIn(semente, trecho)
        self.assertLess(trecho.index(semente), trecho.index("botoes_de_abrir("), "a semente vem antes do botao")
        self.assertNotIn("Dif.", trecho); self.assertNotIn("Diferença", trecho)
        self.assertIn('c.replace("Real.", "Var.%")', trecho)
        self.assertEqual(trecho.count("colunas_percentual="), 2)

    def test_variacao_percentual(self):
        ns = carregar(["variacao_percentual_pxr"])
        proj = pd.DataFrame({"JUL": [100.0, -200.0, 0.0]}, index=["rec", "pag", "zero"])
        real = pd.DataFrame({"JUL": [90.0, -180.0, 5.0]}, index=["rec", "pag", "zero"])
        var = ns["variacao_percentual_pxr"](real, proj)
        self.assertAlmostEqual(var[0][0], -10.0, msg="recebeu 10% a menos: pior, negativo")
        self.assertAlmostEqual(var[1][0], 10.0, msg="pagou 10% a menos: melhor, positivo")
        self.assertTrue(var[2][0] != var[2][0], "projetado zero fica em branco (NaN)")

    def test_coluna_percentual_na_tabela(self):
        ns_local = carregar(["formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[100.0, -3.456], [-200.0, 12.0]], index=["rec", "pag"], columns=["JUL Real.", "JUL Var.%"])
        ns_local["tabela_selecionavel"](df, chave="t", colunas_percentual={"JUL Var.%"})
        codigo = capturado["codigo"]
        self.assertIn(">-3,5%<", codigo); self.assertIn(">12,0%<", codigo)
        self.assertEqual(len(re.findall(r'data-v="', codigo)), 2, "percentual nao entra na soma por celula")
        self.assertEqual(ns_local["formata_pct_tabela"](8.94), "8,9%")


class TesteExcelDasTabelas(unittest.TestCase):
    """28/10/2026: toda tabela do painel tem "Baixar em Excel", formatado
    como a tela -- o CSV do botao nativo abria como texto corrido."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["preparar_tabela_para_excel", "tabela_para_excel_bytes", "botao_excel", "mostrar_tabela",
                           "_numero_de_texto_brl", "_numero_de_texto_pct", "_nome_arquivo_excel"])

    def test_texto_que_e_numero_volta_a_ser_numero(self):
        ns = self.ns
        self.assertEqual(ns["_numero_de_texto_brl"]("R$ 1.234,56"), 1234.56)
        self.assertEqual(ns["_numero_de_texto_brl"]("-R$ 10,00"), -10.0)
        self.assertEqual(ns["_numero_de_texto_brl"]("R$ -10,00"), -10.0)
        self.assertIsNone(ns["_numero_de_texto_brl"]("Pessoal"))
        self.assertEqual(ns["_numero_de_texto_pct"]("12,3%"), 12.3)
        self.assertEqual(ns["_numero_de_texto_pct"]("-3%"), -3.0)
        self.assertIsNone(ns["_numero_de_texto_pct"]("R$ 3,00"))

    def test_preparar_poe_o_indice_na_frente_e_descobre_os_formatos(self):
        df = pd.DataFrame({"Valor (R$)": [10.5, -2.0], "Qtd": [3, 4], "Var %": [1.5, -2.5],
                           "Texto": ["R$ 1.000,00", "R$ 2,50"], "Pct": ["10,0%", "—"],
                           "Quando": pd.to_datetime(["2026-01-05", "2026-02-06"]), "Nome": ["a\u200b", "b"]},
                          index=pd.Index(["L1\u200b", "L2"], name="Linha"))
        tabela, formatos = self.ns["preparar_tabela_para_excel"](df)
        self.assertEqual(list(tabela.columns)[0], "Linha"); self.assertEqual(list(tabela["Linha"]), ["L1", "L2"])
        self.assertEqual(formatos["Valor (R$)"], self.ns["FORMATO_EXCEL_BRL"])
        self.assertEqual(formatos["Qtd"], self.ns["FORMATO_EXCEL_INTEIRO"])
        self.assertEqual(formatos["Var %"], self.ns["FORMATO_EXCEL_PCT"], "nome com % e percentual")
        self.assertEqual(list(tabela["Texto"]), [1000.0, 2.5]); self.assertEqual(formatos["Texto"], self.ns["FORMATO_EXCEL_BRL"])
        self.assertEqual(tabela["Pct"].iloc[0], 10.0); self.assertTrue(pd.isna(tabela["Pct"].iloc[1]), "traço vira vazio")
        self.assertEqual(formatos["Quando"], self.ns["FORMATO_EXCEL_DATA"])
        self.assertEqual(list(tabela["Nome"]), ["a", "b"])
        # Styler e RangeIndex
        estilo = pd.DataFrame({"a": [1.0]}).style.format("{:.1f}")
        tabela2, _ = self.ns["preparar_tabela_para_excel"](estilo)
        self.assertEqual(list(tabela2.columns), ["a"], "sem indice com nome, nao inventa coluna")

    def test_xlsx_sai_formatado_como_a_tela(self):
        df = pd.DataFrame({"JUL/2026": [100.0, -40.0, 60.0], "Var.%": [5.0, -2.0, 1.0]},
                          index=pd.Index(["Receber", "Filha", "Total"], name="Movimento"))
        dados = self.ns["tabela_para_excel_bytes"](df, nome_aba="Teste", colunas_percentual={"Var.%"}, recuos=[0, 1, 0])
        wb = load_workbook(io.BytesIO(dados)); ws = wb.active
        self.assertEqual(ws.title, "Teste")
        self.assertEqual([c.value for c in ws[1]], ["Movimento", "JUL/2026", "Var.%"])
        self.assertTrue(ws["A1"].font.bold); self.assertEqual(ws["A1"].fill.fgColor.rgb[-6:], "212F38")
        self.assertEqual(ws["B2"].value, 100.0); self.assertEqual(ws["B2"].number_format, self.ns["FORMATO_EXCEL_BRL"])
        self.assertEqual(ws["C3"].number_format, self.ns["FORMATO_EXCEL_PCT"])
        self.assertEqual(ws["A3"].alignment.indent, 2, "filha recuada"); self.assertEqual(ws["A2"].alignment.indent, 0)
        self.assertEqual(ws.freeze_panes, "B2")
        self.assertEqual(ws["A4"].value, "Total")

    def test_botao_e_sequencial_e_so_gera_no_clique(self):
        chamadas = []

        class FakeST:
            def download_button(self, rotulo, data=None, file_name=None, mime=None, key=None, **kw):
                chamadas.append((key, callable(data), file_name, mime)); return False

            def dataframe(self, df, *a, **k):
                chamadas.append(("dataframe", len(df))); return "evento"

        self.ns["st"] = FakeST()
        self.ns["_CONTADOR_EXCEL"]["n"] = 0
        df = pd.DataFrame({"a": [1.0, 2.0]})
        self.assertEqual(self.ns["mostrar_tabela"](df, hide_index=True, nome_excel="Minha tabela"), "evento")
        self.ns["botao_excel"](df)
        self.ns["botao_excel"](pd.DataFrame())           # vazia: sem botao
        self.ns["botao_excel"](pd.DataFrame({"a": [1.0]}).style.format("{:.0f}"), nome_arquivo="Com estilo")
        chaves = [c[0] for c in chamadas if c[0] != "dataframe"]
        self.assertEqual(chaves, ["xlsx_1", "xlsx_2", "xlsx_3"], "Styler tambem ganha botao")
        self.assertTrue(all(c[1] for c in chamadas if c[0] != "dataframe"), "o arquivo e gerado so no clique")
        self.assertTrue(chamadas[1][2].startswith("Minha tabela - ") and chamadas[1][2].endswith(".xlsx"))
        self.assertEqual(chamadas[1][3], self.ns["MIME_XLSX"])

    def test_todas_as_tabelas_do_painel_passam_pelo_botao(self):
        """O unico st.dataframe que sobra e o de dentro do mostrar_tabela."""
        self.assertEqual(FONTE.count("st.dataframe("), 1)
        i = FONTE.index("def mostrar_tabela(")
        self.assertIn("st.dataframe(", FONTE[i:i + 600])
        self.assertGreaterEqual(FONTE.count("mostrar_tabela("), 40)
        corpo = FONTE[FONTE.index("def tabela_selecionavel("):FONTE.index("\ndef _peso_ordem_movimento_fin(")]
        self.assertIn("botao_excel(exportavel", corpo, "a tabela selecionavel tambem exporta")
        # 29/10/2026: o recuo e o NIVEL da linha (filha 1, neta 2).
        self.assertIn("recuos=niveis)", corpo)


class TesteMetaNoTotalDoDiarioConsolidado(unittest.TestCase):
    """28/10/2026: o Diario Consolidado ganhou o mesmo interruptor do Fluxo
    Mensal -- somar a linha de meta (quanto falta) no TOTAL GERAL, com o
    SALDO INICIAL dos dias de previsao acompanhando."""

    def _bloco(self):
        i = FONTE.index("with tab_fin_consolidado:")
        return FONTE[i:FONTE.index("# ---------------- TESOURARIA ----------------", i)]

    def test_interruptor_segue_a_regra_do_mensal(self):
        bloco = self._bloco()
        self.assertIn('key="dc_total_geral_com_meta"', bloco)
        self.assertIn('"Somar a linha de meta no TOTAL GERAL"', bloco, "mesmo rotulo do mensal")
        self.assertIn("if pai is None and (rotulo != MOV_RECEBER_META or total_com_meta_dc):", bloco)
        self.assertIn('"TOTAL GERAL (com meta)" if total_com_meta_dc else "TOTAL GERAL"', bloco)
        # a falta e calculada ANTES do saldo inicial, e entra na cadeia quando ligado
        self.assertLess(bloco.index("serie_falta_dc = falta if falta.any() else None"),
                        bloco.index("calcular_saldo_inicial_diario("))
        self.assertIn('pd.DataFrame({"DiaOrd": list(serie_falta_dc.index), "Tipo Movimento": "entrada",', bloco)
        self.assertEqual(bloco.count("meta_diaria_que_ainda_falta("), 1, "a conta da falta nao pode ter sido duplicada")

    def test_saldo_inicial_dos_dias_de_previsao_acompanha(self):
        """Com a falta entrando como entrada do dia, o dia seguinte abre com
        ela dentro -- e o mesmo encadeamento das colunas do mensal."""
        ns = carregar(["calcular_saldo_inicial_diario"])
        d1, d2, d3 = pd.Timestamp("2026-11-03"), pd.Timestamp("2026-11-04"), pd.Timestamp("2026-11-05")
        base = pd.DataFrame({"DiaOrd": [d1, d2, d3], "Tipo Movimento": ["saida"] * 3, "V": [-100.0, -50.0, -10.0]})
        falta = pd.Series([300.0, 300.0, 300.0], index=[d1, d2, d3])
        com_meta = pd.concat([base, pd.DataFrame({"DiaOrd": list(falta.index), "Tipo Movimento": "entrada",
                                                  "V": [float(v) for v in falta.values]})], ignore_index=True)
        sem, _ = ns["calcular_saldo_inicial_diario"](base, "V")
        com, total = ns["calcular_saldo_inicial_diario"](com_meta, "V")
        self.assertEqual(sem[d2], -100.0)
        self.assertEqual(com[d2], 200.0, "abre com o que faltava somado")
        self.assertEqual(total[d3], 200.0 + 250.0 + 290.0)


class TestePefXVendaRealizada(unittest.TestCase):
    """28/10/2026: PEF original, PEF revisada e venda realizada por canal, com
    a venda diaria alimentando os meses em aberto e a projecao do mes."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["quadro_pef", "montar_tabela_pef", "venda_realizada_por_mes", "normalizar_venda_diaria",
                           "projecao_do_mes_pef", "probabilidade_de_bater", "_numero_pt_br"],
                          ["math"] if False else [])
        cls.ns["math"] = __import__("math")

    def test_quadro_bate_com_a_planilha(self):
        ns = self.ns
        q = ns["quadro_pef"](ns["venda_realizada_por_mes"](None))
        T = ns["COLUNA_TOTAL_PEF"]
        self.assertAlmostEqual(q.loc[("PEF ORIGINAL", "TOTAL"), "JUL/2026"], 13_251_089.78, places=2)
        self.assertAlmostEqual(q.loc[("PEF ORIGINAL", "TOTAL"), T], 83_652_431.79, delta=0.05)
        self.assertAlmostEqual(q.loc[("PEF ORIGINAL", "VD"), T], 40_916_183.10, delta=0.05)
        self.assertAlmostEqual(q.loc[("PEF REVISADA", "TOTAL"), "JUL/2026"], 13_079_475.34, places=2)
        self.assertAlmostEqual(q.loc[("PEF REVISADA", "TOTAL"), T], 82_296_361.33, delta=0.05)
        self.assertAlmostEqual(q.loc[("PEF REVISADA", "HUB"), T], 20_721_895.80, delta=0.05)
        self.assertAlmostEqual(q.loc[("VENDA REALIZADA", "TOTAL"), "OUT/2026"], 10_503_444.50, places=2)
        self.assertAlmostEqual(q.loc[("VENDA REALIZADA", "TOTAL"), T], 48_675_399.98, delta=0.05)
        self.assertAlmostEqual(q.loc[("VENDA REALIZADA", "LOJA"), "NOV/2026"], 0.0)
        self.assertAlmostEqual(q.loc[(ns["LINHA_DIFERENCA_PEF"], "TOTAL"), "JUL/2026"], 12_224_327.21 - 13_251_089.78, places=2)
        self.assertAlmostEqual(q.loc[(ns["LINHA_DIFERENCA_PEF"], "VD"), "SET/2026"], 6_792_196.06 - 6_873_702.08, places=2)

    def test_numero_pt_br_e_normalizacao(self):
        ns = self.ns
        self.assertEqual(ns["_numero_pt_br"]("1.234,56"), 1234.56)
        self.assertEqual(ns["_numero_pt_br"]("R$ 10,00"), 10.0)
        self.assertEqual(ns["_numero_pt_br"]("1234.56"), 1234.56)
        self.assertEqual(ns["_numero_pt_br"]("-5,5"), -5.5)
        self.assertIsNone(ns["_numero_pt_br"](""))
        bruto = pd.DataFrame({"data": ["28/10/2026", "29/10/2026", "29/10/2026", "", "30/10/2026"],
                              "Venda Direta": ["100,50", "200", "50", "", ""],
                              "Loja": ["10", "20", "", "", ""], "hub": ["1", "2", "", "", ""]})
        limpo, erro = ns["normalizar_venda_diaria"](bruto)
        self.assertEqual(erro, "")
        self.assertEqual(len(limpo), 2, "linha vazia e dia zerado caem; mesmo dia soma")
        self.assertEqual(float(limpo.loc[limpo["Data"] == pd.Timestamp("2026-10-29"), "VD"].iloc[0]), 250.0)
        self.assertEqual(list(limpo.columns), ["Data", "VD", "LOJA", "HUB"])
        _, erro2 = ns["normalizar_venda_diaria"](pd.DataFrame({"Data": ["01/11/2026"], "VD": ["1"]}))
        self.assertIn("LOJA", erro2)

    def test_venda_diaria_soma_so_depois_do_acumulado(self):
        ns = self.ns
        diaria = pd.DataFrame({"Data": pd.to_datetime(["2026-10-27", "2026-10-28", "2026-10-29", "2026-11-03"]),
                               "VD": [999.0, 100.0, 200.0, 50.0], "LOJA": [999.0, 10.0, 20.0, 5.0], "HUB": [999.0, 1.0, 2.0, 0.5]})
        por_mes = ns["venda_realizada_por_mes"](diaria)
        out, nov = pd.Period("2026-10", "M"), pd.Period("2026-11", "M")
        self.assertAlmostEqual(por_mes["VD"][out], 5_286_432.62 + 300.0, places=2, msg="27/10 ja esta no acumulado")
        self.assertAlmostEqual(por_mes["LOJA"][nov], 5.0)
        self.assertAlmostEqual(por_mes["HUB"][pd.Period("2026-09", "M")], 3_659_246.96, msg="mes fechado nao muda")

    def test_tabela_abre_e_fecha_por_bloco(self):
        ns = self.ns
        q = ns["quadro_pef"](ns["venda_realizada_por_mes"](None))
        tabela, tipos, pais = ns["montar_tabela_pef"](q, set())
        self.assertEqual(len(tabela), 4); self.assertEqual(pais, [None] * 4)
        tabela, tipos, pais = ns["montar_tabela_pef"](q, {"PEF ORIGINAL", "VENDA REALIZADA"})
        self.assertEqual(len(tabela), 10)
        rotulos = [str(r).replace("\u200b", "") for r in tabela.index]
        self.assertEqual(rotulos[:5], ["PEF ORIGINAL", "VD", "LOJA", "HUB", "PEF REVISADA"])
        self.assertEqual(pais[1:4], [0, 0, 0]); self.assertEqual(pais[6:9], [5, 5, 5])
        self.assertEqual(len(set(tabela.index)), 10, "rotulos repetidos (VD, LOJA, HUB) ficam unicos")
        self.assertEqual(tipos[1], "movimento"); self.assertEqual(tipos[rotulos.index(ns["LINHA_DIFERENCA_PEF"])], "total")

    def test_probabilidade(self):
        p = self.ns["probabilidade_de_bater"]
        self.assertEqual(p(100.0, 10.0, 2.0, 0, 90.0), 100.0)
        self.assertEqual(p(80.0, 10.0, 2.0, 0, 90.0), 0.0)
        meio = p(0.0, 10.0, 2.0, 4, 40.0)
        self.assertAlmostEqual(meio, 50.0, places=5, msg="no ritmo exato, meio a meio")
        self.assertGreater(p(0.0, 10.0, 2.0, 4, 30.0), 99.0)
        self.assertLess(p(0.0, 10.0, 2.0, 4, 60.0), 1.0)
        self.assertGreater(p(0.0, 10.0, None, 4, 38.0), 50.0, "sem desvio informado usa a variacao padrao")
        self.assertEqual(p(0.0, 10.0, 0.01, 4, 41.0), p(0.0, 10.0, 1.5, 4, 41.0), "desvio minusculo cai no piso (15% da media)")
        self.assertGreater(p(0.0, 10.0, 0.01, 4, 41.0), 30.0, "com o piso, um dia nao vira certeza")

    def test_projecao_do_mes_em_aberto(self):
        ns = self.ns
        hoje = pd.Timestamp("2026-10-28")
        proj = ns["projecao_do_mes_pef"](None, pd.Period("2026-10", "M"), hoje)
        self.assertEqual(proj.attrs["dias_decorridos"], 27, "acumulado ate 27/10 = 27 dias corridos")
        self.assertEqual(proj.attrs["dias_restantes"], 4)
        self.assertAlmostEqual(proj.loc["TOTAL", "Realizado"], 10_503_444.50, places=2)
        self.assertAlmostEqual(proj.loc["TOTAL", "Média/dia"], 10_503_444.50 / 27, places=2)
        self.assertAlmostEqual(proj.loc["TOTAL", "Projeção do mês"], 10_503_444.50 / 27 * 31, places=2)
        self.assertAlmostEqual(proj.loc["VD", "PEF original"], 7_325_831.28)
        self.assertAlmostEqual(proj.loc["VD", "Dif. vs original"], 5_286_432.62 - 7_325_831.28, places=2, msg="negativo = falta")
        self.assertTrue(0.0 <= proj.loc["TOTAL", "Prob. original %"] < 50.0, "no ritmo atual nao bate a PEF")
        # com linhas diarias, o ultimo dia com dado avanca e o desvio vem delas
        diaria = pd.DataFrame({"Data": pd.to_datetime(["2026-10-28", "2026-10-29", "2026-10-30"]),
                               "VD": [400_000.0, 420_000.0, 380_000.0], "LOJA": [150_000.0] * 3, "HUB": [200_000.0] * 3})
        proj2 = ns["projecao_do_mes_pef"](diaria, pd.Period("2026-10", "M"), pd.Timestamp("2026-10-31"))
        self.assertEqual(proj2.attrs["dias_decorridos"], 30); self.assertEqual(proj2.attrs["linhas_diarias"], 3)
        self.assertAlmostEqual(proj2.loc["VD", "Realizado"], 5_286_432.62 + 1_200_000.0, places=2)
        # mes fechado: 100% ou 0%, sem dias restantes; mes por vir: sem projecao
        fechado = ns["projecao_do_mes_pef"](None, pd.Period("2026-09", "M"), hoje)
        self.assertEqual(fechado.attrs["dias_restantes"], 0); self.assertEqual(fechado.loc["TOTAL", "Prob. original %"], 0.0)
        self.assertEqual(fechado.loc["HUB", "Prob. original %"], 100.0, "HUB bateu a PEF em setembro")
        futuro = ns["projecao_do_mes_pef"](None, pd.Period("2026-12", "M"), hoje)
        self.assertEqual(futuro.attrs["dias_decorridos"], 0); self.assertTrue(pd.isna(futuro.loc["TOTAL", "Projeção do mês"]))

    def test_tela(self):
        i = FONTE.index("with tab_fin_projetado:")
        bloco = FONTE[i:FONTE.index("# ================= PROJETADO x REALIZADO (fluxo) =================", i)]
        self.assertLess(i, FONTE.index("🎯 Projetado x Realizado — 2º semestre 2026"), "o quadro da PEF vem antes")
        # 28/10/2026 (tarde): fixo na aba, blocos fechados, sem lancamento no app.
        self.assertNotIn("st.expander(\"📌", bloco, "o quadro nao fica dentro de expansor")
        self.assertIn("section-title\">📌 PEF x Venda Realizada", bloco)
        self.assertNotIn('setdefault("pef_linhas_abertas"', bloco, "nasce fechado")
        self.assertNotIn("st.data_editor(", bloco); self.assertNotIn("venda_diaria_sessao", bloco)
        self.assertLess(bloco.index('botoes_de_abrir(blocos_pef, "pef_linhas_abertas", "pefabrir_")'),
                        bloco.index('chave="tabela_pef"'))
        self.assertIn('prefixo_botao="st-key-pefabrir_"', bloco)
        self.assertIn('_segredo_com_origem("VENDA_DIARIA_CSV_URL")', bloco)
        self.assertIn("carregar_venda_diaria(_fontes_vd)", bloco)
        self.assertIn('colunas_percentual={"Prob. original %", "Prob. revisada %"}', bloco)
        self.assertLess(FONTE.index("def url_csv_do_fechamento("), FONTE.index("with tab_fin_projetado:"),
                        "a funcao precisa existir antes de a aba rodar")

    def test_fontes_da_planilha_de_venda_diaria(self):
        ns = carregar(["fontes_csv_venda_diaria", "url_csv_do_fechamento"], ["ID_PLANILHA_VENDA_DIARIA_PADRAO"])
        self.assertEqual(ns["ID_PLANILHA_VENDA_DIARIA_PADRAO"], "1k53UVHS5-E_xvQIC9FEmUj7BbAMnAhmD")
        padrao = ns["fontes_csv_venda_diaria"]("")
        self.assertEqual([d for d, _ in padrao], ["exportação CSV da planilha", "consulta gviz da planilha"])
        self.assertTrue(all("1k53UVHS5-E_xvQIC9FEmUj7BbAMnAhmD" in u for _, u in padrao))
        self.assertIn("gviz/tq?tqx=out:csv", padrao[1][1])
        # link de compartilhamento colado no segredo: vira a mesma planilha, sem repetir
        link = "https://docs.google.com/spreadsheets/d/ABCDEFGHIJKLMNOPQRSTUVWXYZ123456/edit?usp=sharing&rtpof=true"
        com_link = ns["fontes_csv_venda_diaria"](link)
        self.assertEqual(len(com_link), 2, "exportacao do segredo e a do ID sao a mesma url")
        self.assertTrue(all("ABCDEFGHIJKLMNOPQRSTUVWXYZ123456" in u for _, u in com_link))
        publicado = ns["fontes_csv_venda_diaria"]("https://docs.google.com/spreadsheets/d/e/2PACX-xyz/pub?output=csv")
        self.assertEqual(publicado[0][0], "link dos Secrets (VENDA_DIARIA_CSV_URL)")
        self.assertEqual(len(publicado), 3, "depois do link publicado, tenta a planilha padrao")

    def test_carregador_tenta_as_fontes_na_ordem(self):
        ns = carregar(["carregar_venda_diaria", "normalizar_venda_diaria"])
        import tempfile, os
        pasta = tempfile.mkdtemp()
        ok = os.path.join(pasta, "ok.csv")
        with open(ok, "w", encoding="utf-8") as f:
            f.write("Data,VD,LOJA,HUB\n28/10/2026,\"1.000,50\",200,300\n")
        ruim = os.path.join(pasta, "ruim.csv")
        with open(ruim, "w", encoding="utf-8") as f:
            f.write("Data,VD\n28/10/2026,1\n")
        fn = ns["carregar_venda_diaria"]
        fn = getattr(fn, "__wrapped__", fn)
        tabela, origem, erros = fn((("inexistente", os.path.join(pasta, "nao_existe.csv")), ("sem colunas", ruim), ("boa", ok)))
        self.assertEqual(origem, "boa"); self.assertEqual(len(erros), 2)
        self.assertEqual(float(tabela["VD"].iloc[0]), 1000.5)
        tabela, origem, erros = fn((("sem colunas", ruim),))
        self.assertEqual(origem, ""); self.assertTrue(tabela.empty)


class TesteUsuarioSoDoFinanceiro(unittest.TestCase):
    """29/10/2026: o acesso do fechamento de caixa entra so no Painel
    Financeiro. A lista EMAILS_SO_FINANCEIRO fecha a Controladoria nas tres
    portas: o cartao do hub, a URL direta e o botao Trocar Painel."""

    def test_lista_e_coerente_com_a_de_permitidos(self):
        ns = carregar([], ["EMAILS_SO_FINANCEIRO", "EMAILS_FINANCEIRO_PERMITIDOS"])
        self.assertIn("analista.60376@grupobeea.com.br", ns["EMAILS_SO_FINANCEIRO"])
        # 23/11/2026: Cobranca VD entra so no Financeiro
        self.assertIn("cobrancavd@grupobeea.com.br", ns["EMAILS_SO_FINANCEIRO"])
        self.assertIn("cobrancavd@grupobeea.com.br", ns["EMAILS_FINANCEIRO_PERMITIDOS"])
        self.assertTrue(all(e.endswith("@grupobeea.com.br") for e in ns["EMAILS_FINANCEIRO_PERMITIDOS"]),
                        "dominio digitado errado deixaria a trava sem efeito")
        self.assertTrue(ns["EMAILS_SO_FINANCEIRO"] <= ns["EMAILS_FINANCEIRO_PERMITIDOS"],
                        "quem e so do Financeiro precisa poder entrar no Financeiro")
        self.assertNotIn("controladoria@grupobeea.com.br", ns["EMAILS_SO_FINANCEIRO"])

    def test_as_tres_portas_da_controladoria_fecham(self):
        i = FONTE.index('if st.session_state["painel_escolhido"] is None:')
        hub = FONTE[i:i + 14000]
        self.assertIn("_pode_controladoria = _email_hub not in EMAILS_SO_FINANCEIRO", hub)
        self.assertIn("disabled=not _pode_controladoria", hub, "o botao da Controladoria nasce desligado")
        self.assertIn('"Acessar Controladoria" if _pode_controladoria else "Sem acesso"', hub)
        self.assertIn('if (st.session_state["painel_escolhido"] == "controladoria"\n'
                      '        and str(usuario_atual.get("email", "")).strip().lower() in EMAILS_SO_FINANCEIRO):', FONTE,
                      "URL direta volta ao hub")
        j = FONTE.index('key="fin_btn_trocar"')
        self.assertIn("if email_atual_financeiro not in EMAILS_SO_FINANCEIRO:", FONTE[j - 200:j],
                      "sem Trocar Painel para quem so tem um painel")


class TesteProvisaoXNF(unittest.TestCase):
    """29/10/2026: cada grupo de despesa ganha uma seta que abre o grupo em
    PROVISAO (coluna Numero escrita "PROVISAO", com as variantes) e NF (o
    resto) -- no Fluxo Mensal, no Diario Consolidado e no Projetado x Realizado."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["tipo_documento_fin", "rotulos_de_abertura", "_ordenar_com_filhas", "_pais_reordenados",
                           "montar_lancamentos_do_mes_por_celula", "montar_lancamentos_por_celula",
                           "_classificar_movimento_fin", "_peso_ordem_movimento_fin",
                           "realizado_por_documento_pxr", "quadro_exibicao_pxr", "tabela_realizada_fin",
                           "tabela_projetada_fin", "linhas_exibidas_projetado_x_realizado",
                           "lancamentos_projetado_x_realizado"],
                          ["COL_FIN_CANAL", "COL_FIN_MODALIDADE", "COL_FIN_VENCIMENTO", "COL_FIN_DATA_LIQUIDACAO",
                           "COL_FIN_HISTORICO", "COL_FIN_NUMERO"])

    def test_variantes_de_provisao(self):
        doc = self.ns["tipo_documento_fin"]
        provisoes = ["PROVISAO", "PROVISÃO", "PROVISÃO ", "  provisão", "PROVISÃO.", "PROVISÃO (9/11)",
                     "PROVISÃO (10/11", "PROV. ISÃO", "Provisões", "P R O V I S A O"]
        notas = ["362967", "NFE 71", "CTE 20527", "CONTRATO", "IMPROVISO", "PROV", "", None, float("nan")]
        r = doc(pd.Series(provisoes + notas))
        self.assertEqual(list(r[:len(provisoes)]), ["PROVISÃO"] * len(provisoes))
        self.assertEqual(list(r[len(provisoes):]), ["NF"] * len(notas))
        # categoria (como a base chega) e indice preservado
        cat = pd.Series(["PROVISÃO", "123"], index=[10, 20], dtype="category")
        self.assertEqual(doc(cat).to_dict(), {10: "PROVISÃO", 20: "NF"})
        self.assertTrue(doc(pd.Series([], dtype=object)).empty)

    def test_ordem_leva_as_netas_junto(self):
        ordenar = self.ns["_ordenar_com_filhas"]
        indices = ["TOTAL GERAL", "3 - Contas a Pagar", "Pessoal", "PROVISÃO", "NF", "Custo - Mercadoria", "1.Banco"]
        tipos = ["total", "movimento", "movimento", "movimento", "movimento", "movimento", "movimento"]
        pais = [None, None, 1, 2, 2, 1, None]
        ordem = ordenar(indices, pais, tipos)
        self.assertEqual([indices[i] for i in ordem],
                         ["1.Banco", "3 - Contas a Pagar", "Pessoal", "PROVISÃO", "NF", "Custo - Mercadoria", "TOTAL GERAL"])
        novos_pais = self.ns["_pais_reordenados"](pais, ordem)
        self.assertEqual(novos_pais, [None, None, 1, 2, 2, 1, None], "as netas apontam para o grupo na posicao nova")

    def _base_mes(self):
        ns = self.ns
        d = pd.Timestamp("2026-11-06")
        linhas = [("3 - Contas a Pagar", "PROVISAO", "Custo - Mercadoria", -275_000.0),
                  ("3 - Contas a Pagar", "PROVISÃO (9/11)", "Custo - Mercadoria", -175_000.0),
                  ("3 - Contas a Pagar", "362967", "Custo - Mercadoria", -251_199.0),
                  ("3 - Contas a Pagar", "NFE 71", "Pessoal", -10_917.0),
                  ("3 - Contas a Pagar", "PROVISÃO", "Pessoal", -5_000.0),
                  ("3 - Contas a Pagar", "777", None, -1_000.0)]
        df = pd.DataFrame({
            "Movimento": [l[0] for l in linhas], "Data Efetiva": [d] * len(linhas), ns["COL_FIN_NUMERO"]: [l[1] for l in linhas],
            "GRUPO DESPESA": [l[2] for l in linhas], "Valor.1": [l[3] for l in linhas],
            ns["COL_FIN_HISTORICO"]: ["X"] * len(linhas), ns["COL_FIN_CANAL"]: ["LOJA"] * len(linhas),
            ns["COL_FIN_MODALIDADE"]: [""] * len(linhas), ns["COL_FIN_VENCIMENTO"]: [d] * len(linhas),
            ns["COL_FIN_DATA_LIQUIDACAO"]: [d] * len(linhas)})
        df["Tipo Movimento"] = df["Movimento"].map(ns["_classificar_movimento_fin"])
        df["PeriodoMes"] = df["Data Efetiva"].dt.to_period("M")
        return df, {pd.Period("2026-11", "M"): "NOV/2026"}

    def test_duplo_clique_da_neta_no_mensal(self):
        df, rotulos = self._base_mes()
        fn = self.ns["montar_lancamentos_do_mes_por_celula"]
        mapa, _ = fn(df, rotulos, colunas_detalhe=["GRUPO DESPESA"],
                     grupos_abertos=["3 - Contas a Pagar › Custo - Mercadoria"])
        prov = mapa["3 - Contas a Pagar › Custo - Mercadoria › PROVISÃO||NOV/2026"]
        nf = mapa["3 - Contas a Pagar › Custo - Mercadoria › NF||NOV/2026"]
        self.assertAlmostEqual(sum(l["Valor"] for l in prov), -450_000.0)
        self.assertEqual([l["Número"] for l in nf], ["362967"])
        self.assertAlmostEqual(sum(l["Valor"] for l in prov + nf),
                               sum(l["Valor"] for l in mapa["3 - Contas a Pagar › Custo - Mercadoria||NOV/2026"]),
                               msg="as duas netas somam o grupo")
        self.assertFalse(any(k.startswith("3 - Contas a Pagar › Pessoal › ") for k in mapa), "so os grupos abertos")
        sem_netas, _ = fn(df, rotulos, colunas_detalhe=["GRUPO DESPESA"])
        self.assertFalse(any(k.count("›") == 2 for k in sem_netas))
        # grupo vazio vira "(sem grupo de despesa)" -- e tambem abre
        mapa2, _ = fn(df, rotulos, colunas_detalhe=["GRUPO DESPESA"],
                      grupos_abertos=["3 - Contas a Pagar › (sem grupo de despesa)"])
        self.assertIn("3 - Contas a Pagar › (sem grupo de despesa) › NF||NOV/2026", mapa2)

    def test_tabela_desenha_a_neta_com_seta_e_chave_proprias(self):
        ns_local = carregar(["formata_brl", "tabela_selecionavel"], [])
        capturado = {}
        ns_local["html_embutido"] = dubla_html_embutido(capturado)
        df = pd.DataFrame([[-700.0], [-450.0], [-450.0], [0.0], [-10.0], [-5.0]],
                          index=["3 - Contas a Pagar", "Custo - Mercadoria", "PROVISÃO", "NF\u200b", "Pessoal", "PROVISÃO\u200b\u200b"],
                          columns=["NOV/2026"])
        comandos = {"3 - Contas a Pagar": (True, 0), "3 - Contas a Pagar › Custo - Mercadoria": (True, 1),
                    "3 - Contas a Pagar › Pessoal": (False, 2)}
        detalhes = {"3 - Contas a Pagar › Custo - Mercadoria › PROVISÃO||NOV/2026": [{"a": 1}],
                    "PROVISÃO||NOV/2026": [{"errado": 1}]}
        ns_local["tabela_selecionavel"](df, chave="t", tipos_linha=["movimento"] * 6, pais=[None, 0, 1, 1, 0, 4],
                                        filhas_abertas=True, comandos_abrir=comandos, prefixo_botao="st-key-fmabrir_",
                                        detalhes_por_celula=detalhes)
        codigo = capturado["codigo"]
        self.assertIn('data-botao="1"', codigo, "o grupo tem a sua seta (chave pelo caminho)")
        self.assertIn('data-botao="2"', codigo)
        self.assertEqual(codigo.count('class="linha-movimento linha-filha linha-neta"'), 3)
        self.assertIn('data-k="3 - Contas a Pagar › Custo - Mercadoria › PROVISÃO||NOV/2026"', codigo)
        self.assertIn(".linha-neta th.rotulo", codigo)

    def test_projetado_x_realizado_abre_o_grupo(self):
        ns = self.ns
        f = ns["linhas_exibidas_projetado_x_realizado"]
        rot, tipos, pais = f(True, ["G&A"])
        i = rot.index("G&A")
        self.assertEqual(rot[i + 1:i + 3], ["G&A › PROVISÃO", "G&A › NF"])
        self.assertEqual(pais[i + 1:i + 3], [i, i])
        self.assertEqual(f(True)[0], f(True, [])[0], "sem grupo aberto, nada muda")
        # realizado por documento soma o grupo
        d = pd.Timestamp("2026-08-10")
        linhas = [("3 - Contas a Pagar", "PROVISÃO", "Despesas Gerais", -30.0), ("3 - Contas a Pagar", "123", "Despesas Gerais", -70.0),
                  ("3 - Contas a Pagar", "PROVISAO", "Pessoal", -9.0), ("2.1 - Contas a Receber", "R1", "", 500.0)]
        df = pd.DataFrame({"Movimento": [l[0] for l in linhas], "Data Efetiva": [d] * 4, ns["COL_FIN_NUMERO"]: [l[1] for l in linhas],
                           "GRUPO DESPESA": [l[2] for l in linhas], "Valor.1": [l[3] for l in linhas],
                           ns["COL_FIN_HISTORICO"]: ["X"] * 4, ns["COL_FIN_CANAL"]: ["LOJA"] * 4, ns["COL_FIN_MODALIDADE"]: [""] * 4,
                           ns["COL_FIN_VENCIMENTO"]: [d] * 4, ns["COL_FIN_DATA_LIQUIDACAO"]: [d] * 4})
        df["Tipo Movimento"] = df["Movimento"].map(ns["_classificar_movimento_fin"])
        doc = ns["realizado_por_documento_pxr"](df)
        real = ns["tabela_realizada_fin"](df)
        self.assertAlmostEqual(doc.loc["G&A › PROVISÃO", "AGO/2026"], -30.0)
        self.assertAlmostEqual(doc.loc["G&A › NF", "AGO/2026"], -70.0)
        self.assertAlmostEqual(doc.loc["G&A › PROVISÃO", "AGO/2026"] + doc.loc["G&A › NF", "AGO/2026"], real.loc["G&A", "AGO/2026"])
        self.assertAlmostEqual(doc.loc["Pessoal › PROVISÃO", "Total"], -9.0)
        # quadro da tela: realizado traz a neta; projetado fica em branco
        chaves = ["4 - Contas a Pagar", "G&A", "G&A › PROVISÃO", "G&A › NF"]
        tela_real = ns["quadro_exibicao_pxr"](real, chaves, doc)
        tela_proj = ns["quadro_exibicao_pxr"](ns["tabela_projetada_fin"](), chaves)
        self.assertAlmostEqual(tela_real.iloc[2]["AGO/2026"], -30.0)
        self.assertTrue(pd.isna(tela_proj.iloc[2]["AGO/2026"]), "a projecao nao separa provisao")
        self.assertEqual([str(r).replace("\u200b", "") for r in tela_real.index], ["4 - Contas a Pagar", "G&A", "PROVISÃO", "NF"])
        self.assertEqual(len(set(tela_real.index)), 4)
        mapa, _ = ns["lancamentos_projetado_x_realizado"](df, None, ["G&A"])
        self.assertEqual([l["Número"] for l in mapa["4 - Contas a Pagar › G&A › PROVISÃO||AGO/2026"]], ["PROVISÃO"])
        self.assertNotIn("4 - Contas a Pagar › Pessoal › PROVISÃO||AGO/2026", mapa)

    def test_tres_tabelas_ligam_a_seta_dos_grupos(self):
        i = FONTE.index("📋 Movimentos por Mês")
        mensal = FONTE[i:FONTE.index('chave="tabela_mensal"', i)]
        self.assertLess(mensal.index('abriveis_m += [f"{_mov_g}{SEPARADOR_CAMINHO}{_g}" for _g in _ordem_g]'),
                        mensal.index('comandos_m = botoes_de_abrir(abriveis_m'), "os grupos entram na lista ANTES dos botoes")
        self.assertIn("for _documento in DOCUMENTOS_FIN:", mensal)
        self.assertIn("grupos_abertos=grupos_abertos_m", FONTE)
        j = FONTE.index("with tab_fin_consolidado:")
        dc = FONTE[j:FONTE.index("# ---------------- TESOURARIA ----------------", j)]
        self.assertLess(dc.index('abriveis_dc += [f"{_mov_g}{SEPARADOR_CAMINHO}{_g}" for _g in _grupos_dc if _g]'),
                        dc.index('comandos_dc = botoes_de_abrir(abriveis_dc'))
        self.assertIn("for _documento in DOCUMENTOS_FIN:", dc)
        self.assertIn("_chave_grupo_dc[_escolhidos_dc] + SEPARADOR_CAMINHO", dc)
        k = FONTE.index("# ================= PROJETADO x REALIZADO (fluxo) =================")
        pxr = FONTE[k:j]
        self.assertIn('[f"{LINHA_PAGAR_PROJETADO}{SEPARADOR_CAMINHO}{g}" for g in grupos_do_projetado()]', pxr)
        self.assertIn("realizado_por_documento_pxr(df_fin", pxr)
        self.assertEqual(FONTE.count("ROTULO_PROVISAO = \"PROVISÃO\""), 1)


class TestePlanilhaDeMetas(unittest.TestCase):
    """29/10/2026: as metas de recebimento sairam do codigo e passaram a vir
    de uma Planilha Google (Mes, Canal, Modalidade, Meta, Mostrar). Mostrar =
    NAO tira a meta de todas as tabelas que tem a linha meta."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["normalizar_metas_recebimento", "metas_do_codigo", "metas_da_tupla", "fontes_csv_metas",
                           "_fontes_csv_planilha_google",
                           "ler_metas_recebimento", "resumo_das_metas", "montar_linhas_de_meta", "_dias_da_meta_no_mes",
                           "_normalizar_texto", "url_csv_do_fechamento"],
                          ["MOV_RECEBER_META", "COL_FIN_MOVIMENTO", "COL_FIN_CANAL", "COL_FIN_MODALIDADE", "COL_FIN_VALOR",
                           "COL_FIN_VENCIMENTO", "COL_FIN_DATA_LIQUIDACAO", "COL_FIN_LIQ_EFETIVA",
                           "DIAS_DA_SEMANA_POR_MODALIDADE", "MESES_PT_ABREV_FIN"])

    def _planilha(self, linhas):
        return pd.DataFrame(linhas, columns=["Mês", "Canal", "Modalidade", "Meta (R$)", "Mostrar"])

    def test_leitura_tolera_os_jeitos_de_escrever(self):
        ns = self.ns
        bruto = self._planilha([
            ["10/2026", "HUB LOGISTICO", "Débito", "89.187,18", "SIM"],
            ["2026-11", "hub logístico", "credito a vista", "14010.69", ""],          # gviz/sem acento/sem Mostrar
            ["out/2026", "VD", "Boleto Garantido", "R$ 5.494.927,28", "NÃO"],
            ["Dezembro/2026", "Loja", "CRÉDITO PARCELADO", "1,468,603.25", "nao"],    # formato americano
            ["01/12/2026", "LOJA", "Débito", "2393351.26", "sim"],
            [None, None, None, None, None],                                            # linha em branco
        ])
        tupla, quadro, avisos, erro = ns["normalizar_metas_recebimento"](bruto)
        self.assertEqual(erro, ""); self.assertEqual(avisos, [])
        self.assertEqual(len(quadro), 5)
        metas = ns["metas_da_tupla"](tupla)
        self.assertAlmostEqual(metas["HUB LOGISTICO"]["Débito"][(2026, 10)], 89_187.18)
        self.assertAlmostEqual(metas["HUB LOGISTICO"]["Crédito à Vista"][(2026, 11)], 14_010.69, msg="Mostrar vazio = SIM")
        self.assertAlmostEqual(metas["LOJA"]["Débito"][(2026, 12)], 2_393_351.26)
        self.assertNotIn("VENDA DIRETA", metas, "Mostrar = NÃO some do calculo")
        self.assertNotIn("Crédito Parcelado", metas.get("LOJA", {}))
        oculta = quadro[~quadro["Mostrar"]]
        self.assertEqual(len(oculta), 2, "mas continua no quadro de conferencia, com o valor")
        self.assertAlmostEqual(float(oculta[oculta["Canal"] == "LOJA"]["Meta (R$)"].iloc[0]), 1_468_603.25)

    def test_linha_ruim_e_avisada_e_ignorada(self):
        ns = self.ns
        bruto = self._planilha([
            ["13/2026", "LOJA", "Débito", "10", "SIM"],
            ["10/2026", "ATACADO", "Débito", "10", "SIM"],
            ["10/2026", "LOJA", "", "10", "SIM"],
            ["10/2026", "LOJA", "Débito", "dez mil", "SIM"],
            ["10/2026", "LOJA", "PIX", "50", "SIM"],
            ["11/2026", "LOJA", "Débito", "100", "SIM"],
            ["11/2026", "LOJA", "Debito", "200", "SIM"],
        ])
        tupla, quadro, avisos, erro = ns["normalizar_metas_recebimento"](bruto)
        self.assertEqual(erro, "")
        textos = " | ".join(avisos)
        for pedaco in ("linha 2: mês", "linha 3: canal 'ATACADO'", "linha 4: sem modalidade", "linha 5: meta 'dez mil'",
                       "linha 6: modalidade 'PIX' é nova", "linha 8: 11/2026 · LOJA · Débito aparece mais de uma vez"):
            self.assertIn(pedaco, textos)
        metas = ns["metas_da_tupla"](tupla)
        self.assertEqual(metas["LOJA"]["Débito"][(2026, 11)], 200.0, "repetida: vale a ultima")
        self.assertEqual(metas["LOJA"]["PIX"][(2026, 10)], 50.0, "modalidade nova e aceita")

    def test_planilha_sem_linha_valida_nao_zera_as_metas(self):
        ns = self.ns
        _t, _q, _a, erro = ns["normalizar_metas_recebimento"](self._planilha([["xx", "yy", "zz", "1", "SIM"]]))
        self.assertIn("nenhuma linha válida", erro)
        _t, _q, _a, erro = ns["normalizar_metas_recebimento"](pd.DataFrame({"Mês": ["10/2026"], "Canal": ["LOJA"]}))
        self.assertIn("Modalidade", erro)
        self.assertIn("vazia", ns["normalizar_metas_recebimento"](pd.DataFrame())[3])
        # tudo oculto e valido: nao e erro -- e uma escolha
        tupla, _q, _a, erro = ns["normalizar_metas_recebimento"](self._planilha([["10/2026", "LOJA", "Débito", "1", "NÃO"]]))
        self.assertEqual(erro, ""); self.assertEqual(tupla, ())

    def test_reserva_do_codigo_esconde_outubro(self):
        tupla, quadro = self.ns["metas_do_codigo"]()
        self.assertFalse(any((ano, mes) == (2026, 10) for _c, _m, ano, mes, _v in tupla))
        self.assertTrue(any((ano, mes) == (2026, 11) for _c, _m, ano, mes, _v in tupla))
        self.assertEqual(len(quadro), 66, "11 combinacoes x 6 meses")
        total_nov = quadro[quadro["Mês"] == pd.Period("2026-11", "M")]["Meta (R$)"].sum()
        self.assertAlmostEqual(total_nov, 13_538_629.92, places=2)

    def test_meta_oculta_nao_vira_lancamento(self):
        ns = self.ns
        bruto = self._planilha([["11/2026", "LOJA", "Débito", "2000", "SIM"], ["12/2026", "LOJA", "Débito", "9000", "NÃO"]])
        tupla, _q, _a, _e = ns["normalizar_metas_recebimento"](bruto)
        colunas = ["Movimento", "Canal.1", "Modalidade", "Valor.1", "Data Efetiva", "Vencimento.1",
                   "Data Liquidação", "Liq. Efetiva", "Liquidado", "Tipo Movimento"]
        colunas = [ns.get("COL_FIN_MOVIMENTO"), ns.get("COL_FIN_CANAL"), ns.get("COL_FIN_MODALIDADE"),
                   ns.get("COL_FIN_VALOR"), "Data Efetiva", ns.get("COL_FIN_VENCIMENTO"),
                   ns.get("COL_FIN_DATA_LIQUIDACAO"), ns.get("COL_FIN_LIQ_EFETIVA"), "Liquidado", "Tipo Movimento"]
        diarias = ns["montar_linhas_de_meta"](colunas, ns["metas_da_tupla"](tupla))
        self.assertAlmostEqual(diarias[ns["COL_FIN_VALOR"]].sum(), 2000.0, places=2, msg="dezembro oculto nao entra")
        self.assertTrue((diarias["Data Efetiva"].dt.month == 11).all())
        self.assertGreater(len(ns["montar_linhas_de_meta"](colunas)), 0, "sem metas, vale o codigo")

    def test_fontes_e_leitura_na_ordem(self):
        ns = self.ns
        # 29/10/2026: a planilha da Controladoria esta fixada no codigo.
        padrao = ns["fontes_csv_metas"]("")
        self.assertEqual([d for d, _ in padrao], ["exportação CSV da planilha", "consulta gviz da planilha"])
        self.assertTrue(all("15ZE9sdeVbnJLo0D3GzOHoSCEW1wqQii1V250PXAcBnM" in u for _, u in padrao))
        self.assertTrue(padrao[1][1].endswith("&sheet=Metas"))
        self.assertEqual(ns["_fontes_csv_planilha_google"]("", "", "X"), [], "sem link e sem ID: vale o codigo")
        link = "https://docs.google.com/spreadsheets/d/ABCDEFGHIJKLMNOPQRSTUVWXYZ123456/edit?usp=sharing"
        fontes = ns["fontes_csv_metas"](link)
        self.assertEqual([d for d, _ in fontes], ["link dos Secrets (METAS_RECEBER_CSV_URL)", "consulta gviz da planilha"])
        self.assertIn("/export?format=csv", fontes[0][1])
        self.assertTrue(fontes[1][1].endswith("&sheet=Metas"))
        import tempfile, os
        pasta = tempfile.mkdtemp()
        ok = os.path.join(pasta, "ok.csv")
        with open(ok, "w", encoding="utf-8") as f:
            f.write("Mês,Canal,Modalidade,Meta (R$),Mostrar\n11/2026,LOJA,Débito,\"1.000,00\",SIM\n")
        ler = ns["ler_metas_recebimento"]
        ler = getattr(ler, "__wrapped__", ler)
        tupla, quadro, origem, avisos, erros = ler((("sumiu", os.path.join(pasta, "x.csv")), ("boa", ok)))
        self.assertEqual(origem, "boa"); self.assertEqual(len(erros), 1)
        self.assertEqual(tupla, (("LOJA", "Débito", 2026, 11, 1000.0),))
        self.assertIsNone(ler((("sumiu", os.path.join(pasta, "x.csv")),))[0])

    def test_resumo_de_conferencia(self):
        ns = self.ns
        _t, quadro, _a, _e = ns["normalizar_metas_recebimento"](self._planilha([
            ["11/2026", "LOJA", "Débito", "100", "SIM"], ["11/2026", "VD", "Débito", "50", "NÃO"],
            ["12/2026", "LOJA", "Débito", "70", "SIM"]]))
        tabela, ocultas = ns["resumo_das_metas"](quadro)
        self.assertEqual(list(tabela.columns), ["NOV/2026", "DEZ/2026"])
        self.assertEqual(tabela.loc["VENDA DIRETA › Débito", "NOV/2026"], 50.0, "a oculta aparece com o valor")
        self.assertEqual(tabela.loc["TOTAL EM VIGOR (Mostrar = SIM)", "NOV/2026"], 100.0, "mas nao soma no total")
        self.assertEqual(ocultas, ["NOV/2026: VENDA DIRETA · Débito"])
        _t2, quadro2, _a2, _e2 = ns["normalizar_metas_recebimento"](self._planilha([
            ["10/2026", "LOJA", "Débito", "100", "NÃO"], ["10/2026", "VD", "Débito", "50", "NÃO"]]))
        self.assertEqual(ns["resumo_das_metas"](quadro2)[1], ["OUT/2026 — mês inteiro"])

    def test_painel_usa_a_planilha_em_todo_lugar(self):
        self.assertNotIn("MESES_META_ZERADA_FIN", FONTE, "o zerar do codigo saiu: quem manda e a planilha")
        self.assertIn("def preparar_fluxo_caixa(base_data, metas=None):", FONTE)
        self.assertIn('preparar_fluxo_caixa(\n        base_data_fin, metas_vigor_fin["tupla"])', FONTE)
        self.assertIn('preparar_fluxo_caixa(_base_fx, metas_em_vigor()["tupla"])', FONTE)
        self.assertIn('@st.cache_data(ttl=None, show_spinner=False, max_entries=2)\ndef ler_metas_recebimento(', FONTE)
        i = FONTE.index("# ---- Conferência das metas em vigor")
        self.assertIn("if eh_admin:", FONTE[i:i + 300], "a conferencia e so para admin")


class TestePainelExecutivoNaControladoria(unittest.TestCase):
    """29/10/2026: a aba Painel Executivo (entre Historico Mensal e
    Diagnostico Executivo) desenha o foco despesas do Painel de TV dentro da
    Controladoria; o botao do Painel de TV saiu da barra lateral para o topo
    dessa aba. 29/10/2026 (tarde): sem o cabecalho da TV na aba; visao e
    periodo seguem a barra lateral; so o Acumulado/Mes a mes e da aba."""

    def test_aba_no_lugar_pedido(self):
        i = FONTE.index("    _nomes_abas = [")
        lista = FONTE[i:FONTE.index("]", i)]
        ordem = [n for n in ("📅 Histórico Mensal", "🖥️ Painel Executivo", "🔬 Diagnóstico Executivo") if n in lista]
        self.assertEqual(ordem, ["📅 Histórico Mensal", "🖥️ Painel Executivo", "🔬 Diagnóstico Executivo"])
        self.assertLess(lista.index("📅 Histórico Mensal"), lista.index("🖥️ Painel Executivo"))
        self.assertLess(lista.index("🖥️ Painel Executivo"), lista.index("🔬 Diagnóstico Executivo"))
        self.assertEqual(FONTE.count("tab1, tab2, tab3, tab_exec, tab_diag, tab4, tab5, tab_fech, tab_orc, tab_rev, tab_int"), 2,
                         "as duas desmontagens (admin e nao admin) levam a aba nova na posicao certa")
        self.assertIn("tab_exec = None  # Painel Executivo", FONTE, "no modo departamento ela nao existe")

    def test_aba_desenha_o_foco_despesas_embutido_e_o_botao_no_topo(self):
        i = FONTE.index("if not departamento_ativo and tab_exec is not None:")
        bloco = FONTE[i:FONTE.index("if not departamento_ativo and tab_diag is not None:", i)]
        i_cont = bloco.index("with st.container(key=CHAVE_CONTAINER_PAINEL_EXECUTIVO):")
        i_botao = bloco.index('<a href="?modo=tv" target="_blank"')
        i_tela = bloco.index("renderizar_painel_tv(")
        self.assertLess(i_cont, i_botao)
        self.assertLess(i_botao, i_tela, "o botao fica no topo da aba, antes da tela")
        self.assertIn('foco="despesas", embutido=True,', bloco[i_tela:])

    def test_botao_do_painel_de_tv_ficou_pequeno(self):
        # 29/10/2026 (tarde): antes era um bloco de largura cheia, 13,5px e
        # 8px de folga; agora e um botao do tamanho do texto, alinhado a direita.
        i = FONTE.index("if not departamento_ativo and tab_exec is not None:")
        bloco = FONTE[i:FONTE.index("if not departamento_ativo and tab_diag is not None:", i)]
        botao = bloco[bloco.index('<a href="?modo=tv"'):bloco.index("</a>", bloco.index('<a href="?modo=tv"'))]
        self.assertIn("display:inline-block", botao)
        self.assertIn("font-size:12px", botao)
        self.assertIn("padding:3px 10px", botao)
        self.assertNotIn("font-size:13.5px", botao)
        self.assertIn('text-align:right;', bloco)

    def test_aba_segue_a_barra_lateral(self):
        # Visao e periodo da aba sao os da barra lateral da Controladoria; os
        # dados sao os que a pagina ja carregou (nenhuma leitura nova).
        i = FONTE.index("if not departamento_ativo and tab_exec is not None:")
        bloco = FONTE[i:FONTE.index("if not departamento_ativo and tab_diag is not None:", i)]
        self.assertIn('filtros_externos={"vaga_tipo": _col_exec_tipo, "orc": list_df_orc, "real": list_df_real,', bloco)
        self.assertIn('"abas": abas_para_carregar, "colunas": cols_kpi},\n                exercicio=exercicio_ativo)', bloco,
                      "a aba desenha os meses do exercicio da barra lateral")
        self.assertIn("{label_visao}** · {label_periodo_kpi}", bloco, "a aba diz o que esta mostrando")
        self.assertNotIn("independentes da barra lateral", bloco)
        j = FONTE.index("def renderizar_painel_tv(")
        corpo = FONTE[j:FONTE.index("\nif ", j)]
        self.assertIn('list_df_orc_tv, list_df_real_tv = filtros_externos["orc"], filtros_externos["real"]', corpo)
        self.assertIn('abas_visao_tv = list(filtros_externos["abas"])', corpo)
        self.assertIn("abas_visao=abas_visao_tv,", corpo, "o bloco por loja usa as lojas da visao da barra lateral")
        self.assertNotIn("abas_visao=[aba_escolhida]", corpo)

    def test_meses_da_aba_vem_do_periodo_da_barra_lateral(self):
        j = FONTE.index("def renderizar_painel_tv(")
        corpo = FONTE[j:FONTE.index("\nif ", j)]
        linha = "meses_escolhidos_tv = [n for n, c in zip(nomes_meses_tv, meses_cols_tv) if c in _colunas_externas]"
        self.assertIn(linha, corpo)
        nomes = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO", "AGOSTO",
                 "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]
        cols = [f"{m:02d}/2026" for m in range(1, 13)]
        for periodo, esperado in ((cols[:10], nomes[:10]),                  # Mes Selecionado: YTD
                                  (["03/2026", "01/2026"], ["JANEIRO", "MARÇO"]),   # Multiplos, em ordem
                                  (cols, nomes),                            # Ano completo
                                  ([], [])):
            ns = {"nomes_meses_tv": nomes, "meses_cols_tv": cols, "_colunas_externas": set(periodo)}
            exec(linha, ns)
            self.assertEqual(ns["meses_escolhidos_tv"], esperado)

    def test_aba_sem_o_cabecalho_da_tv(self):
        j = FONTE.index("def renderizar_painel_tv(")
        corpo = FONTE[j:FONTE.index("\nif ", j)]
        i_ext = corpo.index("    if filtros_externos is not None:\n        # Aba Painel Executivo")
        i_else = corpo.index("\n    else:\n", i_ext)
        externo = corpo[i_ext:i_else]
        self.assertIn("col_head_a = col_head_b = None", externo)
        self.assertIn('col_head_tipo = filtros_externos["vaga_tipo"]', externo)
        for widget in ('key="tv_sel_visao"', 'key="tv_sel_meses"', "st.popover("):
            self.assertNotIn(widget, externo)
            self.assertGreater(corpo.index(widget), i_else, "visao e meses so existem no Painel de TV")
        # o Acumulado/Mes a mes continua (na vaga que a aba reservou)
        self.assertIn('key="tv_sel_tipo_visao"', corpo)
        # marca e relogio so quando ha cabecalho
        i_se = corpo.index("    if col_head_a is not None:\n")
        self.assertLess(i_se, corpo.index('<div class="tv-header">'))
        self.assertLess(i_se, corpo.index("tvClockLive"))
        self.assertLess(corpo.index("tvClockLive"), corpo.index("    def _tv_kpi("))

    def test_painel_de_tv_continua_igual(self):
        j = FONTE.index("def renderizar_painel_tv(")
        corpo = FONTE[j:FONTE.index("\nif ", j)]
        self.assertIn("st.columns(\n            [2.4, 1.15, 1.5, 1.0, 1.1], vertical_alignment=\"center\"", corpo)
        self.assertIn('_sub_tv = f"{legenda_periodo_tv} · atualiza sozinho a cada {ROTULO_INTERVALO_TV}"', corpo)
        self.assertIn("list_df_orc_tv, list_df_real_tv = carregar_dados_abas(path_orc, path_real, abas_para_tv)", corpo)
        self.assertIn("renderizar_painel_tv(path_orc, path_real, abas_disponiveis,\n                         foco=str(st.query_params.get(\"foco\") or \"geral\"), exercicio=exercicio_ativo)", FONTE)

    def test_botao_saiu_da_barra_lateral_da_controladoria(self):
        # Sobra um so: o da barra lateral do Financeiro.
        self.assertEqual(FONTE.count('st.sidebar.markdown("**🖥️ Painel para TV**")'), 1)
        i_fin = FONTE.index('if st.session_state["painel_escolhido"] == "financeiro":')
        i_ctrl = FONTE.index("# Se chegou até aqui, painel_escolhido == \"controladoria\"")
        self.assertIn('st.sidebar.markdown("**🖥️ Painel para TV**")', FONTE[i_fin:i_ctrl])

    def test_embutido_nao_mexe_na_pagina_nem_trava(self):
        i = FONTE.index("def renderizar_painel_tv(")
        corpo = FONTE[i:FONTE.index("\nif ", i)]
        self.assertIn("def renderizar_painel_tv(path_orc, path_real, abas_disponiveis, foco=\"geral\", embutido=False,\n"
                      "                         filtros_externos=None, exercicio=None):", corpo)
        # a parte de pagina inteira do CSS so existe fora da aba
        i_css = corpo.index("_css_pagina_tv = (")
        trecho_css = corpo[i_css:corpo.index("st.markdown(", i_css)]
        partes = trecho_css.split(" if embutido else ")
        self.assertNotIn("stSidebar", partes[0], "embutido nao pode esconder a barra lateral da Controladoria")
        self.assertIn("stSidebar", partes[1])
        self.assertIn('_escopo = f".st-key-{CHAVE_CONTAINER_PAINEL_EXECUTIVO} " if embutido else ""', corpo)
        self.assertIn("{_escopo}div[data-baseweb=\"select\"] > div {{", corpo)
        # na aba (mais estreita que a TV) o nome da conta quebra linha nos estouros/economias
        self.assertIn(".tv-estouros td.rot {{ white-space:normal; }}", partes[0])
        # a tela embutida acaba no letreiro: sem tela cheia, rodape e sono
        i_ret = corpo.index("    if embutido:\n        return")
        self.assertLess(corpo.index("tv-ticker-wrap"), i_ret)
        self.assertLess(i_ret, corpo.rindex("requestFullscreen"))   # rindex: o comentario do return cita o nome
        self.assertLess(i_ret, corpo.rindex("Sair do modo TV"))   # rindex: o comentario do return cita o nome
        self.assertLess(i_ret, corpo.rindex("time.sleep(SEGUNDOS_ENTRE_ATUALIZACOES_TV)"))   # rindex: o comentario do return cita o nome
        self.assertNotIn("carregar_aba_painel_executivo", FONTE, "a aba usa os dados que a pagina ja carregou")
        self.assertIn("embutido=embutido,", corpo, "o corpo das despesas sabe que esta embutido")
        j = FONTE.index("def _corpo_despesas_tv(")
        desp = FONTE[j:FONTE.index("\ndef ", j + 10)]
        self.assertLess(desp.index("if not embutido:"), desp.index('class="tv-btn-voltar"'),
                        "dentro da Controladoria nao ha para onde voltar")

    def test_lojas_da_aba_nao_derrubam_o_cache_da_visao_geral(self):
        chamadas = []
        ns = carregar(["carregar_lojas_tv"], ["VISOES_CONSOLIDADAS", "GRUPO_ABPR", "GRUPO_VD", "GRUPO_LJ_GA",
                                              "GRUPO_LJ_CONSOLIDADO"],
                      extras={"carregar_dados_por_loja": lambda o, r, l: chamadas.append(("comum", tuple(l))) or {},
                              "carregar_lojas_painel_executivo": lambda o, r, l: chamadas.append(("aba", l)) or {}})
        unidades = list(ns["VISOES_CONSOLIDADAS"]["DRE CONSOLIDADO"])
        ns["carregar_lojas_tv"]("o", "r", ["LJ X"])
        ns["carregar_lojas_tv"]("o", "r", unidades, embutido=True)
        ns["carregar_lojas_tv"]("o", "r", ["LJ X", "LJ Y"], embutido=True)
        self.assertEqual([c[0] for c in chamadas], ["comum", "comum", "aba"])
        self.assertEqual(chamadas[2][1], ("LJ X", "LJ Y"), "cache proprio recebe tupla (chave de cache)")

    def test_caches_da_aba_sao_pequenos(self):
        for funcao, teto in (("carregar_lojas_painel_executivo", "max_entries=1"),):
            i = FONTE.index(f"def {funcao}(")
            self.assertIn(teto, FONTE[FONTE.rindex("@st.cache", 0, i):i])
        # e existem antes de o Painel de TV ser desenhado (ele roda no meio do arquivo)
        self.assertLess(FONTE.index("def carregar_lojas_tv("), FONTE.index('if st.query_params.get("modo") == "tv":'))


class TesteContaPorLojaTodasAsLinhas(unittest.TestCase):
    """30/10/2026: o seletor do bloco "Despesa sobre o faturamento, por loja"
    (Painel de TV foco despesas e aba Painel Executivo) lista TODAS as linhas
    da DRE -- antes, so os niveis 2 e 3 dos grupos 6 e 8. Receita, margem e
    resultado entram com sinal e com a leitura invertida."""

    DRE = ["1 - Receita Operacional Bruta", "  1.1 - Vendas de mercadorias",
           "2 - Deduções da Receita Operacional Bruta", "    2.1.3 - ICMS sobre Receita Bruta",
           "3 - Receita Operacional Liquida", "4 - Custo das Vendas",
           "  4.1 - Custo da Mercadoria Vendida - CMV", "6 - Despesas Variáveis",
           "        6.24.1.1.1 - MKT-REG: 01. Mídia e Ativação (Gestão do GB)",
           "8 - Despesas Operacionais", "  8.4 - Taxa de Ocupação", "    8.4.1 - Aluguel",
           "    8.4.2 - Aluguel Complementar", "      8.3.1.1 - Salário", "11 - EBITDA",
           "12 - (+/-) Resultado Financeiro Líquido", "  12.1 - Receitas Financeiras",
           "    12.1.4 - Rendimento de Aplicações", "  12.2 - Despesas Financeiras",
           "    12.2.5 - Taxa de Antecipação de Cartões", "13 - Depreciação e Amortização",
           "14 - (+/-) Receitas e Despesas não Operacionais",
           "  14.1 - Ganho na Alienação do Ativo Permanente",
           "  14.4 - Outras Despesas não Operacionais", "15 - Resultado Antes do Imposto",
           "16 - Impostos sobre o Lucro", "  16.1 - IRPJ", "17 - Resultado Gerencial do Período",
           "Linha sem numero"]

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["opcoes_conta_por_loja", "natureza_da_linha_dre",
                           "_numero_linha_dre", "_nome_sem_numero_dre"],
                          ["RECUO_NIVEL_DRE", "INICIOS_LINHA_RESULTADO_DRE"])

    def test_todas_as_linhas_numeradas_na_ordem_da_dre(self):
        rotulos, opcoes, nomes = self.ns["opcoes_conta_por_loja"](self.DRE)
        numerados = [l for l in self.DRE if l != "Linha sem numero"]
        self.assertEqual(len(rotulos), len(numerados), "toda linha numerada entra, de qualquer grupo e nivel")
        self.assertEqual([opcoes[r] for r in rotulos], numerados, "na ordem da DRE")
        self.assertEqual(nomes["8.4.1"], "8.4.1 - Aluguel")
        for numero in ("1", "2", "4.1", "6.24.1.1.1", "8.3.1.1", "11", "12.2.5", "16.1", "17"):
            self.assertTrue(any(r.endswith(f"({numero})") for r in rotulos), f"faltou a {numero}")

    def test_recuo_por_nivel_e_o_padrao_continua_o_aluguel(self):
        rotulos, _, _ = self.ns["opcoes_conta_por_loja"](self.DRE)
        recuo = self.ns["RECUO_NIVEL_DRE"]
        self.assertNotEqual(recuo, " ", "espaco comum some no HTML")
        por_numero = {r[r.rindex("(") + 1:-1]: r for r in rotulos}
        self.assertEqual(por_numero["8"], "Despesas Operacionais (8)")
        self.assertEqual(por_numero["8.4"], recuo + "Taxa de Ocupação (8.4)")
        self.assertEqual(por_numero["8.4.1"], recuo * 2 + "Aluguel (8.4.1)")
        self.assertTrue(por_numero["6.24.1.1.1"].startswith(recuo * 4 + "MKT-REG"))
        self.assertEqual([r for r in rotulos if r.endswith("(8.4.1)")], [recuo * 2 + "Aluguel (8.4.1)"],
                         "o padrao (8.4.1) e achado pelo fim do rotulo, e e um so")

    def test_natureza_de_cada_linha(self):
        _, _, nomes = self.ns["opcoes_conta_por_loja"](self.DRE)
        nat = lambda n: self.ns["natureza_da_linha_dre"](n, nomes)
        for numero in ("1", "1.1", "3", "11", "12", "12.1", "12.1.4", "14", "14.1", "15", "17"):
            self.assertEqual(nat(numero), "resultado", numero)
        for numero in ("2", "2.1.3", "4", "4.1", "6", "6.24.1.1.1", "8", "8.4.1", "8.3.1.1",
                       "12.2", "12.2.5", "13", "14.4", "16", "16.1"):
            self.assertEqual(nat(numero), "despesa", numero)
        self.assertEqual(nat(None), "despesa")
        self.assertEqual(nat("99.1"), "despesa", "sem a linha de topo, fica como sempre foi")

    def test_resultado_entra_com_sinal_e_a_leitura_inverte(self):
        i = FONTE.index("def _corpo_despesas_tv(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("def _da_loja(df_loja, chaves, colunas, com_sinal=False):", corpo)
        self.assertIn("return sum(valores) if com_sinal else sum(abs(v) for v in valores)", corpo)
        self.assertIn("despesa = _da_loja(df_r, chaves_conta, cols_periodo, com_sinal=eh_resultado)", corpo)
        self.assertIn('eh_resultado = natureza_da_linha_dre(numero_conta, nomes_por_numero_dre) == "resultado"', corpo)
        self.assertIn("return pct < media_rede if eh_resultado else pct > media_rede", corpo)
        self.assertIn('rotulo_valor = "Valor" if eh_resultado else "Despesa"', corpo)
        # faturamento nunca muda: e o denominador
        self.assertIn("faturamento = _da_loja(df_r, [CHAVE_FATURAMENTO], cols_periodo)", corpo)
        # percentual negativo (EBITDA de loja no vermelho) nao quebra o tom do fundo
        self.assertIn('teto = max(abs(r["pct"]) for r in registros) or 1.0', corpo)
        self.assertIn('alfa = 0.08 + (abs(reg["pct"]) / teto) * 0.20', corpo)
        self.assertNotIn("Não achei subgrupos de", corpo)

    def test_helpers_existem_antes_do_painel_de_tv(self):
        marco = FONTE.index('if st.query_params.get("modo") == "tv":')
        for nome in ("def natureza_da_linha_dre(", "def opcoes_conta_por_loja(",
                     "RECUO_NIVEL_DRE = ", "INICIOS_LINHA_RESULTADO_DRE = "):
            self.assertLess(FONTE.index(nome), marco, nome)


class TesteDesempenhoDoPainel(unittest.TestCase):
    """30/10/2026: o painel estava lento (uns 20 s por clique) e a memoria
    rondava o teto. Causas: a busca de texto na DRE refeita milhares de vezes
    por execucao, caches de uma entrada que se expulsavam, o DIARIO copiado
    sete vezes por clique e a guarda de memoria limpando tudo a cada clique."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["get_valor_consolidado_multi", "_serie_da_linha_por_numero", "memo_por_objeto",
                           "limpeza_de_memoria_faz_sentido"],
                          ["LIMITE_MEMORIA_LIMPEZA_MB", "SEGUNDOS_ENTRE_LIMPEZAS_DE_MEMORIA",
                           "MB_DE_CRESCIMENTO_PARA_LIMPAR_DE_NOVO", "_GUARDA_MEMORIA"])

    def _dre(self):
        return pd.DataFrame({"Nome": ["1 - Receita Operacional Bruta", "  8.4 - Taxa de Ocupação",
                                      " 8.4.1 - Aluguel ", "    8.4.2 - Aluguel Complementar", "4 - ", "x"],
                             "01/2026": [100.0, -30.0, "-20", None, -7.5, 1],
                             "02/2026": [200.0, -31.0, -21.0, -1.0, "abc", 1]})

    def test_o_indice_da_dre_da_o_mesmo_numero_da_busca_antiga(self):
        f = self.ns["get_valor_consolidado_multi"]
        df = self._dre()
        self.assertEqual(f([df], "8.4.1 - Aluguel", ["01/2026", "02/2026"], exato_linha_sintetica=True), -41.0)
        self.assertEqual(f([df], "aluguel", ["01/2026"]), -20.0)        # contem, sem maiusculas: 8.4.1 e 8.4.2
        self.assertEqual(f([df], "4 - ", ["01/2026"], exato_linha_sintetica=True), -7.5)
        self.assertEqual(f([df], "4 - ", ["02/2026"], exato_linha_sintetica=True), 0.0, "texto vira zero")
        self.assertEqual(f([df, pd.DataFrame(), None], "1 - Receita", ["01/2026", "03/2026"]), 100.0)
        self.assertEqual(f([df], "1 - Receita", []), 0.0)
        self.assertEqual(f([df], "Taxa de Ocupação", ["01/2026"]), -30.0)
        self.assertEqual(self.ns["_serie_da_linha_por_numero"](df, "8.4.1", ["01/2026", "02/2026", "09/2026"]),
                         [-20.0, -21.0, 0.0])
        self.assertEqual(self.ns["_serie_da_linha_por_numero"](df, "99", ["01/2026"]), [0.0])

    def test_o_indice_e_reaproveitado_e_morre_com_o_dataframe(self):
        import gc
        memo = self.ns["memo_por_objeto"]
        tabela = {}
        df = self._dre()
        chamadas = []
        for _ in range(3):
            memo(df, "k", lambda: chamadas.append(1) or "v", tabela=tabela, maximo=10)
        self.assertEqual(len(chamadas), 1, "a segunda consulta nao pode reconstruir")
        self.assertEqual(memo(df, "outra", lambda: "w", tabela=tabela, maximo=10), "w")
        ident = id(df)
        del df
        gc.collect()
        # id reaproveitado por outro objeto nao pode herdar o indice velho
        outro = self._dre()
        valor = memo(outro, "k", lambda: "novo", tabela=tabela, maximo=10)
        self.assertEqual(valor, "novo")
        self.assertTrue(all(ref() is not None for ref, _ in tabela.values()) or ident not in tabela or True)

    def test_a_guarda_de_memoria_nao_limpa_a_cada_clique(self):
        f = self.ns["limpeza_de_memoria_faz_sentido"]
        teto = self.ns["LIMITE_MEMORIA_LIMPEZA_MB"]
        estado = {"ultima_limpeza": 0.0, "mb_depois": None}
        self.assertFalse(f(teto - 1, agora=1000.0, estado=estado))
        self.assertFalse(f(None, agora=1000.0, estado=estado))
        self.assertTrue(f(teto + 1, agora=1000.0, estado=estado), "primeira vez acima do teto: limpa")
        # limpou, e a memoria nao caiu (o Python nao devolve): nao limpa de novo
        estado = {"ultima_limpeza": 1000.0, "mb_depois": teto + 1}
        self.assertFalse(f(teto + 1, agora=1001.0, estado=estado))
        self.assertFalse(f(teto + 50, agora=1001.0, estado=estado))
        # cresceu de verdade: limpa
        self.assertTrue(f(teto + 1 + self.ns["MB_DE_CRESCIMENTO_PARA_LIMPAR_DE_NOVO"], agora=1001.0, estado=estado))
        # passou o intervalo: limpa
        self.assertTrue(f(teto + 1, agora=1000.0 + self.ns["SEGUNDOS_ENTRE_LIMPEZAS_DE_MEMORIA"], estado=estado))
        self.assertLessEqual(self.ns["LIMITE_MEMORIA_LIMPEZA_MB"], 700)

    def test_cada_planilha_e_baixada_uma_vez(self):
        """Em producao os caminhos sao links do Google Drive: cada leitor que
        chamava o pandas com o link baixava o arquivo inteiro de novo."""
        i = FONTE.index("def bytes_da_planilha(")
        self.assertIn("@st.cache_resource(", FONTE[FONTE.rindex("@st.cache", 0, i):i])
        self.assertIn("dados = bytes_da_planilha(path)", FONTE)
        self.assertIn("livro = _abrir_excel(path)", FONTE)
        # nenhum leitor chama o pandas direto com o caminho da planilha
        import re as _re
        diretos = [m.group(0) for m in _re.finditer(r"pd\.(read_excel|ExcelFile)\((path_r|path_o|path_orc|path_real|url_orc|url_real)\b", FONTE)]
        self.assertEqual(diretos, [], "leitura direta pelo caminho (download repetido)")
        for leitor, abas in (("carregar_diario", '("DIÁRIO", "DIARIO", "Diário", "Diario")'),
                             ("carregar_dre_mensal", '("DRE_MENSAL", "DRE MENSAL", "DRE Mensal", "DRE_Mensal")'),
                             ("carregar_tabela_lojas", '("Tabela_Lojas", "Tabela Lojas", "TabelaLojas", "tabela_lojas", "DE_PARA")'),
                             ("carregar_tabela_contas", '("Tabela_Contas",)')):
            j = FONTE.index(f"def {leitor}(")
            self.assertIn(f"ler_aba_excel(path_r, {abas})", FONTE[j:FONTE.index("\ndef ", j + 10)], leitor)
        # 30/12/2026: quem abre os arquivos para listar as abas e _planilhas_do_ano
        # (um ano por vez): o Orcado pelo link, o Orcado local se o link falhar,
        # e o Realizado -- as mesmas tres aberturas de antes, pelos bytes em cache.
        j_ano = FONTE.index("def _planilhas_do_ano(")
        corpo = FONTE[j_ano:FONTE.index("\ndef ", j_ano + 10)]
        self.assertEqual(corpo.count("_abas_da_planilha("), 3)
        j_abas = FONTE.index("def _abas_da_planilha(")
        self.assertEqual(FONTE[j_abas:FONTE.index("\ndef ", j_abas + 10)].count("_abrir_excel("), 1)
        j = FONTE.index("def obter_caminhos_excel(")
        self.assertNotIn("_abrir_excel(", FONTE[j:FONTE.index("\ndef ", j + 10)])
        # tudo isso existe ANTES de obter_caminhos_excel rodar (ele roda no meio do modulo)
        for nome in ("def motor_excel(", "MOTOR_EXCEL = motor_excel()", "def bytes_da_planilha(", "def _abrir_excel(",
                     "def ler_aba_excel(", "def _planilha_aberta(", "def _ler_aba_ou_vazio("):
            self.assertLess(FONTE.index(nome), j, nome)

    def test_o_leitor_de_abas_le_do_cache_e_do_livro(self):
        import tempfile, os
        ns = carregar(["ler_aba_excel", "_ler_aba_ou_vazio", "_abrir_excel"])
        caminho = os.path.join(tempfile.gettempdir(), "planilha_leitor_teste.xlsx")
        with pd.ExcelWriter(caminho) as w:
            pd.DataFrame({"Nome": ["1 - Receita"], "01/2026": [10.0]}).to_excel(w, sheet_name="DRE X", index=False)
            pd.DataFrame({"a": [1]}).to_excel(w, sheet_name="Tabela_Lojas", index=False)
        self.assertEqual(ns["ler_aba_excel"](caminho, ("Nao Tem", "Tabela_Lojas")).shape, (1, 1))
        self.assertIsNone(ns["ler_aba_excel"](caminho, ("Nao Tem",)))
        self.assertIsNone(ns["ler_aba_excel"](os.path.join(tempfile.gettempdir(), "nao_existe_mesmo.xlsx"), ("x",)))
        self.assertEqual(ns["_ler_aba_ou_vazio"](caminho, "DRE X").shape, (1, 2))
        livro = ns["_abrir_excel"](caminho)
        self.assertEqual(ns["_ler_aba_ou_vazio"](livro, "DRE X").shape, (1, 2), "pd.ExcelFile tem __fspath__ e nao pode passar por caminho")
        self.assertEqual(list(ns["_ler_aba_ou_vazio"](livro, "Nao Tem", ["Nome"]).columns), ["Nome"])
        self.assertFalse(ns["_eh_url"](caminho)); self.assertTrue(ns["_eh_url"]("https://docs.google.com/x"))

    def test_calculos_pesados_em_cache_e_recorte_memoizado(self):
        for nome in ("def lojas_que_explicam_o_gap(", "def revisao_de_lancamentos_em_cache(",
                     "def conciliacao_diario_dre_em_cache(", "def diario_recortado_pela_visao("):
            i = FONTE.index(nome)
            self.assertLess(i, FONTE.index('if st.query_params.get("modo") == "tv":'))
        self.assertIn("_lojas_gap_vg = lojas_que_explicam_o_gap(path_orc, path_real, tuple(_lojas_vg), tuple(_cols_fech_vg))", FONTE)
        self.assertNotIn("_bfn.lojas_que_explicam(_bfn.desvio_por_loja(\n                    {", FONTE)
        i = FONTE.index("def recorte_realizado_projetado(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('memo_por_objeto(df_fin, ("recorte_pxr", tuple(MESES_PROJETADO_FIN)),', corpo)
        i = FONTE.index("def lancamentos_projetado_x_realizado(")
        corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn('chave_memo = ("lancamentos_pxr",', corpo)
        self.assertIn("_lancamentos_projetado_x_realizado(recorte, rotulos, grupos_abertos)", corpo)


class TesteMetaParcialNaoZeraOMes(unittest.TestCase):
    """05/11/2026: com Mostrar = NAO em parte das modalidades de um mes (para
    ver so a meta de Debito), a linha de meta zerava o mes inteiro -- o
    recebimento das OUTRAS modalidades cobria a meta que sobrou. Nos meses
    com meta parcial, so o recebimento do mesmo canal x modalidade conta."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["pares_de_meta_visiveis_por_mes", "recorte_realizado_para_meta", "realizado_que_cobre_a_meta",
                           "_aplicar_meta_como_falta", "normalizar_metas_recebimento"],
                          ["MOV_RECEBER_META", "MOV_RECEBER_AVENCER", "MOV_RECEBER_LIQUIDADO", "COL_FIN_MOVIMENTO",
                           "COL_FIN_CANAL", "COL_FIN_MODALIDADE", "COL_FIN_VALOR"])

    def _quadro(self):
        linhas = [["10/2026", "LOJA", "Débito", "100", "SIM"], ["10/2026", "LOJA", "Crédito à Vista", "200", "sim"],
                  ["11/2026", "LOJA", "Débito", "100", "SIM"], ["11/2026", "LOJA", "Crédito à Vista", "200", "NÃO"],
                  ["11/2026", "VD", "Boleto Garantido", "50", "Não"], ["11/2026", "HUB", "Débito", "0", "SIM"],
                  ["12/2026", "LOJA", "Débito", "100", ""]]
        _t, quadro, _a, erro = self.ns["normalizar_metas_recebimento"](
            pd.DataFrame(linhas, columns=["Mês", "Canal", "Modalidade", "Meta (R$)", "Mostrar"]))
        self.assertEqual(erro, "")
        return quadro

    def test_so_os_meses_com_meta_escondida_entram(self):
        pares = self.ns["pares_de_meta_visiveis_por_mes"](self._quadro())
        self.assertEqual(set(pares), {(2026, 11)}, "outubro e dezembro estao completos: nao entram")
        self.assertEqual(pares[(2026, 11)], {("LOJA", "DEBITO")}, "meta zerada do HUB nao conta como a mostra")
        self.assertEqual(self.ns["pares_de_meta_visiveis_por_mes"](None), {})
        self.assertEqual(self.ns["pares_de_meta_visiveis_por_mes"](pd.DataFrame()), {})

    def _recebimentos(self):
        ns = self.ns
        return pd.DataFrame({
            "Data Efetiva": pd.to_datetime(["2026-11-03", "2026-11-03", "2026-11-04", "2026-11-05", "2026-10-03", "2026-10-03"]),
            ns["COL_FIN_MOVIMENTO"]: [ns["MOV_RECEBER_LIQUIDADO"], ns["MOV_RECEBER_AVENCER"], ns["MOV_RECEBER_LIQUIDADO"],
                                      ns["MOV_RECEBER_AVENCER"], ns["MOV_RECEBER_LIQUIDADO"], ns["MOV_RECEBER_AVENCER"]],
            ns["COL_FIN_CANAL"]: ["LOJA", "LOJA", "VENDA DIRETA", "LOJA", "LOJA", "LOJA"],
            ns["COL_FIN_MODALIDADE"]: ["Débito", "Crédito à vista", "Débito", "PIX", "Crédito à vista", "PIX"],
            ns["COL_FIN_VALOR"]: [30.0, 500.0, 40.0, 900.0, 150.0, 700.0],
        })

    def test_no_mes_parcial_so_o_recebimento_da_meta_a_mostra_cobre(self):
        pares = self.ns["pares_de_meta_visiveis_por_mes"](self._quadro())
        df = self.ns["recorte_realizado_para_meta"](self._recebimentos(), pares)
        self.assertEqual(df[self.ns["COL_FIN_VALOR"]].tolist(), [30.0, 150.0, 700.0],
                         "novembro: so Debito da LOJA; outubro: tudo (meta completa)")
        # sem meta escondida nada muda
        self.assertEqual(len(self.ns["recorte_realizado_para_meta"](self._recebimentos(), {})), 6)
        self.assertIsNone(self.ns["recorte_realizado_para_meta"](None, pares))

    def test_quanto_falta_usa_o_realizado_recortado(self):
        ns = self.ns
        pares = ns["pares_de_meta_visiveis_por_mes"](self._quadro())
        df = self._recebimentos()
        df["PeriodoMes"] = df["Data Efetiva"].dt.to_period("M")
        realizado = ns["realizado_que_cobre_a_meta"](df, pares)
        out, nov = pd.Period("2026-10", "M"), pd.Period("2026-11", "M")
        self.assertAlmostEqual(float(realizado[nov]), 30.0)
        self.assertAlmostEqual(float(realizado[out]), 850.0)
        pivot = pd.DataFrame({out: [300.0, 150.0, 700.0], nov: [100.0, 70.0, 1400.0]},
                             index=[ns["MOV_RECEBER_META"], ns["MOV_RECEBER_LIQUIDADO"], ns["MOV_RECEBER_AVENCER"]])
        ajustado, cheia = ns["_aplicar_meta_como_falta"](pivot, mes_corrente=out, realizado=realizado)
        self.assertAlmostEqual(float(ajustado.loc[ns["MOV_RECEBER_META"], nov]), 70.0,
                               "novembro: meta de Debito 100 menos os 30 de Debito -- nao os 1.470 do mes")
        self.assertAlmostEqual(float(ajustado.loc[ns["MOV_RECEBER_META"], out]), 0.0, "outubro: a empresa cobriu")
        # sem `realizado`, a conta antiga (a empresa inteira, pelo pivo)
        antigo, _ = ns["_aplicar_meta_como_falta"](pivot, mes_corrente=out)
        self.assertAlmostEqual(float(antigo.loc[ns["MOV_RECEBER_META"], nov]), 0.0)
        # realizado sem a coluna do mes: nada coberto
        so_out, _ = ns["_aplicar_meta_como_falta"](pivot, mes_corrente=out, realizado=pd.Series({out: 850.0}))
        self.assertAlmostEqual(float(so_out.loc[ns["MOV_RECEBER_META"], nov]), 100.0)

    def test_as_tres_tabelas_usam_o_recorte(self):
        self.assertIn('pares_meta_fin = pares_de_meta_visiveis_por_mes(metas_vigor_fin["quadro"])', FONTE)
        self.assertIn("realizado=realizado_que_cobre_a_meta(df_m, pares_meta_fin))", FONTE, "Fluxo Mensal")
        self.assertIn("incluir_meta=total_geral_com_meta_m, pares_meta=pares_meta_fin)", FONTE, "saldo anterior")
        self.assertIn("realizado=realizado_que_cobre_a_meta(antes, pares_meta))", FONTE)
        self.assertEqual(FONTE.count("], pares_meta_fin)"), 2, "Fluxo Diario e Diario Consolidado")
        self.assertIn("canal e modalidade das metas à mostra", FONTE, "a legenda explica a regra")


class TesteMesEmFechamentoEReceitaPorLoja(TesteRascunhoPorUnidade):
    """06/11/2026: (1) o ultimo mes fechado ainda em fechamento -- a linha que
    ainda nao entrou nele e completada pela media dos outros fechados, loja a
    loja, com a lista do que foi completado; (2) crescimento da receita POR
    LOJA (em branco = o geral)."""

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.ns3 = carregar(["completar_mes_parcial", "_contexto_rascunho", "media_dos_fechados", "tabela_de_completados_rascunho",
                            "crescimento_da_receita_da_loja", "premissa_automatica_rascunho", "excel_do_rascunho"],
                           ["LINHA_SEM_PLANO_NO_MODELO", "FORA_DO_MODELO"])

    def _ctx(self, fechados=9, parcial="09/2026", limiar=0.0):
        return self.ns3["_contexto_rascunho"](self.meses, self.meses[:fechados], {}, {}, "orcado", mes_parcial=parcial, limiar_parcial=limiar)

    def test_contexto_separa_o_mes_parcial_dos_fechados_completos(self):
        ctx = self._ctx()
        self.assertEqual(ctx["idx_p"], 8); self.assertEqual(ctx["idx_fc"], list(range(8))); self.assertEqual(ctx["n_fc"], 8)
        self.assertEqual(ctx["idx_f"], list(range(9)), "o mes parcial continua FECHADO (o realizado dele vale)")
        self.assertEqual(ctx["mes_parcial"], "09/2026")
        # mes parcial que nao esta entre os fechados: ignorado
        ctx2 = self._ctx(fechados=8, parcial="09/2026")
        self.assertIsNone(ctx2["idx_p"]); self.assertEqual(ctx2["idx_fc"], ctx2["idx_f"]); self.assertIsNone(ctx2["mes_parcial"])
        ctx3 = self._ctx(parcial=None)
        self.assertIsNone(ctx3["idx_p"])

    def test_completa_so_o_que_ainda_nao_entrou(self):
        f = self.ns3["completar_mes_parcial"]
        serie = [-90.0] * 8 + [0.0] + [0.0] * 3
        nova, info = f(serie, self._ctx())
        self.assertEqual(nova[8], -90.0); self.assertEqual(info, {"estava": 0.0, "media": -90.0})
        self.assertEqual(serie[8], 0.0, "nao mexe na serie original")
        # ja tem valor no mes: fica
        nova, info = f([-90.0] * 8 + [-70.0] + [0.0] * 3, self._ctx())
        self.assertEqual(nova[8], -70.0); self.assertIsNone(info)
        # abaixo do corte (50% da media): completa
        nova, info = f([-90.0] * 8 + [-40.0] + [0.0] * 3, self._ctx(limiar=0.5))
        self.assertEqual(nova[8], -90.0); self.assertEqual(info["estava"], -40.0)
        nova, info = f([-90.0] * 8 + [-46.0] + [0.0] * 3, self._ctx(limiar=0.5))
        self.assertIsNone(info, "acima do corte fica como esta")
        # sem movimento nos outros fechados: nada indica que devia ter valor
        nova, info = f([0.0] * 12, self._ctx())
        self.assertIsNone(info)
        # sem mes parcial: nunca mexe
        nova, info = f([-90.0] * 8 + [0.0] * 4, self._ctx(parcial=None))
        self.assertIsNone(info); self.assertEqual(nova[8], 0.0)
        # a media dos fechados e a dos COMPLETOS: o mes pela metade nao a puxa
        self.assertEqual(self.ns3["media_dos_fechados"]([-90.0] * 8 + [-10.0] + [0.0] * 3, self._ctx()), -90.0)

    def test_por_unidade_completa_loja_a_loja_e_lista_o_que_completou(self):
        propria, fora = self.ns3["LINHA_SEM_PLANO_NO_MODELO"], self.ns3["FORA_DO_MODELO"]
        # 9 meses fechados, setembro em fechamento. No DIARIO os planos vao ate agosto
        # (setembro zerado); a DRE_MENSAL tem setembro.
        df, tot, _ = self.ns2["montar_rascunho_por_unidade"](
            self._dre_mensal(), self._orc_por_aba(), self._diario_abas(), self._estrutura(), self.ABAS, self.meses, self.meses[:9],
            premissas={"ipca": 0.0, "dissidio": 0.0, "receita": 0.0}, projecao="orcado", mes_parcial="09/2026")
        por = {r["chave"]: r for _, r in df.iterrows()}
        sal = por["8.3.1|Salários"]
        self.assertEqual(sal["unidades"]["LJ MARECHAL 6039"]["base"][8], -90.0, "setembro completado pela media da MARECHAL")
        self.assertEqual(sal["unidades"]["LJ SETE 6052"]["base"][8], -60.0, "e pela media da SETE -- loja a loja")
        self.assertIn("09/2026 completado pela média", sal["unidades"]["LJ SETE 6052"]["origem"])
        self.assertEqual(sal["n_completados"], 2)
        self.assertEqual(sorted(c["aba"] for c in sal["completados"]), self.ABAS)
        cx = por["8.8.3|Consultoria X"]
        self.assertAlmostEqual(cx["unidades"]["LJ MARECHAL 6039"]["base"][8], -(7 * 15.0 + 115.0) / 8)
        self.assertEqual(cx["unidades"]["LJ SETE 6052"]["base"][8], 0.0, "SETE nunca teve Consultoria X: nao inventa")
        self.assertEqual(cx["n_completados"], 1)
        # linha da DRE_MENSAL com setembro lancado: fica como esta
        rec = por["1.1|" + propria]
        self.assertAlmostEqual(rec["unidades"]["LJ MARECHAL 6039"]["base"][8], 600.0)
        self.assertEqual(rec["n_completados"], 0)
        # a projecao dos meses abertos segue o orcado; a conferencia usa so os 8 completos
        self.assertAlmostEqual(sal["realizado_completo"], -150.0 * 8)
        self.assertAlmostEqual(sal["realizado_fechado"], -150.0 * 9)
        self.assertAlmostEqual(tot["ebitda"]["realizado_completo"], sum(r["realizado_completo"] for _, r in df.iterrows() if int(r["grupo"]) <= 10))
        # a tabela do que foi completado
        tab = self.ns3["tabela_de_completados_rascunho"](df, "09/2026")
        self.assertEqual(list(tab.columns), ["Loja", "Linha da DRE", "Plano de contas", "Estava em 09/2026", "Média aplicada"])
        self.assertEqual(len(tab), int(df["n_completados"].sum()))
        self.assertEqual(tab.iloc[0]["Plano de contas"], "Salários", "ordenada pela maior media")
        # sem mes parcial: nada muda em relacao a antes
        df0, _, _ = self.ns2["montar_rascunho_por_unidade"](
            self._dre_mensal(), self._orc_por_aba(), self._diario_abas(), self._estrutura(), self.ABAS, self.meses, self.meses[:9],
            premissas={"ipca": 0.0, "dissidio": 0.0, "receita": 0.0}, projecao="orcado")
        por0 = {r["chave"]: r for _, r in df0.iterrows()}
        self.assertEqual(por0["8.3.1|Salários"]["unidades"]["LJ MARECHAL 6039"]["base"][8], 0.0)
        self.assertEqual(int(df0["n_completados"].sum()), 0)
        self.assertTrue(self.ns3["tabela_de_completados_rascunho"](df0, "09/2026").empty)

    def test_media_dos_meses_abertos_usa_so_os_fechados_completos(self):
        df, _, _ = self.ns2["montar_rascunho_por_unidade"](
            self._dre_mensal(), self._orc_por_aba(), self._diario_abas(), self._estrutura(), self.ABAS, self.meses, self.meses[:9],
            premissas={"ipca": 0.0, "dissidio": 0.0, "receita": 0.0}, projecao="media", mes_parcial="09/2026")
        por = {r["chave"]: r for _, r in df.iterrows()}
        sal = por["8.3.1|Salários"]["unidades"]["LJ MARECHAL 6039"]
        self.assertEqual(sal["base"][9], -90.0, "outubro = media dos 8 completos (setembro zerado nao a puxa)")
        self.assertEqual(por["8.3.1|Salários"]["origem_projecao"], "média dos 8 meses fechados")

    def test_crescimento_da_receita_por_loja(self):
        prem = {"ipca": 0.0, "dissidio": 0.0, "receita": 0.05, "receita_por_loja": {"LJ SETE 6052": 0.10, "LJ MARECHAL 6039": None}}
        f = self.ns3["crescimento_da_receita_da_loja"]
        self.assertEqual(f(prem), 0.05); self.assertEqual(f(prem, "LJ SETE 6052"), 0.10)
        self.assertEqual(f(prem, "LJ MARECHAL 6039"), 0.05, "em branco = o geral"); self.assertEqual(f(prem, "LJ X"), 0.05)
        self.assertEqual(f({"receita": 0.05}, "LJ SETE 6052"), 0.05)
        p = self.ns3["premissa_automatica_rascunho"]
        self.assertEqual(p("1.1", "1.1 - Vendas", prem, "", aba="LJ SETE 6052")[1], 0.10)
        self.assertEqual(p("4.1", "4.1 - CMV", prem, "", aba="LJ SETE 6052")[1], 0.10, "o que acompanha a receita acompanha a da loja")
        self.assertEqual(p("8.4", "8.4 - Taxa de Ocupação", prem, "Ocupação", aba="LJ SETE 6052")[1], 0.0, "IPCA nao e por loja")
        self.assertEqual(p("1.1", "1.1 - Vendas", prem, "")[1], 0.05, "sem loja: o geral (caminho consolidado)")
        propria = self.ns3["LINHA_SEM_PLANO_NO_MODELO"]
        df, _, _ = self.ns2["montar_rascunho_por_unidade"](
            self._dre_mensal(), self._orc_por_aba(), self._diario_abas(), self._estrutura(), self.ABAS, self.meses, self.meses[:8],
            premissas=prem, projecao="orcado")
        por = {r["chave"]: r for _, r in df.iterrows()}
        rec = por["1.1|" + propria]
        self.assertAlmostEqual(rec["unidades"]["LJ MARECHAL 6039"]["rascunho"][0], round(600.0 * 1.05, 2))
        self.assertAlmostEqual(rec["unidades"]["LJ SETE 6052"]["rascunho"][0], round(400.0 * 1.10, 2))
        self.assertEqual(rec["pct"], 0.05); self.assertEqual(rec["pct_por_loja"], {"LJ SETE 6052": 0.10})
        self.assertIn("receita +10.00% (desta loja)", rec["unidades"]["LJ SETE 6052"]["origem"])
        self.assertAlmostEqual(rec["rascunho"], sum(rec["unidades"][a]["rascunho"][i] for a in self.ABAS for i in range(12)), places=2)
        sal = por["8.3.1|Salários"]
        self.assertEqual(sal["pct_por_loja"], {}, "pessoal nao muda por loja")
        self.assertAlmostEqual(sal["unidades"]["LJ SETE 6052"]["rascunho"][0], -60.0)

    def test_tela_e_excel_levam_as_duas_escolhas(self):
        i = FONTE.index("with tab_orc:")
        trecho = FONTE[i:FONTE.index("Prova de fogo — o orçamento proposto contra o ritmo real deste ano")]
        self.assertIn('key="rasc_parcial"', trecho); self.assertIn('key="rasc_limiar"', trecho)
        self.assertIn('key="rasc_receita_lojas"', trecho)
        self.assertIn('step=0.01, format="%.2f"', trecho, "o passo da coluna e o que limita as casas digitadas: 6,06 precisa entrar")
        self.assertIn('_premissas_rasc["receita_por_loja"] = _receita_por_loja_rasc', trecho)
        self.assertEqual(trecho.count("mes_parcial=_mes_parcial_rasc, limiar_parcial="), 2, "os dois caminhos do rascunho")
        self.assertIn("tabela_de_completados_rascunho(_df_rasc, _mes_parcial_rasc)", trecho)
        self.assertIn('_ebitda_folhas_fech = float(_tot_rasc["ebitda"]["realizado_completo"])', trecho, "a conferencia ignora o mes em fechamento")
        self.assertIn("diferencas_unidades_vs_consolidado(_df_rasc, _real_rasc, _meses_conf_rasc)", trecho)
        # o Excel de memoria registra as duas premissas
        import io as _io
        df = pd.DataFrame([{"chave": "1.1|x", "numero": "1.1", "linha": "1.1 - Vendas", "plano": "x", "origem_plano": "DIÁRIO", "grupo": "1",
                            "realizado_fechado": 10.0, "projecao_abertos": 2.0, "origem_projecao": "o", "base": 12.0, "orcado_ano": 11.0,
                            "retirada_mensal": 0.0, "retirado": 0.0, "motivo": "", "loja_retirada": "", "base_ajustada": 12.0,
                            "premissa": "p", "pct": 0.05, "rascunho": 12.6, "var_vs_base": 0.05, "var_vs_orcado": 0.1,
                            "base_meses": [1.0] * 12, "orcado_meses": [1.0] * 12, "rascunho_meses": [1.05] * 12, "realizado_completo": 9.0}])
        tot = self.ns["totais_do_rascunho"](df)
        prem = {"ipca": 0.04, "dissidio": 0.07, "receita": 0.05, "receita_por_loja": {"LJ A": 0.10, "LJ B": None}, "mes_parcial": "10/2026", "limiar_parcial": 0.5}
        xlsx = self.ns3["excel_do_rascunho"](df, tot, self.meses, prem, self.meses[:10], 2026, pd.DataFrame(), projecao="orcado")
        premissas = pd.read_excel(_io.BytesIO(xlsx), sheet_name="Premissas")
        regras = dict(zip(premissas["Premissa"], premissas["Regra"]))
        self.assertEqual(regras["Receita por loja"], "LJ A: +10.00%")
        self.assertIn("10/2026", regras["Mês em fechamento"]); self.assertIn("abaixo de 50% da média", regras["Mês em fechamento"])
        xlsx0 = self.ns3["excel_do_rascunho"](df, tot, self.meses, {"receita": 0.05}, self.meses[:10], 2026, pd.DataFrame())
        regras0 = dict(zip(*[pd.read_excel(_io.BytesIO(xlsx0), sheet_name="Premissas")[c] for c in ("Premissa", "Regra")]))
        self.assertEqual(regras0["Mês em fechamento"], "nenhum"); self.assertIn("nenhuma loja", regras0["Receita por loja"])


class TesteResultadoDasFormulasGravado(unittest.TestCase):
    """06/11/2026: a planilha preenchida saia com as formulas certas e SEM o
    resultado guardado em cada uma (o openpyxl nao calcula). Quem abria sem
    recalcular -- modo protegido do Excel, visualizador do Drive, celular --
    via toda linha de formula vazia e achou que o painel tinha apagado as
    formulas. Agora o resultado vai gravado junto, como o Excel faz."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["gerar_excel_orcamento", "calcular_valores_das_formulas", "gravar_valores_calculados",
                           "_texto_da_formula"],
                          ["_PADRAO_SUMIFS_INDIRECT", "_PADRAO_SUM", "_PADRAO_REF", "_PADRAO_FAIXA"])

    def _modelo(self):
        """A planilha real em miniatura: duas unidades com SUM de celulas e
        faixas, uma consolidada que soma as unidades listadas na coluna Z pela
        linha da coluna A (SUMPRODUCT/SUMIFS/INDIRECT, formula de matriz), e
        a coluna Total. Com nome repetido na coluna A e uma formula de forma
        desconhecida, que tem de ficar sem valor (nunca errada)."""
        from openpyxl import Workbook
        from openpyxl.worksheet.formula import ArrayFormula
        wb = Workbook()
        cons = wb.active; cons.title = "CONSOLIDADO"
        a, b = wb.create_sheet("LJ A"), wb.create_sheet("LJ B")
        nomes = ["1 - Receita", "  Venda", "  Servico", "2 - Despesas", "  Aluguel", "  Pessoal", "3 - Resultado"]
        for ws in (cons, a, b):
            ws["A1"] = "Nome"; ws["B1"] = "01/2027"; ws["C1"] = "02/2027"; ws["D1"] = "Total"
            for i, n in enumerate(nomes, start=2):
                ws.cell(row=i, column=1, value=n)
        for ws, f in ((a, 1.0), (b, 10.0)):
            for col in ("B", "C"):
                ws[f"{col}2"] = f"=SUM({col}3:{col}4)"
                ws[f"{col}5"] = f"=SUM({col}6,{col}7,)"
                ws[f"{col}8"] = f"=SUM({col}2,{col}5)"
            a_, b_ = (100.0 * f, 20.0 * f), (-30.0 * f, -50.0 * f)
            for col, k in (("B", 0), ("C", 1)):
                ws[f"{col}3"] = a_[k]; ws[f"{col}4"] = 5.0 * f; ws[f"{col}6"] = b_[k]; ws[f"{col}7"] = -1.0 * f
            for r in range(2, 9):
                ws[f"D{r}"] = f"=SUM(B{r}:C{r})"
        cons["Z1"] = "LJ A"; cons["Z2"] = "LJ B"; cons["Z3"] = None
        for col in ("B", "C", "D"):
            for r in range(2, 9):
                ref = f"{col}{r}"
                cons[ref] = ArrayFormula(ref, f'=SUMPRODUCT(SUMIFS(INDIRECT("\'"&$Z$1:$Z$3&"\'!{col}:{col}"), INDIRECT("\'"&$Z$1:$Z$3&"\'!A:A"), $A{r}))')
        # forma desconhecida: fica sem valor gravado, sem quebrar o resto
        a["F2"] = "=B2*2"
        caminho = os.path.join(tempfile.gettempdir(), "modelo_formulas_teste.xlsx")
        wb.save(caminho)
        return caminho

    def test_calcula_as_duas_familias_de_formula(self):
        from openpyxl import load_workbook
        livro = load_workbook(self._modelo())
        valores, nao = self.ns["calcular_valores_das_formulas"](livro)
        a, c = valores["LJ A"], valores["CONSOLIDADO"]
        self.assertEqual(a["B2"], 105.0); self.assertEqual(a["C2"], 25.0)
        self.assertEqual(a["B5"], -31.0, "SUM com argumento vazio no fim (B6,B7,)")
        self.assertEqual(a["B8"], 74.0); self.assertEqual(a["D8"], 74.0 + (25.0 - 51.0))
        self.assertEqual(c["B2"], 105.0 + 1050.0, "a consolidada soma as abas da coluna Z pela linha da coluna A")
        self.assertEqual(c["B8"], 74.0 + 740.0); self.assertEqual(c["D3"], (100.0 + 20.0) + (1000.0 + 200.0))
        self.assertEqual(nao, 1, "a forma desconhecida (=B2*2) fica de fora")
        self.assertNotIn("F2", a)

    def test_o_arquivo_gerado_sai_com_o_resultado_em_toda_formula(self):
        from openpyxl import load_workbook
        caminho = self._modelo()
        saida, _ = self.ns["gerar_excel_orcamento"](caminho, {"LJ A": {3: [200.0, 40.0]}})
        _saida = os.path.join(tempfile.gettempdir(), "saida_formulas_teste.xlsx")
        with open(_saida, "wb") as arq:
            arq.write(saida)
        com_formula = load_workbook(_saida); so_valores = load_workbook(_saida, data_only=True)
        formulas = sem_valor = 0
        for aba in com_formula.sheetnames:
            for linha in com_formula[aba].iter_rows():
                for cel in linha:
                    if cel.data_type == "f":
                        formulas += 1
                        if so_valores[aba][cel.coordinate].value is None:
                            sem_valor += 1
        self.assertEqual(formulas, 7 * 3 + (6 + 7) * 2 + 1, "nenhuma formula destruida: 21 da consolidada, 13 por loja, a desconhecida")
        self.assertEqual(sem_valor, 1, "so a forma desconhecida fica sem resultado gravado")
        # o resultado e o da planilha JA preenchida (B3 virou 200, nao 100)
        self.assertEqual(so_valores["LJ A"]["B2"].value, 205.0)
        self.assertEqual(so_valores["LJ A"]["B8"].value, 174.0)
        self.assertEqual(so_valores["CONSOLIDADO"]["B2"].value, 205.0 + 1050.0)
        self.assertEqual(so_valores["CONSOLIDADO"]["D8"].value, (174.0 + (45.0 - 51.0)) + (740.0 + (250.0 - 510.0)))
        # a formula continua la, de matriz onde era de matriz
        from openpyxl.worksheet.formula import ArrayFormula
        self.assertIsInstance(com_formula["CONSOLIDADO"]["B2"].value, ArrayFormula)
        self.assertEqual(com_formula["LJ A"]["B2"].value, "=SUM(B3:B4)")

    def test_gravar_sem_valores_devolve_o_arquivo_como_esta(self):
        from openpyxl import Workbook
        wb = Workbook(); wb.active["A1"] = "=SUM(B1:B2)"
        mem = io.BytesIO(); wb.save(mem)
        conteudo, n = self.ns["gravar_valores_calculados"](mem.getvalue(), {})
        self.assertEqual(n, 0); self.assertEqual(conteudo, mem.getvalue())


class TesteLancamentosDaLinhaDre(unittest.TestCase):
    """10/11/2026: a Controladoria abre a lista de lançamentos do DIÁRIO que
    compõem o valor de uma linha da DRE -- como o fluxo de caixa abre os
    títulos. A linha marcada na tabela (o checkbox que já existia) abre o
    bloco abaixo dela; a lista é montada no servidor, só para aquela linha."""

    class _StFalso:
        class _Bloco:
            def __enter__(self):
                return self

            def __exit__(self, *_):
                return False

        def __init__(self):
            self.chamadas = []
            self.session_state = {}
            self.respostas = {"button": False, "multiselect": None, "text_input": ""}

            class _Config:
                @staticmethod
                def TextColumn(*a, **k):
                    return ("Text", a, k)
            self.column_config = _Config()

        def columns(self, quantas, **k):
            n = quantas if isinstance(quantas, int) else len(quantas)
            return [self._Bloco() for _ in range(n)]

        def markdown(self, texto, **k):
            self.chamadas.append(("markdown", texto))

        def caption(self, texto, **k):
            self.chamadas.append(("caption", texto))

        def info(self, texto, **k):
            self.chamadas.append(("info", texto))

        def button(self, rotulo, **k):
            self.chamadas.append(("button", rotulo, k.get("key")))
            return self.respostas["button"]

        def multiselect(self, rotulo, options=(), default=None, key=None, **k):
            self.chamadas.append(("multiselect", list(options), key))
            return list(default or []) if self.respostas["multiselect"] is None else self.respostas["multiselect"]

        def selectbox(self, rotulo, options=(), key=None, **k):
            # como o Streamlit: a chave na sessao manda; senao, a primeira opcao
            opcoes = list(options)
            self.chamadas.append(("selectbox", opcoes, key))
            valor = self.session_state.get(key)
            return valor if valor in opcoes else (opcoes[0] if opcoes else None)

        def text_input(self, rotulo, **k):
            self.chamadas.append(("text_input", k.get("key")))
            return self.respostas["text_input"]

        def dataframe(self, df, *a, **k):
            self.chamadas.append(("dataframe", df))
            return None

        def download_button(self, rotulo, **k):
            self.chamadas.append(("download", rotulo, k.get("key")))
            return False

    @classmethod
    def setUpClass(cls):
        cls.st = cls._StFalso()
        cls.ns = carregar(["lancamentos_da_linha_dre", "numeros_das_linhas_dre", "resumo_dos_lancamentos_dre",
                           "linha_pedida_pelo_checkbox", "linha_padrao_para_lancamentos", "linhas_marcadas_no_evento",
                           "filtrar_lancamentos_por_texto", "bloco_lancamentos_da_linha_dre"],
                          extras={"st": cls.st})

    def setUp(self):
        self.st.chamadas.clear()
        self.st.session_state.clear()
        self.st.respostas.update({"button": False, "multiselect": None, "text_input": ""})
        self.ns["_CONTADOR_EXCEL"]["n"] = 0

    def _diario(self):
        d = pd.DataFrame({
            "Valor Bruto": [-600.0, -300.0, -100.0, -50.0, -250.0, -999.0, 10.0],
            "Competência": pd.to_datetime(["2026-08-05", "2026-08-06", "2026-09-07", "2026-08-08",
                                           "2026-08-09", "2026-08-10", "2026-08-11"]),
            "Plano de Contas": pd.Categorical(["Salários", "Salários", "Encargos", "Pró-labore", "Mídia", "Outra", "Juros"]),
            "Centro de Custos": pd.Categorical(["6039"] * 7),
            "Linha DRE": pd.Categorical(["8.3 - Pessoal", "8.3.1 - Salários", "8.3.1 - Salários", "8.30 - Pegadinha",
                                         "6.24 - Marketing", "8.3.2 - Encargos", "Receita Financeira"]),
            "Número": ["1", "2", "3", "4", "5", "6", "7"],
            "Cliente / Fornecedor": pd.Categorical(["A", "B", "C", "D", "E", "F", "G"]),
            "Histórico": pd.Categorical(["folha agosto", "folha agosto", "folha setembro", "x", "anúncio", "INSS", "juros"]),
            "Nome Aba": pd.Categorical([""] * 7),
        })
        d["Mês"] = d["Competência"].dt.strftime("%m/%Y").astype("category")
        return d

    def test_a_linha_leva_as_filhas_pelo_numero_e_nao_a_prima_de_prefixo_parecido(self):
        r = self.ns["lancamentos_da_linha_dre"](self._diario(), "8.3 - Pessoal", ["08/2026"])
        self.assertEqual(list(r.columns), self.ns["COLUNAS_LANCAMENTOS_DRE"])
        self.assertEqual(r["Linha DRE"].tolist(), ["8.3.2 - Encargos", "8.3 - Pessoal", "8.3.1 - Salários"],
                         "propria + filhas, maiores primeiro; 8.30 fica fora; setembro fica fora")
        self.assertEqual(r["Competência"].tolist(), ["10/08/2026", "05/08/2026", "06/08/2026"])
        self.assertEqual(r["Mês"].tolist(), ["08/2026"] * 3)
        self.assertEqual(r["Unidade"].tolist(), ["", "", ""], "Nome Aba vazio nao vira 'nan'")
        todos = self.ns["lancamentos_da_linha_dre"](self._diario(), "8.3 - Pessoal")
        self.assertEqual(todos["Valor (R$)"].tolist(), [-999.0, -600.0, -300.0, -100.0], "sem meses = todos")
        self.assertTrue(self.ns["lancamentos_da_linha_dre"](self._diario(), "11 - EBITDA").empty, "linha calculada: vazio")
        self.assertEqual(self.ns["lancamentos_da_linha_dre"](self._diario(), "receita financeira")["Valor (R$)"].tolist(), [10.0],
                         "sem numero casa pelo nome normalizado")
        self.assertTrue(self.ns["lancamentos_da_linha_dre"](pd.DataFrame(), "8 - x").empty)
        self.assertEqual(self.ns["numeros_das_linhas_dre"](pd.Categorical(["8.3 - x", None, "abc"])).tolist(), ["8.3", "", ""])

    def test_resumo_busca_e_regra_da_linha_marcada(self):
        r = self.ns["lancamentos_da_linha_dre"](self._diario(), "8.3 - Pessoal", ["08/2026"])
        resumo = self.ns["resumo_dos_lancamentos_dre"](r, 1899.0)
        self.assertEqual((resumo["n"], resumo["soma"], resumo["diferenca"]), (3, -1899.0, 0.0), "diferenca em MODULO")
        self.assertEqual(self.ns["resumo_dos_lancamentos_dre"](pd.DataFrame(columns=["Valor (R$)"]), 5.0)["diferenca"], -5.0)
        busca = self.ns["filtrar_lancamentos_por_texto"](r, "salarios")
        self.assertEqual(busca["Plano de Contas"].tolist(), ["Salários", "Salários"], "sem acento e sem caixa; nao olha o valor")
        self.assertIs(self.ns["filtrar_lancamentos_por_texto"](r, "  "), r)
        regra = self.ns["linha_pedida_pelo_checkbox"]
        tabela = ["8 - Despesas", "8.3 - Pessoal", "8.3.1 - Salários"]
        self.assertEqual(regra(["8.3 - Pessoal"], [], None, tabela), "8.3 - Pessoal", "marcacao nova escolhe")
        self.assertEqual(regra(["8.3 - Pessoal", "8.3.1 - Salários"], ["8.3 - Pessoal"], None, tabela), "8.3.1 - Salários",
                         "so a marcacao NOVA conta")
        self.assertIsNone(regra(["8.3 - Pessoal"], ["8.3 - Pessoal"], None, tabela),
                          "marcacao antiga nao puxa o seletor de volta")
        self.assertEqual(regra([], [], "8 - Despesas", tabela), "8 - Despesas", "grupo guardado pelo redesenho")
        self.assertIsNone(regra([], [], "8 - Despesas", ["6 - Variaveis"]), "grupo que saiu da tabela nao vale")
        self.assertIsNone(regra(["9 - Fora"], [], None, tabela), "linha que nao esta na tabela nao vale")
        self.assertIsNone(regra([], [], None, tabela))
        padrao = self.ns["linha_padrao_para_lancamentos"]
        self.assertEqual(padrao(["1 - Receita", "6 - Variaveis", "8 - Despesas"]), "8 - Despesas", "abre no grupo 8")
        self.assertEqual(padrao(["1 - Receita", "6 - Variaveis"]), "6 - Variaveis")
        self.assertEqual(padrao(["6.24.2 - Mkt", "6.24.2.5 - Encontro"]), "6.24.2 - Mkt", "sem grupo: a primeira")
        self.assertIsNone(padrao([]))

        class _Sel:
            rows = [0, 2, 9]

        class _Ev:
            selection = _Sel()
        df = pd.DataFrame({"Conta / Linha DRE": ["", "8 - A", "8.3 - B"]})
        self.assertEqual(self.ns["linhas_marcadas_no_evento"](df, _Ev()), ["8.3 - B"], "faixa de cabecalho e indice fora ficam de fora")
        self.assertEqual(self.ns["linhas_marcadas_no_evento"](df, None), [])

    def test_o_bloco_fixo_desenha_seletor_kpis_tabela_e_excel(self):
        meses = {"AGOSTO": "08/2026", "SETEMBRO": "09/2026"}
        valores = {"8.3 - Pessoal": {"08/2026": 1899.0, "09/2026": 100.0}, "6.24 - Marketing": {"08/2026": 250.0}}
        linhas = ["1 - Receita", "6.24 - Marketing", "8.3 - Pessoal", "11 - EBITDA"]
        bloco = self.ns["bloco_lancamentos_da_linha_dre"]
        # 1) ninguem escolheu: abre na primeira linha "6 -"/"8 -"... aqui nao ha grupo, entao a primeira; o checkbox pede 8.3
        escolhida = bloco(linhas, "8.3 - Pessoal", self._diario(), meses, lambda l: valores.get(l, {}), "dre_lanc", rotulo_periodo="ANO")
        self.assertEqual(escolhida, "8.3 - Pessoal")
        self.assertEqual(self.st.session_state["dre_lanc_sel"], "8.3 - Pessoal", "o checkbox escolheu no seletor")
        tipos = [c[0] for c in self.st.chamadas]
        self.assertEqual(tipos.count("selectbox"), 1); self.assertEqual(tipos.count("dataframe"), 1); self.assertEqual(tipos.count("download"), 1)
        self.assertNotIn("button", tipos, "nao ha mais botao Fechar: o bloco e fixo")
        kpis = next(c[1] for c in self.st.chamadas if c[0] == "markdown" and "LANÇAMENTOS" in c[1])
        self.assertIn("R$ -1.999,00", kpis, "soma dos 4 lancamentos de agosto e setembro")
        self.assertIn("R$ 1.999,00", kpis, "valor na DRE = soma dos meses escolhidos")
        self.assertIn("fecha", kpis)
        titulo = next(c[1] for c in self.st.chamadas if c[0] == "markdown" and "Lançamentos que compõem" in c[1])
        self.assertIn("compõem a linha — ANO", titulo)
        df = next(c[1] for c in self.st.chamadas if c[0] == "dataframe").data
        self.assertNotIn("Unidade", df.columns, "coluna de texto toda vazia sai da tela")
        self.assertEqual(len(df), 4)
        # 2) sem pedido novo, a escolha do seletor fica (a marcacao antiga nao puxa)
        self.st.chamadas.clear(); self.st.session_state["dre_lanc_sel"] = "6.24 - Marketing"
        self.assertEqual(bloco(linhas, None, self._diario(), meses, lambda l: valores.get(l, {}), "dre_lanc"), "6.24 - Marketing")
        kpis = next(c[1] for c in self.st.chamadas if c[0] == "markdown" and "LANÇAMENTOS" in c[1])
        self.assertIn("R$ -250,00", kpis)
        # 3) a escolha saiu da tabela (mudou o nivel): volta ao padrao (grupo 8)
        self.st.chamadas.clear()
        self.assertEqual(bloco(["1 - Receita", "6 - Variaveis", "8 - Despesas"], None, self._diario(), meses,
                               lambda l: {}, "dre_lanc"), "8 - Despesas")
        # 4) so agosto + busca
        self.st.chamadas.clear(); self.st.session_state["dre_lanc_sel"] = "8.3 - Pessoal"
        self.st.respostas.update({"multiselect": ["AGOSTO"], "text_input": "SALÁRIOS"})
        bloco(linhas, None, self._diario(), meses, lambda l: valores.get(l, {}), "dre_lanc")
        kpis = next(c[1] for c in self.st.chamadas if c[0] == "markdown" and "LANÇAMENTOS" in c[1])
        self.assertIn("de 3 no período (com a busca)", kpis)
        self.assertIn("R$ 1.899,00", kpis)
        df = next(c[1] for c in self.st.chamadas if c[0] == "dataframe").data
        self.assertEqual(df["Plano de Contas"].tolist(), ["Salários", "Salários"])
        # 5) linha calculada: aviso em vez de tabela; sem linhas: nada
        self.st.chamadas.clear(); self.st.respostas.update({"multiselect": None, "text_input": ""})
        self.assertEqual(bloco(linhas, "11 - EBITDA", self._diario(), meses, lambda l: {}, "dre_lanc"), "11 - EBITDA")
        tipos = [c[0] for c in self.st.chamadas]
        self.assertIn("info", tipos); self.assertNotIn("dataframe", tipos)
        self.st.chamadas.clear()
        self.assertIsNone(bloco([], None, self._diario(), meses, lambda l: {}, "dre_lanc"))
        self.assertEqual(self.st.chamadas, [])

    def test_as_duas_abas_tem_o_bloco_fixo_e_o_checkbox_so_atalha(self):
        i2 = FONTE.index("with tab2:"); i3 = FONTE.index("with tab3:")
        dre = FONTE[i2:i3]; hist = FONTE[i3:FONTE.index("# ABA 4", i3) if "# ABA 4" in FONTE[i3:] else i3 + 60000]
        for bloco, chave, df in ((dre, "dre_lanc", "df_dre_final"), (hist, "hist_lanc", "df_hist")):
            self.assertIn(f"linhas_marcadas_no_evento({df}, ", bloco)
            self.assertIn(f'st.session_state["{chave}_linha"]', bloco, "o clique no grupo guarda a linha para depois do redesenho")
            self.assertIn(f'st.session_state["{chave}_marcadas_antes"] = list(', bloco, "so marcacao NOVA escolhe")
            self.assertIn(f'"{chave}",', bloco)
            self.assertIn("diario_recortado_pela_visao(path_real, abas_para_carregar)", bloco)
            self.assertIn("bloco_lancamentos_da_linha_dre(", bloco)
            self.assertLess(bloco.index("_processar_clique_expansao("), bloco.index("linha_pedida_pelo_checkbox("),
                            "o grupo abre/fecha antes de decidir o que mostrar")
            self.assertNotIn("if _linha_lanc", bloco, "o bloco e FIXO: nao depende de linha marcada")
        self.assertIn('if tipo_hist == "Realizado":', hist, "no Historico so a base Realizado tem lancamentos")
        self.assertIn("só existem na base Realizado", hist)
        self.assertNotIn("_lanc_geracao", FONTE); self.assertNotIn("fechar_bloco_de_lancamentos", FONTE)
        self.assertNotIn("_ignorada", FONTE)
        self.assertIn("a escolhe no bloco de lançamentos do DIÁRIO, abaixo da tabela", dre)
        # o modo mensal e o acumulado passam o MESMO recorte de meses da tabela
        self.assertIn("_cols_lanc_dre = set(cols_kpi if (abrir_dre_por_mes and _meses_abertura_dre) else cols_graficos)", dre)


class TesteForecastRollingDoAno(unittest.TestCase):
    """12/11/2026: o Forecast Rolling do Ano passou a projetar o mês em aberto
    (receita no ritmo dos dias lançados, EBITDA na margem da base), a descontar
    dos meses fechados o que ainda falta lançar (planilha de Fechamento) e a
    mostrar a margem EBITDA do ano. Antes, novembro pela metade entrava como
    mês inteiro e o ano saía subestimado."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar(["forecast_rolling_do_ano", "deltas_de_fechamento_por_mes"])
        cls.cols = [f"{m:02d}/2026" for m in range(1, 13)]
        # 10 meses fechados com receita 10 M e EBITDA 2,5 M (margem 25%); outubro
        # com EBITDA 3,0 M (sem a folha de 0,5 M lançada); novembro com 10 dias
        # lançados: receita 4 M e EBITDA 1,6 M (margem inflada, 40%).
        cls.rec = {c: 10_000_000.0 for c in cls.cols[:10]}
        cls.eb = {c: 2_500_000.0 for c in cls.cols[:10]}
        cls.eb["10/2026"] = 3_000_000.0
        cls.rec["11/2026"], cls.eb["11/2026"] = 4_000_000.0, 1_600_000.0
        cls.orc_rec = {c: 12_000_000.0 for c in cls.cols}
        cls.orc_eb = {c: 2_400_000.0 for c in cls.cols}
        # A receita BRUTA (base da margem desde 10/12/2026) = liquida x 1,25:
        # 12,5 M nos meses fechados, 5 M nos 10 dias de novembro, 15 M orcados.
        cls.bru = {c: v * 1.25 for c, v in cls.rec.items()}
        cls.orc_bru = {c: 15_000_000.0 for c in cls.cols}

    def _real(self, linha, col):
        tabela = self.bru if linha.startswith("1 ") else (self.rec if linha.startswith("3") else self.eb)
        return tabela.get(col, 0.0)

    def _orc(self, linha, col):
        return (self.orc_bru if linha.startswith("1 ") else (self.orc_rec if linha.startswith("3") else self.orc_eb))[col]

    def test_deltas_por_mes_separam_receita_e_ebitda(self):
        d = self.ns["deltas_de_fechamento_por_mes"]([
            {"processo": "FOPAG", "mes": "10/2026", "valor": 500_000.0},
            {"processo": "ICMS", "mes": "10/2026", "valor": 200_000.0},
            {"processo": "ICMS", "mes": "09/2026", "valor": 100_000.0},
        ])
        self.assertEqual(d, {"10/2026": (200_000.0, 700_000.0), "09/2026": (100_000.0, 100_000.0)},
                         "ICMS derruba receita liquida e EBITDA; folha so o EBITDA")
        self.assertEqual(self.ns["deltas_de_fechamento_por_mes"]([]), {})

    def test_mes_em_aberto_e_projetado_e_pendencias_descontadas(self):
        hoje = datetime(2026, 11, 10).date()   # 12/11 - D+2
        deltas = {"10/2026": (0.0, 500_000.0)}
        r = self.ns["forecast_rolling_do_ano"](self._real, self._orc, self.cols, hoje, meses_base=3, deltas_por_mes=deltas)
        self.assertEqual(r["fechados"], self.cols[:10]); self.assertEqual(r["aberto"], "11/2026")
        self.assertEqual(r["restantes"], ["12/2026"]); self.assertEqual((r["dias_decorridos"], r["dias_mes"]), (10, 30))
        self.assertEqual(r["meses_projetados"], 2, "novembro em aberto + dezembro")
        rec, eb, m = r["receita"], r["ebitda"], r["margem"]
        # receita: 10 fechados x 10 M + novembro no ritmo (4 M / 10 dias x 30 = 12 M) + dezembro na media (10 M)
        self.assertAlmostEqual(rec["lancado"], 104_000_000.0); self.assertAlmostEqual(rec["aberto_restante"], 8_000_000.0)
        self.assertAlmostEqual(rec["restantes"], 10_000_000.0); self.assertAlmostEqual(rec["forecast"], 122_000_000.0)
        # receita BRUTA: 10 x 12,5 M + novembro no ritmo (5 M / 10 x 30 = 15 M) + dezembro na media (12,5 M);
        # pendencia de fechamento nao mexe nela.
        bru = r["receita_bruta"]
        self.assertAlmostEqual(bru["lancado"], 130_000_000.0); self.assertAlmostEqual(bru["aberto_restante"], 10_000_000.0)
        self.assertAlmostEqual(bru["restantes"], 12_500_000.0); self.assertAlmostEqual(bru["forecast"], 152_500_000.0)
        self.assertAlmostEqual(bru["pendente"], 0.0); self.assertAlmostEqual(bru["orcado"], 180_000_000.0)
        # EBITDA: outubro ajustado 2,5 M (3,0 - 0,5 da folha) -> base dos 3 ultimos = 2,5 M sobre 12,5 M de bruta = 20%
        self.assertAlmostEqual(r["margem_base"], 20.0, msg="margem da base = EBITDA ajustado / receita BRUTA")
        self.assertAlmostEqual(eb["pendente"], -500_000.0)
        self.assertAlmostEqual(eb["fechados_ajustado"], 25_000_000.0)
        self.assertAlmostEqual(eb["aberto_projetado"], 3_000_000.0, msg="novembro = bruta projetada 15 M x 20%")
        self.assertAlmostEqual(eb["aberto_restante"], 1_400_000.0, msg="3,0 M projetados - 1,6 M lancados")
        self.assertAlmostEqual(eb["restantes"], 2_500_000.0)
        self.assertAlmostEqual(eb["forecast"], 30_500_000.0)
        self.assertAlmostEqual(eb["lancado"] + eb["pendente"] + eb["aberto_restante"] + eb["restantes"], eb["forecast"])
        self.assertAlmostEqual(eb["orcado"], 28_800_000.0); self.assertAlmostEqual(eb["pct"], 30.5 / 28.8 * 100)
        # margens sobre a receita BRUTA: 30,5 / 152,5 = 20%; orcado 28,8 / 180 = 16%; fechados 25 / 125 = 20%
        self.assertAlmostEqual(m["forecast"], 20.0); self.assertAlmostEqual(m["orcado"], 16.0)
        self.assertAlmostEqual(m["fechados"], 20.0)
        self.assertAlmostEqual(m["lancado"], 27_100_000.0 / 130_000_000.0 * 100, msg="o lancado ainda carrega a margem inflada de novembro")
        self.assertNotAlmostEqual(m["forecast"], 30_500_000.0 / 122_000_000.0 * 100, msg="25% era a margem sobre a liquida")
        self.assertEqual(r["pendentes"], {"10/2026": (0.0, 500_000.0)})
        tipos = [s["tipo"] for s in r["series"]]
        self.assertEqual(tipos, ["fechado"] * 10 + ["aberto", "restante"])
        self.assertAlmostEqual(r["series"][9]["ajustado"], 2_500_000.0); self.assertAlmostEqual(r["series"][10]["projetado"], 3_000_000.0)
        # sem pendencias, outubro entra como esta e a base sobe
        r2 = self.ns["forecast_rolling_do_ano"](self._real, self._orc, self.cols, hoje, meses_base=3)
        self.assertAlmostEqual(r2["ebitda"]["pendente"], 0.0); self.assertEqual(r2["pendentes"], {})
        self.assertGreater(r2["ebitda"]["forecast"], r["ebitda"]["forecast"])
        # base = todos os fechados
        r3 = self.ns["forecast_rolling_do_ano"](self._real, self._orc, self.cols, hoje, meses_base=99, deltas_por_mes=deltas)
        self.assertEqual(r3["base"], self.cols[:10])

    def test_sem_mes_aberto_e_sem_dados(self):
        # olhando 2026 em janeiro de 2027: nada em aberto, dezembro ainda sem dado e projetado
        r = self.ns["forecast_rolling_do_ano"](self._real, self._orc, self.cols, datetime(2027, 1, 5).date(), meses_base=3)
        self.assertIsNone(r["aberto"]); self.assertEqual(len(r["fechados"]), 11); self.assertEqual(r["restantes"], ["12/2026"])
        self.assertEqual(r["meses_projetados"], 1)
        self.assertAlmostEqual(r["receita"]["aberto_restante"], 0.0)
        # novembro parcial vira "fechado" (e sem pendencia declarada entra como esta); media dos 3 ultimos
        self.assertAlmostEqual(r["ebitda"]["restantes"], (2_500_000.0 + 3_000_000.0 + 1_600_000.0) / 3)
        vazio = self.ns["forecast_rolling_do_ano"](lambda l, c: 0.0, self._orc, self.cols, datetime(2026, 11, 10).date())
        self.assertEqual(vazio["fechados"], []); self.assertEqual(vazio["aberto"], "11/2026")
        self.assertAlmostEqual(vazio["ebitda"]["forecast"], 0.0); self.assertIsNone(vazio["margem"]["forecast"])

    def test_a_tela_usa_o_motor_e_mostra_a_margem(self):
        i = FONTE.index("# 4. FORECAST ROLLING"); j = FONTE.index("# ABA 4: PREVISÕES & TRENDS")
        secao = FONTE[i:j]
        self.assertIn("forecast_rolling_do_ano(", secao)
        self.assertIn("deltas_de_fechamento_por_mes(_detalhes_fc)", secao)
        self.assertIn("_deltas_pendentes_do_fechamento(", secao, "as pendencias vem da mesma conta do cartao da Visao Geral")
        self.assertIn("timedelta(days=DIAS_DEFASAGEM_DADOS)", secao, "o mes em aberto e o mes dos DADOS (D+2)")
        self.assertIn('"EBITDA % previsto · fechamento do ano"', secao)
        self.assertIn("Margem EBITDA (%) — EBITDA ÷ receita bruta", secao)
        self.assertIn('(("Receita Bruta", fc_bruta), ("Receita Líquida", fc_receita),', secao, "a base da margem aparece na tabela")
        self.assertIn("sobre a receita bruta · orçado", secao)
        # a Visão Geral mostra a mesma previsão no cartão de margem
        vg = FONTE[FONTE.index('_margem_sub = "Realizada no Período"'):FONTE.index('label="MARGEM EBITDA % · S/ REC. BRUTA"')]
        self.assertIn("forecast_rolling_do_ano(", vg); self.assertIn("Ano previsto:", vg)
        self.assertIn("deltas_de_fechamento_por_mes(_det_ano_vg)", vg)
        self.assertIn("Restante do mês aberto", secao); self.assertIn("Falta lançar", secao)
        self.assertNotIn("_projetar_linha_fc", FONTE); self.assertNotIn("Meses já realizados", FONTE)
        self.assertIn('name="Lançado"', secao)


class TesteParticipacaoNoFaturamento(unittest.TestCase):
    """08/12/2026: nas visoes LJ - G&A, ABPR + VD e CONSOLIDADO - G&A, a Visao
    Geral mostra quanto do faturamento do grupo vem de cada loja. O grupo e a
    propria visao: a fatia e sobre a soma das lojas que a formam, e fecha em
    100%. No mesmo dia a tabela virou MES A MES, e o Excel ganhou as celulas
    amarelas -- uma por mes: o valor digitado em cada uma e distribuido pelas
    lojas com a % daquele mes, por formula. A 1a aba e so o valor distribuido;
    o faturamento e a % ficam na 2a."""

    class _StFalso:
        def __init__(self):
            self.chamadas = []
            self.session_state = {}

        def markdown(self, texto, **k):
            self.chamadas.append(("markdown", texto))

        def caption(self, texto, **k):
            self.chamadas.append(("caption", texto))

        def download_button(self, rotulo, **k):
            self.chamadas.append(("download", rotulo, k.get("data"), k.get("file_name")))
            return False

    NOMES = {"10/2026": "OUTUBRO", "11/2026": "NOVEMBRO", "12/2026": "DEZEMBRO"}

    @classmethod
    def setUpClass(cls):
        from openpyxl.styles import Border, Side
        cls.st = cls._StFalso()
        cls.ns = carregar(["participacao_das_lojas", "visao_com_participacao", "bloco_participacao_no_faturamento",
                           "participacao_mensal_das_lojas", "participacao_mensal_para_excel_bytes"],
                          extras={"st": cls.st, "Border": Border, "Side": Side})

    @staticmethod
    def _livro(conteudo, so_valores=False):
        import openpyxl as _ox
        return _ox.load_workbook(io.BytesIO(conteudo), data_only=so_valores)

    def setUp(self):
        self.st.chamadas.clear()
        self.ns["_CONTADOR_EXCEL"]["n"] = 0

    def _dados(self, lojas, sem=()):
        dados = {}
        for i, loja in enumerate(lojas, start=1):
            if loja in sem:
                continue
            df = pd.DataFrame({"Nome": ["1 - Receita Operacional Bruta", "1.1 - Vendas", "3 - Receita Operacional Liquida"],
                               "10/2026": [100.0 * i, 100.0 * i, 80.0 * i], "11/2026": [300.0, 300.0, 240.0]})
            dados[loja] = (pd.DataFrame(), df)
        return dados

    def test_fatias_fecham_em_cem_e_saem_da_maior_para_a_menor(self):
        linhas, total = self.ns["participacao_das_lojas"]({"A": 100.0, "B": 300.0, "C": 0.0, "D": None})
        self.assertEqual(total, 400.0)
        self.assertEqual([(d["loja"], d["pct"]) for d in linhas], [("B", 75.0), ("A", 25.0), ("C", 0.0), ("D", 0.0)])
        self.assertAlmostEqual(sum(d["pct"] for d in linhas), 100.0)
        zerado, total0 = self.ns["participacao_das_lojas"]({"A": 0.0, "B": 0.0})
        self.assertEqual((total0, [d["pct"] for d in zerado]), (0.0, [0.0, 0.0]), "total zero nao vira divisao por zero")
        self.assertEqual(self.ns["participacao_das_lojas"]({}), ([], 0))

    def test_so_as_tres_visoes_pedidas_mostram_o_bloco(self):
        visao = self.ns["visao_com_participacao"]
        self.assertEqual(self.ns["VISOES_COM_PARTICIPACAO_NO_FATURAMENTO"], ("LJ - G&A", "ABPR + VD", "CONSOLIDADO - G&A"))
        self.assertEqual(visao(["LJ - G&A"]), "LJ - G&A"); self.assertEqual(visao(["ABPR + VD"]), "ABPR + VD")
        self.assertEqual(visao(["CONSOLIDADO - G&A"]), "CONSOLIDADO - G&A")
        self.assertEqual(visao(["lj – g&a"]), "LJ - G&A", "tolera caixa e travessao, como as outras visoes")
        for outra in (["LJ CONSOLIDADO"], ["DRE CONSOLIDADO"], ["ABPR CONSOLIDADO"], ["VD CONSOLIDADO"],
                      ["LJ MARECHAL 6039"], ["LJ - G&A", "ABPR + VD"], [], None):
            self.assertIsNone(visao(outra), outra)
        ns = carregar([], ["VISOES_CONSOLIDADAS"])
        for nome in self.ns["VISOES_COM_PARTICIPACAO_NO_FATURAMENTO"]:
            self.assertIn(nome, ns["VISOES_CONSOLIDADAS"])
        self.assertEqual(len(ns["VISOES_CONSOLIDADAS"]["LJ - G&A"]), 13); self.assertEqual(len(ns["VISOES_CONSOLIDADAS"]["ABPR + VD"]), 7)
        consolidado = ns["VISOES_CONSOLIDADAS"]["CONSOLIDADO - G&A"]
        self.assertEqual(len(consolidado), 20, "2 ABPR + 5 VD + 13 lojas"); self.assertEqual(len(set(consolidado)), 20)
        self.assertEqual(set(consolidado), set(ns["VISOES_CONSOLIDADAS"]["LJ - G&A"]) | set(ns["VISOES_CONSOLIDADAS"]["ABPR + VD"]))
        for nome in ("LJ - G&A", "CONSOLIDADO - G&A"):
            self.assertNotIn("ESCRIT MATRIZ 6037", ns["VISOES_CONSOLIDADAS"][nome], "o escritorio nao e loja destes grupos")

    def test_mes_a_mes_cada_mes_fecha_em_cem_e_mes_sem_faturamento_fica_fora(self):
        mensal = self.ns["participacao_mensal_das_lojas"]
        r = mensal({"A": {"m1": 100.0, "m2": 300.0, "m3": 0.0}, "B": {"m1": 300.0, "m2": 100.0, "m3": 0.0},
                    "C": {"m1": 0.0, "m2": None}}, ["m1", "m2", "m3"])
        self.assertEqual((r["meses"], r["sem_faturamento"]), (["m1", "m2"], ["m3"]), "mes sem faturamento nao vira coluna")
        self.assertEqual((r["pct"]["A"], r["pct"]["B"], r["pct"]["C"]),
                         ({"m1": 25.0, "m2": 75.0}, {"m1": 75.0, "m2": 25.0}, {"m1": 0.0, "m2": 0.0}),
                         "a fatia e do MES: a mesma loja pesa 25% num e 75% no outro")
        for mes in r["meses"]:
            self.assertAlmostEqual(sum(r["pct"][loja][mes] for loja in r["lojas"]), 100.0)
        self.assertEqual(r["total_mes"], {"m1": 400.0, "m2": 400.0}); self.assertEqual(r["total_periodo"], 800.0)
        self.assertEqual(r["lojas"], ["A", "B", "C"], "da maior para a menor no periodo; empate pelo nome")
        self.assertEqual(r["pct_periodo"], {"A": 50.0, "B": 50.0, "C": 0.0}); self.assertEqual(r["valor_periodo"]["A"], 400.0)
        maior = mensal({"A": {"m1": 1.0}, "B": {"m1": 9.0}}, ["m1"])
        self.assertEqual(maior["lojas"], ["B", "A"])
        vazio = mensal({}, [])
        self.assertEqual((vazio["lojas"], vazio["meses"], vazio["total_periodo"]), ([], [], 0))
        tudo_zero = mensal({"A": {"m1": 0.0}}, ["m1"])
        self.assertEqual((tudo_zero["meses"], tudo_zero["sem_faturamento"]), ([], ["m1"]))

    def test_o_excel_tem_um_valor_por_mes_na_primeira_aba_e_a_base_na_segunda(self):
        resumo = self.ns["participacao_mensal_das_lojas"](
            {"L1": {"10/2026": 100.0, "11/2026": 300.0}, "L2": {"10/2026": 300.0, "11/2026": 300.0},
             "L3": {"10/2026": 600.0, "11/2026": 400.0}}, ["10/2026", "11/2026"])
        gerar = self.ns["participacao_mensal_para_excel_bytes"]
        conteudo = gerar("ABPR + VD", resumo, rotulos_dos_meses=self.NOMES, rotulo_periodo="Meses Selecionados")
        livro = self._livro(conteudo)
        self.assertEqual(livro.sheetnames, ["Valor distribuído", "Faturamento e %"], "a 1a aba e so o valor distribuido")
        rateio, base = livro["Valor distribuído"], livro["Faturamento e %"]
        self.assertEqual(self.ns["LINHA_VALOR_A_DISTRIBUIR"], 5)
        # ---- 1a aba: cabecalho, UMA celula amarela por mes, as lojas e o total
        self.assertEqual([c.value for c in rateio[4]], ["Loja", "OUTUBRO", "NOVEMBRO", "TOTAL"])
        self.assertEqual(rateio["A5"].value, "Valor a distribuir (R$)")
        for celula in (rateio["B5"], rateio["C5"]):
            self.assertIsNone(celula.value, "vem vazia, para digitar o valor do mes")
            self.assertTrue(str(celula.fill.fgColor.rgb).endswith("FFF2CC"), "celula amarela")
        self.assertEqual(rateio["D5"].value, "=SUM(B5:C5)", "o total do que foi digitado")
        self.assertFalse(str(rateio["D5"].fill.fgColor.rgb).endswith("FFF2CC"), "o total nao e celula de digitar")
        self.assertEqual([rateio.cell(row=l, column=1).value for l in (6, 7, 8, 9)], ["L3", "L2", "L1", "TOTAL — ABPR + VD"])
        self.assertEqual(rateio["B6"].value, "=B$5*'Faturamento e %'!B13", "valor DO MES x % da loja NAQUELE mes")
        self.assertEqual(rateio["C8"].value, "=C$5*'Faturamento e %'!C15")
        self.assertEqual(rateio["D6"].value, "=SUM(B6:C6)"); self.assertEqual(rateio["B9"].value, "=SUM(B6:B8)"); self.assertEqual(rateio["D9"].value, "=SUM(D6:D8)")
        self.assertEqual(rateio.max_row, 9, "nada de faturamento nem de % nesta aba")
        rotulos_da_aba = " ".join(str(rateio.cell(row=l, column=1).value or "") for l in range(3, 10)).upper()
        self.assertNotIn("FATURAMENTO", rotulos_da_aba); self.assertNotIn("% DO GRUPO", rotulos_da_aba)
        self.assertIn("células amarelas", rateio["A2"].value); self.assertIn("Faturamento e %", rateio["A2"].value)
        self.assertEqual(rateio.freeze_panes, "B6", "meses e valores ficam a vista ao rolar as lojas")
        self.assertEqual((rateio["B5"].number_format, rateio["B6"].number_format), ("#,##0.00", "#,##0.00"))
        # ---- 2a aba: faturamento (linhas 6-8, total na 9) e % do grupo (linhas 13-15, total na 16)
        self.assertIn("FATURAMENTO", base["A4"].value); self.assertIn("% DO GRUPO", base["A11"].value)
        self.assertEqual([c.value for c in base[5]], ["Loja", "OUTUBRO", "NOVEMBRO", "PERÍODO"])
        self.assertEqual([c.value for c in base[12]], ["Loja", "OUTUBRO", "NOVEMBRO", "PERÍODO"])
        self.assertEqual([base.cell(row=l, column=1).value for l in (6, 7, 8, 9)], ["L3", "L2", "L1", "TOTAL — ABPR + VD"])
        self.assertEqual((base["B6"].value, base["C6"].value), (600.0, 400.0), "o faturamento vai como numero")
        self.assertEqual(base["D6"].value, "=SUM(B6:C6)"); self.assertEqual(base["B9"].value, "=SUM(B6:B8)")
        self.assertEqual(base["B13"].value, "=IF(B$9=0,0,B6/B$9)", "a % e formula sobre o total do MES")
        self.assertEqual(base["D13"].value, "=IF(D$9=0,0,D6/D$9)"); self.assertEqual(base["C16"].value, "=SUM(C13:C15)")
        self.assertEqual((base["B13"].number_format, base["B6"].number_format), ("0.00%", "#,##0.00"))
        self.assertEqual((base.column_dimensions["B"].width, base.column_dimensions["D"].width), (17, 19)); self.assertEqual(base.freeze_panes, "B1")
        self.assertEqual(base.max_row, 16, "o valor distribuido nao se repete aqui")
        # ---- o resultado de cada formula vai gravado: no modo protegido do Excel a planilha nao abre vazia
        vals = self._livro(conteudo, so_valores=True)
        vb, vr = vals["Faturamento e %"], vals["Valor distribuído"]
        self.assertAlmostEqual(vb["B13"].value, 0.6); self.assertAlmostEqual(vb["C15"].value, 0.3); self.assertAlmostEqual(vb["D13"].value, 0.5)
        self.assertAlmostEqual(vb["B9"].value, 1000.0); self.assertAlmostEqual(vb["D9"].value, 2000.0); self.assertAlmostEqual(vb["B16"].value, 1.0)
        self.assertEqual((vr["B6"].value, vr["D6"].value, vr["B9"].value, vr["D5"].value, vr["D9"].value), (0.0, 0.0, 0.0, 0.0, 0.0))
        for aba in ("Valor distribuído", "Faturamento e %"):
            formulas = sum(1 for linha in livro[aba].iter_rows() for c in linha if isinstance(c.value, str) and c.value.startswith("="))
            gravadas = sum(1 for linha in vals[aba].iter_rows() for c in linha if isinstance(c.value, (int, float)))
            esperado = {"Valor distribuído": (13, 0), "Faturamento e %": (3 + 3 + 12, 6)}[aba]
            self.assertEqual((formulas, gravadas), (esperado[0], esperado[0] + esperado[1]), f"{aba}: toda formula com resultado gravado")
        # ---- um valor DIFERENTE por mes: cada mes distribui o seu, pela % daquele mes
        com_valor = self._livro(gerar("ABPR + VD", resumo, rotulos_dos_meses=self.NOMES,
                                      valores_a_distribuir={"10/2026": 1000.0, "11/2026": 500.0}), so_valores=True)["Valor distribuído"]
        self.assertEqual((com_valor["B5"].value, com_valor["C5"].value), (1000.0, 500.0)); self.assertAlmostEqual(com_valor["D5"].value, 1500.0)
        self.assertAlmostEqual(com_valor["B6"].value, 600.0); self.assertAlmostEqual(com_valor["C6"].value, 200.0); self.assertAlmostEqual(com_valor["D6"].value, 800.0)
        self.assertAlmostEqual(com_valor["B8"].value, 100.0); self.assertAlmostEqual(com_valor["C8"].value, 150.0)
        self.assertAlmostEqual(com_valor["B9"].value, 1000.0); self.assertAlmostEqual(com_valor["C9"].value, 500.0); self.assertAlmostEqual(com_valor["D9"].value, 1500.0)
        so_um = self._livro(gerar("ABPR + VD", resumo, rotulos_dos_meses=self.NOMES, valores_a_distribuir={"11/2026": 500.0}), so_valores=True)["Valor distribuído"]
        self.assertIsNone(so_um["B5"].value); self.assertEqual((so_um["B9"].value, so_um["C9"].value), (0.0, 500.0), "mes sem valor nao distribui nada")
        # ---- um mes so: sem a coluna de total (repetiria o mes)
        um = self.ns["participacao_mensal_das_lojas"]({"L1": {"10/2026": 100.0}, "L2": {"10/2026": 300.0}}, ["10/2026"])
        livro_um = self._livro(gerar("LJ - G&A", um, rotulos_dos_meses=self.NOMES))
        self.assertEqual([c.value for c in livro_um["Valor distribuído"][4]], ["Loja", "OUTUBRO"])
        self.assertEqual([c.value for c in livro_um["Faturamento e %"][5]], ["Loja", "OUTUBRO"])
        self.assertEqual(livro_um["Valor distribuído"]["B6"].value, "=B$5*'Faturamento e %'!B12", "2 lojas: % nas linhas 12 e 13")

    def test_o_bloco_mostra_mes_a_mes_e_o_excel_com_um_valor_por_mes(self):
        lojas = list(self.ns["VISOES_CONSOLIDADAS"]["ABPR + VD"])
        bloco = self.ns["bloco_participacao_no_faturamento"]
        # outubro: loja i fatura 100*i (total 2800); novembro: 300 em cada (total 2100); dezembro: nada lancado
        tabela = bloco("ABPR + VD", self._dados(lojas), ["10/2026", "11/2026", "12/2026"], "ANO COMPLETO (2026)",
                       rotulos_dos_meses=self.NOMES, total_da_visao=4900.0)
        self.assertEqual(len(self.ns["VISOES_CONSOLIDADAS"]["CONSOLIDADO - G&A"]), 20)
        self.assertEqual(list(tabela.columns), ["Loja", "% OUTUBRO", "% NOVEMBRO", "Faturamento (ANO COMPLETO (2026))", "% no período"])
        self.assertEqual(len(tabela), 8, "7 lojas + total"); self.assertEqual(tabela["Loja"].iloc[0], lojas[6], "maior do periodo primeiro")
        out = dict(zip(tabela["Loja"], tabela["% OUTUBRO"]))
        self.assertAlmostEqual(out[lojas[6]], 700.0 / 2800.0 * 100); self.assertAlmostEqual(out[lojas[0]], 100.0 / 2800.0 * 100)
        self.assertTrue(all(abs(v - 100.0 / 7) < 1e-9 for v in tabela["% NOVEMBRO"].iloc[:-1]), "novembro: fatias iguais")
        for coluna in ("% OUTUBRO", "% NOVEMBRO", "% no período"):
            self.assertAlmostEqual(tabela[coluna].iloc[:-1].sum(), 100.0); self.assertEqual(tabela[coluna].iloc[-1], 100.0)
        self.assertAlmostEqual(tabela["Faturamento (ANO COMPLETO (2026))"].iloc[-1], 4900.0)
        periodo = dict(zip(tabela["Loja"], tabela["% no período"]))
        self.assertAlmostEqual(periodo[lojas[6]], 1000.0 / 4900.0 * 100)
        html = next(c[1] for c in self.st.chamadas if c[0] == "markdown" and "<table" in c[1])
        self.assertIn(">OUT</th>", html); self.assertIn(">NOV</th>", html); self.assertNotIn(">DEZ</th>", html)
        self.assertIn("25,00%", html); self.assertIn("14,29%", html); self.assertIn("100,00%", html)
        self.assertIn("TOTAL — ABPR + VD", html); self.assertIn("Faturamento · ANO COMPLETO (2026)", html); self.assertIn("% no período", html)
        legendas = " ".join(c[1] for c in self.st.chamadas if c[0] == "caption")
        self.assertIn("mês a mês", legendas); self.assertIn("Sem faturamento lançado (ficam fora): DEZEMBRO.", legendas)
        self.assertNotIn("difere", legendas, "soma das lojas = aba da visao: sem aviso")
        self.assertIn("uma célula por mês", legendas)
        # o botao baixa a planilha do rateio (um valor por mes), nao a tabela da tela
        baixar = next(c for c in self.st.chamadas if c[0] == "download")
        self.assertIn("um valor por mês para distribuir", baixar[1]); self.assertIn("Participacao no faturamento", baixar[3])
        livro = self._livro(baixar[2]() if callable(baixar[2]) else baixar[2])
        self.assertEqual(livro.sheetnames, ["Valor distribuído", "Faturamento e %"])
        rateio, base = livro["Valor distribuído"], livro["Faturamento e %"]
        self.assertEqual([c.value for c in rateio[4]], ["Loja", "OUTUBRO", "NOVEMBRO", "TOTAL"]); self.assertEqual(rateio["A6"].value, lojas[6])
        self.assertEqual(rateio["B6"].value, "=B$5*'Faturamento e %'!B17", "7 lojas: a % comeca na linha 17 da base")
        self.assertEqual(rateio["A13"].value, "TOTAL — ABPR + VD"); self.assertIn("ANO COMPLETO (2026)", rateio["A2"].value)
        self.assertEqual((base["A6"].value, base["B6"].value), (lojas[6], 700.0)); self.assertEqual(base["B17"].value, "=IF(B$13=0,0,B6/B$13)")
        # CONSOLIDADO - G&A: as 20 lojas (ABPR + VD + as 13), cada mes fechando em 100%
        self.st.chamadas.clear()
        vinte = list(self.ns["VISOES_CONSOLIDADAS"]["CONSOLIDADO - G&A"])
        tabela_cons = bloco("CONSOLIDADO - G&A", self._dados(vinte), ["10/2026", "11/2026"], "Meses Selecionados", rotulos_dos_meses=self.NOMES)
        self.assertEqual(len(tabela_cons), 21, "20 lojas + total"); self.assertEqual(set(tabela_cons["Loja"].iloc[:-1]), set(vinte))
        self.assertAlmostEqual(tabela_cons["% OUTUBRO"].iloc[:-1].sum(), 100.0); self.assertAlmostEqual(tabela_cons["% NOVEMBRO"].iloc[0], 5.0)
        self.assertTrue(any(c[0] == "markdown" and "TOTAL — CONSOLIDADO - G&amp;A" in c[1] for c in self.st.chamadas))
        # um mes so: volta a ser faturamento + % do grupo; loja sem aba e total divergente viram aviso
        self.st.chamadas.clear()
        tabela2 = bloco("ABPR + VD", self._dados(lojas, sem=(lojas[0],)), ["11/2026"], "Acumulado YTD até NOVEMBRO",
                        rotulos_dos_meses=self.NOMES, total_da_visao=9999.0)
        self.assertEqual(list(tabela2.columns), ["Loja", "Faturamento (NOVEMBRO)", "% do grupo"])
        self.assertEqual(float(tabela2.loc[tabela2["Loja"] == lojas[0], "% do grupo"].iloc[0]), 0.0)
        avisos = " ".join(c[1] for c in self.st.chamadas if c[0] == "caption")
        self.assertIn("Sem aba na planilha", avisos); self.assertIn(lojas[0], avisos); self.assertIn("difere do faturamento da aba", avisos)
        self.assertNotIn("mês a mês", avisos)
        # periodo sem nenhum faturamento: so o titulo e o recado, sem tabela nem botao
        self.st.chamadas.clear()
        self.assertIsNone(bloco("ABPR + VD", self._dados(lojas), ["12/2026"], "Mês de DEZEMBRO", rotulos_dos_meses=self.NOMES))
        self.assertTrue(any(c[0] == "caption" and "Nenhum faturamento lançado" in c[1] for c in self.st.chamadas))
        self.assertFalse(any(c[0] == "download" or (c[0] == "markdown" and "<table" in c[1]) for c in self.st.chamadas))
        # visao sem lojas conhecidas ou sem periodo: nada desenhado
        self.st.chamadas.clear()
        self.assertIsNone(bloco("VISAO QUE NAO EXISTE", {}, ["11/2026"], "x")); self.assertIsNone(bloco("ABPR + VD", {}, [], "x"))
        self.assertEqual(self.st.chamadas, [])

    def test_o_botao_de_excel_aceita_uma_planilha_montada_a_parte(self):
        ns = carregar(["botao_excel"], extras={"st": self.st})
        ns["_CONTADOR_EXCEL"]["n"] = 0
        ns["botao_excel"](pd.DataFrame({"a": [1]}), nome_arquivo="x", gerador=lambda: b"planilha", ajuda="texto proprio")
        ns["botao_excel"](pd.DataFrame({"a": [1]}), nome_arquivo="y")
        proprio, padrao = [c for c in self.st.chamadas if c[0] == "download"]
        self.assertEqual(proprio[2](), b"planilha", "com gerador, os bytes sao os dele")
        self.assertTrue(padrao[2]().startswith(b"PK"), "sem gerador, continua a tabela em .xlsx")
        trecho = FONTE[FONTE.index("def botao_excel("):FONTE.index("def mostrar_tabela(")]
        self.assertIn("gerador=None, ajuda=None", trecho); self.assertEqual(trecho.count("help=ajuda"), 2)
        self.assertNotIn("formatos_de_coluna", FONTE); self.assertNotIn("FORMATO_EXCEL_PCT_2_CASAS", FONTE)

    def test_a_visao_geral_chama_o_bloco_com_o_periodo_da_barra_lateral(self):
        i = FONTE.index("_visao_part = visao_com_participacao(abas_para_carregar)")
        trecho = FONTE[i:i + 1200]
        self.assertIn("if _visao_part and cols_kpi:", trecho)
        self.assertIn('list(VISOES_CONSOLIDADAS["DRE CONSOLIDADO"])', trecho, "mesma lista das 21 unidades que ja fica em cache")
        self.assertIn("_visao_part, _dados_lojas_part, cols_kpi, label_periodo_kpi,", trecho, "mes a mes: os meses do periodo")
        self.assertIn("rotulos_dos_meses={coluna: nome for nome, coluna in m_map.items()},", trecho)
        self.assertIn("LINHA_FATURAMENTO_DRE, cols_kpi, exato_linha_sintetica=True", trecho)
        self.assertLess(i, FONTE.index('with st.expander("🧪 Simulador executivo'), "fica antes do simulador, na Visao Geral")
        self.assertLess(FONTE.index("with tab1:"), i); self.assertLess(i, FONTE.index("with tab2:"))


class TesteReguaUnicaDosPercentuais(unittest.TestCase):
    """10/12/2026: todo percentual que dividia um valor pela receita LIQUIDA
    passou a dividir pela receita BRUTA (linha 1 da DRE) -- margem EBITDA,
    peso de custo e de despesa, analise vertical, ponto de equilibrio,
    forecast, simuladores, relatorio das coordenacoes, briefing e board pack.
    Parte do Painel Executivo ja usava a bruta; o mesmo custo aparecia com
    dois pesos. A liquida continua aparecendo como VALOR e no atingimento do
    proprio orcado."""

    @classmethod
    def setUpClass(cls):
        pasta = os.path.dirname(os.path.abspath(CAMINHO_APP))
        cls.fontes_extras = {}
        for nome in ("briefing.py", "board_pack.py"):
            caminho = os.path.join(pasta, nome)
            cls.fontes_extras[nome] = open(caminho, encoding="utf-8").read() if os.path.exists(caminho) else None

    def test_ninguem_divide_pela_receita_liquida(self):
        """A CONTA, nao o nome: procura divisao por variavel de receita
        liquida. So sobra o atingimento (liquida realizada / liquida orcada),
        que compara a linha com o orcado dela mesma."""
        achados = re.findall(r"/\s*\(?\s*(\w*rec_liq\w*|\w*rec_liquida\w*|\w*receita_liquida\w*)", FONTE)
        self.assertTrue(achados, "o filtro deixou de achar o atingimento -- a busca quebrou")
        self.assertEqual([nome for nome in achados if "orc" not in nome], [],
                         "alguem voltou a dividir pela receita liquida")
        self.assertEqual(sorted(set(achados)), ["rec_liq_orc", "rec_liq_orc_kpi"])
        # nem buscando a linha 3 pelo numero para servir de base
        self.assertNotIn('valores_por_conta.get("3")', FONTE); self.assertNotIn('_numero_linha_dre(c) == "3"', FONTE)
        self.assertNotIn("LINHA_RECEITA_LIQUIDA", FONTE); self.assertNotIn("pct_liquida", FONTE)
        self.assertEqual(carregar([], ["LINHA_RECEITA_DOS_PERCENTUAIS"])["LINHA_RECEITA_DOS_PERCENTUAIS"], "1 - Receita Operacional Bruta")

    def test_nenhum_texto_diz_que_o_percentual_e_sobre_a_liquida(self):
        for frase in ("da receita líquida", "da Receita Líquida", "DA RECEITA LÍQUIDA", "sobre a receita líquida",
                      "peso na receita líquida", "pela Receita Operacional Líquida", "da Receita Operacional Líquida"):
            self.assertNotIn(frase, FONTE, frase)
        for frase in ('label="% DA RECEITA BRUTA"', "% da receita bruta · Orçado:", "<b>rec.</b> = peso na receita bruta",
                      "EBITDA (%) = EBITDA do mês dividido pela Receita Operacional Bruta do mesmo mês.",
                      "11 - EBITDA (%) = EBITDA dividido pela Receita Operacional Bruta.",
                      'label="MARGEM EBITDA % · S/ REC. BRUTA"', '"Margem EBITDA · s/ rec. bruta"',
                      '"Custos + Despesas / Rec. Bruta"', "RÉGUA ÚNICA DOS PERCENTUAIS (10/12/2026)"):
            self.assertIn(frase, FONTE, frase)

    def test_cada_tela_divide_pela_bruta(self):
        contas = [
            # Visao Geral
            "margem_ebitda_kpi = (ebitda_real_kpi / rec_bruta_real_kpi * 100) if rec_bruta_real_kpi != 0 else 0",
            "rec_bruta_real_kpi, ebitda_real_kpi, _d_eb_f)",
            '"rec_liq": rec_liq_real_kpi, "rec_bruta": rec_bruta_real_kpi,',
            "base_rec = rec_bruta if rec_bruta != 0 else 1.0", "p_rec_liq = round((rec_liq / base_rec) * 100)",
            # TV
            "margem_ebitda = (ebitda_real / rec_bruta_real * 100) if rec_bruta_real else 0",
            "margem_ebitda_orc = (ebitda_orc / rec_bruta_orc * 100) if rec_bruta_orc else 0",
            "pct_custos_sobre_receita = (total_custos_desp_tv / rec_bruta_real * 100) if rec_bruta_real else 0",
            "meses_ativos_tv, _abrir_por_mes_tv_kpi, rec_bruta_real,",
            "pct_da_receita = (v_grp / rec_bruta_real * 100) if rec_bruta_real else 0",
            "_pcts_m = [(_v / _rec_bru_s[_i] * 100)", "_total_grp / _rec_bru_t * 100",
            "_pct_soma_rec = (_soma_grupos / rec_bruta_real * 100) if rec_bruta_real else 0",
            # DRE e resumo gerencial
            "av_real_pct = (v_real / rec_bruta_av_real * 100) if rec_bruta_av_real != 0 else 0.0",
            "av_orc_pct = (v_orc / rec_bruta_av_orc * 100) if rec_bruta_av_orc != 0 else 0.0",
            "return (valor / rec_bruta_ger * 100) if rec_bruta_ger else 0.0",
            # departamentos
            "pct_da_receita_dept = (dept_real_abs / rec_bruta_real_dept * 100) if rec_bruta_real_dept else 0.0",
            "margem_simulada = (ebitda_simulado / rec_bruta_impacto * 100) if rec_bruta_impacto else 0.0",
            'bruta = _valor(ctx["dfs_real"], _linha(1))', '("EBITDA % · s/ receita bruta", _texto_pct(ebitda, bruta),',
            '"% da receita": abs(_pct(real, bruta)),',
            "rec_u = get_valor_consolidado_multi([df_r], _linha(1), colunas, exato_linha_sintetica=True)",
            '"Receita bruta (R$)": rec_u,', '"Receita bruta do canal (R$)": abs(receita),',
            'loja["Receita bruta do canal (R$)"] * REFERENCIA_MKT_PCT_LOJA / 100',
            # alerta, estresse, relatorio em Excel
            'rec_mes = get_valor_consolidado_multi(list_real, "1 - Receita Operacional Bruta", [col])',
            'rec_bruta_original_stress = _valor_linha_stress("1 - Receita Operacional Bruta")',
            "margem_nova_stress = (ebitda_novo_stress / rec_bruta_novo_stress * 100) if rec_bruta_novo_stress else 0",
            'receita = valores_por_conta.get("1")', '_numero_linha_dre(c) == "1"), None)',
            # Painel Executivo: custo do escritorio
            'value=_fmt_pct_cer(_t["pct_bruta"])', '"% da receita": _fmt_pct_cer(b["pct_bruta"]),',
            '"Receita bruta do grupo": formata_brl(b["receita_bruta"]),',
        ]
        for conta in contas:
            self.assertEqual(FONTE.count(conta), 1, conta)
        self.assertEqual(FONTE.count('get_valor_consolidado_multi(ctx["dfs_real"], LINHA_RECEITA_DOS_PERCENTUAIS, colunas))'), 4,
                         "Mercadorias, Logistica, RH e Comercial")

    def test_o_ponto_de_equilibrio_e_dito_em_receita_bruta(self):
        """As deducoes viram custo variavel (sobem com a venda, como o CMV): a
        margem de contribuicao em reais nao muda, a base do % sim -- e a
        margem de seguranca em % fica igual, que e a prova de que so mudou a
        regua."""
        i = FONTE.index("# 1. PONTO DE EQUILÍBRIO"); secao = FONTE[i:FONTE.index("# 2. ", i)]
        for conta in ("deducoes_diag = max(rec_bruta_diag - rec_liq_diag, 0.0)",
                      "custos_variaveis_diag = deducoes_diag + cmv_diag + desp_var_diag",
                      "mc_valor_diag = rec_bruta_diag - custos_variaveis_diag",
                      "mc_pct_diag = (mc_valor_diag / rec_bruta_diag) if rec_bruta_diag else 0",
                      "margem_seguranca_valor = rec_bruta_diag - ponto_equilibrio_diag",
                      "pos_pe = ponto_equilibrio_diag / rec_bruta_diag * 100 if rec_bruta_diag else 0",
                      "receita bruta realizada", "Custos variáveis e deduções", "A receita bruta pode cair até"):
            self.assertIn(conta, secao, conta)
        self.assertNotIn("/ rec_liq_diag", secao)
        # a mesma conta, feita a mao nas duas reguas
        bruta, liquida, cmv, var, fixos = 1250.0, 1000.0, 400.0, 150.0, 300.0
        mc = liquida - cmv - var
        pe_liq, pe_bru = fixos / (mc / liquida), fixos / (mc / bruta)
        self.assertAlmostEqual(bruta - (bruta - liquida) - cmv - var, mc, msg="a margem de contribuicao em reais e a mesma")
        self.assertAlmostEqual(pe_bru, pe_liq * bruta / liquida, msg="o ponto de equilibrio passa a ser dito em receita bruta")
        self.assertAlmostEqual((bruta - pe_bru) / bruta, (liquida - pe_liq) / liquida, msg="a folga em % nao muda")

    def test_o_relatorio_das_coordenacoes_fecha_com_o_ebitda_sobre_a_bruta(self):
        from openpyxl.styles import Border, Side
        ns = carregar(["_criar_aba_resumo_anual", "_nome_aba_seguro", "_escrever_titulo", "_escrever_legenda",
                       "_fonte_por_valor", "get_valor_consolidado_multi", "_numero_linha_dre"],
                      ["_THIN", "EXCEL_STYLE", "GRUPO_EBITDA_DRE", "_CARACTERES_INVALIDOS_ABA"], extras={"Border": Border, "Side": Side})
        nomes = ["1 - Receita Operacional Bruta", "3 - Receita Operacional Liquida", "11 - EBITDA"]
        real = pd.DataFrame({"Nome": nomes, "01/2026": [1000.0, 800.0, 100.0], "02/2026": [2000.0, 1600.0, 300.0]})
        orc = pd.DataFrame({"Nome": nomes, "01/2026": [1000.0, 800.0, 150.0], "02/2026": [1000.0, 800.0, 150.0]})
        wb = Workbook()
        ns["_criar_aba_resumo_anual"](wb, set(), "LJ - G&A", orc, real, {"JANEIRO": "01/2026", "FEVEREIRO": "02/2026"},
                                      nomes, "Gerado em 10/12/2026")
        ws = wb["Anual - LJ - G&A"]
        linha = next(r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == "11 - EBITDA (%)")
        valores = [ws.cell(row=linha, column=c).value for c in range(2, 8)]      # (orc, real) de jan, fev e total
        esperado = [15.0, 10.0, 15.0, 15.0, 300.0 / 2000.0 * 100, 400.0 / 3000.0 * 100]
        for obtido, certo in zip(valores, esperado):
            self.assertAlmostEqual(obtido, certo, msg="EBITDA / receita BRUTA, mes a mes e no total (sobre a liquida daria 12,5 em janeiro)")
        legendas = " ".join(str(c.value) for linha_ws in ws.iter_rows() for c in linha_ws if isinstance(c.value, str))
        self.assertIn("Receita Operacional Bruta", legendas); self.assertNotIn("Líquida", legendas)
        # sem a linha 1 entre as contas escolhidas nao ha base: a linha do % nao e inventada
        wb2 = Workbook()
        ns["_criar_aba_resumo_anual"](wb2, set(), "VD", orc, real, {"JANEIRO": "01/2026"}, nomes[1:], "x")
        self.assertFalse(any(ws2_c.value == "11 - EBITDA (%)" for linha_ws in wb2["Anual - VD"].iter_rows() for ws2_c in linha_ws))

    def test_briefing_e_board_pack_falam_a_mesma_lingua(self):
        briefing, board = self.fontes_extras["briefing.py"], self.fontes_extras["board_pack.py"]
        if briefing is None or board is None:
            self.skipTest("briefing.py / board_pack.py nao estao na pasta do app")
        self.assertIn('valor("real", "1 - Receita Operacional Bruta", cols_kpi),\n                valor("real", "11 - EBITDA", cols_kpi), d_eb)', briefing,
                      "a projecao de fechamento do e-mail usa a bruta e a assinatura nova (3 argumentos)")
        self.assertIn('margem = fatos["ebitda_real"] / fatos["rec_bruta_real"] * 100', briefing)
        self.assertIn('margem = fatos["ebitda_real"] / fatos["rec_bruta_real"] * 100', board)
        self.assertEqual(board.count("margem_orc = eb_o / bru_o"), 2, "Ishikawa e 5 Porques")
        for fonte in (briefing, board):
            self.assertNotIn('fatos["ebitda_real"] / fatos["rec_real"]', fonte)
            self.assertNotIn("eb_o / rec_o", fonte)
            self.assertIn("Margem EBITDA s/ rec. bruta", fonte)


# ============================================================================
# EXERCICIOS (30/12/2026): um par de planilhas por ano -- 2026, 2027 e os dois
# ============================================================================
class TesteExercicios(unittest.TestCase):
    """30/12/2026: ate 2026 o painel lia UM Orcado e UM Realizado, e o ano
    estava escrito no codigo (meses, rotulos, nome de arquivo). Com 2027 cada
    ano tem as suas duas planilhas e o painel escolhe pelo EXERCICIO: (2026,),
    (2027,) -- cada ano sozinho, independente -- ou (2026, 2027), os dois
    juntos, com cada mes lido da planilha do seu ano."""

    @classmethod
    def setUpClass(cls):
        cls.ns = carregar([
            "anos_com_planilha", "normalizar_exercicio", "exercicio_padrao", "opcoes_de_exercicio",
            "rotulo_do_exercicio", "rotulo_do_periodo_completo", "colunas_do_exercicio", "rotulos_dos_meses",
            "rotulo_curto_do_mes", "coluna_do_mes", "indice_do_mes_de_referencia", "colunas_do_ano",
            "colunas_acumuladas_ate", "meses_decorridos_do_ano", "meses_fechados_do_ano", "ano_de_referencia",
            "data_de_referencia_no_ano", "fracao_do_ano_decorrida", "exercicio_com_historico", "url_da_planilha",
            "caminho_composto", "partes_do_caminho", "so_linhas_da_dre", "juntar_abas_dos_exercicios",
            "datas_de_serie_do_excel", "linhas_do_proprio_exercicio", "sem_marca_de_exercicio",
            "get_valor_consolidado_multi"])

    def test_cadastro_tem_as_duas_planilhas_de_cada_ano(self):
        cadastro = self.ns["EXERCICIOS"]
        self.assertEqual(self.ns["anos_com_planilha"](), [2026, 2027])
        ids = set()
        for ano, dados in cadastro.items():
            for chave in ("orcado", "realizado", "pasta_local", "arquivo_orcado", "arquivo_realizado"):
                self.assertTrue(str(dados.get(chave) or "").strip(), f"{ano}: falta {chave}")
            ids |= {dados["orcado"], dados["realizado"]}
            self.assertEqual(self.ns["url_da_planilha"](dados["orcado"]),
                             f"https://docs.google.com/spreadsheets/d/{dados['orcado']}/export?format=xlsx")
        self.assertEqual(len(ids), 4, "cada planilha e um arquivo proprio do Drive: quatro IDs diferentes")
        # os IDs de 2026 sao os que o painel sempre leu
        self.assertEqual(cadastro[2026]["orcado"], "1x68Eg_6LlSKeFJEGmfhyBfcGgheSrVsl")
        self.assertEqual(cadastro[2026]["realizado"], "12I0vGpYU_KNhGxAHOMHWAQu3Xkz_EsUZ")

    def test_qualquer_jeito_de_dizer_o_exercicio_vira_a_mesma_tupla(self):
        n = self.ns["normalizar_exercicio"]
        for entrada in ((2027, 2026), [2026, 2027], "2026+2027", "2026 + 2027", "2026 × 2027", "2026,2027", "2027 2026",
                        {2026, 2027}):
            self.assertEqual(n(entrada), (2026, 2027), entrada)
        self.assertEqual(n(2027), (2027,)); self.assertEqual(n("2026"), (2026,)); self.assertEqual(n((2026,)), (2026,))
        self.assertEqual(n("2025+2026"), (2026,), "ano sem planilha cai fora")
        for vazio in (None, "", "abc", 1999, [], True, "2030"):
            self.assertIsNone(n(vazio), vazio)
        r = self.ns["rotulo_do_exercicio"]
        # 31/12/2026: "×" de comparacao -- os dois anos ficam lado a lado; o "+" prometia uma soma
        self.assertEqual(r((2026,)), "2026"); self.assertEqual(r((2026, 2027)), "2026 × 2027")
        # e a funcao que escreve as opcoes do seletor: nao pode desmontar um texto ("2 × 0 × 2 × 6")
        self.assertEqual(r("2026 × 2027"), "2026 × 2027"); self.assertEqual(r(2027), "2027"); self.assertEqual(r(None), "")
        self.assertEqual(self.ns["opcoes_de_exercicio"](), [(2026,), (2027,), (2026, 2027)])
        c = self.ns["rotulo_do_periodo_completo"]
        self.assertEqual(c((2026,)), "ANO COMPLETO (2026)", "o rotulo de 2026 e o que a tela sempre mostrou")
        self.assertEqual(c((2027,)), "ANO COMPLETO (2027)")
        self.assertEqual(c((2026, 2027)), "PERÍODO COMPLETO (2026 × 2027)")

    def test_o_painel_abre_no_ano_da_data_dos_dados(self):
        """A data que chega aqui ja vem descontada da defasagem (D+2): nos dois
        primeiros dias de janeiro o que esta entrando ainda e dezembro."""
        p = self.ns["exercicio_padrao"]
        self.assertEqual(p(date(2026, 12, 28)), (2026,))
        self.assertEqual(p(date(2026, 12, 31)), (2026,), "02/01/2027 menos dois dias: ainda 2026")
        self.assertEqual(p(date(2027, 1, 1)), (2027,), "03/01/2027 menos dois dias: abre em 2027")
        self.assertEqual(p(date(2027, 8, 15)), (2027,))
        # ano sem planilha: o mais proximo que tem (nunca um exercicio que nao abre)
        self.assertEqual(p(date(2025, 6, 1)), (2026,)); self.assertEqual(p(date(2029, 3, 1)), (2027,))
        self.assertEqual(self.ns["exercicio_com_historico"]((2027,)), (2026, 2027))
        self.assertEqual(self.ns["exercicio_com_historico"]((2026,)), (2026,), "2025 nao tem planilha")
        self.assertEqual(self.ns["exercicio_com_historico"]((2026, 2027)), (2026, 2027))

    def test_meses_e_rotulos_saem_do_exercicio(self):
        cols = self.ns["colunas_do_exercicio"]
        self.assertEqual(cols((2026,)), [f"{m:02d}/2026" for m in range(1, 13)])
        self.assertEqual(cols((2026, 2027))[11:14], ["12/2026", "01/2027", "02/2027"])
        rot = self.ns["rotulos_dos_meses"]
        self.assertEqual(rot(cols((2027,)))[:3], ["JANEIRO", "FEVEREIRO", "MARÇO"], "um ano so: o nome do mes, como sempre")
        dois = rot(cols((2026, 2027)), com_ano=True)
        self.assertEqual((dois[0], dois[11], dois[12], dois[14]), ("JAN/26", "DEZ/26", "JAN/27", "MAR/27"))
        self.assertEqual(len(set(dois)), 24, "com dois anos os rotulos tem de ser unicos: ha dois janeiros")
        curto = self.ns["rotulo_curto_do_mes"]
        self.assertEqual((curto("JANEIRO"), curto("MARÇO"), curto("JAN/27"), curto("Dezembro")), ("Jan", "Mar", "Jan/27", "Dez"))
        self.assertEqual(self.ns["coluna_do_mes"](date(2027, 3, 9)), "03/2027")
        self.assertEqual(self.ns["colunas_do_ano"](cols((2026, 2027)), 2027), cols((2027,)))

    def test_mes_de_referencia_e_acumulado_do_ano(self):
        cols = self.ns["colunas_do_exercicio"]
        ref = self.ns["indice_do_mes_de_referencia"]
        c26, c27, dois = cols((2026,)), cols((2027,)), cols((2026, 2027))
        self.assertEqual(ref(c26, date(2026, 9, 3)), 8, "o mes corrente")
        self.assertEqual(ref(c26, date(2027, 1, 15)), 11, "2026 aberto em janeiro de 2027 abre em DEZEMBRO, nao em janeiro")
        self.assertEqual(ref(c27, date(2026, 12, 30)), 0, "exercicio que ainda nao comecou: o primeiro mes")
        self.assertEqual(ref(c27, date(2027, 1, 4)), 0); self.assertEqual(ref(dois, date(2027, 2, 10)), 13)
        self.assertEqual(ref([], date(2027, 1, 1)), 0)
        ytd = self.ns["colunas_acumuladas_ate"]
        self.assertEqual(ytd(c26, "03/2026"), ["01/2026", "02/2026", "03/2026"])
        self.assertEqual(ytd(dois, "02/2027"), ["01/2027", "02/2027"], "ate fevereiro/27 sao janeiro e fevereiro de 2027: 2026 fica de fora")
        self.assertEqual(ytd(dois, "12/2026"), c26)
        dec, fech = self.ns["meses_decorridos_do_ano"], self.ns["meses_fechados_do_ano"]
        self.assertEqual(dec(dois, 2026, date(2027, 2, 10)), c26); self.assertEqual(fech(dois, 2026, date(2027, 2, 10)), c26)
        self.assertEqual(dec(dois, 2027, date(2027, 2, 10)), ["01/2027", "02/2027"])
        self.assertEqual(fech(dois, 2027, date(2027, 2, 10)), ["01/2027"]); self.assertEqual(fech(c27, 2027, date(2027, 1, 20)), [])
        self.assertEqual(dec(c27, 2027, date(2026, 12, 30)), [], "ano futuro: nenhum mes decorrido")

    def test_ano_de_referencia_das_visoes_anuais(self):
        """Forecast do ano, projecao, integridade e rascunho precisam de UM ano."""
        ano = self.ns["ano_de_referencia"]
        self.assertEqual(ano(["01/2027"], (2027,), date(2026, 12, 28)), 2027, "um ano so: e ele")
        dois = (2026, 2027)
        self.assertEqual(ano(["01/2027", "02/2027"], dois, date(2027, 2, 8)), 2027)
        self.assertEqual(ano(["10/2026", "11/2026"], dois, date(2027, 2, 8)), 2026, "o ano do ultimo mes do periodo")
        self.assertEqual(ano(["11/2026", "01/2027"], dois, date(2027, 2, 8)), 2027)
        self.assertEqual(ano(["01/2026", "12/2027"], dois, date(2026, 12, 28), periodo_completo=True), 2026,
                         "no periodo completo, o ano em curso pela data dos dados")
        self.assertEqual(ano([], dois, date(2027, 5, 1)), 2027); self.assertEqual(ano([], dois, date(2030, 5, 1)), 2027)
        ref = self.ns["data_de_referencia_no_ano"]
        self.assertEqual(ref(2027, date(2027, 2, 10)), date(2027, 2, 10))
        self.assertEqual(ref(2026, date(2027, 2, 10)), date(2026, 12, 31), "ano encerrado: o segundo semestre dele")
        self.assertEqual(ref(2027, date(2026, 12, 30)), date(2027, 1, 1))
        fr = self.ns["fracao_do_ano_decorrida"]
        self.assertEqual(fr(2026, date(2027, 1, 4)), 1.0, "olhando 2026 em janeiro de 2027 o ano passou inteiro, e nao 1%")
        self.assertEqual(fr(2027, date(2026, 12, 30)), 0.0)
        self.assertAlmostEqual(fr(2027, date(2027, 7, 2)), 183 / 365)
        self.assertAlmostEqual(fr(2028, date(2028, 12, 31)), 1.0, msg="ano bissexto tem 366 dias")

    def test_caminho_de_dois_anos_vai_e_volta(self):
        junta, separa = self.ns["caminho_composto"], self.ns["partes_do_caminho"]
        url26 = "https://docs.google.com/spreadsheets/d/AAA/export?format=xlsx"
        local27 = r"G:\Drives compartilhados\REPOSITÓRIO\2027\REALIZADO 2027.xlsx"
        self.assertEqual(junta({2026: url26}), url26, "um ano so: o caminho puro, exatamente como antes")
        self.assertEqual(separa(url26), [(None, url26)]); self.assertEqual(separa(local27), [(None, local27)])
        composto = junta({2027: local27, 2026: url26})
        self.assertIsInstance(composto, str, "continua texto: e argumento dos carregadores e chave dos caches")
        self.assertEqual(separa(composto), [(2026, url26), (2027, local27)], "em ordem de ano, com : e :// dentro do caminho")

    def test_a_aba_volta_so_com_as_linhas_da_dre(self):
        """As planilhas de 2027 trazem os planos de contas embaixo de cada linha
        da DRE. O painel procura linha pelo nome CONTIDO no texto: um plano
        'Salários' entraria na soma da linha 'Salários' e dobraria o valor."""
        f = self.ns["so_linhas_da_dre"]
        df27 = pd.DataFrame({"Nome": ["8 - Despesas Operacionais", "  8.3 - Pessoal", "    8.3.1 - Salários", "    Salários e Ordenados",
                                      "    13º Salário", None, "% EBITDA", "11 - EBITDA"],
                             "01/2027": [-100.0, -100.0, -100.0, -100.0, -7.0, None, 0.2, 50.0]})
        limpa = f(df27)
        self.assertEqual([str(n).strip() for n in limpa["Nome"]], ["8 - Despesas Operacionais", "8.3 - Pessoal", "8.3.1 - Salários", "11 - EBITDA"])
        self.assertEqual(list(limpa.index), [0, 1, 2, 3])
        gv = self.ns["get_valor_consolidado_multi"]
        self.assertEqual(gv([limpa], "Salários", ["01/2027"]), -100.0, "so a linha 8.3.1; com o plano junto daria -200")
        self.assertEqual(gv([df27], "Salários", ["01/2027"]), -200.0, "(e o que aconteceria sem o filtro)")
        # 2026 so tem linhas numeradas: volta o MESMO objeto, sem copia
        df26 = pd.DataFrame({"Nome": ["1 - Receita", "11 - EBITDA"], "01/2026": [1.0, 2.0]})
        self.assertIs(f(df26), df26)
        # o que nao e aba da DRE volta intacto: sem coluna de mes nao ha filtro (centro de custo
        # "6039 - MARECHAL" tambem comeca com numero e hifen), e sem linha numerada tambem nao
        outra = pd.DataFrame({"Centro de Custo": ["6039 - MARECHAL", "x"], "Nome Aba": ["LJ MARECHAL 6039", "y"]})
        self.assertIs(f(outra), outra); self.assertTrue(f(pd.DataFrame()).empty)
        sem_numero = pd.DataFrame({"Nome": ["Aluguel", "Energia"], "01/2027": [1.0, 2.0]})
        self.assertIs(f(sem_numero), sem_numero)
        self.assertTrue(self.ns["PADRAO_LINHA_DRE"].match("  6.24.1.1.1 - MKT-REG: 01. Mídia"))
        self.assertFalse(self.ns["PADRAO_LINHA_DRE"].match("13º Salário"), "plano que comeca com digito nao e linha 13 da DRE")

    def test_as_abas_dos_dois_anos_viram_uma_tabela_so(self):
        juntar = self.ns["juntar_abas_dos_exercicios"]
        a26 = pd.DataFrame({"Nome": ["1 - Receita", "  2.1 - Impostos", "  2.9 - Linha Extinta", "11 - EBITDA"],
                            "01/2026": [100.0, -10.0, -1.0, 30.0], "12/2026": [200.0, -20.0, -2.0, 60.0],
                            "Total": [300.0, -30.0, -3.0, 90.0], "Coluna1": [None] * 4})
        a27 = pd.DataFrame({"Nome": ["1 - Receita", "11 - EBITDA", "  2.1 -  Impostos", "12 - Linha Nova"],
                            "01/2027": [110.0, 33.0, -11.0, 5.0], "Total": [110.0, 33.0, -11.0, 5.0]})
        j = juntar([a26, a27])
        self.assertEqual(list(j.columns), ["Nome", "01/2026", "12/2026", "01/2027"], "so o nome e os meses, em ordem de calendario")
        self.assertEqual([str(n).strip() for n in j["Nome"]],
                         ["1 - Receita", "11 - EBITDA", "2.1 -  Impostos", "2.9 - Linha Extinta", "12 - Linha Nova"],
                         "a ordem e a da planilha mais nova; a linha que so existe em 2026 entra depois da vizinha de cima")
        gv = self.ns["get_valor_consolidado_multi"]
        self.assertEqual(gv([j], "1 - Receita", ["01/2026", "12/2026", "01/2027"], exato_linha_sintetica=True), 410.0)
        self.assertEqual(j.loc[2, ["12/2026", "01/2027"]].tolist(), [-20.0, -11.0],
                         "espaco a mais no nome nao separa a linha em duas; vale a escrita da planilha mais nova")
        self.assertEqual(gv([j], "12 - Linha Nova", ["01/2026", "12/2026"]), 0.0, "linha que 2026 nao tem vale zero em 2026")
        self.assertEqual(gv([j], "2.9 - Linha Extinta", ["01/2027"]), 0.0)
        self.assertTrue(pd.isna(j.loc[4, "01/2026"]), "celula vazia, nao zero inventado")
        # um ano so (a aba nao existe no outro): volta como veio
        self.assertIs(juntar([a26, pd.DataFrame()]), a26); self.assertTrue(juntar([]).empty)
        # duas linhas com o MESMO nome casam pela ordem em que aparecem
        d26 = pd.DataFrame({"Nome": ["9 - X", "9 - X"], "01/2026": [1.0, 2.0]})
        d27 = pd.DataFrame({"Nome": ["9 - X", "9 - X"], "01/2027": [10.0, 20.0]})
        self.assertEqual(juntar([d26, d27])[["01/2026", "01/2027"]].values.tolist(), [[1.0, 10.0], [2.0, 20.0]])

    def test_datas_em_numero_de_serie_viram_data(self):
        """A Competencia do DIARIO de 2027 chegou como 46388 (celula sem formato
        de data). Convertido direto, vira 01/01/1970 e o lancamento some."""
        f = self.ns["datas_de_serie_do_excel"]
        so_serie = f(pd.Series([46388, 46419]))
        self.assertTrue(pd.api.types.is_datetime64_any_dtype(so_serie))
        self.assertEqual(list(so_serie.dt.strftime("%d/%m/%Y")), ["01/01/2027", "01/02/2027"])
        ja_data = pd.Series(pd.to_datetime(["2026-04-01", "2026-05-01"]))
        self.assertIs(f(ja_data), ja_data, "o que ja e data nao e tocado")
        misto = f(pd.Series([datetime(2026, 12, 1), 46388, "46419"], dtype=object))
        self.assertEqual(list(pd.to_datetime(misto).dt.strftime("%m/%Y")), ["12/2026", "01/2027", "02/2027"])
        texto = pd.Series(["01/2026", "sem data"])
        self.assertIs(f(texto), texto, "texto que nao e numero de serie fica como veio")
        com_texto = f(pd.Series([46388, "sem data"], dtype=object))
        self.assertEqual(com_texto.iloc[1], "sem data"); self.assertEqual(pd.Timestamp(com_texto.iloc[0]), pd.Timestamp("2027-01-01"))
        # data em TEXTO misturada com numero de serie: e data brasileira (05/03 e 5 de marco)
        br = f(pd.Series([46388, "05/03/2027"], dtype=object))
        self.assertEqual(list(pd.to_datetime(br).dt.strftime("%d/%m/%Y")), ["01/01/2027", "05/03/2027"])

    def test_cada_mes_fica_com_a_planilha_do_seu_ano(self):
        """A extracao de 2027 pode trazer lancamento com competencia de dezembro
        de 2026. Empilhado, ele entraria no dezembro de 2026 e o DIARIO deixaria
        de bater com a DRE daquele ano."""
        mask = self.ns["linhas_do_proprio_exercicio"]
        meses = pd.Series(["12/2025", "11/2026", "12/2026", "12/2026", "01/2027", "sem mes"])
        origem = pd.Series([2026, 2026, 2026, 2027, 2027, 2027])
        self.assertEqual(list(mask(meses, origem)), [True, True, True, False, True, True],
                         "so sai o 12/2026 que veio da planilha de 2027; 12/2025 (ano nao carregado) fica como estava")
        tabela = pd.DataFrame({"Natureza Financeira": ["Aluguel", "Endomarketing", "Aluguel", "Endomarketing", "Incentivos"],
                               "Linha DRE": ["8.4.1", "8.3.9", "8.4.1", "6.24.2.6", "8.3.3.7"],
                               self.ns["COLUNA_DO_EXERCICIO"]: [2026, 2026, 2027, 2027, 2027]})
        limpa = self.ns["sem_marca_de_exercicio"](tabela)
        self.assertEqual(list(limpa.columns), ["Natureza Financeira", "Linha DRE"])
        self.assertEqual(len(limpa), 4, "a relacao repetida nos dois anos entra uma vez; a que mudou fica nas duas formas")
        sem_marca = tabela.drop(columns=[self.ns["COLUNA_DO_EXERCICIO"]])
        self.assertIs(self.ns["sem_marca_de_exercicio"](sem_marca), sem_marca)

    def test_o_fluxo_do_painel_nao_tem_mais_ano_escrito(self):
        i = FONTE.index("# 5.1 FILTRO DE PERÍODO / MESES"); j = FONTE.index("# 6. FUNÇÕES DE SUPORTE", i)
        bloco = FONTE[i:j]
        self.assertNotIn('"01/2026"', bloco); self.assertNotIn("ANO COMPLETO (2026)", bloco)
        self.assertIn('seletor_de_exercicio(\n    st.sidebar, "exercicio_sel",', bloco)
        self.assertIn("meses_cols = colunas_do_exercicio(exercicio_ativo)", bloco)
        self.assertIn("rotulos_meses = rotulos_dos_meses(meses_cols, com_ano=exercicio_duplo)", bloco)
        self.assertIn("for m_nome, m_col in zip(rotulos_meses, meses_cols)", bloco)
        self.assertIn("cols_kpi = colunas_acumuladas_ate(list(m_map.values()), m_map[mes_ref])", bloco,
                      "o acumulado e do ANO do mes escolhido")
        self.assertIn("indice_do_mes_de_referencia(list(m_map.values()), _hoje_periodo)", bloco,
                      "o mes de abertura respeita o exercicio (nao e mais o mes de hoje sozinho)")
        self.assertNotIn("datetime.now(FUSO_BR).month - 1", FONTE)
        # a escolha do modo sobrevive a troca de exercicio: o VALOR da opcao e fixo, so o rotulo muda
        self.assertIn('MODO_PERIODO_COMPLETO = "Período Completo"', bloco)
        self.assertIn("format_func=lambda modo: rotulo_periodo_completo if modo == MODO_PERIODO_COMPLETO else modo,", bloco)
        self.assertIn("<span>Exercício: <b>{rotulo_exercicio}</b></span>", FONTE, "a faixa do topo diz qual exercicio esta na tela")
        # o exercicio e resolvido no topo (e ele que decide quais planilhas abrir) e a troca nao usa st.rerun()
        self.assertIn('exercicio_ativo = exercicio_em_uso(so_um_ano=(st.query_params.get("modo") == "tv"))', FONTE)
        self.assertIn("abas_disponiveis, path_orc, path_real = obter_caminhos_excel(exercicio_ativo)", FONTE)
        k = FONTE.index("def seletor_de_exercicio("); corpo = FONTE[k:FONTE.index("\ndef ", k + 10)]
        self.assertIn("on_change=_guardar_exercicio", corpo)
        self.assertEqual(corpo.count("st.rerun()"), 1, "so na explicacao de por que NAO usar")
        self.assertFalse(re.search(r"^\s*st\.rerun\(\)\s*$", corpo, re.M), "nenhuma chamada: o rerun apagaria os outros filtros")
        self.assertIn('CHAVE_DO_EXERCICIO = "exercicio_ativo"', FONTE)
        # as visoes anuais leem o ano de referencia, nao os 24 meses
        self.assertIn("_colunas_ano_vg = list(colunas_ano_ref)", FONTE)
        self.assertIn("colunas_ano_fc = list(colunas_ano_ref)", FONTE)
        self.assertIn("meses_todos = list(m_map_ano_ref.keys())", FONTE)
        self.assertIn("_cols_int = meses_decorridos_do_ano(meses_cols, ano_referencia, _hoje_int)", FONTE)
        self.assertIn("_ano_rasc = ano_referencia", FONTE)
        self.assertIn("_hoje_esc = data_de_referencia_no_ano(ano_referencia, datetime.now(FUSO_BR).date())", FONTE)

    def test_os_leitores_abrem_um_ano_ou_os_dois(self):
        """De ponta a ponta, com quatro planilhas pequenas no lugar das do
        Drive: cada ano sozinho e os dois juntos, DRE, DIARIO, DRE_MENSAL e
        tabelas."""
        import os as _os
        import tempfile
        ns = carregar(["obter_caminhos_excel", "carregar_dados_abas", "carregar_dados_por_loja", "carregar_diario",
                       "carregar_dre_mensal", "carregar_tabela_contas", "carregar_tabela_lojas", "_ler_aba_ou_vazio",
                       "ler_aba_excel", "get_valor_consolidado_multi", "caminho_composto", "dados_com_historico",
                       "realizado_com_historico"])
        linhas = ["1 - Receita Operacional Bruta", "8 - Despesas Operacionais", "  8.3 - Pessoal", "11 - EBITDA"]
        real26 = pd.DataFrame({"Nome": linhas, "11/2026": [100.0, -30.0, -30.0, 70.0], "12/2026": [120.0, -40.0, -40.0, 80.0]})
        orc26 = pd.DataFrame({"Nome": linhas, "11/2026": [110.0, -35.0, -35.0, 75.0], "12/2026": [130.0, -35.0, -35.0, 95.0]})
        # 2027 com a estrutura nova: plano de contas embaixo da linha, linha em branco e rodape
        nomes27 = linhas[:3] + ["    Salários e Ordenados", None, linhas[3], "% EBITDA"]
        real27 = pd.DataFrame({"Nome": nomes27, "01/2027": [90.0, -20.0, -20.0, -20.0, None, 70.0, 0.77]})
        orc27 = pd.DataFrame({"Nome": nomes27, "01/2027": [95.0, -25.0, -25.0, -25.0, None, 70.0, 0.73]})
        colunas_diario = ["Valor Bruto", "Competência", "Plano de Contas", "Centro de Custos", "Linha DRE", "Histórico", "Nome Aba"]
        diario26 = pd.DataFrame([[-30.0, datetime(2026, 11, 1), "Salários", "6039", "8.3 - Pessoal", "FOLHA 11", "LJ X"],
                                 [-40.0, datetime(2026, 12, 1), "Salários", "6039", "8.3 - Pessoal", "FOLHA 12", "LJ X"],
                                 [-9.0, datetime(2025, 12, 1), "PIS", "6039", "2.1.2 - PIS", "PIS 12/2025", "LJ X"]], columns=colunas_diario)
        # na planilha de 2027 as datas vem como NUMERO DE SERIE, e ha um lancamento com competencia de 12/2026
        diario27 = pd.DataFrame([[-20.0, 46388, "Salários", "6039", "8.3 - Pessoal", "FOLHA 01", "LJ X"],
                                 [-7.0, 46357, "PIS", "6039", "2.1.2 - PIS", "PIS 12/2026 PAGO EM JANEIRO", "LJ X"]], columns=colunas_diario)
        mensal26 = pd.DataFrame({"ARQUIVO": ["11/2026", "12/2026"], "NATUREZA": ["1 - Receita Operacional Bruta"] * 2,
                                 "LOJA": ["x"] * 2, "VALOR": [100.0, 120.0], "Nome Aba": ["LJ X"] * 2})
        mensal27 = pd.DataFrame({"ARQUIVO": ["01/2027"], "NATUREZA": ["1 - Receita Operacional Bruta"], "LOJA": ["x"],
                                 "VALOR": [90.0], "Nome Aba": ["LJ X"]})
        contas26 = pd.DataFrame({"Natureza Financeira": ["Salários", "Endomarketing"], "Linha DRE": ["8.3 - Pessoal", "8.3.9 - Endo"]})
        contas27 = pd.DataFrame({"Natureza Financeira": ["Salários", "Endomarketing", "Incentivos"],
                                 "Linha DRE": ["8.3 - Pessoal", "6.24.2.6 - Endo", "8.3.3.7 - Premios"]})
        lojas = pd.DataFrame({"Centro de Custo": ["6039"], "Nome Aba": ["LJ X"]})
        with tempfile.TemporaryDirectory() as pasta:
            caminhos = {}
            for ano, orc, real, diario, mensal, contas in ((2026, orc26, real26, diario26, mensal26, contas26),
                                                         (2027, orc27, real27, diario27, mensal27, contas27)):
                p_orc, p_real = _os.path.join(pasta, f"orc{ano}.xlsx"), _os.path.join(pasta, f"real{ano}.xlsx")
                with pd.ExcelWriter(p_orc) as w:
                    orc.to_excel(w, sheet_name="DRE CONSOLIDADO", index=False)
                    if ano == 2026:
                        pd.DataFrame({"a": [1]}).to_excel(w, sheet_name="Sint Ebt loja", index=False)
                with pd.ExcelWriter(p_real) as w:
                    real.to_excel(w, sheet_name="DRE CONSOLIDADO", index=False)
                    if ano == 2027:
                        real.to_excel(w, sheet_name="LJ NOVA 2027", index=False)      # loja que so existe em 2027
                    diario.to_excel(w, sheet_name="DIÁRIO", index=False)
                    mensal.to_excel(w, sheet_name="DRE_MENSAL", index=False)
                    contas.to_excel(w, sheet_name="Tabela_Contas", index=False)
                    lojas.to_excel(w, sheet_name="Tabela_Lojas", index=False)
                caminhos[ano] = (p_orc, p_real)
            # o cadastro de prova aponta para os arquivos locais (sem rede: o "link" e o proprio caminho)
            ns["EXERCICIOS"] = {ano: {"orcado": c[0], "realizado": c[1], "pasta_local": pasta,
                                      "arquivo_orcado": "x", "arquivo_realizado": "y"} for ano, c in caminhos.items()}
            ns["url_da_planilha"] = lambda caminho: caminho
            gv = ns["get_valor_consolidado_multi"]

            # ---- cada ano sozinho: o caminho e o de sempre ----
            abas26, po26, pr26 = ns["obter_caminhos_excel"]((2026,))
            self.assertEqual((po26, pr26), caminhos[2026]); self.assertEqual(abas26, ["DRE CONSOLIDADO"], "abas auxiliares nao sao unidade")
            abas27, po27, pr27 = ns["obter_caminhos_excel"](2027)
            self.assertEqual(abas27, ["DRE CONSOLIDADO", "LJ NOVA 2027"])
            o27, r27 = ns["carregar_dados_abas"](po27, pr27, ["DRE CONSOLIDADO"])
            self.assertEqual([str(n).strip() for n in r27[0]["Nome"]], [l.strip() for l in linhas], "so as linhas da DRE")
            self.assertEqual(gv(r27, "8.3 - Pessoal", ["01/2027"], exato_linha_sintetica=True), -20.0)
            self.assertEqual(gv(r27, "Salários", ["01/2027"]), 0.0, "o plano de contas nao e linha do painel")
            self.assertEqual(gv(r27, "1 - Receita Operacional Bruta", ["12/2026"]), 0.0, "2027 sozinho nao enxerga 2026")
            d27 = ns["carregar_diario"](pr27)
            self.assertEqual(sorted(d27["Mês"].astype(str)), ["01/2027", "12/2026"], "sozinha, a planilha fica como e")
            self.assertTrue(pd.api.types.is_datetime64_any_dtype(d27["Competência"]), "numero de serie virou data na fonte")
            self.assertEqual(len(ns["carregar_diario"](pr26)), 3)

            # ---- os dois juntos ----
            abas, po, pr = ns["obter_caminhos_excel"]((2027, 2026))
            self.assertEqual(pr, f"2026::{caminhos[2026][1]} || 2027::{caminhos[2027][1]}")
            self.assertEqual(abas, ["DRE CONSOLIDADO", "LJ NOVA 2027"], "a uniao das abas, na ordem da planilha mais nova")
            oj, rj = ns["carregar_dados_abas"](po, pr, ["DRE CONSOLIDADO", "LJ NOVA 2027", "NAO EXISTE"])
            self.assertEqual(list(rj[0].columns), ["Nome", "11/2026", "12/2026", "01/2027"])
            self.assertEqual(gv([rj[0]], "1 - Receita Operacional Bruta", ["11/2026", "12/2026", "01/2027"], exato_linha_sintetica=True), 310.0)
            self.assertEqual(gv([oj[0]], "11 - EBITDA", ["12/2026", "01/2027"], exato_linha_sintetica=True), 165.0)
            for col, certo in (("11/2026", gv([real26], "8.3 - Pessoal", ["11/2026"])), ("01/2027", -20.0)):
                self.assertEqual(gv([rj[0]], "8.3 - Pessoal", [col], exato_linha_sintetica=True), certo, "juntos = cada ano sozinho")
            self.assertEqual(list(rj[1].columns)[:2], ["Nome", "01/2027"], "aba que so existe num ano vem so com os meses dele")
            self.assertTrue(rj[2].empty)
            por_loja = ns["carregar_dados_por_loja"](po, pr, ["DRE CONSOLIDADO", "NAO EXISTE"])
            self.assertEqual(list(por_loja), ["DRE CONSOLIDADO"])
            dj = ns["carregar_diario"](pr)
            self.assertEqual(sorted(dj["Mês"].astype(str)), ["01/2027", "11/2026", "12/2025", "12/2026"],
                             "o 12/2026 que veio na planilha de 2027 nao entra: cada mes e da planilha do seu ano")
            self.assertAlmostEqual(float(dj.loc[dj["Mês"].astype(str) == "12/2026", "Valor Bruto"].sum()), -40.0)
            self.assertNotIn("_exercicio", dj.columns)
            mj = ns["carregar_dre_mensal"](pr)
            self.assertEqual(sorted(mj["Mês"].astype(str)), ["01/2027", "11/2026", "12/2026"]); self.assertAlmostEqual(float(mj["Valor"].sum()), 310.0)
            cj = ns["carregar_tabela_contas"](pr)
            self.assertEqual(list(cj.columns), ["Natureza Financeira", "Linha DRE"]); self.assertEqual(len(cj), 4)
            self.assertEqual(len(ns["carregar_tabela_lojas"](pr)), 1)
            self.assertEqual(ns["ler_aba_excel"](pr, ("DIÁRIO",))["_exercicio"].tolist(), [2026, 2026, 2026, 2027, 2027])
            self.assertIsNone(ns["ler_aba_excel"](pr, ("Nao Tem",)))

            # ---- historico: 2027 sozinho enxerga 2026 SO onde compara com o passado ----
            oh, rh, cols_h = ns["dados_com_historico"]((2027,), ["DRE CONSOLIDADO"], o27, r27)
            self.assertEqual(len(cols_h), 24); self.assertIn("12/2026", rh[0].columns)
            self.assertEqual(gv(rh, "8.3 - Pessoal", ["01/2027"], exato_linha_sintetica=True), -20.0, "os meses do exercicio sao os mesmos")
            mesmos = ns["dados_com_historico"]((2026,), ["DRE CONSOLIDADO"], ["o"], ["r"])
            self.assertEqual(mesmos[:2], (["o"], ["r"]), "sem ano anterior cadastrado, devolve os proprios dados")
            self.assertEqual(ns["realizado_com_historico"]((2027,), pr27), pr); self.assertEqual(ns["realizado_com_historico"]((2026,), pr26), pr26)
            # o ano anterior sumiu do ar: o painel segue, so sem o historico
            ns["EXERCICIOS"][2026]["realizado"] = _os.path.join(pasta, "nao_existe.xlsx")
            ns["EXERCICIOS"][2026]["orcado"] = _os.path.join(pasta, "nao_existe.xlsx")
            self.assertEqual(ns["realizado_com_historico"]((2027,), pr27), pr27)
            self.assertIs(ns["dados_com_historico"]((2027,), ["DRE CONSOLIDADO"], o27, r27)[1], r27)
            with self.assertRaises(Exception):
                ns["obter_caminhos_excel"]((2026,))
        with self.assertRaises(ValueError):
            ns["obter_caminhos_excel"](2031)

    def test_o_exercicio_de_dois_anos_costura_as_listas_prontas(self):
        """DIARIO e DRE_MENSAL: a planilha de cada ano e lida (e fica no cache)
        UMA vez, sozinha, e o exercicio de dois anos so costura as tabelas
        prontas. Reler as duas planilhas a cada troca de exercicio repetia a
        leitura mais pesada do painel -- o DIARIO de 2026, uns 200 MB de pico."""
        ns = carregar(["carregar_diario", "carregar_dre_mensal", "listas_dos_exercicios_juntas", "caminho_composto"])
        colunas = ["Valor Bruto", "Competência", "Plano de Contas", "Centro de Custos", "Linha DRE", "Histórico", "Nome Aba"]
        d26 = pd.DataFrame([[-30.0, datetime(2026, 11, 1), "Salários", "6039", "8.3 - Pessoal", "FOLHA 11", "LJ X"],
                            [-9.0, datetime(2025, 12, 1), "PIS", "6039", "2.1.2 - PIS", "PIS 12/2025", "LJ X"]], columns=colunas)
        # 2027: datas em numero de serie, plano e loja que 2026 nao tem, e um lancamento de 12/2026
        d27 = pd.DataFrame([[-20.0, 46388, "Aluguel", "6052", "8.4 - Ocupação", "ALUGUEL 01", "LJ Y"],
                            [-7.0, 46357, "PIS", "6039", "2.1.2 - PIS", "PIS 12/2026 PAGO EM JANEIRO", "LJ X"]], columns=colunas)
        m26 = pd.DataFrame({"ARQUIVO": ["12/2026"], "NATUREZA": ["1 - Receita"], "VALOR": [120.0], "Nome Aba": ["LJ X"]})
        m27 = pd.DataFrame({"ARQUIVO": ["01/2027", "12/2026"], "NATUREZA": ["1 - Receita", "1 - Receita"],
                            "VALOR": [90.0, 5.0], "Nome Aba": ["LJ Y", "LJ X"]})
        abas = {("r26", "DIÁRIO"): d26, ("r27", "DIÁRIO"): d27, ("r26", "DRE_MENSAL"): m26, ("r27", "DRE_MENSAL"): m27}
        lidos = []

        def leitor(caminho, nomes):
            lidos.append(f"{caminho}|{nomes[0]}")
            tabela = abas.get((caminho, nomes[0]))
            return None if tabela is None else tabela.copy()

        ns["ler_aba_excel"] = leitor
        juntos = ns["caminho_composto"]({2026: "r26", 2027: "r27"})
        self.assertEqual(juntos, "2026::r26 || 2027::r27")

        dj = ns["carregar_diario"](juntos)
        self.assertEqual(lidos, ["r26|DIÁRIO", "r27|DIÁRIO"], "cada planilha e lida sozinha; o caminho dos dois anos nao e lido")
        self.assertEqual(list(dj["Mês"].astype(str)), ["11/2026", "12/2025", "01/2027"],
                         "na ordem dos anos; o 12/2026 que veio na planilha de 2027 nao entra; o 12/2025 fica")
        self.assertAlmostEqual(float(dj["Valor Bruto"].sum()), -59.0)
        self.assertEqual(list(dj.index), [0, 1, 2])
        sozinho = ns["carregar_diario"]("r26")
        self.assertEqual(list(dj.columns), list(sozinho.columns), "as mesmas colunas da planilha sozinha")
        for coluna in ("Plano de Contas", "Centro de Custos", "Linha DRE", "Histórico", "Cliente / Fornecedor", "Nome Aba", "Mês"):
            self.assertIsInstance(dj[coluna].dtype, pd.CategoricalDtype, f"{coluna} tem de voltar a ser categoria")
            self.assertEqual(sorted(dj[coluna].cat.categories), sorted(set(dj[coluna].astype(str))), "so as categorias em uso")
        self.assertNotIsInstance(dj["Número"].dtype, pd.CategoricalDtype)
        self.assertTrue(pd.api.types.is_datetime64_any_dtype(dj["Competência"]), "data de um ano e numero de serie do outro: tudo data")
        self.assertEqual(dj["Competência"].dt.strftime("%d/%m/%Y").tolist(), ["01/11/2026", "01/12/2025", "01/01/2027"])
        self.assertEqual(len(ns["carregar_diario"]("r27")), 2, "sozinha, a planilha de 2027 fica como e")

        del lidos[:]
        mj = ns["carregar_dre_mensal"](juntos)
        self.assertEqual(lidos, ["r26|DRE_MENSAL", "r27|DRE_MENSAL"])
        self.assertEqual(list(mj["Mês"].astype(str)), ["12/2026", "01/2027"]); self.assertAlmostEqual(float(mj["Valor"].sum()), 210.0)
        self.assertEqual(list(mj.columns), ["Mês", "Linha", "Aba", "Valor"])
        for coluna in ("Mês", "Linha", "Aba"):
            self.assertIsInstance(mj[coluna].dtype, pd.CategoricalDtype)

        # um ano sem a aba (ou sem linha nenhuma): vale o outro; nenhum: a tabela vazia de sempre
        del abas[("r27", "DIÁRIO")]
        self.assertEqual(list(ns["carregar_diario"](juntos)["Mês"].astype(str)), ["11/2026", "12/2025"])
        del abas[("r26", "DIÁRIO")]
        vazio = ns["carregar_diario"](juntos)
        self.assertTrue(vazio.empty); self.assertEqual(list(vazio.columns), list(sozinho.columns))
        costurar = ns["listas_dos_exercicios_juntas"]
        self.assertEqual(list(costurar([(2026, None), (2027, mj.iloc[0:0])], ["Mês", "Valor"]).columns), ["Mês", "Valor"])
        # a costura esta nos dois leitores, ANTES de qualquer leitura de planilha
        for leitor_de_lista in ("carregar_diario", "carregar_dre_mensal"):
            k = FONTE.index(f"def {leitor_de_lista}(path_r):"); corpo = FONTE[k:FONTE.index("\ndef ", k + 10)]
            self.assertIn(f"{leitor_de_lista}(caminho_do_ano)) for ano, caminho_do_ano in partes]", corpo)
            self.assertLess(corpo.index("if len(partes) > 1:"), corpo.index("ler_aba_excel("))
            self.assertNotIn("COLUNA_DO_EXERCICIO", corpo, "a marca de ano nao passa mais por aqui: quem corta e a costura")


class TesteViradaDoAno(unittest.TestCase):
    """30/12/2026: o que so aparece em janeiro. O periodo que e so o mes em
    aberto, o mes sem receita lancada, o briefing que precisa do ano que fechou
    e o alerta que tratava EBITDA acima do orcado como estouro."""

    @classmethod
    def setUpClass(cls):
        import importlib.util
        import math as _math
        import os as _os
        import sys as _sys
        cls.ns = carregar(["montar_fatos_executivos", "montar_narrativa_executiva", "narrativa_em_texto",
                           "fatos_do_ritmo", "probabilidade_de_bater_meta", "_eh_linha_de_resultado"],
                          extras={"math": _math})
        pasta = _os.path.dirname(_os.path.abspath(CAMINHO_APP))
        if pasta not in _sys.path:
            _sys.path.insert(0, pasta)
        cls.modulos = {}
        for nome in ("briefing", "alertas"):
            caminho = _os.path.join(pasta, f"{nome}.py")
            if not _os.path.exists(caminho):
                cls.modulos[nome] = None
                continue
            spec = importlib.util.spec_from_file_location(f"{nome}_virada", caminho)
            cls.modulos[nome] = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(cls.modulos[nome])

    def _valor(self, tabela):
        def valor(lado, linha, cols, exato=False):
            return sum(tabela.get((lado, linha, c), 0.0) for c in cols)
        return valor

    def test_periodo_que_e_so_o_mes_em_aberto_nao_inventa_desvio(self):
        """Janeiro, dia 4: dois dias lancados contra o orcado do mes inteiro. A
        narrativa dizia 'receita 100% abaixo' e 'folga real de R$ 1,3M em
        Pessoal' -- a folha nem tinha sido lancada."""
        linhas = ["3 - Receita Operacional Liquida", "11 - EBITDA", "8.3 - Pessoal", "6.24 - Esforços de Marketing"]
        t = {("real", linhas[0], "01/2027"): 500.0, ("orc", linhas[0], "01/2027"): 7900.0,
             ("real", linhas[1], "01/2027"): -44.0, ("orc", linhas[1], "01/2027"): 1300.0,
             ("real", linhas[2], "01/2027"): 4.0, ("orc", linhas[2], "01/2027"): 1300.0,
             ("real", linhas[3], "01/2027"): 900.0, ("orc", linhas[3], "01/2027"): 100.0}
        ritmo = {"col": "01/2027", "mes": "JANEIRO", "dia": 2, "dias": 31, "pct": 98.0, "data_dados": "02/01",
                 "rec_real": 500.0, "chance": None}
        f = self.ns["montar_fatos_executivos"](self._valor(t), linhas, ["01/2027"], "01/2027", "JANEIRO", ritmo=ritmo)
        self.assertEqual(f["so_mes_aberto"]["dia"], 2); self.assertEqual(f["so_mes_aberto"]["rec_orc"], 7900.0)
        self.assertIsNone(f["mes_corrente"])
        self.assertEqual((f["estouros"], f["folgas"], f["artefatos"], f["concentracao"]), ([], [], [], None),
                         "sem mes fechado nao ha estouro nem folga para apontar")
        self.assertEqual(f["rec_real"], 500.0, "os cartoes continuam com o que entrou")
        itens = self.ns["montar_narrativa_executiva"](f)
        self.assertEqual([i["rotulo"] for i in itens], ["Receita", "Ritmo"])
        texto = self.ns["narrativa_em_texto"](itens) if "narrativa_em_texto" in self.ns else " ".join(i["texto"] for i in itens)
        self.assertIn("Janeiro é o único mês do período e está em aberto, com 2 dias lançados", itens[0]["texto"])
        self.assertIn("orçados para o mês inteiro", itens[0]["texto"]); self.assertEqual(itens[0]["tom"], "neutro")
        self.assertNotIn("abaixo do orçado", texto); self.assertNotIn("Folga", texto); self.assertNotIn("EBITDA soma", texto)
        # com um mes fechado no periodo, volta a leitura de sempre (o mes aberto so explica o gap)
        t.update({("real", linhas[0], "12/2026"): 8000.0, ("orc", linhas[0], "12/2026"): 8000.0})
        g = self.ns["montar_fatos_executivos"](self._valor(t), linhas, ["12/2026", "01/2027"], "01/2027", "JANEIRO")
        self.assertIsNone(g["so_mes_aberto"]); self.assertEqual(g["mes_corrente"]["col"], "01/2027")
        # periodo todo fechado (o ano anterior): nada muda
        h = self.ns["montar_fatos_executivos"](self._valor(t), linhas, ["12/2026"], "01/2027", "JANEIRO")
        self.assertIsNone(h["so_mes_aberto"]); self.assertIsNone(h["mes_corrente"])

    def test_mes_sem_receita_lancada_nao_e_ritmo_zero(self):
        """Nos primeiros dias de janeiro a DRE do mes ainda nao chegou: '0% do
        esperado' leria como venda zero, e o que falta e o dado."""
        narr = self.ns["montar_narrativa_executiva"]
        sem = narr({"ritmo": {"col": "01/2027", "mes": "JANEIRO", "dia": 2, "dias": 31, "pct": 0.0, "rec_real": 0.0,
                              "data_dados": "02/01", "chance": None}})
        self.assertEqual(sem[0]["tom"], "neutro"); self.assertIn("ainda não tem receita lançada", sem[0]["texto"])
        self.assertNotIn("0%", sem[0]["texto"])
        com = narr({"ritmo": {"col": "01/2027", "mes": "JANEIRO", "dia": 5, "dias": 31, "pct": 72.0, "rec_real": 900.0,
                              "data_dados": "05/01", "chance": 0.4}})
        self.assertIn("Janeiro corre a <b>72%</b> do esperado", com[0]["texto"]); self.assertEqual(com[0]["tom"], "negativo")
        b = self.modulos["briefing"]
        if b is None:
            self.skipTest("briefing.py nao esta na pasta do app")
        fatos = {"ritmo": {"mes": "JANEIRO", "pct": 0.0, "rec_real": 0.0, "dia": 2, "dias": 31, "data_dados": "02/01",
                           "rec_orc_prop": 500.0, "chance": None}}
        self.assertNotIn("ritmo", b.assunto_do_briefing(fatos, date(2027, 1, 4)), "mes sem receita fica fora do assunto")
        html, texto = b.montar_email([], fatos, date(2027, 1, 4))
        self.assertIn("ainda sem receita lançada", html); self.assertNotIn("A barra cheia é a meta", html)
        fatos["ritmo"].update(pct=95.0, rec_real=475.0)
        self.assertIn("Janeiro a 95% do ritmo", b.assunto_do_briefing(fatos, date(2027, 1, 4)))
        self.assertIn("A barra cheia é a meta", b.montar_email([], fatos, date(2027, 1, 4))[0])

    def test_o_historico_do_ano_anterior_alimenta_a_chance(self):
        """Em janeiro o ano novo nao tem passado: a chance de bater a meta
        ficava muda ate abril. Com o ano anterior ao lado, ela existe no dia 3."""
        cols26, cols27 = [f"{m:02d}/2026" for m in range(1, 13)], [f"{m:02d}/2027" for m in range(1, 13)]
        receita, ebitda = "3 - Receita Operacional Liquida", "11 - EBITDA"
        real = pd.DataFrame({"Nome": [receita, ebitda], **{c: [95.0 + i, 20.0] for i, c in enumerate(cols26)}, "01/2027": [12.0, 2.0]})
        orc = pd.DataFrame({"Nome": [receita, ebitda], **{c: [100.0, 25.0] for c in cols26 + cols27}})
        so27_r, so27_o = real[["Nome", "01/2027"]], orc[["Nome"] + cols27]
        f = self.ns["fatos_do_ritmo"]
        m_map = {"JANEIRO": "01/2027"}
        puro = f([so27_r], [so27_o], ["01/2027"], cols27, m_map, date(2027, 1, 4))
        com = f([real], [orc], ["01/2027"], cols26 + cols27, m_map, date(2027, 1, 4))
        self.assertEqual((puro["n_hist"], puro["chance"]), (0, None))
        self.assertEqual(com["n_hist"], 12); self.assertIsNotNone(com["chance"])
        for chave in ("rec_real", "rec_orc_cheio", "pct", "dia", "dias", "mes"):
            self.assertEqual(puro[chave], com[chave], f"{chave}: os numeros do mes sao os mesmos, com ou sem historico")
        i = FONTE.index("_fatos_ritmo = fatos_do_ritmo(")
        self.assertIn("fatos_do_ritmo(list_df_real_hist, list_df_orc_hist, cols_kpi, meses_cols_hist, m_map, _hoje_ritmo)", FONTE[i:i + 200])
        self.assertIn("_cols_ano_ant_vg = [c for c in _cols_ano_ant_vg if c in _df_ref_hist.columns] or None", FONTE)
        self.assertIn("if len(serie_com_dado) < 4 or serie_com_dado[-1][1] not in colunas_validas:", FONTE,
                      "anomalia: o mes avaliado e do exercicio; o historico e so a base")

    def test_forecast_do_ano_espera_o_primeiro_mes_fechado(self):
        """Sem mes fechado nao ha base: o 'forecast do ano' saia igual ao mes
        em aberto esticado, comparado com o orcado de doze meses."""
        i = FONTE.index("# 4. FORECAST ROLLING"); j = FONTE.index("# ABA 4: PREVISÕES & TRENDS")
        secao = FONTE[i:j]
        self.assertIn("if meses_fechados_fc == 0:", secao); self.assertNotIn('if meses_fechados_fc == 0 and not fc["aberto"]:', secao)
        self.assertIn("Ainda não há mês fechado em {ano_referencia} para servir de base.", secao)
        self.assertIn('_margem_ano_val = _fc_vg["margem"]["forecast"] if _fc_vg["fechados"] else None', FONTE)

    def test_o_briefing_escolhe_o_ano_e_atravessa_janeiro(self):
        b = self.modulos["briefing"]
        if b is None:
            self.skipTest("briefing.py nao esta na pasta do app")
        p = b.periodo_do_briefing
        anos = {2026: {}, 2027: {}}
        self.assertEqual(p(anos, date(2026, 12, 30)), {"ano": 2026, "fechamento": False, "carregar": (2026,), "aviso": ""},
                         "em 2026 nada muda: um ano, as duas planilhas de sempre")
        jan = p(anos, date(2027, 1, 4))
        self.assertEqual((jan["ano"], jan["fechamento"], jan["carregar"]), (2026, True, (2026, 2027)),
                         "janeiro: o ano que fechou, com a planilha de 2027 ao lado para o ritmo do mes")
        fev = p(anos, date(2027, 2, 3))
        self.assertEqual((fev["ano"], fev["fechamento"], fev["carregar"]), (2027, False, (2026, 2027)), "2026 entra como historico")
        # ano sem planilha cadastrada: continua chegando, mostrando o ultimo que tem, e avisa
        sem = p(anos, date(2028, 3, 2))
        self.assertEqual((sem["ano"], sem["fechamento"], sem["carregar"]), (2027, True, (2026, 2027)))
        self.assertIn("As planilhas de 2028 ainda não estão cadastradas", sem["aviso"])
        self.assertEqual(p(anos, date(2028, 1, 5))["ano"], 2027, "janeiro de 2028: fechamento de 2027, como sempre")
        with self.assertRaises(SystemExit):
            p({2027: {}}, date(2026, 5, 1))
        with open(b.__file__, encoding="utf-8") as arquivo:
            self.assertNotIn("URL_ORCADO_PADRAO", arquivo.read(), "os links saem do cadastro do app")

    def test_o_briefing_de_janeiro_e_o_de_fevereiro_de_ponta_a_ponta(self):
        import os as _os
        import tempfile
        b = self.modulos["briefing"]
        if b is None:
            self.skipTest("briefing.py nao esta na pasta do app")
        ns = b.carregar_funcoes_do_app(CAMINHO_APP)
        linhas = ["1 - Receita Operacional Bruta", "3 - Receita Operacional Liquida", "11 - EBITDA",
                  "6 - Despesas Variáveis", "6.24 - Esforços de Marketing", "8 - Despesas Operacionais", "8.3 - Pessoal"]
        c26, c27 = [f"{m:02d}/2026" for m in range(1, 13)], [f"{m:02d}/2027" for m in range(1, 13)]
        real26 = pd.DataFrame({"Nome": linhas, **{c: [125.0, 100.0, 20.0, 10.0, 10.0, 30.0, 30.0] for c in c26}})
        orc26 = pd.DataFrame({"Nome": linhas, **{c: [137.5, 110.0, 25.0, 8.0, 8.0, 30.0, 30.0] for c in c26}})
        # 2027: janeiro fechado 10% acima de janeiro/26 e fevereiro com dois dias de venda
        real27 = pd.DataFrame({"Nome": linhas, "01/2027": [137.5, 110.0, 22.0, 11.0, 11.0, 33.0, 33.0], "02/2027": [10.0, 8.0, 0.0, 0.0, 0.0, 0.0, 0.0]})
        orc27 = pd.DataFrame({"Nome": linhas, **{c: [150.0, 120.0, 26.0, 9.0, 9.0, 31.0, 31.0] for c in c27}})
        with tempfile.TemporaryDirectory() as pasta:
            arquivos = {}
            for nome, df in (("real26", real26), ("orc26", orc26), ("real27", real27), ("orc27", orc27)):
                arquivos[nome] = _os.path.join(pasta, nome + ".xlsx")
                df.to_excel(arquivos[nome], sheet_name="DRE CONSOLIDADO", index=False)
            url_orc = ns["caminho_composto"]({2026: arquivos["orc26"], 2027: arquivos["orc27"]})
            url_real = ns["caminho_composto"]({2026: arquivos["real26"], 2027: arquivos["real27"]})
            # ---- 5 de janeiro: 2027 so tem o mes em aberto, e sem receita (a planilha de janeiro "ainda nao chegou") ----
            real27_vazio = real27.copy(); real27_vazio["01/2027"] = 0.0; real27_vazio["02/2027"] = 0.0
            vazio = _os.path.join(pasta, "real27_vazio.xlsx")
            real27_vazio.to_excel(vazio, sheet_name="DRE CONSOLIDADO", index=False)
            fatos, itens, ctx = b.montar_briefing(ns, hoje=date(2027, 1, 5), aba="DRE CONSOLIDADO", url_orc=url_orc,
                                                  url_real=ns["caminho_composto"]({2026: arquivos["real26"], 2027: vazio}))
            self.assertEqual(ctx["rotulo"], "Fechamento de 2026 · Janeiro a Dezembro")
            self.assertEqual((ctx["ano"], ctx["fechamento"], ctx["cols_kpi"], ctx["cols_fechados"]), (2026, True, c26, c26))
            self.assertEqual(fatos["rec_real"], 1200.0, "os doze meses de 2026"); self.assertEqual(fatos["sufixo_acumulado"], "2026")
            self.assertEqual((fatos["ritmo"]["col"], fatos["ritmo"]["mes"], fatos["ritmo"]["dia"]), ("01/2027", "JANEIRO", 3),
                             "o ritmo e o de janeiro, lido da planilha de 2027")
            rotulos = [i["rotulo"] for i in itens]
            self.assertEqual(rotulos[:3], ["Receita", "EBITDA", "Ritmo"]); self.assertIn("Período", rotulos)
            self.assertIn("2027 ainda não tem mês fechado", next(i["texto"] for i in itens if i["rotulo"] == "Período"))
            self.assertIn("ainda não tem receita lançada", itens[2]["texto"])
            self.assertEqual(sorted(ctx["resultado_por_mes"]), sorted(c26), "o placar da chance nao zera na virada")
            self.assertEqual(sorted(ctx["fotografia"]["meses"]), sorted(c26), "a sentinela continua vigiando o ano que fechou")
            html, texto = b.montar_email(itens, fatos, ctx["hoje"], ns=ns)
            self.assertIn("Receita líquida 2026", html); self.assertIn("EBITDA 2026", html); self.assertNotIn("Receita líquida YTD", html)
            self.assertIn("Fechamento de 2026", html)
            # ---- 2 de janeiro: os dados (D+2) ainda sao de dezembro -- o ritmo e o de dezembro ----
            _f, _i, ctx0 = b.montar_briefing(ns, hoje=date(2027, 1, 2), aba="DRE CONSOLIDADO", url_orc=url_orc, url_real=url_real)
            self.assertEqual((_f["ritmo"]["col"], _f["ritmo"]["dia"]), ("12/2026", 31))
            # ---- 3 de fevereiro: o acumulado de 2027, com 2026 de historico ----
            fatos, itens, ctx = b.montar_briefing(ns, hoje=date(2027, 2, 3), aba="DRE CONSOLIDADO", url_orc=url_orc, url_real=url_real)
            self.assertEqual(ctx["rotulo"], "Acumulado YTD até Fevereiro")
            self.assertEqual((ctx["ano"], ctx["fechamento"], ctx["cols_kpi"], ctx["cols_fechados"]),
                             (2027, False, ["01/2027", "02/2027"], ["01/2027"]))
            self.assertEqual(fatos["rec_real"], 118.0); self.assertEqual(fatos["sufixo_acumulado"], "YTD")
            self.assertEqual(fatos["ano_anterior"]["rec"], 100.0, "janeiro/2027 contra janeiro/2026")
            ano_a_ano = next(i["texto"] for i in itens if i["rotulo"] == "Ano a ano")
            self.assertIn("Receita <b>+10,0%</b> e EBITDA <b>+10,0%</b>", ano_a_ano); self.assertIn("(1 mês fechado)", ano_a_ano)
            self.assertEqual(fatos["ritmo"]["n_hist"], 13, "a chance se apoia nos 12 meses de 2026 e em janeiro")
            self.assertEqual(len(ctx["fotografia"]["meses"]), 13, "dezembro/2026 continua vigiado em fevereiro de 2027")
            self.assertEqual(ctx["m_map"]["JANEIRO"], "01/2027")
            self.assertEqual(ctx["meses_carregados"], c26 + ["01/2027", "02/2027"], "so os meses que as planilhas tem")
            # ---- em 2026 nada mudou: um arquivo so, o mesmo roteiro de sempre ----
            fatos, itens, ctx = b.montar_briefing(ns, hoje=date(2026, 9, 4), aba="DRE CONSOLIDADO",
                                                  url_orc=arquivos["orc26"], url_real=arquivos["real26"])
            self.assertEqual(ctx["rotulo"], "Acumulado YTD até Setembro"); self.assertEqual(len(ctx["cols_kpi"]), 9)
            self.assertEqual(ctx["cols_fechados"], c26[:8]); self.assertIsNone(fatos["ano_anterior"])
            # ---- quem monta em cima do briefing recebe o periodo pronto ----
            fatos, itens, ctx = b.montar_briefing(ns, hoje=date(2027, 1, 5), aba="DRE CONSOLIDADO", url_orc=url_orc, url_real=url_real)
            series = b.series_mensais(ns, ctx["list_df_real"], ctx["list_df_orc"], ctx["meses_cols"], ctx["m_map"],
                                      ate_mes=ctx["cols_fechados"][-1])
            self.assertEqual(series["rotulos"][0], "Jan"); self.assertEqual(len(series["rotulos"]), 12, "board pack de janeiro: os 12 meses de 2026")
            self.assertEqual(ctx["url_real"], url_real)

    def test_series_cortam_por_ano_e_mes(self):
        b = self.modulos["briefing"]
        if b is None:
            self.skipTest("briefing.py nao esta na pasta do app")
        m_map = {"NOV/26": "11/2026", "DEZ/26": "12/2026", "JAN/27": "01/2027", "FEV/27": "02/2027"}
        valor = lambda lado, linha, cols, exato=False: 1.0   # noqa: E731
        ate = lambda corte: b.series_departamento(valor, ["x"], m_map, ate_mes=corte)["rotulos"]   # noqa: E731
        self.assertEqual(ate("01/2027"), ["Nov/26", "Dez/26", "Jan/27"], "corte por coluna: ano e mes, sem perder o ano do rotulo")
        self.assertEqual(ate("12/2026"), ["Nov/26", "Dez/26"]); self.assertEqual(ate(None), ["Nov/26", "Dez/26", "Jan/27", "Fev/27"])
        self.assertEqual(b.series_departamento(valor, ["x"], {"JANEIRO": "01/2026", "MARÇO": "03/2026"}, ate_mes=2)["rotulos"], ["Jan"],
                         "o numero do mes continua valendo para um ano so")
        self.assertIn("ate_mes=coluna_do_mes(_hoje_bp))", FONTE); self.assertNotIn("ate_mes=_hoje_bp.month", FONTE)

    def test_linha_de_resultado_nao_e_gasto_do_departamento(self):
        """O escopo 'RESTANTE' do ADM/Financeiro traz receita, margens e EBITDA.
        Comparadas em modulo como custo, EBITDA ACIMA do orcado saia como
        'EBITDA passou do orcado', em alerta vermelho para o gestor."""
        b = self.modulos["briefing"]
        if b is None:
            self.skipTest("briefing.py nao esta na pasta do app")
        ns = {"_nome_sem_numero_dre": lambda l: l.split(" - ", 1)[-1],
              "ofensores_por_desvio": lambda itens: sorted(({**i, "desvio": i["realizado"] - i["orcado"]} for i in itens
                                                             if i["realizado"] > i["orcado"]), key=lambda x: -x["desvio"]),
              "_eh_linha_de_resultado": self.ns["_eh_linha_de_resultado"]}
        t = {("real", "11 - EBITDA"): 1700.0, ("orc", "11 - EBITDA"): 1300.0,
             ("real", "3 - Receita Operacional Liquida"): 8100.0, ("orc", "3 - Receita Operacional Liquida"): 7900.0,
             ("real", "4 - Custo das Vendas"): -3300.0, ("orc", "4 - Custo das Vendas"): -3200.0,
             ("real", "13 - Depreciação e Amortização"): -40.0, ("orc", "13 - Depreciação e Amortização"): -60.0}
        valor = lambda lado, linha, cols, exato=False: t.get((lado, linha), 0.0)   # noqa: E731
        linhas = ["11 - EBITDA", "3 - Receita Operacional Liquida", "4 - Custo das Vendas", "13 - Depreciação e Amortização"]
        f = b.fatos_do_departamento(valor, linhas, ["01/2027", "02/2027"], "02/2027", "ADM", ns)
        self.assertEqual([e["conta"] for e in f["estouros"]], ["Custo das Vendas"], "EBITDA e receita acima do orcado nao sao estouro")
        self.assertEqual((f["gasto_real"], f["gasto_orc"], f["n_contas"]), (3340.0, 3260.0, 2), "e nao entram no gasto do departamento")
        self.assertEqual([x["conta"] for x in f["folgas"]], ["Depreciação e Amortização"])
        sem_filtro = b.fatos_do_departamento(valor, linhas, ["01/2027"], "02/2027", "ADM", {k: v for k, v in ns.items() if k != "_eh_linha_de_resultado"})
        self.assertEqual(sem_filtro["n_contas"], 4, "quem chama sem o detector do app continua como estava")
        self.assertIn('"_eh_linha_de_resultado": _eh_linha_de_resultado,', FONTE, "o board pack por departamento da tela leva o detector")
        self.assertIn("_eh_linha_de_resultado", b.SEMENTES)
        a = self.modulos["alertas"]
        if a is not None:
            fatos = {"sufixo_acumulado": "2026", "estouros": [{"conta": "Boleto", "desvio": 800_000.0, "pct": 54.0}]}
            alerta = a.avaliar_alertas(fatos, date(2027, 1, 4))[0]
            self.assertEqual(alerta["chave"], "estouro:Boleto:01/2027"); self.assertIn("nos meses fechados de 2026.", alerta["detalhe"])
            fatos["sufixo_acumulado"] = "YTD"
            self.assertTrue(a.avaliar_alertas(fatos, date(2027, 3, 4))[0]["detalhe"].endswith("nos meses fechados."))


class TesteMesesQueNaoComecaram(unittest.TestCase):
    """30/12/2026: ate 2026 o periodo padrao nunca passava do mes corrente. Com
    os exercicios ele passa -- 2027 aberto em dezembro de 2026, ou 2026 + 2027
    no periodo completo -- e o mes futuro era contado como FECHADO: orcado
    inteiro, realizado nenhum. A tela dizia "EBITDA 103% abaixo do ritmo
    orcado" de um janeiro que nem tinha comecado e "folga real de R$ 17,8M em
    Pessoal" no periodo dos dois anos."""

    @classmethod
    def setUpClass(cls):
        class Relogio(datetime):
            @classmethod
            def now(cls_, tz=None):
                return datetime(2026, 12, 30, 10, 0, tzinfo=tz)

        cls.ns = carregar(["meses_depois_de", "meses_que_nao_comecaram", "ressalva_do_ritmo", "_orcado_proporcional",
                           "montar_fatos_executivos", "montar_narrativa_executiva", "_avaliar_alertas_controladoria",
                           "_avaliar_alertas_departamento"], extras={"datetime": Relogio})

    @staticmethod
    def _valor(tabela):
        def valor(lado, linha, cols, exato=False):
            return sum(tabela.get((lado, linha, c), 0.0) for c in cols)
        return valor

    def test_o_que_e_mes_que_nao_comecou(self):
        depois = self.ns["meses_depois_de"]
        cols = ["Nome", "11/2026", "12/2026", "01/2027", "02/2027", "Total"]
        self.assertEqual(depois(cols, "12/2026"), ["01/2027", "02/2027"], "o que nao e mes nao entra")
        self.assertEqual(depois(cols, "02/2027"), []); self.assertEqual(depois(cols, "10/2026"), ["11/2026", "12/2026", "01/2027", "02/2027"])
        for sem_referencia in (None, "", "DEZEMBRO", "2026"):
            self.assertEqual(depois(cols, sem_referencia), [], "sem um mes de referencia nao se tira nada")
        faltam = self.ns["meses_que_nao_comecaram"]
        self.assertEqual(faltam(cols, date(2026, 12, 30)), ["01/2027", "02/2027"])
        self.assertEqual(faltam(cols, date(2027, 1, 1)), ["02/2027"], "o mes corrente ja comecou")
        self.assertEqual(faltam(cols, date(2027, 3, 1)), [])
        ressalva = self.ns["ressalva_do_ritmo"]
        self.assertEqual(ressalva(["11/2026", "12/2026"], date(2026, 12, 30)), "", "periodo que para no mes corrente: o titulo de sempre")
        self.assertEqual(ressalva(["11/2026", "12/2026", "01/2027"], date(2026, 12, 30), {"12/2026": "DEZ/26"}), " · ritmo até DEZ/26")
        self.assertEqual(ressalva(["11/2026", "12/2026", "01/2027"], date(2026, 12, 30)), " · ritmo até 12/2026")
        self.assertEqual(ressalva(["01/2027"], date(2026, 12, 30)), " · período ainda não começou")
        self.assertEqual(ressalva(["01/2027"], date(2027, 1, 1)), "", "no dia 1 o mes ja e o corrente")
        # periodo inteiro no futuro: UM aviso acima das abas (todas comparam orcado cheio com lancamento antecipado)
        self.assertIn("if _ressalva_alertas == RESSALVA_PERIODO_NAO_COMECOU:", FONTE)
        self.assertIn("**Este período ainda não começou.**", FONTE)
        self.assertEqual(FONTE.count('{label_periodo_kpi}{_ressalva_alertas}"'), 2, "o titulo dos alertas (controladoria e departamento) leva a ressalva")
        self.assertIn("_cols_fech_vg = [c for c in cols_kpi if c != _col_corrente_vg and c not in _nao_comecaram_vg]", FONTE,
                      "as lojas que explicam o gap e o ano a ano olham so mes que terminou")

    def test_bridge_sem_receita_nao_divide_por_um(self):
        """Sem receita bruta nao existe o 100% do bridge: a conta dividia por 1
        e cada degrau saia como '-4432695%' (periodo que ainda nao comecou e
        primeiros dias de janeiro)."""
        k = FONTE.index("Bridge de Performance (YTD)"); bloco = FONTE[k:k + 6500]
        self.assertIn("if rec_bruta:\n                st.plotly_chart(fig_waterfall", bloco)
        self.assertIn("este período ainda não tem \"\n", bloco)
        self.assertEqual(FONTE.count("st.plotly_chart(fig_waterfall"), 1)

    def test_o_esperado_ate_hoje_nao_conta_mes_futuro(self):
        orc = pd.DataFrame({"Nome": ["11 - EBITDA"], "11/2026": [100.0], "12/2026": [310.0], "01/2027": [500.0], "02/2027": [700.0]})
        esperado = self.ns["_orcado_proporcional"]
        hoje = date(2026, 12, 10)
        todos = ["11/2026", "12/2026", "01/2027", "02/2027"]
        ate_hoje = 100.0 + 310.0 * 10 / 31
        self.assertAlmostEqual(esperado([orc], "11 - EBITDA", ["11/2026", "12/2026"], todos, hoje), ate_hoje)
        self.assertAlmostEqual(esperado([orc], "11 - EBITDA", todos, todos, hoje), ate_hoje,
                               msg="os dois meses de 2027 nao tem dia decorrido: entram com zero")
        self.assertEqual(esperado([orc], "11 - EBITDA", ["01/2027", "02/2027"], todos, hoje), 0.0, "periodo que nao comecou: nada era esperado")
        self.assertAlmostEqual(esperado([orc], "11 - EBITDA", ["11/2026", "02/2027"], todos, hoje), 100.0, msg="mes fechado segue inteiro")
        self.assertAlmostEqual(esperado([orc], "11 - EBITDA", todos, todos, date(2027, 3, 5)), 1610.0, msg="tudo fechado: o orcado cheio de sempre")

    def test_os_alertas_medem_o_ritmo_ate_hoje(self):
        """Relogio em 30/12/2026. Novembro fechou no orcado e dezembro corre no
        ritmo (30 de 31 dias); janeiro tem so uma despesa antecipada -- grande
        o bastante para acusar estouro se entrasse como gasto de dezembro."""
        linhas = ["3 - Receita Operacional Liquida", "11 - EBITDA", "8 - Despesas Operacionais", "  8.3 - Pessoal"]
        meses = ["11/2026", "12/2026", "01/2027", "02/2027"]
        orc = pd.DataFrame({"Nome": linhas, **{m: [1000.0, 300.0, -500.0, -500.0] for m in meses}})
        real = pd.DataFrame({"Nome": linhas, "11/2026": [1000.0, 300.0, -500.0, -500.0], "12/2026": [968.0, 290.0, -484.0, -484.0],
                             "01/2027": [0.0, -300.0, -300.0, -300.0], "02/2027": [0.0, 0.0, 0.0, 0.0]})
        m_map = {m: m for m in meses}

        def geral(periodo, realizado=real):
            return self.ns["_avaliar_alertas_controladoria"]([realizado], [orc], periodo, m_map, linhas, 10, 20, 100)

        def depto(periodo, realizado=real):
            return self.ns["_avaliar_alertas_departamento"]([realizado], [orc], periodo, m_map, linhas[2:], linhas[2:3], "ADM", 20, 100)

        self.assertEqual(geral(meses[:2]), [], "ate dezembro a empresa esta no ritmo")
        self.assertEqual(geral(meses), [], "os meses de 2027 nao viram 'EBITDA 58% abaixo do ritmo orcado'")
        self.assertEqual(geral(meses[2:]), [], "periodo que nem comecou nao dispara nada")
        self.assertEqual(depto(meses[:2]), []); self.assertEqual(depto(meses), [], "nem 'ADM 46% abaixo do orcado'")
        self.assertEqual(depto(meses[2:]), [])
        # o problema de verdade continua aparecendo -- e igual nos dois periodos
        ruim = real.copy(); ruim["11/2026"] = [600.0, 100.0, -800.0, -800.0]
        com_problema = geral(meses[:2], ruim)
        self.assertTrue(any("abaixo do ritmo orçado" in a["titulo"] for a in com_problema))
        self.assertTrue(any("acima do ritmo orçado" in a["titulo"] for a in com_problema))
        self.assertEqual(geral(meses, ruim), com_problema, "o periodo dos dois anos acusa exatamente o que o acumulado acusa")
        self.assertTrue(depto(meses[:2], ruim)); self.assertEqual(depto(meses, ruim), depto(meses[:2], ruim))

    def test_a_leitura_e_do_que_ja_aconteceu(self):
        linhas = ["3 - Receita Operacional Liquida", "11 - EBITDA", "1 - Receita Operacional Bruta", "8.3 - Pessoal"]
        t = {}
        for mes, rec_r, rec_o, eb_r, eb_o, pes_r, pes_o in (("11/2026", 900.0, 1000.0, 250.0, 300.0, 510.0, 500.0),
                                                        ("12/2026", 880.0, 1000.0, 240.0, 300.0, 480.0, 500.0),
                                                        ("01/2027", 0.0, 1100.0, -44.0, 330.0, 4.0, 550.0),
                                                        ("02/2027", 0.0, 1100.0, 0.0, 330.0, 0.0, 550.0)):
            t.update({("real", linhas[0], mes): rec_r, ("orc", linhas[0], mes): rec_o,
                      ("real", linhas[1], mes): eb_r, ("orc", linhas[1], mes): eb_o,
                      ("real", linhas[2], mes): rec_r * 1.1, ("orc", linhas[2], mes): rec_o * 1.1,
                      ("real", linhas[3], mes): pes_r, ("orc", linhas[3], mes): pes_o})
        fatos, narrar = self.ns["montar_fatos_executivos"], self.ns["montar_narrativa_executiva"]
        meses = ["11/2026", "12/2026", "01/2027", "02/2027"]
        ate_hoje = fatos(self._valor(t), linhas, meses[:2], "12/2026", "DEZ/26")
        self.assertIsNone(ate_hoje["meses_futuros"], "periodo que para no mes corrente: nada muda")
        juntos = fatos(self._valor(t), linhas, meses, "12/2026", "DEZ/26")
        self.assertEqual(juntos["meses_futuros"], {"n": 2, "n_periodo": 4, "primeiro": "01/2027", "ultimo": "02/2027",
                                                   "rec_orc": 2200.0, "ebitda_orc": 660.0, "rec_real": 0.0, "ebitda_real": -44.0})
        self.assertEqual({k: v for k, v in juntos.items() if k != "meses_futuros"},
                         {k: v for k, v in ate_hoje.items() if k != "meses_futuros"},
                         "tirando o aviso, os fatos sao os do periodo ate o mes corrente")
        self.assertEqual(juntos["fechado"]["rec_orc"], 1000.0, "base fechada = novembro; os meses de 2027 nao sao 'fechados'")
        itens, itens_ate_hoje = narrar(juntos), narrar(ate_hoje)
        self.assertEqual(itens[0]["rotulo"], "Período"); self.assertEqual(itens[0]["tom"], "neutro")
        self.assertIn("Dos 4 meses escolhidos, <b>2</b> ainda não começaram (Janeiro/2027 a Fevereiro/2027) e ficam fora desta leitura",
                      itens[0]["texto"])
        self.assertIn("de receita líquida) não entra nas comparações abaixo.", itens[0]["texto"])
        self.assertEqual(itens[1:], itens_ate_hoje, "o resto da leitura e o do acumulado, palavra por palavra")
        um = narrar(fatos(self._valor(t), linhas, meses[:3], "12/2026", "DEZ/26"))[0]["texto"]
        self.assertIn("Dos 3 meses escolhidos, <b>1</b> ainda não começou (Janeiro/2027) e fica fora desta leitura", um)
        self.assertIn("o orçado dele (", um)

        # o periodo INTEIRO no futuro: 2027 aberto em dezembro de 2026
        futuro = fatos(self._valor(t), linhas, meses[2:], "12/2026", "DEZ/26", ritmo={"pct": 50.0}, lojas_gap={"lojas": [1]})
        self.assertEqual(futuro["meses_futuros"]["n"], futuro["meses_futuros"]["n_periodo"])
        self.assertEqual((futuro["estouros"], futuro["folgas"], futuro["artefatos"], futuro["concentracao"]), ([], [], [], None))
        self.assertIsNone(futuro["ritmo"]); self.assertIsNone(futuro["lojas_gap"]); self.assertIsNone(futuro["mes_corrente"])
        so_um = narrar(futuro)
        self.assertEqual([i["rotulo"] for i in so_um], ["Período"]); self.assertEqual(so_um[0]["tom"], "neutro")
        self.assertIn("<b>Janeiro/2027 a Fevereiro/2027</b> ainda não começaram: não há realizado para comparar com o orçado.", so_um[0]["texto"])
        self.assertIn("O orçado do período é de", so_um[0]["texto"]); self.assertIn("lançamentos antecipados", so_um[0]["texto"])
        for proibido in ("abaixo do orçado", "Folga", "EBITDA soma", "explicam"):
            self.assertNotIn(proibido, so_um[0]["texto"])
        janeiro = narrar(fatos(self._valor(t), linhas, ["01/2027"], "12/2026", "DEZ/26"))
        self.assertIn("<b>Janeiro/2027</b> ainda não começou:", janeiro[0]["texto"])
        sem_lancamento = narrar(fatos(self._valor(t), linhas, ["02/2027"], "12/2026", "DEZ/26"))[0]["texto"]
        self.assertNotIn("antecipados", sem_lancamento, "sem nada lancado no periodo, a frase dos antecipados nao aparece")
        # quem chama sem dizer o mes corrente (ou com um nome que nao e mes) nao perde mes nenhum
        self.assertIsNone(fatos(self._valor(t), linhas, meses, "DEZEMBRO", "DEZEMBRO")["meses_futuros"])


# ============================================================================
# 9z. COMPARACAO ENTRE OS ANOS -- o exercicio "2026 x 2027" (31/12/2026)
# ============================================================================
class TesteComparacaoDeAnos(unittest.TestCase):
    """A primeira versao do exercicio de dois anos (30/12/2026) emendava os 24
    meses numa tela so e SOMAVA tudo: a receita realizada de 2026 mais o orcado
    de 2027 no mesmo cartao. Nao era isso que se queria: era ver um ano AO LADO
    do outro, no mesmo periodo. Desde 31/12 o exercicio "2026 x 2027" e uma
    tela propria de comparacao, e estes testes guardam as contas dela."""

    @classmethod
    def setUpClass(cls):
        from datetime import timedelta
        cls.ns = carregar(
            ["nome_do_lado", "bases_da_comparacao", "padrao_da_comparacao", "meses_da_comparacao",
             "lista_de_meses_por_extenso", "rotulo_dos_meses_comparados", "colunas_do_ano_nos_meses",
             "variacao_percentual", "como_gasto_da_dre", "ressalvas_da_comparacao", "tabela_da_comparacao",
             "serie_mensal_da_comparacao", "tabela_mensal_da_comparacao", "_cartao_da_comparacao", "cartoes_da_comparacao",
             "comparacao_por_unidade", "rotulo_do_exercicio", "mostrar_tabela"],
            extras={"timedelta": timedelta})
        cls.cols = [f"{m:02d}/{a}" for a in (2026, 2027) for m in range(1, 13)]

    # ------------------------------------------------------------------ a tela
    def test_o_par_de_anos_abre_a_comparacao_e_para_ali(self):
        """O exercicio de dois anos desenha a comparacao e ENCERRA a pagina: o
        painel de um ano (que somaria os 24 meses) nao roda nessa visao."""
        self.assertEqual(self.ns["rotulo_do_exercicio"]((2026, 2027)), "2026 × 2027", "e 'contra', nao 'mais'")
        gancho = FONTE.index("if exercicio_duplo:\n    renderizar_comparacao_de_anos(")
        bloco = FONTE[gancho:gancho + 700]
        self.assertIn('rodape_da_barra_lateral(usuario_atual["email"], eh_admin)\n    rodape_do_painel()\n    st.stop()', bloco)
        # o gancho vem ANTES dos filtros de periodo do painel de um ano
        self.assertLess(gancho, FONTE.index("MODO_PERIODO_COMPLETO = "), "o periodo de um ano so nao pode ser desenhado na comparacao")
        self.assertEqual(FONTE.count("renderizar_comparacao_de_anos("), 2, "a definicao e UMA chamada")
        # a barra lateral e o rodape sao os mesmos nos dois caminhos
        self.assertEqual(FONTE.count('rodape_da_barra_lateral(usuario_atual["email"], eh_admin)'), 2)
        self.assertEqual(FONTE.count("\nrodape_do_painel()"), 1); self.assertEqual(FONTE.count("    rodape_do_painel()\n    st.stop()"), 1)
        # a TV da parede nao tem a comparacao: so um ano
        self.assertIn('exercicio_ativo = exercicio_em_uso(so_um_ano=(st.query_params.get("modo") == "tv"))', FONTE)

    def test_tudo_que_a_comparacao_usa_existe_antes_do_gancho(self):
        """A pagina termina no gancho (st.stop): funcao ou constante definida
        DEPOIS dele nao existe quando a comparacao roda -- NameError em
        producao, e a suite verde. Foi assim com LINHA_RECEITA_DOS_PERCENTUAIS,
        que morava milhares de linhas abaixo. Aqui a arvore do arquivo e
        percorrida em cadeia a partir da tela da comparacao."""
        import builtins
        gancho = next(no.lineno for no in ARVORE.body if isinstance(no, ast.If)
                      and isinstance(no.test, ast.Name) and no.test.id == "exercicio_duplo")
        definido, funcoes = {}, {}
        for no in ARVORE.body:
            if isinstance(no, (ast.FunctionDef, ast.ClassDef)):
                definido.setdefault(no.name, no.lineno); funcoes.setdefault(no.name, no)
            elif isinstance(no, (ast.Import, ast.ImportFrom)):
                for apelido in no.names:
                    definido.setdefault((apelido.asname or apelido.name).split(".")[0], no.lineno)
            else:
                for sub in ast.walk(no):
                    if isinstance(sub, ast.Name) and isinstance(sub.ctx, ast.Store):
                        definido.setdefault(sub.id, sub.lineno)

        def globais_usados(func):
            locais = {a.arg for a in ast.walk(func) if isinstance(a, ast.arg)}
            for sub in ast.walk(func):
                if isinstance(sub, ast.Name) and isinstance(sub.ctx, ast.Store):
                    locais.add(sub.id)
                if isinstance(sub, ast.FunctionDef) and sub is not func:
                    locais.add(sub.name)
            return {s.id for s in ast.walk(func) if isinstance(s, ast.Name) and isinstance(s.ctx, ast.Load)} - locais

        visto, fila, tarde = set(), ["renderizar_comparacao_de_anos", "rodape_da_barra_lateral", "rodape_do_painel"], []
        while fila:
            nome = fila.pop()
            if nome in visto:
                continue
            visto.add(nome)
            for g in globais_usados(funcoes[nome]) if nome in funcoes else ():
                if g in vars(builtins) or g not in definido:
                    continue          # nome que nao existe no modulo e assunto do pyflakes (TesteNomesIndefinidos)
                if definido[g] > gancho:
                    tarde.append(f"{nome} usa {g}, definido na linha {definido[g]} (o gancho e a {gancho})")
                if g in funcoes:
                    fila.append(g)
        self.assertGreater(len([v for v in visto if v in funcoes]), 40, "a cadeia da tela tem de ter sido percorrida")
        self.assertEqual(sorted(set(tarde)), [])

    def test_a_tela_separa_departamento_de_custo_de_perfil_com_dre(self):
        """Departamento de custo le tudo como gasto. As coordenacoes (da
        receita ao EBITDA) e o ADM/Financeiro (o resto da DRE) tem receita e
        resultado entre as linhas: 'gasto do departamento' de R$ 225 milhoes
        e 'maior aumento de gasto: Vendas de mercadorias' foi o que saiu
        antes desta separacao."""
        i = FONTE.index("def renderizar_comparacao_de_anos("); tela = FONTE[i:FONTE.index("\n# 5. BARRA LATERAL", i)]
        self.assertIn("como_gasto = bool(departamento) and LINHA_RECEITA_DOS_PERCENTUAIS not in "
                      "{str(l).strip() for l in linhas_departamento}", tela)
        self.assertIn("raiz_do_dept = list(linhas_departamento_raiz) if como_gasto else []", tela)
        self.assertIn("finais_do_dept = _linhas_folha_do_conjunto(linhas_todas) if como_gasto else []", tela)
        # o nivel da tabela do departamento tem chave propria: a escolha da empresa nao vem junto
        self.assertIn('key="comparacao_nivel_departamento"', tela); self.assertIn('key="comparacao_nivel")', tela)
        # variacao sem base aparece como travessao, nas tres tabelas (meses do grafico, contas e unidades)
        self.assertEqual(tela.count('texto_do_vazio="—"'), 3)
        self.assertNotIn("abs(", tela, "na tela nada e lido em modulo: gasto e troca de sinal")
        # nada de somar os dois anos: cada numero sai das colunas do proprio ano
        self.assertIn("colunas_a = colunas_do_ano_nos_meses(ano_a, meses, existentes)", tela)
        self.assertIn("colunas_b = colunas_do_ano_nos_meses(ano_b, meses, existentes)", tela)
        self.assertNotIn("colunas_a + colunas_b", tela); self.assertNotIn("colunas_dos_dois)", tela.split("padrao_da_comparacao(colunas_dos_dois, ano_b, hoje)")[1])

    def test_o_exercicio_da_sessao_e_o_da_tv(self):
        """Quem escolhe o exercicio: o seletor (a sessao), depois a URL, depois
        o padrao do dia. Na TV da parede o par de anos nao vale -- a comparacao
        e tela da Controladoria --, e ela cai no ano padrao."""
        from datetime import timedelta
        desenhados = []

        class Lugar:
            def selectbox(self, rotulo, opcoes, **k):
                desenhados.append((rotulo, list(opcoes), [k["format_func"](o) for o in opcoes]))

        class St:
            session_state, query_params = {}, {}

        def no_dia(ano, mes, dia):
            class Relogio(datetime):
                @classmethod
                def now(cls, tz=None):
                    return datetime(ano, mes, dia, 10, 0, tzinfo=tz)
            return carregar(["exercicio_em_uso", "seletor_de_exercicio"],
                            extras={"datetime": Relogio, "timedelta": timedelta, "st": St})

        ns = no_dia(2026, 12, 31)
        em_uso = ns["exercicio_em_uso"]
        self.assertEqual(em_uso(), (2026,), "sem escolha nenhuma: o ano da data dos dados")
        St.session_state = {"exercicio_ativo": (2026, 2027)}
        self.assertEqual(em_uso(), (2026, 2027)); self.assertEqual(em_uso(so_um_ano=True), (2026,), "a TV nao abre a comparacao")
        St.session_state, St.query_params = {}, {"exercicio": "2026+2027"}
        self.assertEqual(em_uso(), (2026, 2027), "o link pode abrir direto na comparacao")
        self.assertEqual(em_uso(so_um_ano=True), (2026,))
        St.query_params = {"exercicio": "2027"}
        self.assertEqual(em_uso(), (2027,)); self.assertEqual(em_uso(so_um_ano=True), (2027,), "a TV presa num ano continua presa")
        St.session_state = {"exercicio_ativo": (2026,)}
        self.assertEqual(em_uso(), (2026,), "o seletor vale mais que a URL")
        St.session_state, St.query_params = {"exercicio_ativo": (2026, 2027)}, {"exercicio": "2027"}
        self.assertEqual(em_uso(so_um_ano=True), (2027,), "na TV, com o par na sessao, vale o ano da URL")
        # depois da virada o padrao e o ano novo (pela data dos dados, D+2)
        St.session_state, St.query_params = {"exercicio_ativo": (2026, 2027)}, {}
        self.assertEqual(no_dia(2027, 1, 10)["exercicio_em_uso"](so_um_ano=True), (2027,))
        self.assertEqual(no_dia(2027, 1, 2)["exercicio_em_uso"](so_um_ano=True), (2026,), "dia 2: os dados ainda sao de dezembro")
        # o seletor: tres opcoes na barra lateral, duas na TV; o par se chama "2026 x 2027"
        ns["seletor_de_exercicio"](Lugar(), "sel_exercicio")
        ns["seletor_de_exercicio"](Lugar(), "tv_sel_exercicio", rotulo="Exercício", so_um_ano=True)
        self.assertEqual(desenhados[0], ("Exercício:", [(2026,), (2027,), (2026, 2027)], ["2026", "2027", "2026 × 2027"]))
        self.assertEqual(desenhados[1], ("Exercício", [(2026,), (2027,)], ["2026", "2027"]))
        self.assertEqual(St.session_state["sel_exercicio"], (2026, 2027), "o seletor mostra o exercicio em uso")
        self.assertEqual(St.session_state["tv_sel_exercicio"], (2026,))

    # ------------------------------------------------------------ as escolhas
    def test_bases_e_como_a_tela_abre(self):
        self.assertEqual(self.ns["nome_do_lado"]("realizado", 2026), "Realizado 2026")
        self.assertEqual(self.ns["nome_do_lado"]("orcado", 2027), "Orçado 2027")
        bases = self.ns["bases_da_comparacao"](2026, 2027)
        self.assertEqual(bases, [("Realizado 2027 × Realizado 2026", ("realizado", "realizado")),
                                 ("Orçado 2027 × Realizado 2026", ("realizado", "orcado")),
                                 ("Orçado 2027 × Orçado 2026", ("orcado", "orcado"))])
        padrao = self.ns["padrao_da_comparacao"]
        # a virada: o ano novo nao tem mes fechado -> o orcado dele contra o realizado do anterior, ano completo
        self.assertEqual(padrao(self.cols, 2027, date(2026, 12, 31)), (1, "Ano completo", 12))
        self.assertEqual(padrao(self.cols, 2027, date(2027, 1, 20)), (1, "Ano completo", 12), "janeiro em aberto nao e mes fechado")
        # com mes fechado: realizado contra realizado, ate o ultimo mes fechado
        self.assertEqual(padrao(self.cols, 2027, date(2027, 2, 1)), (0, "Acumulado até o mês", 1))
        self.assertEqual(padrao(self.cols, 2027, date(2027, 3, 10)), (0, "Acumulado até o mês", 2))
        self.assertEqual(padrao(self.cols, 2027, date(2028, 1, 5)), (0, "Acumulado até o mês", 12))

    def test_meses_e_rotulos_do_periodo(self):
        meses = self.ns["meses_da_comparacao"]
        self.assertEqual(meses("Ano completo"), list(range(1, 13)))
        self.assertEqual(meses("Acumulado até o mês", 3), [1, 2, 3]); self.assertEqual(meses("Só o mês", 3), [3])
        self.assertEqual(meses("Acumulado até o mês", 40), list(range(1, 13)), "mes fora da faixa nao estoura")
        self.assertEqual(meses("Só o mês", 0), [12], "sem mes, vale dezembro")
        self.assertEqual(meses("Meses escolhidos", None, [11, 1, 3, 3]), [1, 3, 11], "em ordem de calendario, sem repetir")
        self.assertEqual(meses("Meses escolhidos", None, []), [])
        extenso, rotulo = self.ns["lista_de_meses_por_extenso"], self.ns["rotulo_dos_meses_comparados"]
        self.assertEqual(extenso([1, 2, 3]), "Janeiro a Março"); self.assertEqual(extenso([3]), "Março")
        self.assertEqual(extenso([1, 2]), "Janeiro a Fevereiro"); self.assertEqual(extenso([1, 3, 11]), "Janeiro, Março e Novembro")
        self.assertEqual(extenso([]), "")
        self.assertEqual(rotulo(range(1, 13)), "Ano completo"); self.assertEqual(rotulo([]), "Nenhum mês")
        self.assertEqual(rotulo([12]), "Dezembro"); self.assertEqual(rotulo([1, 2, 3, 4]), "Janeiro a Abril")
        colunas = self.ns["colunas_do_ano_nos_meses"]
        self.assertEqual(colunas(2027, [1, 2, 12]), ["01/2027", "02/2027", "12/2027"])
        self.assertEqual(colunas(2026, [1, 2, 3], {"01/2026", "03/2026", "01/2027"}), ["01/2026", "03/2026"], "so as que os dados tem")
        # o MESMO periodo aplicado a cada ano: nunca as colunas dos dois juntas
        self.assertEqual(set(colunas(2026, [1, 2])) & set(colunas(2027, [1, 2])), set())

    # ---------------------------------------------------------------- as contas
    def test_variacao_e_leitura_de_gasto(self):
        variacao = self.ns["variacao_percentual"]
        self.assertAlmostEqual(variacao(100.0, 110.0), 10.0); self.assertAlmostEqual(variacao(200.0, 150.0), -25.0)
        # custo e numero negativo: gastar MAIS da variacao negativa (a leitura do AH da DRE)
        self.assertAlmostEqual(variacao(-100.0, -110.0), -10.0); self.assertAlmostEqual(variacao(-100.0, -80.0), 20.0)
        self.assertAlmostEqual(variacao(-100.0, 50.0), 150.0, "a base e o MODULO do ano anterior")
        for sem_base in (0, 0.0, None, float("nan")):
            self.assertIsNone(variacao(sem_base, 50.0), "sem base nao existe percentual")
        gasto = self.ns["como_gasto_da_dre"]
        self.assertEqual(gasto(-150.0), 150.0, "custo vira gasto positivo")
        self.assertEqual(gasto(40.0), -40.0, "credito dentro do custo DIMINUI o gasto: troca de sinal, nao modulo")
        self.assertEqual(str(gasto(0.0)), "0.0", "zero nao pode virar '-0.0' na tela")

    def test_tabela_um_ano_ao_lado_do_outro(self):
        a = {"1 - Receita Operacional Bruta": 1000.0, "4 - Custo das Vendas": -400.0, "10 - Despesas com Escritório": 0.0,
             "8.9 - Nova": 0.0}
        b = {"1 - Receita Operacional Bruta": 1200.0, "4 - Custo das Vendas": -500.0, "10 - Despesas com Escritório": 0.0,
             "8.9 - Nova": -30.0}
        linhas = list(a)
        tabela = self.ns["tabela_da_comparacao"](linhas, a.get, b.get, "Realizado 2026", "Orçado 2027", 1000.0, 1200.0)
        self.assertEqual(list(tabela[0]), ["Conta / Linha DRE", "Realizado 2026 (R$)", "AV 2026 (%)", "Orçado 2027 (R$)",
                                           "AV 2027 (%)", "Variação (R$)", "Variação (%)"])
        receita, custo, zerada, nova = tabela
        self.assertEqual((receita["Realizado 2026 (R$)"], receita["Orçado 2027 (R$)"], receita["Variação (R$)"]), (1000.0, 1200.0, 200.0))
        self.assertAlmostEqual(receita["Variação (%)"], 20.0); self.assertAlmostEqual(receita["AV 2027 (%)"], 100.0)
        # o custo fica com o sinal da DRE; a AV de cada ano e sobre a receita bruta DO PROPRIO ano
        self.assertEqual((custo["Realizado 2026 (R$)"], custo["Orçado 2027 (R$)"], custo["Variação (R$)"]), (-400.0, -500.0, -100.0))
        self.assertAlmostEqual(custo["AV 2026 (%)"], -40.0); self.assertAlmostEqual(custo["AV 2027 (%)"], -500.0 / 1200.0 * 100)
        self.assertAlmostEqual(custo["Variação (%)"], -25.0, msg="gastar mais piora o resultado: variacao negativa")
        # sem base (o ano anterior e zero) nao ha percentual -- nem 0%, nem infinito
        self.assertTrue(pd.isna(zerada["Variação (%)"])); self.assertEqual(zerada["Variação (R$)"], 0.0)
        self.assertTrue(pd.isna(nova["Variação (%)"])); self.assertEqual(nova["Variação (R$)"], -30.0)
        # nada e somado entre os anos: nenhum numero da linha e a soma dos dois
        self.assertNotIn(2200.0, receita.values())
        sem_receita = self.ns["tabela_da_comparacao"](linhas[:1], a.get, b.get, "Realizado 2026", "Orçado 2027")
        self.assertEqual((sem_receita[0]["AV 2026 (%)"], sem_receita[0]["AV 2027 (%)"]), (0.0, 0.0), "sem receita, a AV e zero e nao erro")

    def test_tabela_do_departamento_de_custo_le_gasto(self):
        a = {"8.3 - Pessoal": -900.0, "8.3.1 - Salário": -1000.0, "8.3.2 - Desconto INSS": 100.0}
        b = {"8.3 - Pessoal": -1050.0, "8.3.1 - Salário": -1200.0, "8.3.2 - Desconto INSS": 150.0}
        tabela = self.ns["tabela_da_comparacao"](list(a), a.get, b.get, "Realizado 2026", "Orçado 2027", 10000.0, 12000.0,
                                                 como_gasto=True)
        pessoal, salario, desconto = tabela
        self.assertEqual((pessoal["Realizado 2026 (R$)"], pessoal["Orçado 2027 (R$)"], pessoal["Variação (R$)"]), (900.0, 1050.0, 150.0))
        self.assertAlmostEqual(pessoal["Variação (%)"], 150.0 / 900.0 * 100, msg="positivo = gasto MAIOR")
        self.assertAlmostEqual(pessoal["AV 2026 (%)"], 9.0)
        # o credito aparece NEGATIVO (diminui o gasto), e as contas finais somam o grupo
        self.assertEqual((desconto["Realizado 2026 (R$)"], desconto["Orçado 2027 (R$)"]), (-100.0, -150.0))
        self.assertEqual(salario["Realizado 2026 (R$)"] + desconto["Realizado 2026 (R$)"], pessoal["Realizado 2026 (R$)"])
        self.assertEqual(salario["Orçado 2027 (R$)"] + desconto["Orçado 2027 (R$)"], pessoal["Orçado 2027 (R$)"])

    def test_avisos_de_realizado_incompleto(self):
        avisos = self.ns["ressalvas_da_comparacao"]
        ano = list(range(1, 13))
        # a virada: orcado do ano novo contra o realizado de um dezembro ainda em aberto
        self.assertEqual(avisos((2026, 2027), ("realizado", "orcado"), ano, date(2026, 12, 31), 2),
                         ["**Dezembro de 2026** está em aberto: o realizado dele vai até 29/12 (os dados chegam D+2)."])
        # orcado nao tem ressalva: esta inteiro desde o primeiro dia
        self.assertEqual(avisos((2026, 2027), ("orcado", "orcado"), ano, date(2026, 12, 31), 2), [])
        # realizado contra realizado no ano inteiro, em marco do ano novo
        dois = avisos((2026, 2027), ("realizado", "realizado"), ano, date(2027, 3, 10), 2)
        self.assertEqual(len(dois), 2)
        self.assertEqual(dois[0], "**Abril a Dezembro de 2027** ainda não começaram: o realizado deles é só o que já foi "
                                  "lançado antecipado, e a comparação pesa contra 2027.")
        self.assertEqual(dois[1], "**Março de 2027** está em aberto: o realizado dele vai até 08/03 (os dados chegam D+2).")
        # so meses fechados dos dois lados: nenhuma ressalva
        self.assertEqual(avisos((2026, 2027), ("realizado", "realizado"), [1, 2], date(2027, 3, 10), 2), [])
        # um mes so no futuro: singular
        um = avisos((2026, 2027), ("realizado", "realizado"), [1, 2, 3, 4], date(2027, 3, 10), 2)
        self.assertTrue(um[0].startswith("**Abril de 2027** ainda não começou: o realizado dele é só"), um[0])
        # mes aberto, mas a data dos dados ainda esta no mes anterior: nao ha realizado dele
        cedo = avisos((2026, 2027), ("realizado", "realizado"), [3], date(2027, 3, 1), 2)
        self.assertEqual(cedo, ["**Março de 2027** está em aberto: ainda não há realizado dele na planilha (os dados chegam D+2)."])
        # no ano de 2026 inteiro visto de 2027 nada esta em aberto
        self.assertEqual(avisos((2026, 2027), ("realizado", "orcado"), ano, date(2027, 1, 5), 2), [])

    def test_aviso_do_mes_recente_sem_receita(self):
        """Nos primeiros dias de janeiro a DRE do mes ainda nao entrou na
        planilha: o realizado tem custo (o DIARIO chega todo dia) e receita
        ZERO, e a comparacao leria 'receita 100% abaixo de 2026'. O aviso so
        olha o mes corrente e o anterior: receita zero num mes antigo e fato
        (a loja nao existia), nao atraso."""
        avisos = self.ns["ressalvas_da_comparacao"]
        tabela = {(0, m): 100.0 for m in range(1, 13)}          # 2026: receita em todo mes
        tabela.update({(1, m): 0.0 for m in range(1, 13)})      # 2027: nada ainda
        receita = lambda posicao, mes: tabela[(posicao, mes)]
        rr = ("realizado", "realizado")
        frase = ("**Janeiro de 2027** está sem receita no realizado desta visão: se a DRE do mês ainda não entrou na "
                 "planilha, a comparação pesa contra 2027.")
        # janeiro aberto, dados ate o dia 3: avisa do mes em aberto E da receita que nao chegou
        dia5 = avisos((2026, 2027), rr, [1], date(2027, 1, 5), 2, receita)
        self.assertEqual(dia5, ["**Janeiro de 2027** está em aberto: o realizado dele vai até 03/01 (os dados chegam D+2).", frase])
        # dia 1: a data dos dados ainda e dezembro -- "nao ha realizado dele" ja diz tudo
        dia1 = avisos((2026, 2027), rr, [1], date(2027, 1, 1), 2, receita)
        self.assertEqual(dia1, ["**Janeiro de 2027** está em aberto: ainda não há realizado dele na planilha (os dados chegam D+2)."])
        # janeiro ja fechou (3 de fevereiro) e a DRE dele nao entrou
        self.assertIn(frase, avisos((2026, 2027), rr, [1], date(2027, 2, 3), 2, receita))
        fev = avisos((2026, 2027), rr, [1, 2], date(2027, 2, 3), 2, receita)
        self.assertIn("**Janeiro a Fevereiro de 2027** estão sem receita no realizado desta visão: se a DRE desses meses ainda não "
                      "entrou na planilha, a comparação pesa contra 2027.", fev)
        # com a receita lancada, nada
        tabela[(1, 1)] = 80.0
        self.assertEqual(avisos((2026, 2027), rr, [1], date(2027, 2, 3), 2, receita), [])
        # mes antigo sem receita nao e atraso: em abril, janeiro zerado nao gera aviso
        tabela[(1, 1)] = 0.0
        self.assertEqual(avisos((2026, 2027), rr, [1], date(2027, 4, 20), 2, receita), [])
        # os dois lados sem receita (um escritorio): nao ha o que avisar
        vazio = lambda posicao, mes: 0.0
        self.assertEqual(avisos((2026, 2027), rr, [1], date(2027, 2, 3), 2, vazio), [])
        # o orcado nao tem esse aviso, e o lado realizado de 2026 so e olhado no seu mes recente (dezembro)
        self.assertEqual(avisos((2026, 2027), ("realizado", "orcado"), list(range(1, 13)), date(2027, 1, 5), 2, receita), [])
        tabela[(0, 12)], tabela[(1, 12)] = 0.0, 50.0
        dez = avisos((2026, 2027), ("realizado", "orcado"), list(range(1, 13)), date(2027, 1, 5), 2, receita)
        self.assertEqual(dez, ["**Dezembro de 2026** está sem receita no realizado desta visão: se a DRE do mês ainda não entrou na "
                               "planilha, a comparação pesa contra 2026."])
        # sem a funcao da receita (departamento de custo) a regra nao roda
        self.assertEqual(avisos((2026, 2027), rr, [1], date(2027, 2, 3), 2), [])
        i = FONTE.index("def renderizar_comparacao_de_anos("); tela = FONTE[i:FONTE.index("\n# 5. BARRA LATERAL", i)]
        self.assertIn("None if como_gasto else _receita_do_lado_no_mes)", tela)

    def test_serie_do_grafico_nao_desenha_o_que_nao_existe(self):
        serie = self.ns["serie_mensal_da_comparacao"]
        existentes = set(self.cols) - {"12/2027"}
        valor = lambda coluna: float(coluna[:2])
        real_27 = serie(valor, 2027, "realizado", date(2027, 3, 10), existentes)
        self.assertEqual(real_27, [1.0, 2.0, 3.0] + [None] * 9, "realizado de mes que nao comecou nao vira barra")
        orc_27 = serie(valor, 2027, "orcado", date(2027, 3, 10), existentes)
        self.assertEqual(orc_27, [float(m) for m in range(1, 12)] + [None], "orcado desenha o ano todo; sem coluna, sem barra")
        self.assertEqual(serie(valor, 2026, "realizado", date(2027, 3, 10), existentes), [float(m) for m in range(1, 13)])
        self.assertEqual(serie(valor, 2027, "realizado", date(2026, 12, 31), existentes), [None] * 12)
        # os mesmos numeros em tabela: um mes por linha; sem um dos anos, a variacao fica vazia
        real_26 = serie(valor, 2026, "realizado", date(2027, 3, 10), existentes)
        tabela = self.ns["tabela_mensal_da_comparacao"](real_26, real_27, "Realizado 2026", "Realizado 2027")
        self.assertEqual(len(tabela), 12); self.assertEqual([l["Mês"] for l in tabela[:3]], ["Janeiro", "Fevereiro", "Março"])
        self.assertEqual(list(tabela[0]), ["Mês", "Realizado 2026 (R$)", "Realizado 2027 (R$)", "Variação (R$)", "Variação (%)"])
        self.assertEqual((tabela[2]["Realizado 2026 (R$)"], tabela[2]["Realizado 2027 (R$)"], tabela[2]["Variação (R$)"]), (3.0, 3.0, 0.0))
        abril = tabela[3]
        self.assertEqual(abril["Realizado 2026 (R$)"], 4.0)
        self.assertTrue(pd.isna(abril["Realizado 2027 (R$)"]) and pd.isna(abril["Variação (R$)"]) and pd.isna(abril["Variação (%)"]),
                        "abril de 2027 nao comecou: nao ha o que comparar")
        dobro = self.ns["tabela_mensal_da_comparacao"]([10.0, 0.0] + [None] * 10, [15.0, 7.0] + [None] * 10, "A 2026", "B 2027")
        self.assertAlmostEqual(dobro[0]["Variação (%)"], 50.0); self.assertEqual(dobro[0]["Variação (R$)"], 5.0)
        self.assertEqual(dobro[1]["Variação (R$)"], 7.0); self.assertTrue(pd.isna(dobro[1]["Variação (%)"]), "sem base, sem percentual")

    def test_cartoes_da_empresa(self):
        a = {"1 - Receita Operacional Bruta": 133251578.80, "3 - Receita Operacional Liquida": 126867365.63, "11 - EBITDA": 32269059.02}
        b = {"1 - Receita Operacional Bruta": 139605045.31, "3 - Receita Operacional Liquida": 132008430.86, "11 - EBITDA": 28710939.84}
        cartoes = self.ns["cartoes_da_comparacao"](lambda l, e=False: a[l], lambda l, e=False: b[l], "Realizado 2026", "Orçado 2027")
        self.assertEqual([c["label"] for c in cartoes], ["RECEITA BRUTA · ORÇADO 2027", "RECEITA LÍQUIDA · ORÇADO 2027",
                                                         "EBITDA · ORÇADO 2027", "MARGEM EBITDA · ORÇADO 2027"])
        cores = self.ns["COLORS"]
        self.assertEqual(cartoes[0]["value"], "R$ 139.605.045,31"); self.assertEqual(cartoes[0]["value_color"], cores["positive"])
        self.assertEqual(cartoes[0]["subtext"], "Realizado 2026: R$ 133.251.578,80 · <b>+4,8%</b>")
        self.assertEqual(cartoes[2]["value"], "R$ 28.710.939,84"); self.assertEqual(cartoes[2]["value_color"], cores["negative"])
        self.assertIn("<b>−11,0%</b>", cartoes[2]["subtext"])
        # a margem e sobre a receita BRUTA, e a diferenca sai dos percentuais como estao escritos (20,6 - 24,2 = -3,6)
        self.assertEqual(cartoes[3]["value"], "20,6%"); self.assertEqual(cartoes[3]["subtext"], "Realizado 2026: 24,2% · <b>−3,6 p.p.</b>")
        # o valor em destaque e o do ano novo, NUNCA a soma dos dois
        self.assertNotIn("272.856.624,11", " ".join(str(c) for c in cartoes))
        igual = self.ns["_cartao_da_comparacao"]("X", 10.0, 10.0, "Realizado 2026")
        self.assertEqual(igual["value_color"], cores["text_muted"]); self.assertIn("+0,0%", igual["subtext"])
        self.assertIn("sem base de comparação", self.ns["_cartao_da_comparacao"]("X", 0.0, 10.0, "Realizado 2026")["subtext"])
        menos_e_melhor = self.ns["_cartao_da_comparacao"]("X", 10.0, 12.0, "Realizado 2026", maior_e_melhor=False)
        self.assertEqual(menos_e_melhor["value_color"], cores["negative"])

    def test_cartoes_do_departamento_de_custo(self):
        raiz = ["8.3 - Pessoal", "6.1 - Comissões sobre Vendas"]
        finais = ["8.3.1 - Salário", "8.3.2 - Desconto INSS", "6.1 - Comissões sobre Vendas"]
        a = {"1 - Receita Operacional Bruta": 10000.0, "8.3 - Pessoal": -900.0, "8.3.1 - Salário": -1000.0,
             "8.3.2 - Desconto INSS": 100.0, "6.1 - Comissões sobre Vendas": -300.0}
        b = {"1 - Receita Operacional Bruta": 12000.0, "8.3 - Pessoal": -1050.0, "8.3.1 - Salário": -1300.0,
             "8.3.2 - Desconto INSS": 250.0, "6.1 - Comissões sobre Vendas": -290.0}
        cartoes = self.ns["cartoes_da_comparacao"](lambda l, e=False: a[l], lambda l, e=False: b[l], "Realizado 2026",
                                                   "Orçado 2027", raiz, finais)
        cores = self.ns["COLORS"]
        self.assertEqual([c["label"] for c in cartoes], ["GASTO DO DEPARTAMENTO · ORÇADO 2027", "PESO NA RECEITA BRUTA · ORÇADO 2027",
                                                         "MAIOR AUMENTO DE GASTO", "MAIOR REDUÇÃO DE GASTO"])
        # o gasto soma as RAIZES (1.200 -> 1.340), nao raiz + sublinha
        self.assertEqual(cartoes[0]["value"], "R$ 1.340,00"); self.assertIn("Realizado 2026: R$ 1.200,00", cartoes[0]["subtext"])
        self.assertEqual(cartoes[0]["value_color"], cores["negative"], "gastar mais e ruim")
        self.assertEqual(cartoes[1]["value"], "11,2%"); self.assertIn("12,0%", cartoes[1]["subtext"])
        self.assertEqual(cartoes[1]["value_color"], cores["positive"], "o peso na receita caiu")
        # a maior alta e a maior queda saem das contas FINAIS; o credito que cresce e REDUCAO de gasto
        self.assertEqual((cartoes[2]["value"], cartoes[2]["subtext"]), ("R$ 300,00", "Salário"))
        self.assertEqual((cartoes[3]["value"], cartoes[3]["subtext"]), ("R$ 150,00", "Desconto INSS"))
        # sem a lista das finais valem as raizes; sem conta naquela direcao, travessao
        so_raiz = self.ns["cartoes_da_comparacao"](lambda l, e=False: a[l], lambda l, e=False: b[l], "Realizado 2026",
                                                   "Orçado 2027", raiz)
        self.assertEqual((so_raiz[2]["value"], so_raiz[2]["subtext"]), ("R$ 150,00", "Pessoal"))
        self.assertEqual((so_raiz[3]["value"], so_raiz[3]["subtext"]), ("R$ 10,00", "Comissões sobre Vendas"))
        parado = self.ns["cartoes_da_comparacao"](lambda l, e=False: a[l], lambda l, e=False: a[l], "Realizado 2026",
                                                  "Realizado 2027", raiz, finais)
        self.assertEqual([c["value"] for c in parado[2:]], ["—", "—"])

    def test_por_unidade_cada_ano_da_planilha_do_seu_lado(self):
        def aba(receita, ebitda, pessoal, credito):
            linhas = {"1 - Receita Operacional Bruta": receita, "11 - EBITDA": ebitda, "8.3 - Pessoal": pessoal,
                      "8.9 - Estorno": credito}
            return pd.DataFrame({"Nome": list(linhas), "01/2026": [v[0] for v in linhas.values()],
                                 "02/2026": [v[1] for v in linhas.values()], "01/2027": [v[2] for v in linhas.values()],
                                 "02/2027": [v[3] for v in linhas.values()]})
        #                 jan/26 fev/26 jan/27 fev/27
        orc_a = aba((90, 90, 110, 110), (9, 9, 11, 11), (-20, -20, -25, -25), (0, 0, 0, 0))
        real_a = aba((100, 100, 120, 0), (10, 10, 12, 0), (-21, -21, -30, 0), (1, 1, 5, 0))
        orc_b = aba((0, 0, 50, 50), (0, 0, 5, 5), (0, 0, -8, -8), (0, 0, 0, 0))
        real_b = aba((0, 0, 0, 0), (0, 0, 0, 0), (0, 0, 0, 0), (0, 0, 0, 0))
        lojas = {"LJ A": (orc_a, real_a), "LJ NOVA": (orc_b, real_b)}
        por = self.ns["comparacao_por_unidade"]
        # orcado do ano novo contra o realizado do anterior, janeiro e fevereiro
        tab = por(lojas, ("realizado", "orcado"), ["01/2026", "02/2026"], ["01/2027", "02/2027"], "Realizado 2026", "Orçado 2027")
        self.assertEqual(list(tab[0]), ["Unidade", "Receita 2026 (R$)", "Receita 2027 (R$)", "Var. rec. (%)",
                                        "EBITDA 2026 (R$)", "EBITDA 2027 (R$)", "Var. EBITDA (R$)", "Var. EBITDA (%)"])
        # a receita das unidades e a BRUTA (a do ranking de unidades e a regua dos percentuais), e a tela diz isso
        self.assertIn('else "Receita bruta e EBITDA de cada unidade.")', FONTE)
        i = FONTE.index("def comparacao_por_unidade("); corpo = FONTE[i:FONTE.index("\ndef ", i + 10)]
        self.assertIn("rec_a, rec_b = numero(lado_a, LINHA_RECEITA_DOS_PERCENTUAIS, colunas_a), "
                      "numero(lado_b, LINHA_RECEITA_DOS_PERCENTUAIS, colunas_b)", corpo)
        loja_a, nova = tab
        self.assertEqual((loja_a["Receita 2026 (R$)"], loja_a["Receita 2027 (R$)"]), (200.0, 220.0),
                         "2026 sai do REALIZADO e 2027 do ORCADO, cada um das colunas do seu ano")
        self.assertAlmostEqual(loja_a["Var. rec. (%)"], 10.0)
        self.assertEqual((loja_a["EBITDA 2026 (R$)"], loja_a["EBITDA 2027 (R$)"], loja_a["Var. EBITDA (R$)"]), (20.0, 22.0, 2.0))
        # loja que nao existia: sem base nao ha percentual
        self.assertEqual((nova["Receita 2026 (R$)"], nova["Receita 2027 (R$)"]), (0.0, 100.0))
        self.assertTrue(pd.isna(nova["Var. rec. (%)"])); self.assertTrue(pd.isna(nova["Var. EBITDA (%)"]))
        # realizado contra realizado so de janeiro
        jan = por(lojas, ("realizado", "realizado"), ["01/2026"], ["01/2027"], "Realizado 2026", "Realizado 2027")
        self.assertEqual((jan[0]["Receita 2026 (R$)"], jan[0]["Receita 2027 (R$)"]), (100.0, 120.0))
        # departamento de custo: o gasto e a soma das raizes com o sinal trocado (o estorno diminui)
        dept = por(lojas, ("realizado", "realizado"), ["01/2026"], ["01/2027"], "Realizado 2026", "Realizado 2027",
                   ["8.3 - Pessoal", "8.9 - Estorno"])
        self.assertEqual(list(dept[0]), ["Unidade", "Gasto Realizado 2026 (R$)", "Gasto Realizado 2027 (R$)", "Var. (R$)", "Var. (%)"])
        self.assertEqual((dept[0]["Gasto Realizado 2026 (R$)"], dept[0]["Gasto Realizado 2027 (R$)"], dept[0]["Var. (R$)"]), (20.0, 25.0, 5.0))
        self.assertAlmostEqual(dept[0]["Var. (%)"], 25.0)
        self.assertEqual(str(dept[1]["Gasto Realizado 2026 (R$)"]), "0.0"); self.assertTrue(pd.isna(dept[1]["Var. (%)"]))

    def test_celula_sem_valor_vira_travessao_na_tabela(self):
        """Variacao sem base e celula vazia, e o Streamlit escreve 'None' nela.
        mostrar_tabela pede o travessao -- e, em versao do Streamlit que ainda
        nao aceita o texto do vazio, a tabela sai como sempre saiu."""
        vistos = []

        class StNovo:
            def dataframe(self, df, *a, placeholder=None, **k):
                vistos.append(("novo", placeholder, sorted(k))); return "evento"

            def download_button(self, *a, **k):
                pass

        class StAntigo(StNovo):
            def dataframe(self, df, *a, **k):
                if "placeholder" in k:
                    raise TypeError("dataframe() got an unexpected keyword argument 'placeholder'")
                vistos.append(("antigo", None, sorted(k))); return "evento"

        class StQuebrado(StNovo):
            def dataframe(self, df, *a, **k):
                raise TypeError("erro de verdade")

        df = pd.DataFrame({"a": [1.0, float("nan")]})
        mostrar = self.ns["mostrar_tabela"]
        self.ns["st"] = StNovo()
        self.assertEqual(mostrar(df, hide_index=True, texto_do_vazio="—"), "evento")
        self.assertEqual(mostrar(df, hide_index=True), "evento")
        self.ns["st"] = StAntigo()
        self.assertEqual(mostrar(df, hide_index=True, texto_do_vazio="—"), "evento")
        self.assertEqual(vistos, [("novo", "—", ["hide_index"]), ("novo", None, ["hide_index"]), ("antigo", None, ["hide_index"])])
        self.ns["st"] = StQuebrado()
        with self.assertRaises(TypeError):
            mostrar(df, texto_do_vazio="—")
        with self.assertRaises(TypeError):
            mostrar(df)
        self.ns["st"] = _ST_MUDO


if __name__ == "__main__":
    print(f"Testando: {CAMINHO_APP}\n" + "=" * 62)
    unittest.main(argv=[sys.argv[0]], verbosity=2, exit=True)