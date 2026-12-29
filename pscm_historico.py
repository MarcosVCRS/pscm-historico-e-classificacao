# -*- coding: utf-8 -*-
"""
PSCM – Histórico e classificação: ZPS_PO, ME5A, Manufacturing Management e necessidades CN43N/CN47N/CN52N (versão 0.5)
====================================================================

O que este script faz, em ordem:
  1. Procura, no Box Drive, todas as extrações diárias de ZPS_PO e ME5A
     (inclusive dentro das subpastas de ano/mês e da pasta Older).
  2. Lê a data de cada arquivo pelo NOME (não pela aba) e escolhe um arquivo por dia.
  3. Lê cada arquivo uma única vez e guarda uma cópia enxuta em cache
     (nas próximas execuções, só os arquivos novos são lidos -> rápido).
  4. Monta o histórico de mudanças:
       ZPS_PO: PO + item -> novo, data adiada, data antecipada, entregue, saiu, voltou
       ME5A:   RC + item -> nova, data alterada, saiu (virou PO ou foi eliminada), voltou
  5. Calcula, no arquivo mais recente, as classes e o nível de escalonamento
     com as regras confirmadas pelo Marcos.
  6. Marca o que está na carteira (lista de projetos do Internal Trade).
  7. Grava UM arquivo único e conectado – PSCM_dados.xlsx – com as tabelas ligadas por chaves
     (projeto, chave_po, chave_rc), pronto para o Power Query / Power BI.
     Opcional: o mesmo conteúdo num banco SQLite (pscm.db) e em CSVs soltos.
  8. (Opcional) Compara o resultado com uma exportação da Base_PCSM.
  9. Manufacturing Management (semanal): histórico por ID, KPI de Reprogramação automático
     (L/J/K contra a semana anterior; baseline = primeira vez que o ID apareceu) e ligação
     PO -> atividade de fábrica pelo WBS (folga = início da atividade - data de entrega do PO).
 10. Escalonamento: lista dos POs que pedem cobrança, com comprador (Purch. Group -> Buyer).
 10b. Necessidades (CN52N): cada material que o projeto precisa, classificado em coberto por PO,
     RC pendente, atendido (baixado do estoque) ou "Sem PO nem RC" (candidata a lacuna); folga contra a entrega do PO.
     CN43N vira o dicionário de WBS (nome, status) e CN47N as atividades/marcos da rede.
 11. Modo automático: "python pscm_historico.py --vigiar" fica de olho nas pastas e
     reprocessa sozinho sempre que entra um arquivo novo.

Regras usadas (confirmadas pelo Marcos – ver documentos do Projeto):
  - Projeto = 10 primeiros caracteres do WBS (ex.: IHL-000285).
  - ZPS_PO: Material vazio = serviço; Deliv. Complete vazio = aberto, "X" = entregue.
    Delivery Date = data combinada atual (sobrescrita a cada remarcação).
    Classe (material aberto), com dias = data de referência - Delivery Date:
        dias > 365 -> PNE | 1 a 365 -> Atrasado | -30 a 0 -> A vencer | < -30 -> No prazo
    Serviço -> "Serviço – execução a confirmar" (fora do nível de risco).
  - Remarcação: chave PO + item; adiamento = Delivery Date posterior à anterior;
    antecipação é contada à parte.
  - Nível (provisório; vale o mais grave): 1 adiamento -> Atenção;
    2 -> Cobrar justificativa formal; 3+ ou mais de 30 dias acumulados -> Escalar com urgência.
    O nível só vale para material aberto (serviço e item entregue ficam sem nível).
  - ME5A: só RCs sem PO. Deletion Indicator diferente de "No" = RC eliminada.
    A regra de prazo da RC NÃO está confirmada: o script só calcula idade e dias até a data pedida.

Somente leitura: o script NUNCA altera os arquivos do SAP. Ele só grava na PASTA_SAIDA.

Como rodar (Anaconda já instalado):
    python pscm_historico.py            -> roda uma vez (se não houver arquivo novo, não refaz nada)
    python pscm_historico.py --forcar   -> refaz a saída mesmo sem arquivo novo
    python pscm_historico.py --vigiar   -> fica rodando e atualiza sozinho quando chega arquivo novo
Primeira execução: demora (lê todo o histórico). As seguintes: só os arquivos novos.

Mudanças da versão 0.5 (revisão):
  - A assinatura só é gravada se o PSCM_dados.xlsx foi gravado de fato (arquivo aberto no Excel não trava mais
    as próximas rodadas) e se nenhum arquivo ficou pendente.
  - Erro passageiro de leitura (arquivo do Box ainda sincronizando, travado) não é mais guardado como definitivo.
  - O cache de TODAS as fontes leva em conta o mapeamento de colunas (VERSAO_CACHE + colunas). A 1ª execução
    da 0.5 relê todo o histórico uma vez.
  - Chave duplicada: vale a linha com data (antes a linha sem data podia vencer).
  - Item que some da extração e volta: a data é comparada com a última conhecida (o adiamento não se perde)
    e entra o evento "voltou".
  - Item de PO/RC sem zeros à esquerda ("00010" = "10"), para não gerar eventos falsos entre formatos .xls/.xlsx.
  - Progresso da manufatura normalizado para 0–1 em todas as semanas (antes "concluída" podia disparar em 1%).
  - Nível de escalonamento só para material aberto.
  - Escalonamento por folga negativa inclui também POs "No prazo" (ESCALONAMENTO["classes_folga"]).
  - Dia com extração truncada (queda brusca de linhas) é pulado no histórico (QUEDA_MAXIMA_LINHAS).
  - Arquivo com tamanho ainda mudando fica para a próxima rodada.
  - Carteira/compradores: cabeçalho com células vazias não derruba mais o script; as abas ficam em cache.
  - Ligação PO -> fábrica com WBS normalizado; necessidades com aviso de quantidade de PO insuficiente.
  - Classificação vetorizada (mais rápida), metadados de leitura preservados para arquivos em cache,
    limpeza automática do cache antigo e erros do --vigiar gravados no log.
"""

import os
import re
import sys
import time
import json
import hashlib
from datetime import date, datetime, timedelta
from pathlib import Path
from concurrent.futures import ProcessPoolExecutor, as_completed

import numpy as np
import pandas as pd

VERSAO = "0.5"
# Aumente este número para forçar a releitura de todos os arquivos (ex.: mudou a forma de ler/converter).
VERSAO_CACHE = 2

# =============================================================================
# 1. CONFIGURAÇÃO  (ajuste aqui; o resto do código não precisa mudar)
# =============================================================================

# Raiz da pasta "Projetos" no Box Drive. Se ficar None, o script tenta achar sozinho
# em C:\Users\<você>\Box\Projetos.
RAIZ_PROJETOS = None   # ex.: r"C:\Users\223000000\Box\Projetos"

PASTA_ZPS  = r"03 - Analise Diversas\4 - ZPS_PO"   # relativo à RAIZ_PROJETOS
PASTA_ME5A = r"03 - Analise Diversas\2 - ME5A"

# Onde gravar os resultados (cache + CSVs). Use uma pasta SUA, fora das pastas do SAP.
PASTA_SAIDA = None     # ex.: r"C:\Users\223000000\Box\Base_PCSM\dados_python"

# Lista de projetos do Internal Trade (a carteira). Deixe None para não filtrar.
LISTA_PROJETOS = {
    # "ME5A_MAIS_RECENTE" = usa a aba "Projetos" que já vem no ME5A mais recente
    # (55 projetos: código, nome e responsável). Ou informe o caminho de outro arquivo.
    "arquivo": "ME5A_MAIS_RECENTE",
    "aba": "Projetos",
    "linha_cabecalho": None,  # None = detectar sozinho
    "coluna_codigo": None,    # coluna com IHL-xxxxxx; None = detectar (ex.: "ZPS_PO e CJI5")
    "colunas_extras": ["Nome do Projeto", "Resposáveis", "Responsáveis", "Y/N"],
}

# Ler histórico a partir desta data (acelera a primeira execução). None = tudo.
DATA_INICIO = date(2025, 1, 1)

# Correções manuais de data de arquivo (nome do arquivo -> data correta "aaaa-mm-dd").
# Use quando o nome tiver a data errada. Ex.: ME5A 05.09.2026 que está na pasta de outubro.
CORRECOES_DATA = {
    # "ME5A 05.09.2026.XLSX": "2026-10-05",
    # "ME5A 06.09.2026.XLSX": "2026-10-06",
}

# Arquivos para ignorar sempre (nome exato).
IGNORAR_ARQUIVOS = {
    "ZPS_PO 13.05.2026.xls",   # 63 MB; segundo o AMP, o conteúdo é de ME5A, não de ZPS_PO
}

# Sufixos de nome que indicam cópia/derivado. Se no mesmo dia houver um arquivo "limpo",
# o limpo vence; estes só são usados quando forem a única opção do dia.
SUFIXOS_SECUNDARIOS = ["(1)", "(2)", "atualizado", "iobeya", "copia", "cópia"]
SUFIXOS_SEMPRE_IGNORAR = ["iobeya"]   # versão preparada para o iObeya: nunca usar

# Exportação da Base_PCSM para comparar (opcional). CSV ou XLSX com uma linha por PO + item.
COMPARAR_BASE = {
    "arquivo": None,          # ex.: r"C:\...\itens_base_pcsm.xlsx"
    "aba": None,
    "col_po": "P.O. NO.",
    "col_item": "P.O.ITEM",
    "col_classe": "Classe",
    "col_adiamentos": None,   # nome da coluna de nº de remarcações na Base, se existir
}

PASTA_MANUF = r"03 - Analise Diversas\5 - Manufacturing Management"
# Só o formato novo (aba WK_ATUAL, a partir de ~Week 44). O formato antigo (aba "Gestão Manufatura")
# tem "Unique ID" repetido por linha e não serve como chave do histórico.
MANUF_SO_FORMATO_NOVO = True
# KPI de Reprogramação (regras do kit; provisórias até confirmar com quem montou o KPI)
KPI_HORIZONTE_DIAS = 91          # Início - data de referência < 91 dias -> Short Term
KPI_META = 0.90

# Escalonamento para o Procurement (provisório; validar com a gestora)
ESCALONAMENTO = {
    "classes": ["Atrasado", "A vencer"],                       # critério de remarcações: só material aberto nessas classes
    "niveis": ["Escalar com urgência", "Cobrar justificativa formal"],
    "incluir_folga_negativa": True,   # também entra se o material chega depois do início da atividade de fábrica
    # classes que entram pelo critério de folga negativa (PO "No prazo" que chega depois da fábrica também é risco)
    "classes_folga": ["Atrasado", "A vencer", "No prazo"],
    "so_carteira": True,              # só projetos da carteira (Internal Trade)
}

# Exports de projeto do SAP (só o arquivo mais recente de cada um é usado; pastas opcionais)
PASTA_CN43N = r"04 - Apresentação semanal\Base\CN43N"
PASTA_CN47N = r"04 - Apresentação semanal\Base\CN47N"
PASTA_CN52N = r"04 - Apresentação semanal\Base\CN52N"

# Necessidades (CN52N) – regras provisórias; validar com a gestora
NECESSIDADES = {
    "horizonte_lacuna_dias": 90,   # sem PO/RC e necessidade em menos de X dias = prioridade 1
    # Concentração de datas por projeto: DESLIGADA (1.01). Componentes da mesma atividade têm a mesma data,
    # então concentrar é normal. Para religar, use p.ex. 0.15.
    "data_padrao_min_pct": 1.01,
    "data_padrao_min_linhas": 10,
    "data_valida_de": "2020-01-01",   # datas de necessidade fora desta faixa = suspeitas (há 2004 e 2047 no SAP)
    "data_valida_ate": "2035-12-31",
    # Tipos de necessidade que entram como "Sem PO nem RC" quando nada casa. No export de 03/12, AR e SB casaram
    # com a ZPS_PO em taxas parecidas (~42–45%), então todos entram. Para tratar SB (ordem planejada) à parte,
    # deixe só ["AR", "BB"]: as SB sem PO viram "Sem PO (ordem planejada)".
    "tipos_lacuna": ["AR", "SB", "BB"],
}

# Padrão do código de projeto (10 primeiros caracteres do WBS). Para incluir os EHL: r"[IE]HL-\d{6}"
PADRAO_PROJETO = r"IHL-\d{6}"

# Proteção contra extração truncada: se um dia vier com menos de (1 - X) das linhas do dia anterior aceito,
# esse dia é pulado no histórico (evita uma onda falsa de "saiu" + "novo"). None = desligado.
QUEDA_MAXIMA_LINHAS = 0.30
QUEDA_MINIMO_LINHAS = 200   # só aplica a proteção se o dia anterior tinha pelo menos isso de linhas

# Saídas
ARQUIVO_UNICO = "PSCM_dados.xlsx"   # o arquivo conectado que a Base_PCSM / Power BI leem
GERAR_SQLITE = True                 # também grava pscm.db (banco SQLite, mesmo conteúdo)
GERAR_CSV = False                   # True = grava também os CSVs soltos (versão 0.1)
LIMPAR_CACHE_ANTIGO = True          # apaga do cache os arquivos que não são mais usados

# Modo --vigiar: de quanto em quanto tempo olhar as pastas (minutos)
VIGIAR_A_CADA_MIN = 10
# Arquivo modificado há menos de X minutos é considerado "ainda sendo salvo/sincronizado"
ESPERAR_ARQUIVO_MIN = 2
# Antes de ler um arquivo novo, confere se o tamanho ficou parado por X segundos (Box ainda baixando)
CONFERIR_TAMANHO_SEG = 2

# Leitura em paralelo (processos). 1 = sem paralelismo.
PROCESSOS = max(1, min(4, (os.cpu_count() or 2) - 1))

# Formato dos CSVs de saída (Excel PT-BR abre direto)
CSV_SEP = ";"
CSV_DECIMAL = ","
CSV_ENCODING = "utf-8-sig"

# Ordem de gravidade do nível (para "pior nível" e ordenação)
GRAVIDADE_NIVEL = {"": 0, "Atenção": 1, "Cobrar justificativa formal": 2, "Escalar com urgência": 3}
NIVEL_POR_GRAVIDADE = {v: k for k, v in GRAVIDADE_NIVEL.items()}

# =============================================================================
# 2. DEFINIÇÃO DAS FONTES
# =============================================================================

FONTES = {
    "ZPS_PO": {
        "pasta": PASTA_ZPS,
        # aceita: ZPS_PO 02.12.2026 | ZPS_PO - 31.03.2025 | ZPSPO 20.10.2025 | zps_PO 20220621
        "regex": re.compile(r"^zps_?po\s*-?\s*(?P<data>\d{2}[.\-]\d{2}[.\-]\d{2,4}|\d{8})(?P<resto>.*)$", re.I),
        "colunas_ancora": ["P.O. NO.", "P.O.ITEM"],          # para achar a linha do cabeçalho
        "chave": ["po", "po_item"],
        # nome padronizado -> nomes possíveis no arquivo (comparação sem maiúsc./espaços/pontos)
        "colunas": {
            "wbs":            ["WBS Element", "WBS", "BWS"],
            "wbs_descricao":  ["WBS Description"],
            "rc":             ["Purch. Req", "Purch. Req."],
            "rc_item":        ["Purch. Req. Item"],
            "rc_data_pedida": ["PR Deliev. Date", "PR Deliv. Date"],
            "grupo_material": ["Mat. Group"],
            "material":       ["Material"],
            "material_desc":  ["Mat Desc", "Mat. Desc"],
            "po":             ["P.O. NO.", "PO NO.", "P.O. No"],
            "po_item":        ["P.O.ITEM", "P.O. ITEM", "PO Item"],
            "po_data":        ["P.O.Doc.Date", "PO Doc Date"],
            "fornecedor":     ["Vendor"],
            "fornecedor_nome":["Vendor Name"],
            "fornecedor_pais":["Vendor Country"],
            "delivery_date":  ["Delivery Date"],
            "qtd_po":         ["PO Quantity"],
            "qtd_gr":         ["GR Quantity"],
            "gr_data":        ["GR Date"],
            "deliv_complete": ["Deliv. Complete"],
            "goods_receipt":  ["Goods Receipt"],
            "grupo_compras":  ["Purch. Group"],
            "procurement":    ["Procurement"],
        },
        "obrigatorias": ["po", "po_item", "delivery_date"],
        "datas": ["delivery_date", "po_data", "rc_data_pedida", "gr_data"],
        "numeros": ["qtd_po", "qtd_gr"],
        "sem_zeros": ["po", "po_item", "rc", "rc_item"],   # códigos comparados sem zeros à esquerda
    },
    "ME5A": {
        "pasta": PASTA_ME5A,
        # aceita: ME5A 02.12.2026 | ME5A - 01.04.2026 | Me5a 05-05-26 | me5a 20220621
        "regex": re.compile(r"^me5a\s*-?\s*(?P<data>\d{2}[.\-]\d{2}[.\-]\d{2,4}|\d{8})(?P<resto>.*)$", re.I),
        "colunas_ancora": ["Purchase Requisition", "Item of Requisition"],
        "chave": ["rc", "rc_item"],
        "colunas": {
            "wbs":              ["WBS Element", "WBS", "BWS"],
            "grupo_compras":    ["Purchasing Group"],
            "material":         ["Material"],
            "texto":            ["Short Text"],
            "rc":               ["Purchase Requisition"],
            "rc_item":          ["Item of Requisition"],
            "unidade":          ["Unit of Measure"],
            "rc_data":          ["Requisition Date"],
            "liberacao_data":   ["Release Date"],
            "data_pedida":      ["Deliv. date(From/to)", "Deliv. date (From/to)", "Delivery Date"],
            "po":               ["Purchase Order"],
            "qtd_pedida":       ["Quantity Requested", "Quantity"],
            "qtd_ja_pedida":    ["Quantity Ordered"],
            "fornecedor_nome":  ["Name of Vendor"],
            "deletion":         ["Deletion Indicator"],
            "processing_status":["Processing status"],
            "comprador":        ["Compradores"],        # coluna acrescentada à mão (2026)
            "status_planilha":  ["Status"],             # coluna acrescentada à mão (2026); regra não confirmada
        },
        "obrigatorias": ["rc", "rc_item"],
        "datas": ["rc_data", "liberacao_data", "data_pedida"],
        "numeros": ["qtd_pedida", "qtd_ja_pedida"],
        "sem_zeros": ["rc", "rc_item", "po"],
    },
    "MANUF": {
        "pasta": PASTA_MANUF,
        # aceita: Manufacturing Management - Week 48 | Manufacturing Managment - week47 | ... Week 43X
        "regex": re.compile(r"^manufacturing\s*manag(?:e)?ment\s*-?\s*week\s*(?P<semana>\d{1,2})(?P<resto>.*)$", re.I),
        "por_semana": True,
        "abas": ["WK_ATUAL"] if MANUF_SO_FORMATO_NOVO else ["WK_ATUAL", "Gestão Manufatura"],
        "colunas_ancora": ["Project", "WBS"],
        "chave": ["id"],
        "colunas": {
            "id":               ["ID", "Unique ID"],
            "projeto_nome":     ["Project"],
            "business":         ["Business"],
            "wbs":              ["WBS"],
            "sequencia":        ["Ativity Sequence", "Activity Sequence"],
            "componente":       ["Component Name", "Componente Name"],
            "area":             ["Area", "Área / Descrição"],
            "fabrica":          ["Factory", "Fábrica"],
            "status_atividade": ["Activity Status 2.0", "Activity Status"],
            "progresso":        ["Phisical progress", "Physical progress"],
            "ciclo":            ["cycle", "Ciclo"],
            "prorrogacao":      ["Prorrogation"],
            "ciclo_total":      ["Total Cycle"],
            "inicio":           ["Início", "Inicio"],
            "fim":              ["Fim"],
            "semana_planilha":  ["Week"],
            "ishikawa":         ["Ishikawa Classification"],
            "obs":              ["OBS"],
            "p6_id":            ["P6-ID-Key"],
            "internal_trade":   ["Internal Trade"],
            "material":         ["Material Number"],
        },
        "obrigatorias": ["id", "wbs", "inicio"],
        "datas": ["inicio", "fim"],
        "numeros": ["progresso", "ciclo", "prorrogacao", "ciclo_total"],
    },
    "CN43N": {
        "pasta": PASTA_CN43N, "opcional": True, "so_ultimo": True,
        "regex": re.compile(r"^cn43n\s*-?\s*(?P<data>\d{2}[.\-]\d{2}[.\-]\d{2,4}|\d{8})(?P<resto>.*)$", re.I),
        "colunas_ancora": ["WBS element", "Status"],
        "chave": ["wbs"],
        "colunas": {
            "projeto_def":  ["Project definition"],
            "projeto_desc": ["Project Description"],
            "wbs":          ["WBS element"],
            "wbs_nome":     ["Name"],
            "status":       ["Status"],
            "nivel":        ["Level"],
            "conta":        ["Acct asst elem.ind."],
            "chave_ra":     ["Results Analysis Key"],
        },
        "obrigatorias": ["wbs"],
        "datas": [],
        "numeros": ["nivel"],
    },
    "CN47N": {
        "pasta": PASTA_CN47N, "opcional": True, "so_ultimo": True,
        "regex": re.compile(r"^cn47n\s*-?\s*(?P<data>\d{2}[.\-]\d{2}[.\-]\d{2,4}|\d{8})(?P<resto>.*)$", re.I),
        # exige uma data de atividade: assim um export de componentes (layout da CN52N) é recusado
        "colunas_ancora": ["Network", "Activity", "Latest finish date (basic)"],
        "chave": ["rede", "atividade"],
        "colunas": {
            "projeto_def":       ["Project definition"],
            "rede":              ["Network"],
            "atividade":         ["Activity"],
            "atividade_desc":    ["Activity desc.", "Activity description"],
            "wbs":               ["WBS element"],
            "status":            ["Status"],
            "inicio_mais_cedo":  ["Earliest start date (basic)", "Earl. start date (basic)"],
            "inicio_mais_tarde": ["Latest start date (basic)", "Latest start (basic)"],
            "fim_mais_cedo":     ["Earliest finish date (basic)", "Earl. finish date (basic)"],
            "fim_mais_tarde":    ["Latest finish date (basic)"],
            "inicio_real":       ["Actual start", "Actual start date"],
            "fim_real":          ["Actual finish", "Actual finish date"],
            "ref_externa":       ["External activity reference"],
        },
        "obrigatorias": ["rede", "atividade"],
        "datas": ["inicio_mais_cedo", "inicio_mais_tarde", "fim_mais_cedo", "fim_mais_tarde", "inicio_real", "fim_real"],
        "numeros": [],
    },
    "CN52N": {
        "pasta": PASTA_CN52N, "opcional": True, "so_ultimo": True,
        "regex": re.compile(r"^cn52n\s*-?\s*(?P<data>\d{2}[.\-]\d{2}[.\-]\d{2,4}|\d{8})(?P<resto>.*)$", re.I),
        "colunas_ancora": ["Material", "Requirements date"],
        "chave": ["item"],
        "colunas": {
            "projeto_def":      ["Project definition"],
            "wbs":              ["WBS element"],
            "rede":             ["Network"],
            "atividade":        ["Activity"],
            "reserva":          ["Reservation"],
            "item":             ["Item"],
            "material":         ["Material"],
            "material_desc":    ["Material text"],
            "grupo_material":   ["Material group"],
            "unidade":          ["Unit of entry"],
            "unidade_base":     ["Base unit of measure"],
            # "Reqmts quantity" é a quantidade da necessidade. "Required quantity" veio 0 nas linhas com retirada
            # (export real de 03/12), então não serve para comparar com "Quantity withdrawn".
            "qtd_necessaria":   ["Reqmts quantity", "Requirement quantity"],
            "qtd_required":     ["Required quantity"],
            "qtd_retirada":     ["Quantity withdrawn"],
            "qtd_falta":        ["Shortfall quantity"],
            "peca_faltante":    ["Missing part"],
            "data_necessidade": ["Requirements date"],
            "data_necessidade_limite": ["Latest reqmts date"],
            "prazo_entrega_dias": ["Delivery time (days)"],
            "tipo_necessidade": ["Requirement type"],
            "categoria_ordem":  ["Description of order category"],
            "status":           ["Status"],
            "categoria_item":   ["Item category"],
            "item_bom":         ["BOM item"],
            "ordem_planejada":  ["Planned order"],
            "necessidade_origem": ["Pegged requirements"],
            "grupo_compras":    ["Purchasing group"],
            "numero_mudanca":   ["Change Number"],
        },
        "obrigatorias": ["material", "data_necessidade"],
        "datas": ["data_necessidade", "data_necessidade_limite"],
        "numeros": ["qtd_necessaria", "qtd_required", "qtd_retirada", "qtd_falta", "prazo_entrega_dias"],
    },
}

# =============================================================================
# 3. FUNÇÕES AUXILIARES
# =============================================================================

LOG_LINHAS = []
ME5A_MAIS_RECENTE = None   # preenchido durante a execução
ULTIMOS = {}               # fonte -> (data, cache) do arquivo mais recente
CACHE_DIR = None           # pasta do cache (definida em principal)
USADOS_CACHE = set()       # nomes de arquivos do cache usados nesta execução (o resto pode ser apagado)
PENDENTES = []             # arquivos que ficaram para a próxima rodada (impede gravar a assinatura)
DIAS_PULADOS = {}          # fonte -> datas puladas no histórico por extração truncada


def log(msg):
    linha = f"[{datetime.now():%H:%M:%S}] {msg}"
    print(linha, flush=True)
    LOG_LINHAS.append(linha)


def achar_raiz():
    if RAIZ_PROJETOS:
        return Path(RAIZ_PROJETOS)
    candidatos = [
        Path(os.environ.get("USERPROFILE", "")) / "Box" / "Projetos",
        Path.home() / "Box" / "Projetos",
    ]
    for c in candidatos:
        if c.exists():
            return c
    raise SystemExit("Não achei a pasta Projetos do Box. Preencha RAIZ_PROJETOS no topo do script.")


def pasta_saida():
    return Path(PASTA_SAIDA) if PASTA_SAIDA else Path(__file__).resolve().parent / "saida_pscm"


def normalizar_nome_coluna(s):
    return re.sub(r"[\s._\-()/]", "", str(s)).lower()


def cabecalho_unico(valores):
    """Nomes de coluna limpos e únicos: célula vazia vira col_N; repetidos ganham _2, _3...
    (evita que df['nan'] devolva várias colunas e quebre o .str)."""
    nomes, vistos = [], {}
    for i, v in enumerate(valores):
        n = str(v).strip() if pd.notna(v) and str(v).strip() not in ("", "nan", "None") else f"col_{i + 1}"
        if n in vistos:
            vistos[n] += 1
            n = f"{n}_{vistos[n]}"
        else:
            vistos[n] = 1
        nomes.append(n)
    return nomes


def data_do_nome(texto, mes_pasta=None, ano_pasta=None):
    """'02.12.2026' | '05-05-26' | '08-29-2022' | '20220621' -> date (ou None).
    Quando dia/mês são ambíguos, usa o mês da pasta (ex.: '08 - Agosto') para decidir."""
    t = texto.strip()
    try:
        if re.fullmatch(r"\d{8}", t):
            return datetime.strptime(t, "%Y%m%d").date()
        p1, p2, a = (int(x) for x in re.split(r"[.\-]", t))
        if a < 100:
            a += 2000
        opcoes = []
        for d, m in ((p1, p2), (p2, p1)):          # dd.mm primeiro; mm.dd como alternativa
            try:
                opcoes.append(date(a, m, d))
            except ValueError:
                pass
        if not opcoes:
            return None
        if mes_pasta:
            for o in opcoes:
                if o.month == mes_pasta and (ano_pasta is None or o.year == ano_pasta):
                    return o
        return opcoes[0]
    except Exception:
        return None


def data_da_semana(semana, pasta, modificado):
    """Week NN -> segunda-feira daquela semana ISO. O ano vem de uma pasta 'aaaa' no caminho;
    se não houver, do ano em que o arquivo foi salvo (voltando 1 ano se cair no futuro)."""
    anos = [int(p) for p in pasta.parts if re.fullmatch(r"20\d{2}", p)]
    if anos:
        try:
            return date.fromisocalendar(anos[-1], semana, 1)
        except ValueError:
            return None
    # sem pasta de ano: entre ano-1, ano e ano+1, fica a data mais próxima de quando o arquivo foi salvo
    # (ex.: "Week 1" de 2027 salvo em 30/12/2026 -> 04/01/2027, e não 29/12/2025)
    ref = modificado.date() if hasattr(modificado, "date") else modificado
    opcoes = []
    for a in (ref.year - 1, ref.year, ref.year + 1):
        try:
            opcoes.append(date.fromisocalendar(a, semana, 1))
        except ValueError:
            pass
    opcoes = [d for d in opcoes if d <= date.today() + timedelta(days=7)]
    return min(opcoes, key=lambda d: abs((d - ref).days)) if opcoes else None


def listar_arquivos(raiz, nome_fonte, cfg):
    """Varre a pasta da fonte (recursivo) e devolve um DataFrame com 1 linha por arquivo."""
    base = raiz / cfg["pasta"]
    if not base.exists():
        if cfg.get("opcional"):
            log(f"  [{nome_fonte}] pasta não encontrada ({base}); fonte ignorada.")
            return pd.DataFrame(columns=["fonte", "arquivo", "caminho", "pasta", "status", "motivo",
                                         "data_ref", "secundario", "modificado"])
        raise SystemExit(f"Pasta não encontrada: {base}")
    linhas = []
    hoje = date.today()
    for pasta, _, arquivos in os.walk(base):
        for nome in arquivos:
            caminho = Path(pasta) / nome
            ext = caminho.suffix.lower()
            if ext not in (".xlsx", ".xls", ".xlsm"):
                continue
            if nome.startswith("~$"):
                continue  # arquivo temporário do Excel aberto
            stem = caminho.stem
            m = cfg["regex"].match(stem)
            reg = {"fonte": nome_fonte, "arquivo": nome, "caminho": str(caminho),
                   "pasta": str(Path(pasta).relative_to(base)), "status": "", "motivo": "",
                   "data_ref": None, "secundario": False,
                   "modificado": datetime.fromtimestamp(caminho.stat().st_mtime)}
            if nome in IGNORAR_ARQUIVOS:
                reg.update(status="ignorado", motivo="lista IGNORAR_ARQUIVOS")
            elif not m:
                reg.update(status="ignorado", motivo="nome fora do padrão")
            else:
                pasta_mes = Path(pasta).name
                # mês da pasta: só 01..12 seguido de não-dígito (uma pasta "2026" não vira mês 20)
                mm = re.match(r"^(0[1-9]|1[0-2])(?!\d)", pasta_mes)
                pasta_ano = Path(pasta).parent.name
                mes_p = int(mm.group(1)) if mm else None
                ano_p = int(pasta_ano) if re.fullmatch(r"\d{4}", pasta_ano) else None
                if cfg.get("por_semana"):
                    mes_p = None   # pastas de semana não têm mês
                    d = data_da_semana(int(m.group("semana")), Path(pasta), reg["modificado"])
                else:
                    d = data_do_nome(m.group("data"), mes_p, ano_p)
                resto = m.group("resto").strip().lower()
                if nome in CORRECOES_DATA:
                    d = datetime.strptime(CORRECOES_DATA[nome], "%Y-%m-%d").date()
                    reg["motivo"] = "data corrigida manualmente"
                if d is None:
                    reg.update(status="ignorado", motivo="data ilegível no nome")
                elif d > hoje:
                    reg.update(status="ignorado", motivo=f"data no futuro ({d:%d/%m/%Y})")
                elif (datetime.now() - reg["modificado"]).total_seconds() < ESPERAR_ARQUIVO_MIN * 60:
                    reg.update(status="aguardando", motivo="arquivo modificado agora há pouco; entra na próxima rodada")
                elif any(s in resto for s in SUFIXOS_SEMPRE_IGNORAR):
                    reg.update(status="ignorado", motivo=f"sufixo '{resto}' (sempre ignorar)")
                else:
                    reg["data_ref"] = d
                    reg["secundario"] = bool(resto)   # qualquer texto depois da data = cópia/derivado
                    reg["status"] = "candidato"
                    # confere o mês da pasta (ex.: '10 - Outubro') com o mês do nome
                    if mes_p and ano_p and nome not in CORRECOES_DATA:
                        if mes_p != d.month or ano_p != d.year:
                            reg["motivo"] = (f"ATENÇÃO: data do nome ({d:%d/%m/%Y}) não bate com a pasta "
                                             f"({pasta_ano}/{pasta_mes}); confira e use CORRECOES_DATA")
            linhas.append(reg)
    df = pd.DataFrame(linhas)
    if df.empty:
        return df
    # um arquivo por dia: limpo vence secundário; empate -> o modificado mais recentemente
    cand = df[df["status"] == "candidato"].copy()
    cand = cand.sort_values(["data_ref", "secundario", "modificado"], ascending=[True, True, False])
    escolhidos = cand.drop_duplicates("data_ref", keep="first").index
    df.loc[cand.index.difference(escolhidos), ["status", "motivo"]] = ["ignorado", "outro arquivo do mesmo dia/semana foi usado"]
    df.loc[escolhidos, "status"] = "usar"
    if cfg.get("so_ultimo"):
        usar = df[df["status"] == "usar"].sort_values("data_ref")
        df.loc[usar.index[:-1], ["status", "motivo"]] = ["ignorado", "só o arquivo mais recente é usado"]
        return df.sort_values(["status", "data_ref", "arquivo"]).reset_index(drop=True)
    if DATA_INICIO:
        datas = pd.to_datetime(df["data_ref"])
        antes = (df["status"] == "usar") & datas.notna() & (datas < pd.Timestamp(DATA_INICIO))
        df.loc[antes, ["status", "motivo"]] = ["ignorado", f"antes de DATA_INICIO ({DATA_INICIO:%d/%m/%Y})"]
    return df.sort_values(["status", "data_ref", "arquivo"]).reset_index(drop=True)


def achar_linha_cabecalho(bruto, ancoras):
    alvo = {normalizar_nome_coluna(a) for a in ancoras}
    for i in range(min(15, len(bruto))):
        valores = {normalizar_nome_coluna(v) for v in bruto.iloc[i].tolist() if pd.notna(v)}
        if alvo <= valores:
            return i
    return None


def ler_planilha_bruta(caminho, abas_desejadas=None):
    """Lê o arquivo sem cabeçalho. Trata .xlsx, .xls verdadeiro e .xls que na verdade é HTML/texto.
    abas_desejadas: lê só essas abas (mais rápido em arquivos com abas enormes)."""
    ext = Path(caminho).suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        if abas_desejadas:
            with pd.ExcelFile(caminho, engine="openpyxl") as xf:   # fecha o arquivo (Windows não trava)
                existentes = xf.sheet_names
                norm = {normalizar_nome_coluna(a): a for a in existentes}
                pegar = [norm[normalizar_nome_coluna(a)] for a in abas_desejadas if normalizar_nome_coluna(a) in norm]
                if not pegar:
                    raise ValueError(f"formato antigo ou diferente: não tem as abas {abas_desejadas} (tem {existentes})")
                return pd.read_excel(xf, sheet_name=pegar, header=None, dtype=object)
        return pd.read_excel(caminho, sheet_name=None, header=None, dtype=object, engine="openpyxl")
    # .xls: tenta Excel antigo; se falhar, tenta HTML e texto tabulado (exportações do SAP)
    try:
        return pd.read_excel(caminho, sheet_name=None, header=None, dtype=object, engine="xlrd")
    except Exception:
        pass
    try:
        tabelas = pd.read_html(caminho, header=None)
        return {f"html{i}": t.astype(object) for i, t in enumerate(tabelas)}
    except Exception:
        pass
    for enc in ("utf-16", "latin-1", "utf-8"):
        try:
            t = pd.read_csv(caminho, sep="\t", header=None, dtype=object, encoding=enc, engine="python")
            return {"texto": t}
        except Exception:
            continue
    raise ValueError("formato não reconhecido")


def para_texto_id(serie):
    """Códigos (PO, RC, item, material): texto, sem '.0' e sem espaços."""
    def conv(v):
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            return None
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        s = str(v).strip()
        if s.endswith(".0") and s[:-2].isdigit():
            s = s[:-2]
        return s or None
    return serie.map(conv).astype(object)


def sem_zeros_esquerda(serie):
    """'00010' -> '10' (mantém None; '000' -> '0'). Para chaves de PO/RC e item."""
    def conv(v):
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            return None
        s = str(v).strip().lstrip("0")
        return s or "0"
    return serie.map(conv).astype(object)


def chave_codigo(serie):
    """Material/rede/atividade para cruzar fontes: texto, maiúsculo, sem espaços e sem zeros à esquerda."""
    return serie.fillna("").astype(str).str.strip().str.upper().str.lstrip("0")


def chave_wbs(serie):
    """WBS para cruzar fontes diferentes (ZPS_PO x Manufacturing): maiúsculo e sem espaços."""
    return serie.fillna("").astype(str).str.upper().str.replace(r"\s+", "", regex=True)


def eliminada(serie):
    """Deletion Indicator: vazio/No/Não = não eliminada; qualquer outro valor = eliminada."""
    return ~serie.fillna("").astype(str).str.strip().str.lower().isin(["", "no", "não", "nao", "nan", "none"])


def para_data(serie):
    """Aceita datetime, texto dd.mm.aaaa / dd/mm/aaaa / aaaa-mm-dd e número serial do Excel."""
    def conv(v):
        if v is None or (not isinstance(v, str) and pd.isna(v)) or v == "":
            return pd.NaT
        if isinstance(v, (datetime, pd.Timestamp)):
            return pd.Timestamp(v).normalize()
        if isinstance(v, date):
            return pd.Timestamp(v)
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            if 20000 < float(v) < 80000:   # serial do Excel
                return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))).normalize()
            return pd.NaT
        s = str(v).strip()
        for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y", "%m/%d/%Y"):
            try:
                return pd.Timestamp(datetime.strptime(s, fmt))
            except ValueError:
                continue
        return pd.NaT
    # garante o tipo datetime64 (não depende da inferência do pandas)
    return pd.to_datetime(serie.map(conv), errors="coerce").astype("datetime64[ns]")


def ler_extracao(caminho, nome_fonte):
    """Lê UM arquivo e devolve DataFrame padronizado + informações de leitura."""
    cfg = FONTES[nome_fonte]
    abas = ler_planilha_bruta(caminho, cfg.get("abas"))
    escolhida, bruto, linha_cab = None, None, None
    ordem = sorted(abas, key=lambda n: (str(n).lower() != "sheet1", str(n)))
    for nome_aba in ordem:
        b = abas[nome_aba]
        i = achar_linha_cabecalho(b, cfg["colunas_ancora"])
        if i is not None:
            escolhida, bruto, linha_cab = nome_aba, b, i
            break
    if bruto is None:
        raise ValueError(f"cabeçalho não encontrado (procurei {cfg['colunas_ancora']} nas abas {list(abas)})")
    cab = cabecalho_unico(bruto.iloc[linha_cab].tolist())
    dados = bruto.iloc[linha_cab + 1:].copy()
    dados.columns = cab
    dados = dados.dropna(how="all")
    # mapeia colunas (se houver nome repetido, vale a 1ª ocorrência)
    mapa_arquivo = {}
    for c in cab:
        mapa_arquivo.setdefault(normalizar_nome_coluna(c), c)
    saida, faltando = pd.DataFrame(index=dados.index), []
    for padrao, possiveis in cfg["colunas"].items():
        achou = next((mapa_arquivo[normalizar_nome_coluna(p)] for p in possiveis
                      if normalizar_nome_coluna(p) in mapa_arquivo), None)
        if achou is None:
            saida[padrao] = None
            faltando.append(padrao)
        else:
            saida[padrao] = dados[achou]
    faltam_obrig = [c for c in cfg["obrigatorias"] if c in faltando]
    if faltam_obrig:
        raise ValueError(f"faltam colunas obrigatórias: {faltam_obrig}")
    for c in cfg["datas"]:
        saida[c] = para_data(saida[c])
    for c in cfg["numeros"]:
        saida[c] = pd.to_numeric(saida[c], errors="coerce")
    for c in saida.columns:
        if c not in cfg["datas"] and c not in cfg["numeros"]:
            saida[c] = para_texto_id(saida[c])
    # remove linhas sem chave (ex.: totais no fim)
    saida = saida.dropna(subset=cfg["chave"])
    info = {"aba": str(escolhida), "linha_cabecalho": linha_cab + 1, "linhas": len(saida),
            "colunas_faltando": ",".join(faltando)}
    return saida.reset_index(drop=True), info


def pos_leitura(df, nome_fonte):
    """Normalizações aplicadas a todo snapshot (também aos que vêm do cache)."""
    cfg = FONTES.get(nome_fonte, {})
    for c in cfg.get("sem_zeros", []):
        if c in df.columns:
            df[c] = sem_zeros_esquerda(df[c])
    if nome_fonte == "MANUF" and "progresso" in df.columns:
        prog = pd.to_numeric(df["progresso"], errors="coerce")
        if prog.max(skipna=True) > 1.5:   # planilha em 0–100 -> 0–1
            prog = prog / 100
        df["progresso"] = prog
    return df


def nome_cache(pasta_cache, linha):
    cfg = FONTES[linha["fonte"]]
    # se o mapeamento de colunas (ou VERSAO_CACHE) mudar, o cache antigo deixa de valer – para TODAS as fontes
    chave = (f"{linha['caminho']}|{linha['modificado']}|v{VERSAO_CACHE}|"
             + json.dumps([cfg["colunas"], cfg["datas"], cfg["numeros"], cfg["colunas_ancora"], cfg.get("abas")],
                          sort_keys=True, ensure_ascii=False))
    h = hashlib.md5(chave.encode()).hexdigest()[:10]
    return pasta_cache / f"{linha['fonte']}_{linha['data_ref']:%Y%m%d}_{h}.pkl"


def _tarefa_leitura(args):
    caminho, nome_fonte, destino = args
    t0 = time.time()
    try:
        df, info = ler_extracao(caminho, nome_fonte)
        df.to_pickle(destino)
        info["segundos"] = round(time.time() - t0, 1)
        info["erro"] = ""
        try:   # metadados da leitura (mostrados na aba Arquivos mesmo quando o arquivo vem do cache)
            Path(str(destino) + ".json").write_text(json.dumps(info, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass
    except ValueError as e:
        # erro de conteúdo (formato/cabeçalho/colunas): guarda; o mesmo arquivo não é relido até mudar
        info = {"erro": str(e), "segundos": round(time.time() - t0, 1), "definitivo": True}
        try:
            Path(str(destino) + ".erro.txt").write_text(str(e), encoding="utf-8")
        except Exception:
            pass
    except Exception as e:
        # erro passageiro (arquivo travado, Box sincronizando, rede): NÃO guarda; tenta de novo na próxima rodada
        info = {"erro": f"{type(e).__name__}: {e}", "segundos": round(time.time() - t0, 1), "definitivo": False}
    return caminho, info


def tamanho_estavel(caminhos):
    """Devolve os caminhos cujo tamanho não mudou em CONFERIR_TAMANHO_SEG segundos."""
    if not caminhos or not CONFERIR_TAMANHO_SEG:
        return list(caminhos)
    def tam(c):
        try:
            return os.path.getsize(c)
        except OSError:
            return -1
    t1 = {c: tam(c) for c in caminhos}
    time.sleep(CONFERIR_TAMANHO_SEG)
    return [c for c in caminhos if t1[c] >= 0 and tam(c) == t1[c]]


def carregar_com_cache(arquivos, pasta_cache):
    """Lê só os arquivos ainda não lidos; os demais vêm do cache."""
    pasta_cache.mkdir(parents=True, exist_ok=True)
    usar = arquivos[arquivos["status"] == "usar"].copy()
    if usar.empty:
        return []
    usar["cache"] = [nome_cache(pasta_cache, r) for _, r in usar.iterrows()]
    USADOS_CACHE.update(Path(c).name for c in usar["cache"])
    infos = {}
    for _, r in usar.iterrows():
        marca = Path(str(r["cache"]) + ".erro.txt")
        meta = Path(str(r["cache"]) + ".json")
        if marca.exists():   # erro de conteúdo já conhecido (arquivo e mapeamento não mudaram)
            infos[r["caminho"]] = {"erro": marca.read_text(encoding="utf-8"), "definitivo": True}
        elif meta.exists() and Path(r["cache"]).exists():
            try:
                infos[r["caminho"]] = json.loads(meta.read_text(encoding="utf-8"))
            except Exception:
                pass
    novos = usar[~usar["cache"].map(Path.exists) & ~usar["caminho"].isin([k for k, v in infos.items() if v.get("erro")])]
    log(f"  {len(usar)} arquivos a usar; {len(usar) - len(novos)} já em cache; {len(novos)} para ler agora.")
    if len(novos):
        estaveis = set(tamanho_estavel(list(novos["caminho"])))
        instaveis = novos[~novos["caminho"].isin(estaveis)]
        for _, r in instaveis.iterrows():
            arquivos.loc[arquivos["caminho"] == r["caminho"], ["status", "motivo"]] = [
                "aguardando", "tamanho ainda mudando (Box sincronizando?); entra na próxima rodada"]
            PENDENTES.append(r["arquivo"])
            log(f"  {r['arquivo']}: tamanho ainda mudando; fica para a próxima rodada.")
        novos = novos[novos["caminho"].isin(estaveis)]
    if len(novos):
        tarefas = [(r["caminho"], r["fonte"], r["cache"]) for _, r in novos.iterrows()]
        if PROCESSOS > 1 and len(tarefas) > 1:
            with ProcessPoolExecutor(max_workers=PROCESSOS) as ex:
                futuros = [ex.submit(_tarefa_leitura, t) for t in tarefas]
                for n, f in enumerate(as_completed(futuros), 1):
                    caminho, info = f.result()
                    infos[caminho] = info
                    if n % 10 == 0 or n == len(tarefas):
                        log(f"    lidos {n}/{len(tarefas)}")
        else:
            for n, t in enumerate(tarefas, 1):
                caminho, info = _tarefa_leitura(t)
                infos[caminho] = info
                if n % 10 == 0 or n == len(tarefas):
                    log(f"    lidos {n}/{len(tarefas)}")
    snapshots = []   # lista leve: (data, caminho do cache). Os dados são lidos um dia por vez.
    for _, r in usar.iterrows():
        sel = arquivos["caminho"] == r["caminho"]
        if (arquivos.loc[sel, "status"] == "aguardando").any():
            continue
        info = infos.get(r["caminho"], {})
        if info.get("erro"):
            if info["erro"].startswith("formato antigo"):
                arquivos.loc[sel, ["status", "motivo"]] = ["ignorado", info["erro"]]
                continue
            arquivos.loc[sel, ["status", "motivo"]] = ["erro", info["erro"]]
            if not info.get("definitivo", True):
                PENDENTES.append(r["arquivo"])
                log(f"  ! erro passageiro em {r['arquivo']} (tenta de novo na próxima rodada): {info['erro']}")
            else:
                log(f"  ! erro em {r['arquivo']}: {info['erro']}")
            continue
        if not Path(r["cache"]).exists():
            continue
        snapshots.append((pd.Timestamp(r["data_ref"]), r["cache"]))
        for k in ("aba", "linha_cabecalho", "linhas", "colunas_faltando", "segundos"):
            if k in info:
                arquivos.loc[sel, k] = info[k]
    return sorted(snapshots)


def fonte_do_cache(caminho_cache):
    nome = Path(caminho_cache).name           # FONTE_aaaammdd_hash.pkl  (FONTE pode ter "_", ex.: ZPS_PO)
    return "_".join(nome.split("_")[:-2])


def ler_snapshot_data(caminho_cache):
    nome = Path(caminho_cache).name
    return datetime.strptime(nome.split("_")[-2], "%Y%m%d")


def ler_snapshot(item):
    dia, caminho_cache = item
    df = pd.read_pickle(caminho_cache)
    df = pos_leitura(df, fonte_do_cache(caminho_cache))
    df["data_ref"] = dia
    return df


def ler_aba_com_cache(arquivo, aba):
    """Lê uma aba (sem cabeçalho) e guarda em cache pelo caminho + data de modificação.
    Evita reabrir o ME5A inteiro (grande, no Box) a cada execução para carteira e compradores."""
    p = Path(arquivo)
    chave = f"{p}|{p.stat().st_mtime}|{aba}|v{VERSAO_CACHE}"
    destino = CACHE_DIR / f"ABA_{hashlib.md5(chave.encode()).hexdigest()[:10]}.pkl"
    USADOS_CACHE.add(destino.name)
    if destino.exists():
        return pd.read_pickle(destino)
    t = pd.read_excel(arquivo, sheet_name=aba, header=None, dtype=object)
    t.to_pickle(destino)
    return t


def limpar_cache():
    """Apaga do cache os arquivos de extração que não foram usados nesta execução."""
    if not LIMPAR_CACHE_ANTIGO or CACHE_DIR is None:
        return
    prefixos = tuple(f"{k}_" for k in FONTES) + ("ABA_",)
    apagados = 0
    for f in CACHE_DIR.iterdir():
        if not f.is_file() or not f.name.startswith(prefixos):
            continue
        base = f.name.split(".pkl")[0] + ".pkl"
        if base not in USADOS_CACHE:
            try:
                f.unlink()
                apagados += 1
            except OSError:
                pass
    if apagados:
        log(f"  Cache: {apagados} arquivos antigos apagados.")


# =============================================================================
# 4. HISTÓRICO DE MUDANÇAS
# =============================================================================

def _eventos(df, chave, evento, col_ant, col_novo, dia, delta=False):
    if df.empty:
        return None
    e = df.reset_index()[chave].copy()
    e["data_ref"] = dia
    e["evento"] = evento
    e["data_anterior"] = df[col_ant].values if col_ant else pd.NaT
    e["data_nova"] = df[col_novo].values if col_novo else pd.NaT
    e["dias_delta"] = ((df[col_novo] - df[col_ant]).dt.days.values if delta else None)
    return e


def historico(snapshots, chave, col_data, col_status, status_mudou, nomes, fonte=""):
    """Percorre os dias em ordem (um arquivo por vez) e registra eventos por chave.
    nomes = rótulos dos eventos: primeira, novo, saiu, voltou, mais, menos, status.
    'conhecido' guarda a ÚLTIMA situação conhecida de cada chave (mesmo das que saíram): se um item some
    num dia e volta depois, a data é comparada com a última conhecida e o adiamento não se perde."""
    partes, conhecido, ultimo_wbs = [], None, {}
    n_ant = None
    DIAS_PULADOS[fonte] = []
    for pos, item in enumerate(snapshots):
        snap = ler_snapshot(item)
        dia = item[0]
        if (QUEDA_MAXIMA_LINHAS and n_ant and n_ant >= QUEDA_MINIMO_LINHAS
                and len(snap) < (1 - QUEDA_MAXIMA_LINHAS) * n_ant):
            ultimo = pos == len(snapshots) - 1
            log(f"  ! {fonte} {dia:%d/%m/%Y}: {len(snap)} linhas contra {n_ant} no dia anterior "
                f"(queda > {QUEDA_MAXIMA_LINHAS:.0%}); dia pulado no histórico"
                + (" – É O ARQUIVO MAIS RECENTE, a classificação usa ele assim mesmo: confira a extração!" if ultimo else "."))
            DIAS_PULADOS[fonte].append(dia)
            continue
        n_ant = len(snap)
        # chave repetida: vale a linha de maior data; linha sem data só vence se não houver outra
        atual = (snap.sort_values(col_data, na_position="first").drop_duplicates(chave, keep="last")
                 .set_index(chave)[[col_data, col_status, "wbs"]])
        ultimo_wbs.update(atual["wbs"].dropna().to_dict())
        atual["_presente"] = True
        if conhecido is None:
            partes.append(_eventos(atual, chave, nomes["primeira"], None, col_data, dia))
        else:
            j = conhecido.add_suffix("_ant").join(atual.add_suffix("_novo"), how="outer")
            visto = j["_presente_ant"].notna()                  # já apareceu em algum dia anterior
            estava = j["_presente_ant"].eq(True)                # estava no dia anterior
            esta = j["_presente_novo"].eq(True)                 # está hoje
            novo = ~visto & esta
            voltou = visto & ~estava & esta
            saiu = estava & ~esta
            ambos = j[visto & esta]                             # compara com a última data conhecida
            a, n = ambos[f"{col_data}_ant"], ambos[f"{col_data}_novo"]
            mudou = ambos[a.notna() & n.notna() & (a != n)]
            mais = mudou[mudou[f"{col_data}_novo"] > mudou[f"{col_data}_ant"]]
            menos = mudou[mudou[f"{col_data}_novo"] < mudou[f"{col_data}_ant"]]
            st = ambos[status_mudou(ambos[f"{col_status}_ant"], ambos[f"{col_status}_novo"])]
            partes += [
                _eventos(j[novo], chave, nomes["novo"], None, f"{col_data}_novo", dia),
                _eventos(j[voltou], chave, nomes["voltou"], f"{col_data}_ant", f"{col_data}_novo", dia),
                _eventos(j[saiu], chave, nomes["saiu"], f"{col_data}_ant", None, dia),
                _eventos(mais, chave, nomes["mais"], f"{col_data}_ant", f"{col_data}_novo", dia, True),
                _eventos(menos, chave, nomes["menos"], f"{col_data}_ant", f"{col_data}_novo", dia, True),
                _eventos(st, chave, nomes["status"], f"{col_data}_ant", f"{col_data}_novo", dia),
            ]
            fora = conhecido[~conhecido.index.isin(atual.index)].copy()
            fora["_presente"] = False
            atual = pd.concat([fora, atual])
        conhecido = atual
    partes = [p for p in partes if p is not None and len(p)]
    ev = pd.concat(partes, ignore_index=True) if partes else pd.DataFrame()
    if len(ev):
        ev["dias_delta"] = pd.to_numeric(ev["dias_delta"], errors="coerce").astype("Int64")
        chaves = list(ev[chave[0]]) if len(chave) == 1 else list(zip(*[ev[c] for c in chave]))
        ev["wbs"] = [ultimo_wbs.get(k) for k in chaves]
        ev["projeto"] = ev["wbs"].fillna("").astype(str).str[:10]
    return ev


def historico_zps(snapshots):
    return historico(
        snapshots, ["po", "po_item"], "delivery_date", "deliv_complete",
        lambda ant, novo: (ant.fillna("").astype(str).str.upper() != "X") & (novo.fillna("").astype(str).str.upper() == "X"),
        {"primeira": "primeira observação", "novo": "novo", "saiu": "saiu da extração",
         "voltou": "voltou à extração", "mais": "adiamento", "menos": "antecipação", "status": "entregue (X)"},
        fonte="ZPS_PO")


def historico_me5a(snapshots):
    return historico(
        snapshots, ["rc", "rc_item"], "data_pedida", "deletion",
        lambda ant, novo: ~eliminada(ant) & eliminada(novo),
        {"primeira": "primeira observação", "novo": "nova", "saiu": "saiu da ME5A (virou PO ou foi removida)",
         "voltou": "voltou à ME5A", "mais": "data pedida adiada", "menos": "data pedida antecipada",
         "status": "eliminada (Deletion Indicator)"},
        fonte="ME5A")


def historico_manuf(snapshots):
    # o progresso já vem normalizado para 0–1 (pos_leitura)
    return historico(
        snapshots, ["id"], "inicio", "progresso",
        lambda ant, novo: (pd.to_numeric(ant, errors="coerce").fillna(0) < 1) & (pd.to_numeric(novo, errors="coerce").fillna(0) >= 1),
        {"primeira": "primeira observação", "novo": "nova atividade", "saiu": "saiu do relatório",
         "voltou": "voltou ao relatório", "mais": "reprogramada (L)", "menos": "antecipada (J)",
         "status": "concluída (100%)"},
        fonte="MANUF")


# =============================================================================
# 5. CLASSIFICAÇÃO (arquivo mais recente)
# =============================================================================

def classificar_zps(ultimo, eventos):
    df = ultimo.copy()
    ref = df["data_ref"].iloc[0]
    df["projeto"] = df["wbs"].fillna("").astype(str).str[:10]
    df["tipo"] = np.where(df["material"].isna(), "Serviço", "Material")
    df["entregue"] = df["deliv_complete"].fillna("").astype(str).str.upper().eq("X")
    df["dias"] = (ref - df["delivery_date"]).dt.days
    servico = df["tipo"].eq("Serviço")
    dias = df["dias"]
    df["classe"] = np.select(
        [servico, df["entregue"], dias.isna(), dias > 365, dias >= 1, dias >= -30],
        ["Serviço – execução a confirmar", "Entregue", "Sem data", "PNE", "Atrasado", "A vencer"],
        "No prazo")

    # remarcações por PO + item
    if len(eventos):
        ad = eventos[eventos["evento"] == "adiamento"].groupby(["po", "po_item"]).agg(
            adiamentos=("evento", "size"), dias_adiados=("dias_delta", "sum"),
            ultima_remarcacao=("data_ref", "max"))
        an = eventos[eventos["evento"] == "antecipação"].groupby(["po", "po_item"]).agg(antecipacoes=("evento", "size"))
        obs = eventos.groupby(["po", "po_item"]).agg(observado_desde=("data_ref", "min"))
        df = df.join(ad, on=["po", "po_item"]).join(an, on=["po", "po_item"]).join(obs, on=["po", "po_item"])
    for c in ("adiamentos", "antecipacoes", "dias_adiados"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int) if c in df.columns else 0
    for c in ("ultima_remarcacao", "observado_desde"):
        if c not in df.columns:
            df[c] = pd.NaT

    df["nivel"] = np.select(
        [(df["adiamentos"] >= 3) | (df["dias_adiados"] > 30), df["adiamentos"] == 2, df["adiamentos"] == 1],
        ["Escalar com urgência", "Cobrar justificativa formal", "Atenção"], "")
    # regra: serviço fica fora do nível de risco; item entregue não precisa de cobrança
    df.loc[servico | df["entregue"], "nivel"] = ""
    return df


def classificar_me5a(ultimo):
    df = ultimo.copy()
    ref = df["data_ref"].iloc[0]
    df["projeto"] = df["wbs"].fillna("").astype(str).str[:10]
    df["tipo"] = np.where(df["material"].isna(), "Serviço", "Material")
    df["eliminada"] = eliminada(df["deletion"])
    df["sem_po"] = df["po"].isna()
    df["dias_em_aberto"] = (ref - df["rc_data"]).dt.days
    df["dias_ate_data_pedida"] = (df["data_pedida"] - ref).dt.days
    df["situacao"] = "RC aberta sem PO"
    df.loc[df["eliminada"], "situacao"] = "RC eliminada"
    df.loc[~df["eliminada"] & ~df["sem_po"], "situacao"] = "RC com PO (conferir)"
    df["regra_prazo_rc"] = "a confirmar"
    return df


def classificar_manuf(ultimo, anterior, eventos):
    """KPI de Reprogramação: compara o Início desta semana com o da semana anterior (pelo ID).
    Baseline = Início na primeira vez em que o ID apareceu (não depende de digitação)."""
    df = ultimo.sort_values("inicio", na_position="first").drop_duplicates("id", keep="last").copy()
    ref = df["data_ref"].iloc[0]
    df["projeto"] = df["wbs"].fillna("").astype(str).str[:10]
    df["progresso"] = pd.to_numeric(df["progresso"], errors="coerce").fillna(0)   # já em 0–1 (pos_leitura)
    df["concluida"] = df["progresso"] >= 1
    df["dias_ate_inicio"] = (df["inicio"] - ref).dt.days
    df["horizonte"] = np.select(
        [df["inicio"].isna(), df["dias_ate_inicio"] < KPI_HORIZONTE_DIAS, df["dias_ate_inicio"] < 180],
        ["Sem data", "Short Term", "Medium Term"], "Long Term")
    if anterior is not None and len(anterior):
        ant = anterior.sort_values("inicio", na_position="first").drop_duplicates("id", keep="last").set_index("id")
        df["inicio_semana_anterior"] = df["id"].map(ant["inicio"])
        df["wbs_semana_anterior"] = df["id"].map(ant["wbs"])
        existia = df["id"].isin(ant.index)
    else:
        df["inicio_semana_anterior"] = pd.NaT
        df["wbs_semana_anterior"] = None
        existia = pd.Series(False, index=df.index)
    df["inicio_semana_anterior"] = pd.to_datetime(df["inicio_semana_anterior"])
    df["status_semana"] = np.select(
        [~existia, df["inicio"].isna() | df["inicio_semana_anterior"].isna(),
         df["inicio"] > df["inicio_semana_anterior"], df["inicio"] < df["inicio_semana_anterior"]],
        ["Novo", "Sem data", "L", "J"], "K")
    df["dias_movidos_semana"] = (df["inicio"] - df["inicio_semana_anterior"]).dt.days
    df["id_mudou_de_wbs"] = existia & df["wbs_semana_anterior"].notna() & (df["wbs_semana_anterior"] != df["wbs"])
    if len(eventos):
        base = (eventos[eventos["evento"].isin(["primeira observação", "nova atividade"])]
                .sort_values("data_ref").drop_duplicates("id").set_index("id"))
        df["baseline_inicio"] = df["id"].map(base["data_nova"])
        df["observado_desde"] = df["id"].map(base["data_ref"])
        rep = eventos[eventos["evento"] == "reprogramada (L)"].groupby("id").agg(
            reprogramacoes=("evento", "size"), dias_empurrados=("dias_delta", "sum"))
        df = df.join(rep, on="id")
    for c in ("reprogramacoes", "dias_empurrados"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int) if c in df.columns else 0
    if "baseline_inicio" not in df.columns:
        df["baseline_inicio"], df["observado_desde"] = df["inicio"], df["data_ref"]
    df["baseline_inicio"] = pd.to_datetime(df["baseline_inicio"])
    df["dias_vs_baseline"] = (df["inicio"] - df["baseline_inicio"]).dt.days
    return df


def _projeto_de(df):
    base = df["wbs"] if "wbs" in df.columns else pd.Series(None, index=df.index, dtype=object)
    if "projeto_def" in df.columns:
        base = base.fillna(df["projeto_def"])
    return base.fillna("").astype(str).str[:10]


def _status_tem(serie, codigos):
    return serie.fillna("").astype(str).str.contains(r"\b(?:" + "|".join(codigos) + r")\b", regex=True)


def classificar_cn43n(ultimo):
    df = ultimo.drop_duplicates("wbs", keep="first").copy()
    df["projeto"] = _projeto_de(df)
    st = df["status"].fillna("").astype(str)
    df["status_sistema"] = st.str.split("//").str[0].str.strip()
    df["status_usuario"] = st.str.split("//").str[1].fillna("").str.strip()
    df["encerrado"] = _status_tem(df["status_sistema"], ["TECO", "CLSD"])
    return df


def classificar_cn47n(ultimo):
    df = ultimo.copy()
    df["projeto"] = _projeto_de(df)
    df.insert(0, "chave_atividade", chave_codigo(df["rede"]) + "-" + chave_codigo(df["atividade"]))
    df["marco"] = _status_tem(df["status"], ["MILE"])
    df["confirmada"] = _status_tem(df["status"], ["CNF"])
    df["encerrada"] = _status_tem(df["status"], ["TECO", "CLSD"])
    vazias = [c for c in FONTES["CN47N"]["datas"] if df[c].isna().all()]
    if vazias:
        log(f"  CN47N: colunas de data ausentes ou vazias: {', '.join(vazias)}")
    return df


def classificar_cn52n(ultimo):
    df = ultimo.copy()
    ref = df["data_ref"].iloc[0]
    cfg = NECESSIDADES
    df["projeto"] = _projeto_de(df)
    origem = df["reserva"].where(df["reserva"].notna(), "PLO-" + df["ordem_planejada"].fillna("?").astype(str))
    df.insert(0, "chave_nec", origem.astype(str) + "-" + df["item"].astype(str))
    if df["chave_nec"].duplicated().any():
        n = int(df["chave_nec"].duplicated().sum())
        log(f"  CN52N: {n} linhas com chave repetida (reserva/ordem planejada + item); recebem sufixo #2, #3...")
        df["chave_nec"] = df["chave_nec"] + df.groupby("chave_nec").cumcount().map(lambda k: "" if k == 0 else f"#{k + 1}")
    df["mat_chave"] = chave_codigo(df["material"])
    tem_rede = df["rede"].notna() & df["atividade"].notna()
    df["chave_atividade"] = (chave_codigo(df["rede"]) + "-" + chave_codigo(df["atividade"])).where(tem_rede, None)
    nec = df["qtd_necessaria"].fillna(0)
    df["qtd_pendente"] = (nec - df["qtd_retirada"].fillna(0)).clip(lower=0)
    df["dias_ate_necessidade"] = (df["data_necessidade"] - ref).dt.days
    df["sinal_falta_sap"] = (df["qtd_falta"].fillna(0) > 0) | df["peca_faltante"].fillna("").astype(str).str.upper().eq("X")
    # data de necessidade "padrão": uma mesma data concentrando muitas linhas do projeto
    cont = df.groupby(["projeto", "data_necessidade"]).size().rename("n").reset_index()
    tot = df.groupby("projeto").size().rename("tot")
    cont = cont.join(tot, on="projeto")
    cont["pct"] = cont["n"] / cont["tot"]
    suspeitas = cont[(cont["pct"] >= cfg["data_padrao_min_pct"]) & (cont["n"] >= cfg["data_padrao_min_linhas"])]
    marca = set(zip(suspeitas["projeto"], suspeitas["data_necessidade"]))
    concentrada = pd.Series([(p, d) in marca for p, d in zip(df["projeto"], df["data_necessidade"])], index=df.index)
    fora = (df["data_necessidade"] < pd.Timestamp(cfg["data_valida_de"])) | (df["data_necessidade"] > pd.Timestamp(cfg["data_valida_ate"]))
    df["data_suspeita"] = concentrada | fora
    df["motivo_data_suspeita"] = np.select([fora, concentrada], ["fora da faixa", "data concentrada (possível padrão)"], "")
    if fora.any():
        log(f"  CN52N: {int(fora.sum())} linhas com data de necessidade fora de {cfg['data_valida_de'][:4]}–{cfg['data_valida_ate'][:4]}.")
    if len(suspeitas):
        log(f"  CN52N: {len(suspeitas)} data(s) de necessidade concentrada(s) (possível data padrão); "
            f"{int(df['data_suspeita'].sum())} linhas marcadas em data_suspeita.")
    return df


COLS_LIGACAO_PO = ["po_linhas", "po_abertas", "po_ultima_entrega_aberta", "po_qtd", "po_qtd_aberta",
                   "po_exemplo", "po_pior_nivel"]
COLS_LIGACAO_RC = ["rc_abertas", "rc_data_pedida", "rc_qtd", "rc_exemplo"]


def ligar_necessidades(nec, po, rc, atividades_rede, wbs_dim):
    """Liga cada necessidade (CN52N) ao que foi pedido: PO (ZPS_PO) ou RC aberta (ME5A).
    Chave: WBS completo + material; se não achar, projeto (10 caracteres) + material."""
    df = nec.copy()
    cfg = NECESSIDADES
    horiz = cfg["horizonte_lacuna_dias"]
    stats = {}
    por_wbs = por_proj = rc_wbs = rc_proj = None
    if po is not None and len(po):
        p = po[po["material"].notna()].copy()
        p["mat_chave"] = chave_codigo(p["material"])
        p["aberto"] = ~p["entregue"]
        p["entrega_aberta"] = p["delivery_date"].where(p["aberto"])
        p["qtd_aberta"] = (p["qtd_po"].fillna(0) - p["qtd_gr"].fillna(0)).clip(lower=0).where(p["aberto"], 0)
        p["_g"] = p["nivel"].fillna("").map(GRAVIDADE_NIVEL).fillna(0)
        def agg_po(g):
            return g.agg(po_linhas=("chave_po", "size"), po_abertas=("aberto", "sum"),
                         po_ultima_entrega_aberta=("entrega_aberta", "max"), po_qtd=("qtd_po", "sum"),
                         po_qtd_aberta=("qtd_aberta", "sum"),
                         po_exemplo=("chave_po", "first"), po_pior_nivel=("_g", "max"))
        por_wbs = agg_po(p.groupby(["wbs", "mat_chave"]))
        por_proj = agg_po(p.groupby(["projeto", "mat_chave"]))
    if rc is not None and len(rc):
        r = rc[(rc["situacao"] == "RC aberta sem PO") & rc["material"].notna()].copy()
        r["mat_chave"] = chave_codigo(r["material"])
        def agg_rc(g):
            return g.agg(rc_abertas=("chave_rc", "size"), rc_data_pedida=("data_pedida", "max"),
                         rc_qtd=("qtd_pedida", "sum"), rc_exemplo=("chave_rc", "first"))
        rc_wbs = agg_rc(r.groupby(["wbs", "mat_chave"]))
        rc_proj = agg_rc(r.groupby(["projeto", "mat_chave"]))

    def juntar(df, t_wbs, t_proj, rotulo, col_teste, colunas):
        if t_wbs is None:   # fonte ausente: cria as colunas vazias (o resto do cálculo não quebra)
            for c in colunas:
                df[c] = np.nan
            df[f"ligacao_{rotulo}"] = ""
            return df
        a = df.join(t_wbs, on=["wbs", "mat_chave"])
        achou = a[col_teste].notna()
        b = df.loc[~achou].join(t_proj, on=["projeto", "mat_chave"])
        for c in t_proj.columns:
            a[c] = a[c].astype(object) if a[c].dtype != b[c].dtype else a[c]
            a.loc[~achou, c] = b[c]
        a[f"ligacao_{rotulo}"] = np.where(achou, "WBS", np.where(a[col_teste].notna(), "Projeto", ""))
        return a
    df = juntar(df, por_wbs, por_proj, "po", "po_linhas", COLS_LIGACAO_PO)
    df = juntar(df, rc_wbs, rc_proj, "rc", "rc_abertas", COLS_LIGACAO_RC)
    for c in ("po_linhas", "po_abertas", "rc_abertas"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
    for c in ("po_qtd", "po_qtd_aberta", "rc_qtd"):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df["po_ultima_entrega_aberta"] = pd.to_datetime(df["po_ultima_entrega_aberta"], errors="coerce")
    df["rc_data_pedida"] = pd.to_datetime(df["rc_data_pedida"], errors="coerce")
    df["po_pior_nivel"] = pd.to_numeric(df["po_pior_nivel"], errors="coerce").map(NIVEL_POR_GRAVIDADE)

    sem_mat = df["mat_chave"].eq("")
    baixada = df["qtd_pendente"].eq(0) & df["qtd_necessaria"].fillna(0).gt(0)
    tipo_lacuna = df["tipo_necessidade"].fillna("").isin(cfg["tipos_lacuna"])
    df["retirada_parcial"] = df["qtd_retirada"].fillna(0).gt(0) & ~baixada
    df["situacao"] = np.select(
        [sem_mat, baixada, df["po_abertas"] > 0, df["po_linhas"] > 0, df["rc_abertas"] > 0, ~tipo_lacuna],
        ["Sem material (texto)", "Atendida (baixada do estoque)", "Coberta – PO aberto",
         "Coberta – PO entregue", "RC pendente", "Sem PO (ordem planejada)"], "Sem PO nem RC")
    df["folga_dias"] = (df["data_necessidade"] - df["po_ultima_entrega_aberta"]).dt.days
    df.loc[df["situacao"] != "Coberta – PO aberto", "folga_dias"] = np.nan
    # quantidade: o mesmo PO pode "cobrir" várias necessidades do mesmo material. Soma o pendente de todas
    # as necessidades ligadas ao mesmo grupo (WBS ou projeto + material) e compara com o aberto do PO.
    # Atenção: unidade do PO e da necessidade podem ser diferentes; é um sinal, não muda a situação.
    cob = df["situacao"].eq("Coberta – PO aberto")
    grupo = np.where(df["ligacao_po"].eq("WBS"), "W|" + df["wbs"].fillna("").astype(str),
                     "P|" + df["projeto"].fillna("").astype(str)) + "|" + df["mat_chave"]
    grupo = pd.Series(grupo, index=df.index)
    df["qtd_pendente_grupo"] = np.nan
    if cob.any():
        df.loc[cob, "qtd_pendente_grupo"] = df.loc[cob].groupby(grupo[cob])["qtd_pendente"].transform("sum")
    df["po_qtd_insuficiente"] = cob & df["po_qtd_aberta"].notna() & (df["po_qtd_aberta"] < df["qtd_pendente_grupo"])
    sem = df["situacao"].eq("Sem PO nem RC")
    urg = sem & (df["dias_ate_necessidade"] < horiz)
    df["prioridade"] = np.select(
        [urg, sem, df["folga_dias"] < 0, df["situacao"].eq("RC pendente") & (df["dias_ate_necessidade"] < horiz)],
        [f"1 Sem PO/RC – necessidade em menos de {horiz} d", "3 Sem PO/RC", "2 PO chega depois da necessidade",
         "4 RC pendente perto da data"], "")
    df.loc[df["data_suspeita"] & df["prioridade"].ne(""), "prioridade"] += " (data suspeita)"
    # nomes da rede e do WBS
    if atividades_rede is not None and len(atividades_rede):
        a = atividades_rede.drop_duplicates("chave_atividade").set_index("chave_atividade")
        df["atividade_desc"] = df["chave_atividade"].map(a["atividade_desc"])
        df["atividade_fim"] = df["chave_atividade"].map(a["fim_mais_tarde"])
        df["atividade_marco"] = df["chave_atividade"].map(a["marco"])
    if wbs_dim is not None and len(wbs_dim):
        df["wbs_nome"] = df["wbs"].map(wbs_dim.set_index("wbs")["wbs_nome"])
    # cobertura da ligação (só necessidades com material e ainda pendentes)
    alvo = ~sem_mat & ~baixada
    if alvo.any():
        stats["nec_ligacao_po_wbs"] = f"{(df.loc[alvo, 'ligacao_po'] == 'WBS').mean():.0%}"
        stats["nec_ligacao_po_projeto"] = f"{(df.loc[alvo, 'ligacao_po'] == 'Projeto').mean():.0%}"
        stats["nec_ligacao_rc"] = f"{(df.loc[alvo, 'ligacao_rc'] != '').mean():.0%}"
        stats["nec_sem_po_rc"] = (f"{int((df['situacao'] == 'Sem PO nem RC').sum())} sem PO nem RC (tipos {'/'.join(cfg['tipos_lacuna'])}) "
                                  f"e {int((df['situacao'] == 'Sem PO (ordem planejada)').sum())} sem PO de ordem planejada, "
                                  f"de {int(alvo.sum())} necessidades pendentes")
        stats["nec_po_qtd_insuficiente"] = (f"{int(df['po_qtd_insuficiente'].sum())} necessidades cobertas por PO aberto "
                                            f"com quantidade aberta menor que o pendente (conferir unidade)")
    return df, stats


def carregar_compradores():
    """Aba 'Compradores' do ME5A mais recente: PGr (grupo de compras) -> Buyer."""
    if not ME5A_MAIS_RECENTE:
        return None
    try:
        t = ler_aba_com_cache(ME5A_MAIS_RECENTE, "Compradores")
    except Exception as e:
        log(f"  Compradores: não consegui ler a aba 'Compradores' do ME5A ({e}).")
        return None
    lc = next((i for i in range(min(10, len(t))) if "pgr" in [normalizar_nome_coluna(v) for v in t.iloc[i]]), None)
    if lc is None:
        log("  Compradores: não achei a coluna 'PGr' na aba 'Compradores'.")
        return None
    t = t.copy()
    t.columns = cabecalho_unico(t.iloc[lc].tolist())
    t = t.iloc[lc + 1:]
    col_pg = next(c for c in t.columns if normalizar_nome_coluna(c) == "pgr")
    col_b = next((c for c in t.columns if normalizar_nome_coluna(c) in ("buyer", "comprador")), None)
    if col_b is None:
        log("  Compradores: não achei a coluna 'Buyer' na aba 'Compradores'.")
        return None
    m = pd.DataFrame({"grupo_compras": para_texto_id(t[col_pg]),        # mesmo tratamento da ZPS_PO
                      "comprador": t[col_b].astype(object).where(t[col_b].notna(), None)})
    m = m.dropna()
    m["comprador"] = m["comprador"].astype(str).str.strip()
    log(f"  Compradores: {len(m)} grupos de compras com comprador (aba 'Compradores' do ME5A).")
    return m.drop_duplicates("grupo_compras")


# =============================================================================
# 6. CARTEIRA
# =============================================================================

def carregar_carteira():
    cfg = LISTA_PROJETOS
    if not cfg["arquivo"]:
        return None
    arquivo = cfg["arquivo"]
    if arquivo == "ME5A_MAIS_RECENTE":
        if ME5A_MAIS_RECENTE is None:
            log("  Carteira: ME5A mais recente não encontrado; seguindo sem filtro.")
            return None
        arquivo = ME5A_MAIS_RECENTE
    try:
        t = ler_aba_com_cache(arquivo, cfg["aba"] or 0)
    except Exception as e:
        log(f"  Carteira: não consegui ler a aba '{cfg['aba']}' de {Path(arquivo).name} ({e}); seguindo sem filtro.")
        return None
    t = t.copy()
    lc = cfg["linha_cabecalho"]
    if lc is None:  # primeira linha com 'IHL' na linha seguinte
        lc = 0
        for i in range(min(15, len(t) - 1)):
            if t.iloc[i + 1].astype(str).str.contains(PADRAO_PROJETO, regex=True).any():
                lc = i
                break
    else:
        lc -= 1
    t.columns = cabecalho_unico(t.iloc[lc].tolist())
    t = t.iloc[lc + 1:]
    col = cfg["coluna_codigo"]
    if col is None:
        col = next((c for c in t.columns if t[c].astype(str).str.contains(PADRAO_PROJETO, regex=True).any()), None)
    if col is None or col not in t.columns:
        log(f"  Carteira: não achei coluna com códigos {PADRAO_PROJETO} na aba '{cfg['aba']}'; seguindo sem filtro.")
        return None
    t["projeto"] = t[col].astype(str).str.extract(f"({PADRAO_PROJETO})", expand=False)
    t = t.dropna(subset=["projeto"]).drop_duplicates("projeto")
    manter = ["projeto"] + [c for c in cfg["colunas_extras"] if c in t.columns]
    log(f"  Carteira: {len(t)} projetos lidos de {Path(arquivo).name} / aba {cfg['aba']} (coluna '{col}').")
    return t[manter].reset_index(drop=True)


# =============================================================================
# 7. COMPARAÇÃO COM A BASE_PCSM
# =============================================================================

def comparar_com_base(zps_atual, pasta_saida):
    cfg = COMPARAR_BASE
    if not cfg["arquivo"]:
        return
    arq = Path(cfg["arquivo"])
    base = (pd.read_csv(arq, sep=None, engine="python", dtype=str) if arq.suffix.lower() == ".csv"
            else pd.read_excel(arq, sheet_name=cfg["aba"] or 0, dtype=str))
    base["po"] = sem_zeros_esquerda(para_texto_id(base[cfg["col_po"]]))
    base["po_item"] = sem_zeros_esquerda(para_texto_id(base[cfg["col_item"]]))
    cols = {"classe_base": cfg["col_classe"]}
    if cfg["col_adiamentos"]:
        cols["adiamentos_base"] = cfg["col_adiamentos"]
    for novo, velho in cols.items():
        base[novo] = base[velho]
    base = base[["po", "po_item"] + list(cols)].drop_duplicates(["po", "po_item"])
    py = zps_atual[["po", "po_item", "projeto", "classe", "adiamentos"]]
    comp = py.merge(base, on=["po", "po_item"], how="outer", indicator=True)
    comp["onde"] = comp["_merge"].map({"both": "ambos", "left_only": "só Python", "right_only": "só Base"})
    comp["classe_igual"] = comp["classe"] == comp["classe_base"]
    dif_mask = (comp["onde"] != "ambos") | (~comp["classe_igual"])
    if "adiamentos_base" in comp:
        comp["adiamentos_iguais"] = comp["adiamentos"].astype(str) == comp["adiamentos_base"].astype(str)
        dif_mask = dif_mask | ~comp["adiamentos_iguais"]
    dif = comp[dif_mask]
    salvar(dif.drop(columns="_merge"), pasta_saida / "comparacao_diferencas.csv")
    resumo = comp.groupby("onde").size().to_dict()
    em_comum = comp.loc[comp["onde"] == "ambos", "classe_igual"]
    iguais = f"{em_comum.mean():.1%}" if len(em_comum) else "—"
    log(f"  Comparação com a Base: {resumo}; classe igual em {iguais} das linhas em comum; "
        f"{len(dif)} diferenças em comparacao_diferencas.csv")


# =============================================================================
# 8. SAÍDAS
# =============================================================================

def salvar(df, caminho):
    df = df.copy()
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            df[c] = df[c].dt.strftime("%Y-%m-%d")
    df.to_csv(caminho, sep=CSV_SEP, decimal=CSV_DECIMAL, encoding=CSV_ENCODING, index=False)


def resumo_por_projeto(zps, me5a):
    mat = zps[zps["tipo"] == "Material"]
    r1 = pd.crosstab(mat["projeto"], mat["classe"])
    r1.columns = [re.sub(r"_+", "_", f"qtd_{c}".lower().replace(" ", "_").replace("–", "")) for c in r1.columns]
    r1["linhas_material"] = r1.sum(axis=1)
    r1 = r1.join(zps[zps["tipo"] == "Serviço"].groupby("projeto").size().rename("servicos"), how="outer")
    # nível só existe para material aberto (classificar_zps), então as contagens abaixo não incluem serviço/entregue
    r1 = r1.join(zps[zps["adiamentos"] > 0].groupby("projeto").size().rename("po_com_adiamento"), how="outer")
    r1 = r1.join(zps[zps["nivel"] == "Escalar com urgência"].groupby("projeto").size().rename("escalar_com_urgencia"), how="outer")
    r1 = r1.join(zps[zps["nivel"] == "Cobrar justificativa formal"].groupby("projeto").size().rename("cobrar_justificativa"), how="outer")
    abertas = me5a[me5a["situacao"] == "RC aberta sem PO"]
    r1 = r1.join(abertas.groupby("projeto").agg(rc_abertas_sem_po=("rc", "size"),
                                                 rc_idade_media_dias=("dias_em_aberto", "mean")), how="outer")
    r1 = r1.fillna(0)
    r1["rc_idade_media_dias"] = r1["rc_idade_media_dias"].round(0)
    r1 = r1.astype({c: "int64" for c in r1.columns})
    r1.index.name = "projeto"
    return r1.reset_index()


def montar_modelo(resultados, carteira, arquivos, info, compradores=None):
    """Junta tudo num modelo conectado (estrela):
         Projetos (1) ──< POs (1) ──< PO_Eventos
         Projetos (1) ──< RCs (1) ──< RC_Eventos
         Projetos (1) ──< Atividades (1) ──< Atividade_Eventos
         Projetos (1) ──< Escalonamento
         Projetos (1) ──< WBS (1) ──< Necessidades >── Rede_Atividades (chave_atividade)
    Chaves: projeto | chave_po = PO-item | chave_rc = RC-item | id (atividade).
    POs x Atividades: ligados pelo WBS (colunas atividade_inicio e folga_dias já calculadas em POs)."""
    tabelas = {}
    na_cart = (lambda s: s.isin(carteira["projeto"])) if carteira is not None else (lambda s: pd.Series(True, index=s.index))
    zps, zps_ev = resultados.get("ZPS_PO", (pd.DataFrame(), pd.DataFrame()))
    me, me_ev = resultados.get("ME5A", (pd.DataFrame(), pd.DataFrame()))
    if len(zps):
        zps = zps.copy()
        zps.insert(0, "chave_po", zps["po"].astype(str) + "-" + zps["po_item"].astype(str))
        zps = zps.drop(columns=["data_ref"]).assign(data_ref=zps["data_ref"])
        n_linhas = zps.groupby("chave_po")["chave_po"].transform("size")
        zps["linhas_no_sap"] = n_linhas
        if (n_linhas > 1).any():
            # mesma regra do histórico: vale a linha de maior data de entrega (linha sem data só se não houver outra)
            zps = zps.sort_values(["chave_po", "delivery_date"], na_position="first").drop_duplicates("chave_po", keep="last")
            log(f"  POs: {int((n_linhas > 1).sum())} linhas repetidas (mesmo PO + item) juntadas em uma; "
                f"ver coluna linhas_no_sap.")
    if len(zps_ev):
        zps_ev = zps_ev.copy()
        zps_ev.insert(0, "chave_po", zps_ev["po"].astype(str) + "-" + zps_ev["po_item"].astype(str))
    if len(me):
        me = me.copy()
        me.insert(0, "chave_rc", me["rc"].astype(str) + "-" + me["rc_item"].astype(str))
    if len(me_ev):
        me_ev = me_ev.copy()
        me_ev.insert(0, "chave_rc", me_ev["rc"].astype(str) + "-" + me_ev["rc_item"].astype(str))

    # dimensão Projetos: todo projeto que aparece em qualquer tabela + dados da carteira + resumo
    mf0 = resultados.get("MANUF", (pd.DataFrame(), pd.DataFrame()))[0]
    cns = [resultados[n][0] for n in ("CN43N", "CN47N", "CN52N") if n in resultados]
    series = [t["projeto"] for t in (zps, zps_ev, me, me_ev, mf0, *cns) if len(t) and "projeto" in t.columns]
    projs = (pd.Series(pd.concat(series, ignore_index=True).dropna().unique(), name="projeto")
             if series else pd.Series([], name="projeto", dtype=object))
    projs = projs[projs.astype(str).str.fullmatch(PADRAO_PROJETO, na=False)]
    dim = pd.DataFrame({"projeto": sorted(projs)})
    if carteira is not None:
        dim = dim.merge(carteira, on="projeto", how="outer")
        dim["na_carteira"] = dim["projeto"].isin(carteira["projeto"])
    else:
        dim["na_carteira"] = None
    if len(zps) and len(me):
        res = resumo_por_projeto(zps, me)
        dim = dim.merge(res, on="projeto", how="left")
        cont = [c for c in res.columns if c != "projeto"]
        dim[cont] = dim[cont].fillna(0).astype("int64")
    # a carteira já está na dimensão; nas tabelas-fato fica só a marca na_carteira
    extras = [c for c in carteira.columns if c != "projeto"] if carteira is not None else []
    for nome_t, t in (("POs", zps), ("RCs", me)):
        if len(t):
            t = t.drop(columns=[c for c in extras if c in t.columns], errors="ignore")
            t["na_carteira"] = na_cart(t["projeto"]) if carteira is not None else None
            tabelas[nome_t] = t
    # ---- manufatura
    mf, mf_ev = resultados.get("MANUF", (pd.DataFrame(), pd.DataFrame()))
    if len(mf):
        mf = mf.copy()
        mf["na_carteira"] = na_cart(mf["projeto"])
        mf["base_kpi"] = mf["na_carteira"] & (mf["horizonte"] == "Short Term") & ~mf["concluida"]
        b = mf[mf["base_kpi"]]
        kpi = b.groupby("projeto").agg(
            kpi_atividades_short_term=("id", "size"),
            kpi_reprogramadas_L=("status_semana", lambda x: int((x == "L").sum())),
            kpi_antecipadas_J=("status_semana", lambda x: int((x == "J").sum())),
            kpi_novas=("status_semana", lambda x: int((x == "Novo").sum())))
        kpi["kpi_resultado"] = (1 - kpi["kpi_reprogramadas_L"] / kpi["kpi_atividades_short_term"]).round(3)
        prox = mf[~mf["concluida"]].groupby("projeto")["inicio"].min().rename("proxima_atividade_fabrica")
        dim = dim.merge(kpi, on="projeto", how="left").merge(prox, on="projeto", how="left")
        total, L = len(b), int((b["status_semana"] == "L").sum())
        info += [("kpi_reprogramacao_resultado", f"{1 - L / total:.1%}" if total else "sem base"),
                 ("kpi_reprogramacao_base", f"{total} atividades (carteira, Short Term < {KPI_HORIZONTE_DIAS} d, progresso < 100%); "
                                            f"{L} reprogramadas (L); meta {KPI_META:.0%}"),
                 ("kpi_ids_que_mudaram_de_wbs", str(int(mf["id_mudou_de_wbs"].sum())))]
        tabelas["Atividades"] = mf
        if len(mf_ev):
            tabelas["Atividade_Eventos"] = mf_ev.copy()
        # ligação PO -> atividade de fábrica pelo WBS (normalizado: maiúsculo, sem espaços)
        if "POs" in tabelas:
            po = tabelas["POs"]
            ab = mf[~mf["concluida"]].copy()
            ab["_w"] = chave_wbs(ab["wbs"])
            ab = ab[ab["_w"] != ""]
            abertas = ab.groupby("_w").agg(atividade_inicio=("inicio", "min"), atividades_no_wbs=("id", "size"))
            po = po.drop(columns=[c for c in ("atividade_inicio", "atividades_no_wbs") if c in po.columns])
            po["_w"] = chave_wbs(po["wbs"])
            po = po.join(abertas, on="_w").drop(columns="_w")
            po["folga_dias"] = (po["atividade_inicio"] - po["delivery_date"]).dt.days
            mat_aberto = (po["tipo"] == "Material") & (po["classe"].isin(["Atrasado", "A vencer", "No prazo", "PNE"]))
            cobertura = po.loc[mat_aberto, "atividade_inicio"].notna().mean() if mat_aberto.any() else 0
            log(f"  Ligação PO -> fábrica pelo WBS: {cobertura:.0%} das linhas de material abertas acharam atividade.")
            info.append(("ligacao_po_fabrica_cobertura", f"{cobertura:.0%} das linhas de material abertas"))
            tabelas["POs"] = po
    # ---- dicionário de WBS (CN43N), rede (CN47N) e necessidades (CN52N)
    wbs_dim = resultados.get("CN43N", (pd.DataFrame(),))[0]
    rede = resultados.get("CN47N", (pd.DataFrame(),))[0]
    nec = resultados.get("CN52N", (pd.DataFrame(),))[0]
    if len(wbs_dim):
        nomes = wbs_dim.set_index("wbs")["wbs_nome"]
        for nome_t in ("POs", "RCs", "Atividades"):
            if nome_t in tabelas and "wbs" in tabelas[nome_t].columns:
                t = tabelas[nome_t].drop(columns=["wbs_nome"], errors="ignore")
                t["wbs_nome"] = t["wbs"].map(nomes)
                tabelas[nome_t] = t
        enc = wbs_dim.groupby("projeto").agg(wbs_total=("wbs", "size"), wbs_encerrados=("encerrado", "sum"))
        dim = dim.merge(enc, on="projeto", how="left")
        tabelas["WBS"] = wbs_dim
    if len(rede):
        tabelas["Rede_Atividades"] = rede
    if len(nec):
        nec, st = ligar_necessidades(nec, tabelas.get("POs"), tabelas.get("RCs"), rede, wbs_dim)
        nec["na_carteira"] = na_cart(nec["projeto"])
        r = nec.groupby("projeto").agg(
            nec_total=("chave_nec", "size"),
            nec_sem_po_rc=("situacao", lambda x: int((x == "Sem PO nem RC").sum())),
            nec_sem_po_rc_90d=("prioridade", lambda x: int(x.str.startswith("1 ").sum())),
            nec_sem_po_ordem_planejada=("situacao", lambda x: int((x == "Sem PO (ordem planejada)").sum())),
            nec_rc_pendente=("situacao", lambda x: int((x == "RC pendente").sum())),
            nec_po_aberto=("situacao", lambda x: int((x == "Coberta – PO aberto").sum())),
            nec_folga_negativa=("folga_dias", lambda x: int((x < 0).sum())),
            nec_po_qtd_insuficiente=("po_qtd_insuficiente", "sum"),
            nec_data_suspeita=("data_suspeita", "sum"))
        dim = dim.merge(r, on="projeto", how="left")
        info += list(st.items())
        log("  Necessidades: " + "; ".join(f"{k} = {v}" for k, v in st.items()))
        tabelas["Necessidades"] = nec
    # ---- escalonamento
    if "POs" in tabelas:
        po = tabelas["POs"]
        if compradores is not None and "grupo_compras" in po.columns:
            po = po.drop(columns=["comprador"], errors="ignore").merge(compradores, on="grupo_compras", how="left")
            tabelas["POs"] = po
        cfg = ESCALONAMENTO
        material = po["tipo"] == "Material"
        por_remarcacao = material & po["classe"].isin(cfg["classes"]) & po["nivel"].isin(cfg["niveis"])
        if cfg.get("incluir_folga_negativa") and "folga_dias" in po.columns:
            por_folga = material & po["classe"].isin(cfg.get("classes_folga", cfg["classes"])) & (po["folga_dias"] < 0)
        else:
            por_folga = pd.Series(False, index=po.index)
        filtro = por_remarcacao | por_folga
        if cfg.get("so_carteira") and "na_carteira" in po.columns and carteira is not None:
            filtro = filtro & po["na_carteira"].fillna(False).astype(bool)
        esc = po[filtro].copy()
        esc["_r"], esc["_f"] = por_remarcacao[filtro], por_folga[filtro]
        esc["_g"] = -esc["nivel"].fillna("").map(GRAVIDADE_NIVEL).fillna(0)
        if "folga_dias" in esc.columns:
            esc = esc.sort_values(["_g", "folga_dias", "dias"], ascending=[True, True, False])
        else:
            esc = esc.sort_values(["_g", "dias"], ascending=[True, False])
        motivo = [" + ".join(m for m, ok in (("remarcações", r), ("chega depois do início da fábrica", f)) if ok)
                  for r, f in zip(esc["_r"], esc["_f"])]
        cols = [c for c in ["comprador", "grupo_compras", "procurement", "projeto", "chave_po", "po", "po_item",
                            "material", "material_desc", "fornecedor", "fornecedor_nome", "delivery_date", "dias",
                            "classe", "adiamentos", "dias_adiados", "ultima_remarcacao", "nivel",
                            "atividade_inicio", "folga_dias", "na_carteira"] if c in esc.columns]
        esc = esc[cols]
        esc.insert(0, "motivo", motivo)
        tabelas["Escalonamento"] = esc
        info.append(("escalonamento_linhas", f"{len(esc)} (regra provisória: ver ESCALONAMENTO no script)"))
    if len(zps_ev):
        tabelas["PO_Eventos"] = zps_ev
    if len(me_ev):
        tabelas["RC_Eventos"] = me_ev
    for fonte, dias in DIAS_PULADOS.items():
        if dias:
            info.append((f"dias_pulados_{fonte}", ", ".join(f"{d:%d/%m/%Y}" for d in dias)
                         + " (extração com queda brusca de linhas)"))
    tabelas["Arquivos"] = arquivos.drop(columns=["secundario"], errors="ignore")
    tabelas["Info"] = pd.DataFrame(info, columns=["item", "valor"])
    for c in [c for c in dim.columns if c.startswith(("nec_", "wbs_"))]:
        dim[c] = pd.to_numeric(dim[c], errors="coerce").fillna(0).astype("int64")
    tabelas["Projetos"] = dim
    ordem = ["Info", "Projetos", "Escalonamento", "Necessidades", "POs", "PO_Eventos", "RCs", "RC_Eventos",
             "Atividades", "Atividade_Eventos", "WBS", "Rede_Atividades", "Arquivos"]
    return {k: tabelas[k] for k in ordem if k in tabelas}


def _e_bool(v):
    return isinstance(v, (bool, np.bool_))


def _sim_nao(v):
    if _e_bool(v):
        return "Sim" if v else "Não"
    if v is None or (isinstance(v, float) and np.isnan(v)) or v is pd.NA:
        return ""
    return v


def gravar_arquivo_unico(tabelas, caminho):
    """Grava todas as tabelas num único .xlsx (uma aba por tabela, formatada como Tabela do Excel).
    Grava primeiro num arquivo temporário e só troca no fim: se o arquivo estiver aberto,
    o anterior continua intacto e o log avisa."""
    tmp = caminho.with_name("~tmp_" + caminho.name)
    try:
        import xlsxwriter  # noqa: F401
        motor = "xlsxwriter"
    except ImportError:
        motor = "openpyxl"
    with pd.ExcelWriter(tmp, engine=motor, datetime_format="dd/mm/yyyy", date_format="dd/mm/yyyy") as w:
        for nome, df in tabelas.items():
            df = df.copy()
            for c in df.columns:
                if pd.api.types.is_bool_dtype(df[c]):
                    df[c] = df[c].map(_sim_nao)
                elif df[c].dtype == object and df[c].map(_e_bool).any():
                    # só troca os booleanos; textos e números da mesma coluna ficam como estão
                    df[c] = df[c].map(_sim_nao)
            if len(df) > 1_048_000:
                log(f"  ! {nome} tem {len(df)} linhas (acima do limite do Excel); só as últimas 1.048.000 vão para o xlsx. "
                    f"O conteúdo completo fica no pscm.db.")
                df = df.tail(1_048_000)
            df.to_excel(w, sheet_name=nome, index=False)
            if motor == "xlsxwriter" and len(df.columns):
                ws = w.sheets[nome]
                ws.add_table(0, 0, max(len(df), 1), len(df.columns) - 1,
                             {"name": f"t{nome}", "style": "Table Style Light 9",
                              "columns": [{"header": str(c)} for c in df.columns]})
                ws.freeze_panes(1, 0)
    try:
        os.replace(tmp, caminho)
        return True
    except PermissionError:
        log(f"  ! Não consegui substituir {caminho.name} (está aberto?). O novo ficou em {tmp.name}. "
            f"A próxima rodada tenta de novo.")
        return False


def gravar_sqlite(tabelas, caminho):
    import sqlite3
    tmp = caminho.with_name("~tmp_" + caminho.name)
    if tmp.exists():
        tmp.unlink()
    con = sqlite3.connect(tmp)
    try:
        for nome, df in tabelas.items():
            d = df.copy()
            for c in d.columns:
                if pd.api.types.is_datetime64_any_dtype(d[c]):
                    d[c] = d[c].dt.strftime("%Y-%m-%d")
                elif d[c].dtype == object:
                    d[c] = d[c].map(lambda v: v.isoformat() if isinstance(v, (date, datetime, pd.Timestamp)) else v)
            d.to_sql(nome, con, index=False)
        for t, col in (("POs", "chave_po"), ("PO_Eventos", "chave_po"), ("RCs", "chave_rc"),
                       ("RC_Eventos", "chave_rc"), ("Projetos", "projeto"), ("POs", "projeto"), ("RCs", "projeto"),
                       ("Atividades", "id"), ("Atividade_Eventos", "id"), ("Atividades", "wbs"), ("POs", "wbs"),
                       ("WBS", "wbs"), ("Necessidades", "wbs"), ("Necessidades", "projeto"),
                       ("Rede_Atividades", "chave_atividade")):
            if t in tabelas:
                con.execute(f'CREATE INDEX IF NOT EXISTS ix_{t}_{col} ON "{t}"("{col}")')
        con.commit()
    finally:
        con.close()
    try:
        os.replace(tmp, caminho)
        return True
    except PermissionError:
        log(f"  ! Não consegui substituir {caminho.name} (está em uso?). O novo ficou em {tmp.name}.")
        return False


# =============================================================================
# 9. PRINCIPAL
# =============================================================================

def assinatura(arquivos):
    usar = arquivos[arquivos["status"] == "usar"] if len(arquivos) else arquivos
    txt = "|".join(sorted(f"{r.caminho}#{r.modificado}" for r in usar.itertuples()))
    try:
        txt += "|script:" + hashlib.md5(Path(__file__).read_bytes()).hexdigest()
    except Exception:
        pass
    return hashlib.md5(txt.encode()).hexdigest()


def principal(forcar=False):
    global CACHE_DIR, ME5A_MAIS_RECENTE
    LOG_LINHAS.clear()
    USADOS_CACHE.clear()
    PENDENTES.clear()
    DIAS_PULADOS.clear()
    ME5A_MAIS_RECENTE = None
    t_ini = time.time()
    tempos = {}
    raiz = achar_raiz()
    saida = pasta_saida()
    saida.mkdir(parents=True, exist_ok=True)
    # cache fica no disco local (não sincroniza com o Box; pode ser apagado a qualquer hora)
    cache = Path(os.environ.get("LOCALAPPDATA") or saida) / "pscm_cache"
    CACHE_DIR = cache
    log(f"Raiz: {raiz}")
    log(f"Saída: {saida}")
    log(f"Cache: {cache}")
    cache.mkdir(parents=True, exist_ok=True)

    resultados = {}
    todos_arquivos = []
    ULTIMOS.clear()
    # 1º: lista tudo e vê se entrou arquivo novo desde a última vez
    listas = {nome: listar_arquivos(raiz, nome, cfg) for nome, cfg in FONTES.items()}
    assinatura_atual = assinatura(pd.concat([l for l in listas.values() if len(l)], ignore_index=True)
                                  if any(len(l) for l in listas.values()) else pd.DataFrame())
    arq_assin = cache / "ultima_assinatura.txt"
    if not forcar and arq_assin.exists() and arq_assin.read_text(encoding="utf-8") == assinatura_atual \
            and (saida / ARQUIVO_UNICO).exists():
        log("Nenhum arquivo novo desde a última execução. Nada a fazer (use --forcar para refazer).")
        return False
    for nome, cfg in FONTES.items():
        t0 = time.time()
        log(f"[{nome}] listando arquivos...")
        arqs = listas[nome]
        if arqs.empty:
            continue
        n_usar = (arqs["status"] == "usar").sum()
        log(f"  {len(arqs)} arquivos encontrados; {n_usar} serão usados"
            f"{' (só o mais recente)' if cfg.get('so_ultimo') else ' (1 por dia)'}.")
        alertas = arqs[arqs["motivo"].astype(str).str.startswith("ATENÇÃO", na=False)]
        for _, a in alertas.iterrows():
            log(f"  ! {a['arquivo']}: {a['motivo']}")
        snaps = carregar_com_cache(arqs, cache)
        if nome == "ME5A":
            usados = arqs[arqs["status"] == "usar"].sort_values("data_ref")
            ME5A_MAIS_RECENTE = usados["caminho"].iloc[-1] if len(usados) else None
        todos_arquivos.append(arqs)
        tempos[f"{nome}_leitura"] = round(time.time() - t0, 1)
        if not snaps:
            log(f"  Nenhum arquivo lido para {nome}.")
            continue
        t0 = time.time()
        ULTIMOS[nome] = snaps[-1]
        ultimo = ler_snapshot(snaps[-1])
        if ultimo.empty:
            log(f"  ! {nome}: o arquivo mais recente não tem linhas; fonte ignorada nesta rodada.")
            continue
        if nome == "ZPS_PO":
            ev = historico_zps(snaps)
            atual = classificar_zps(ultimo, ev)
        elif nome == "ME5A":
            ev = historico_me5a(snaps)
            atual = classificar_me5a(ultimo)
        elif nome == "MANUF":
            ev = historico_manuf(snaps)
            anterior = ler_snapshot(snaps[-2]) if len(snaps) > 1 else None
            atual = classificar_manuf(ultimo, anterior, ev)
        else:   # CN43N / CN47N / CN52N: só o arquivo mais recente, sem histórico
            ev = pd.DataFrame()
            atual = {"CN43N": classificar_cn43n, "CN47N": classificar_cn47n, "CN52N": classificar_cn52n}[nome](ultimo)
        tempos[f"{nome}_calculo"] = round(time.time() - t0, 1)
        chave = FONTES[nome]["chave"]
        dup = 0 if cfg.get("so_ultimo") else int(ultimo.duplicated(chave).sum())
        if dup:
            log(f"  ! {dup} linhas com chave repetida ({' + '.join(chave)}) no arquivo mais recente. "
                f"Vale a de maior data de entrega (no histórico e na aba POs).")
        log(f"  Data de referência: {ultimo['data_ref'].iloc[0]:%d/%m/%Y}; {len(atual)} linhas; {len(ev)} eventos.")
        resultados[nome] = (atual, ev)

    carteira = carregar_carteira()
    compradores = carregar_compradores()
    t0 = time.time()
    arquivos = pd.concat(todos_arquivos, ignore_index=True) if todos_arquivos else pd.DataFrame()
    datas_ref = {n: f"{ler_snapshot_data(r[1]):%d/%m/%Y}" for n, r in ULTIMOS.items()}
    info = [("atualizado_em", f"{datetime.now():%d/%m/%Y %H:%M}"),
            ("versao_script", VERSAO),
            ("data_ref_ZPS_PO", datas_ref.get("ZPS_PO", "")),
            ("data_ref_ME5A", datas_ref.get("ME5A", "")),
            ("semana_ref_Manufatura", datas_ref.get("MANUF", "")),
            ("data_ref_CN43N", datas_ref.get("CN43N", "")),
            ("data_ref_CN47N", datas_ref.get("CN47N", "")),
            ("data_ref_CN52N", datas_ref.get("CN52N", "")),
            ("historico_desde", f"{DATA_INICIO:%d/%m/%Y}" if DATA_INICIO else "início da série"),
            ("chaves", "projeto liga tudo; chave_po = PO-item (POs x PO_Eventos); chave_rc = RC-item (RCs x RC_Eventos); "
                       "id = atividade (Atividades x Atividade_Eventos); POs x Atividades pelo WBS; "
                       "wbs (WBS x POs/RCs/Necessidades); chave_atividade = rede-atividade (Rede_Atividades x Necessidades)"),
            ("regras", "classes e nível conforme regras confirmadas; nível de escalonamento e prazo de RC provisórios")]
    if PENDENTES:
        info.append(("arquivos_pendentes", ", ".join(PENDENTES) + " (entram na próxima rodada)"))
    tabelas = montar_modelo(resultados, carteira, arquivos, info, compradores)
    destino = saida / ARQUIVO_UNICO
    ok = gravar_arquivo_unico(tabelas, destino)
    log(f"  {'Gravado' if ok else 'NÃO gravado'}: {destino.name} – abas {', '.join(tabelas)}")
    if GERAR_SQLITE:
        if gravar_sqlite(tabelas, saida / "pscm.db"):
            log("  Gravado: pscm.db (mesmo conteúdo, em banco SQLite)")
    if GERAR_CSV:
        for nome, df in tabelas.items():
            salvar(df, saida / f"{nome}.csv")
    if "POs" in tabelas:
        comparar_com_base(tabelas["POs"], saida)
    tempos["gravacao"] = round(time.time() - t0, 1)
    if ok and not PENDENTES:
        limpar_cache()
    tempos["total"] = round(time.time() - t_ini, 1)
    log(f"Tempos (s): {json.dumps(tempos, ensure_ascii=False)}")
    # a assinatura só é gravada se a saída foi gravada e não ficou arquivo pendente;
    # senão, a próxima rodada (ou o --vigiar) tenta de novo
    if ok and not PENDENTES:
        arq_assin.write_text(assinatura_atual, encoding="utf-8")
    else:
        motivo = "o PSCM_dados.xlsx não foi gravado" if not ok else f"{len(PENDENTES)} arquivo(s) pendente(s)"
        log(f"  Assinatura NÃO gravada ({motivo}): a próxima rodada refaz o processamento.")
    log("Concluído.")
    (saida / "log_execucao.txt").write_text("\n".join(LOG_LINHAS), encoding="utf-8")
    return ok


def vigiar():
    """Fica rodando: a cada VIGIAR_A_CADA_MIN minutos confere as pastas e reprocessa se entrou arquivo novo.
    Para parar: Ctrl+C."""
    print(f"Modo vigiar: conferindo as pastas a cada {VIGIAR_A_CADA_MIN} min. Ctrl+C para parar.")
    while True:
        try:
            principal()
        except Exception as e:  # não derruba o vigia por um arquivo ruim (SystemExit é subclasse de BaseException)
            _registrar_erro_vigiar(f"ERRO inesperado: {type(e).__name__}: {e}")
        except SystemExit as e:
            _registrar_erro_vigiar(f"ERRO: {e}")
        time.sleep(VIGIAR_A_CADA_MIN * 60)


def _registrar_erro_vigiar(msg):
    import traceback
    linha = f"[{datetime.now():%d/%m/%Y %H:%M:%S}] {msg}"
    print(linha)
    try:
        saida = pasta_saida()
        saida.mkdir(parents=True, exist_ok=True)
        with open(saida / "log_erros_vigiar.txt", "a", encoding="utf-8") as f:
            f.write(linha + "\n" + traceback.format_exc() + "\n")
    except Exception:
        pass


if __name__ == "__main__":
    args = set(a.lower() for a in sys.argv[1:])
    try:
        if "--vigiar" in args:
            vigiar()
        else:
            principal(forcar="--forcar" in args)
    except SystemExit as e:
        print(f"\nERRO: {e}")
        sys.exit(1)
    except KeyboardInterrupt:
        print("\nInterrompido. O que já foi lido ficou no cache.")
