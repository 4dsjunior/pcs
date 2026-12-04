#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pcs_xlsx_para_json.py  -  Plano de Cargos e Salarios 2026   (versao 2)

Le a planilha Excel (.xlsx) e gera, na pasta de saida:
  1) dados_pcs.json          -> dados normalizados (cargo -> opcoes -> niveis)
  2) relatorio_problemas.csv -> inconsistencias encontradas (abrir no Excel)
  3) duplicatas.csv          -> linhas repetidas lado a lado, para decidir qual vale

Uso:
    pip install openpyxl
    python pcs_xlsx_para_json.py "copia PCS-2026 1.0 - em revisao.xlsx" --saida saida
    python pcs_xlsx_para_json.py --autoteste        # testes rapidos das regras

Decisoes de projeto:
  - Aba SINDICATOS: usa so ID, CARGO FUNCAO, SINDICATO, AREA, SALARIO ATUAL e OBS.
  - Aba do plano (PCS1.0): colunas A..H e J..L (CBO e Coluna1 sao ignorados).
  - Id CCT vazio ou "AUSENTE NA CCT" => cargo sem CCT: id_cct fica vazio (null) e
    os salarios derivados tambem (status_salario_cct = "sem_cct"). Nao e erro.
  - CLT e PJ sao RECALCULADOS pelas regras (nao dependem do valor salvo na celula).
    Uma EXCECAO so existe quando o fator EFETIVO do nivel da linha difere do padrao.
    Tipos de excecao: fator_individual | progressao_composta | valor_fixo | formula_propria
  - Correcoes de digitacao conhecidas ficam na lista CORRECOES (abaixo): sao aplicadas
    so se a celula tiver o valor esperado e aparecem no relatorio (CORRECAO_APLICADA).
  - Valores monetarios: 2 casas (meio para cima), calculados a partir dos valores
    sem arredondamento.
  - Se o Excel estiver com o arquivo aberto e der PermissionError, rode numa copia.
"""
import argparse
import csv
import json
import re
import sys
import unicodedata
from collections import Counter, OrderedDict
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

# --------------------------------------------------------------------------
# Regras de negocio (vieram do arquivo "formulas do excel.txt")
# --------------------------------------------------------------------------
FATORES_NIVEL = {"I": 1.00, "II": 1.05, "III": 1.10, "IV": 1.15, "V": 1.20}
ORDEM_NIVEL = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5}
FATOR_PJ = 1.75
TOLERANCIA = 0.005          # diferenca aceita (R$) ao comparar valores
LIMITE_REDUZIDO = 30        # limite do HCM para o Titulo Reduzido (eSocial)
NA_CCT = "AUSENTE NA CCT"   # texto digitado no Id CCT dos cargos sem convencao

# --------------------------------------------------------------------------
# Correcoes de digitacao (numero da linha = linha do Excel na aba PCS1.0)
# Cada uma e aplicada SOMENTE se a celula tiver o valor "de".
# --------------------------------------------------------------------------
CORRECOES = [
    dict(linhas=[122, 123, 124], campo="id_cct", de="ANALI-EMEC-ADM", para="ANALI-EMEC-OPER",
         motivo="ANALISTA OPER II a IV apontavam para o CCT de ADM; o nivel I usa ANALI-EMEC-OPER"),
    dict(linhas=[1582], campo="reduzido", de="MOT MUNCK CACAMBA TRUCK IV", para="MOT MUNCK CACAMBA TRUCK V",
         motivo="O nivel da linha e V (a linha 1581 ja e o IV)"),
    dict(linhas=[2560], campo="reduzido", de="SUP DE COORD OPER III", para="SUP DE COORD OPER II",
         motivo="O nivel da linha e II (a linha 2561 ja e o III)"),
    # SOLDADOR TIG: aguardando as linhas reais (2469 a 2500) para definir as correcoes.
]
CORRECOES_TEXTO = [("ELETRECISTA", "ELETRICISTA")]   # aplicada em Titulo Reduzido e Titulo

# --------------------------------------------------------------------------
# Expressoes regulares das formulas
# --------------------------------------------------------------------------
# Coluna K padrao: =IF(ISTEXT(J8), J8, J8 * _xlfn.SWITCH(TRIM(F8), "I", 1, "II", 1.05, ...))
RE_K_PADRAO = re.compile(
    r'^=\s*IF\(\s*ISTEXT\(\s*J\d+\s*\)\s*,\s*J\d+\s*,\s*J\d+\s*\*\s*_xlfn\.SWITCH\(.*\)\s*\)\s*$',
    re.IGNORECASE,
)
RE_FATORES_SWITCH = re.compile(r'"(I{1,3}|IV|V)"\s*,\s*([0-9]+(?:\.[0-9]+)?)')
# Progressao composta: =IF(ISTEXT(J8),J8,J8*1.05^(_xlfn.SWITCH(TRIM(F8),"I",0,"II",1,...)))
RE_K_COMPOSTA = re.compile(
    r'^=\s*IF\(\s*ISTEXT\(\s*J\d+\s*\)\s*,\s*J\d+\s*,\s*J\d+\s*\*\s*([0-9]+(?:\.[0-9]+)?)\s*\^\s*\(\s*'
    r'_xlfn\.SWITCH\(TRIM\(F\d+\)\s*,(.*)\)\s*\)\s*\)\s*$',
    re.IGNORECASE,
)
RE_EXPOENTES = re.compile(r'"(I{1,3}|IV|V)"\s*,\s*([0-9]+)')
# Formula simples propria: =J8*1.14
RE_K_SIMPLES = re.compile(r'^=\s*J(\d+)\s*\*\s*([0-9]+(?:\.[0-9]+)?)\s*$')
# Coluna L (Rem PJ): =tb_PCSgeral[[#This Row],[ ... ]]*1.75  ou  =K8*1.75
RE_L_FATOR = re.compile(r'^=\s*(?:[A-Za-z_]\w*\[.*\]|K(\d+))\s*\*\s*([0-9]+(?:\.[0-9]+)?)\s*$')
RE_REFS_LINHA = re.compile(r'(?<![A-Za-z_\[])\$?[A-Z]{1,2}\$?(\d+)\b')
RE_NIVEL_FINAL = re.compile(r'^(.*\S)\s+(I{1,3}|IV|V)$')


# --------------------------------------------------------------------------
# Utilitarios
# --------------------------------------------------------------------------
def limpar_texto(v):
    if v is None:
        return ""
    if not isinstance(v, str):
        v = str(v)
    v = v.replace("\xa0", " ")
    return re.sub(r"[ \t]+", " ", v).strip()


def sem_acento_upper(texto):
    t = unicodedata.normalize("NFKD", texto or "")
    return "".join(c for c in t if not unicodedata.combining(c)).upper().strip()


def slugify(texto):
    t = unicodedata.normalize("NFKD", texto or "")
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"[^a-zA-Z0-9]+", "-", t).strip("-").lower()
    return t or "cargo"


def para_float(v):
    """Converte numero ou texto monetario (pt-BR ou US) em float; None se nao der."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("R$", "").replace("$", "").replace("\xa0", "").replace(" ", "").strip()
    if not s or s.startswith("#"):
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def arred(x):
    if x is None:
        return None
    return float(Decimal(repr(float(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def texto_formula(v):
    """Devolve o texto da formula (comecando com '=') ou None se nao for formula."""
    if isinstance(v, str):
        return v if v.startswith("=") else None
    t = getattr(v, "text", None)   # ArrayFormula
    if isinstance(t, str):
        return t if t.startswith("=") else "=" + t
    return None


def normalizar_id_cargo(cell):
    """id Cargo e SEMPRE texto (preserva zeros a esquerda, ex.: '070')."""
    v = cell.value
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, int) and not isinstance(v, bool):
        fmt = cell.number_format or ""
        if re.fullmatch(r"0+", fmt):
            return str(v).zfill(len(fmt))
        return str(v)
    s = limpar_texto(v)
    return s or None


def cargo_base(reduzido, nivel):
    """Remove o numeral romano final SOMENTE se for igual ao nivel da linha.
    Ex.: 'AJUDANTE PRATICO II' (nivel II) -> 'AJUDANTE PRATICO'
         'EXECUTOR III' (nivel I)         -> 'EXECUTOR III' (o numeral faz parte do nome)"""
    m = RE_NIVEL_FINAL.match(reduzido)
    if m and m.group(2) == nivel:
        return m.group(1).strip()
    return reduzido


def achar_cabecalho(ws, coluna, texto, max_busca):
    alvo = sem_acento_upper(texto)
    for r in range(1, max_busca + 1):
        if sem_acento_upper(limpar_texto(ws.cell(r, coluna).value)) == alvo:
            return r
    return None


def obter_aba(wb, nome):
    for n in wb.sheetnames:
        if n.strip().lower() == nome.strip().lower():
            return n
    raise SystemExit("Aba '%s' nao encontrada. Abas existentes: %s" % (nome, ", ".join(wb.sheetnames)))


def adicionar(problemas, sev, codigo, aba, linha, detalhe, id_cct="", titulo="", id_cargo=""):
    problemas.append(OrderedDict([
        ("severidade", sev), ("codigo", codigo), ("aba", aba), ("linha", linha),
        ("id_cargo", id_cargo or ""), ("id_cct", id_cct or ""), ("titulo", titulo or ""),
        ("detalhe", detalhe),
    ]))


def valores_iguais(a, b):
    if a is None or b is None:
        return a is None and b is None
    if isinstance(a, float) or isinstance(b, float):
        return abs(float(a) - float(b)) <= TOLERANCIA
    return a == b


def tipo_fator(nivel, fator):
    """progressao_composta (1,05 elevado a n-1) ou fator_individual."""
    n = ORDEM_NIVEL.get(nivel)
    if n and abs(fator - 1.05 ** (n - 1)) < 1e-9:
        return "progressao_composta"
    return "fator_individual"


def parece_meta(fator):
    """Fatores com muitas casas decimais (ex.: 1,099998955) parecem resultado de 'Atingir meta'."""
    s = repr(float(fator))
    return "." in s and len(s.split(".")[1]) > 5


# --------------------------------------------------------------------------
# Correcoes de digitacao
# --------------------------------------------------------------------------
def aplicar_correcoes(r, reg, problemas, aba):
    """reg = dict(id_cct, reduzido, titulo), alterado no lugar. Retorna o conjunto de campos corrigidos."""
    feitos = set()
    for c in CORRECOES:
        if r not in c["linhas"]:
            continue
        atual = reg[c["campo"]]
        if sem_acento_upper(atual) != sem_acento_upper(c["de"]):
            adicionar(problemas, "ATENCAO", "CORRECAO_NAO_APLICADA", aba, r,
                      "%s: esperado %r mas a celula tem %r (%s)" % (c["campo"], c["de"], atual, c["motivo"]),
                      id_cct=reg["id_cct"], titulo=reg["titulo"])
            continue
        reg[c["campo"]] = c["para"]
        if c["campo"] == "reduzido" and reg["titulo"].upper().startswith(c["de"].upper()):
            reg["titulo"] = c["para"] + reg["titulo"][len(c["de"]):]
        feitos.add(c["campo"])
        adicionar(problemas, "INFO", "CORRECAO_APLICADA", aba, r,
                  "%s: %r -> %r (%s)" % (c["campo"], c["de"], c["para"], c["motivo"]),
                  id_cct=reg["id_cct"], titulo=reg["titulo"])
    for velho, novo in CORRECOES_TEXTO:
        for campo in ("reduzido", "titulo"):
            if velho in reg[campo]:
                reg[campo] = reg[campo].replace(velho, novo)
                feitos.add("texto")
    return feitos


# --------------------------------------------------------------------------
# Resolucao dos salarios (CLT e PJ)
# --------------------------------------------------------------------------
def resolver_clt(r, kf, kv, cct, nivel, clt_padrao):
    """Retorna (valor, origem, excecao|None) para a coluna K.
    A excecao so existe quando o fator EFETIVO do nivel da linha difere do padrao."""
    f = texto_formula(kf)
    if f:
        if cct is None:
            return None, "sem_base", None
        f1 = f.replace("\n", " ")
        if nivel in FATORES_NIVEL and set(RE_REFS_LINHA.findall(f1)) <= {str(r)}:
            fator = None
            if RE_K_PADRAO.match(f1):
                fator = {k: para_float(v) for k, v in RE_FATORES_SWITCH.findall(f1)}.get(nivel)
            else:
                mc = RE_K_COMPOSTA.match(f1)
                if mc:
                    base = para_float(mc.group(1))
                    exps = {k: int(v) for k, v in RE_EXPOENTES.findall(mc.group(2))}
                    if base is not None and nivel in exps:
                        fator = base ** exps[nivel]
            if fator is not None:
                if abs(fator - FATORES_NIVEL[nivel]) < 1e-9:
                    return clt_padrao, "formula_padrao", None
                exc = OrderedDict([
                    ("campo", "salario_pcs_clt"), ("tipo", tipo_fator(nivel, fator)),
                    ("fator_efetivo", fator), ("fator_padrao", FATORES_NIVEL[nivel]),
                    ("provavel_meta", parece_meta(fator)), ("formula", f),
                    ("esperado", arred(clt_padrao))])
                return cct * fator, "formula_propria", exc
        # formula que nao reconhecemos: tenta =J8*1.14; senao usa o valor salvo
        valor = None
        m = RE_K_SIMPLES.match(f1)
        if m and int(m.group(1)) == r:
            valor = cct * float(m.group(2))
        if valor is None:
            valor = para_float(kv)
        exc = None
        if valor is None or clt_padrao is None or abs(valor - clt_padrao) > TOLERANCIA:
            exc = OrderedDict([("campo", "salario_pcs_clt"), ("tipo", "formula_propria"),
                               ("formula", f), ("esperado", arred(clt_padrao))])
        return valor, "formula_propria", exc
    num = para_float(kf)
    if num is not None:
        exc = None
        if clt_padrao is None or abs(num - clt_padrao) > TOLERANCIA:
            exc = OrderedDict([("campo", "salario_pcs_clt"), ("tipo", "valor_fixo"),
                               ("valor", arred(num)), ("esperado", arred(clt_padrao))])
        return num, "valor_manual", exc
    return None, "vazio", None


def resolver_pj(r, lf, lv, clt_final):
    """Retorna (valor, origem, excecao|None) para a coluna L."""
    esperado = clt_final * FATOR_PJ if clt_final is not None else None
    f = texto_formula(lf)
    if f:
        f1 = f.replace("\n", " ")
        m = RE_L_FATOR.match(f1)
        if m and (m.group(1) is None or int(m.group(1)) == r):
            fator = para_float(m.group(2))
            valor = clt_final * fator if (clt_final is not None and fator is not None) else None
            if fator is not None and abs(fator - FATOR_PJ) < 1e-9:
                return valor, "formula_padrao", None
            return valor, "formula_fator_diferente", OrderedDict(
                [("campo", "rem_pj"), ("tipo", "fator_individual"), ("fator_efetivo", fator),
                 ("fator_padrao", FATOR_PJ), ("formula", f), ("esperado", arred(esperado))])
        valor = para_float(lv)
        return valor, "formula_propria", OrderedDict(
            [("campo", "rem_pj"), ("tipo", "formula_propria"), ("formula", f),
             ("esperado", arred(esperado))])
    num = para_float(lf)
    if num is not None:
        exc = None
        if esperado is None or abs(num - esperado) > TOLERANCIA:
            exc = OrderedDict([("campo", "rem_pj"), ("tipo", "valor_fixo"),
                               ("valor", arred(num)), ("esperado", arred(esperado))])
        return num, "valor_manual", exc
    return None, "vazio", None


# --------------------------------------------------------------------------
# Leitura das abas
# --------------------------------------------------------------------------
def ler_sindicatos(ws_v, nome_aba, problemas):
    """Colunas: A=ID, B=CARGO FUNCAO, C=SINDICATO, D=AREA, E=SALARIO ATUAL, G=OBS."""
    cab = achar_cabecalho(ws_v, 1, "ID", 10) or 1
    tabelas = OrderedDict()
    for r in range(cab + 1, ws_v.max_row + 1):
        id_cct = limpar_texto(ws_v.cell(r, 1).value)
        if not id_cct:
            continue
        chave = id_cct.upper()
        valor_sal = ws_v.cell(r, 5).value
        sal = para_float(valor_sal)
        reg = OrderedDict([
            ("id_cct", id_cct),
            ("cargo_funcao", limpar_texto(ws_v.cell(r, 2).value)),
            ("sindicato", limpar_texto(ws_v.cell(r, 3).value)),
            ("area", limpar_texto(ws_v.cell(r, 4).value)),
            ("salario_atual", sal),
            ("obs", limpar_texto(ws_v.cell(r, 7).value) or None),
            ("usada_no_plano", False),
        ])
        if chave in tabelas:
            adicionar(problemas, "ERRO", "ID_DUPLICADO_SINDICATOS", nome_aba, r,
                      "ID repetido; mantida a primeira ocorrencia (linha %s)" % tabelas[chave]["_linha"],
                      id_cct=id_cct)
            continue
        if sal is None:
            adicionar(problemas, "ERRO", "SINDICATOS_SALARIO_INVALIDO", nome_aba, r,
                      "SALARIO ATUAL nao numerico: %r" % (valor_sal,), id_cct=id_cct)
        elif sal <= 1.0:
            adicionar(problemas, "ERRO", "SINDICATOS_SALARIO_PLACEHOLDER", nome_aba, r,
                      "SALARIO ATUAL <= 1,00: %s" % sal, id_cct=id_cct)
        if not reg["sindicato"]:
            adicionar(problemas, "ATENCAO", "SINDICATOS_SEM_SINDICATO", nome_aba, r, "Coluna SINDICATO vazia", id_cct=id_cct)
        if not reg["area"]:
            adicionar(problemas, "ATENCAO", "SINDICATOS_SEM_AREA", nome_aba, r, "Coluna AREA vazia", id_cct=id_cct)
        reg["_linha"] = r
        tabelas[chave] = reg
    return tabelas


def ler_plano(ws_f, ws_v, nome_aba, sind, problemas, estat):
    """Colunas: A=id Cargo, B=Id CCT, C=Titulo Reduzido, D=Titulo, E=Tipo, F=Nivel,
    G=Tabela Salarial, H=Sindicato, J=Salario CCT, K=Salario PCS CLT, L=Rem PJ."""
    cab = achar_cabecalho(ws_v, 2, "ID CCT", 30)
    if cab is None:
        raise SystemExit("Nao encontrei o cabecalho 'Id CCT' na coluna B da aba %s." % nome_aba)
    linhas = []
    for r in range(cab + 1, ws_v.max_row + 1):
        bruto_cct = ws_v.cell(r, 2).value
        reduzido = limpar_texto(ws_v.cell(r, 3).value)
        if bruto_cct in (None, "") and not reduzido:
            continue

        # Id CCT (a planilha usa so a 1a linha da celula no VLOOKUP)
        partes = [limpar_texto(p) for p in str(bruto_cct or "").replace("\r", "").split("\n")]
        partes = [p for p in partes if p]
        id_cct = partes[0] if partes else ""
        id_cct_obs = " | ".join(partes[1:]) or None
        if id_cct_obs:
            estat["id_cct_multilinha"] += 1

        id_cargo = normalizar_id_cargo(ws_v.cell(r, 1))
        tipo = limpar_texto(ws_v.cell(r, 5).value).upper()
        nivel_bruto = ws_v.cell(r, 6).value
        nivel = limpar_texto(nivel_bruto).upper()
        if isinstance(nivel_bruto, str) and nivel_bruto != nivel_bruto.strip():
            estat["niveis_com_espaco"] += 1
        tabela = limpar_texto(ws_v.cell(r, 7).value)
        sind_pcs = limpar_texto(ws_v.cell(r, 8).value)

        # Titulo (D = Reduzido + " - " + Tabela)
        titulo_cache = limpar_texto(ws_v.cell(r, 4).value)
        if not titulo_cache:
            titulo_cache = (reduzido + " - " + tabela) if tabela else reduzido
        titulo = re.sub(r"\s*-\s*$", "", titulo_cache).strip()
        if not reduzido:
            reduzido = re.sub(r"\s*-\s*" + re.escape(tabela) + r"$", "", titulo) if tabela else titulo
            adicionar(problemas, "ERRO", "TITULO_REDUZIDO_VAZIO", nome_aba, r,
                      "Titulo Reduzido vazio; usado o Titulo", id_cct, titulo, id_cargo)
        if texto_formula(ws_f.cell(r, 4).value) is None and limpar_texto(ws_v.cell(r, 4).value):
            adicionar(problemas, "INFO", "TITULO_DIGITADO", nome_aba, r,
                      "Coluna D nao e formula (valor digitado)", id_cct, titulo, id_cargo)

        # correcoes de digitacao conhecidas
        reg_c = {"id_cct": id_cct, "reduzido": reduzido, "titulo": titulo}
        corrigidos = aplicar_correcoes(r, reg_c, problemas, nome_aba)
        id_cct, reduzido, titulo = reg_c["id_cct"], reg_c["reduzido"], reg_c["titulo"]
        id_corrigido = "id_cct" in corrigidos
        if "texto" in corrigidos:
            estat["correcoes_texto"] += 1

        # cargo sem CCT: Id CCT vazio ou "AUSENTE NA CCT" => deixa vazio
        sem_cct = (not id_cct) or id_cct.upper() == NA_CCT
        if sem_cct:
            id_cct = ""

        ctx = dict(id_cct=id_cct, titulo=titulo, id_cargo=id_cargo)
        if len(reduzido) > LIMITE_REDUZIDO:
            adicionar(problemas, "ATENCAO", "REDUZIDO_MAIOR_30", nome_aba, r,
                      "Titulo Reduzido tem %d caracteres (limite do HCM: %d)" % (len(reduzido), LIMITE_REDUZIDO), **ctx)
        if not tabela:
            adicionar(problemas, "ATENCAO", "TABELA_SALARIAL_VAZIA", nome_aba, r, "Tabela Salarial vazia", **ctx)
        if nivel not in FATORES_NIVEL:
            adicionar(problemas, "ERRO", "NIVEL_INVALIDO", nome_aba, r, "Nivel lido: %r" % (nivel_bruto,), **ctx)
        m = RE_NIVEL_FINAL.match(reduzido)
        if m and nivel in FATORES_NIVEL and m.group(2) != nivel:
            adicionar(problemas, "INFO", "NIVEL_DIFERENTE_DO_TITULO", nome_aba, r,
                      "Titulo Reduzido termina em %s mas Nivel = %s (numeral tratado como parte do nome)" % (m.group(2), nivel), **ctx)

        # ---- Salario CCT ---------------------------------------------------
        jv = ws_v.cell(r, 10).value
        jf = texto_formula(ws_f.cell(r, 10).value)
        ref = sind.get(id_cct.upper()) if id_cct else None
        sal_aba = ref["salario_atual"] if ref else None
        cct = para_float(jv)
        status = "ok"
        if id_corrigido and sal_aba is not None:
            cct = sal_aba      # o valor salvo em J ainda reflete o Id CCT antigo
        if sem_cct:
            status = "sem_cct"
            cct = None
            adicionar(problemas, "INFO", "SEM_CCT", nome_aba, r,
                      "Sem Id CCT (vazio ou 'AUSENTE NA CCT'); id_cct e salarios derivados ficam vazios", **ctx)
        elif ref is None:
            status = "ausente_cct"
            cct = None
            adicionar(problemas, "ERRO", "ID_CCT_AUSENTE_NA_ABA_SINDICATOS", nome_aba, r,
                      "Id CCT '%s' nao existe na aba SINDICATOS" % id_cct, **ctx)
        else:
            ref["usada_no_plano"] = True
            if jf is None and cct is not None and not id_corrigido:
                adicionar(problemas, "ATENCAO", "SALARIO_CCT_DIGITADO", nome_aba, r,
                          "Salario CCT (coluna J) e valor digitado, nao formula", **ctx)
            if cct is None and sal_aba is not None:
                cct = sal_aba
                adicionar(problemas, "ATENCAO", "SALARIO_CCT_RECUPERADO_DA_ABA", nome_aba, r,
                          "Coluna J sem valor numerico; usado SALARIO ATUAL da aba SINDICATOS", **ctx)
            elif cct is not None and sal_aba is not None and abs(cct - sal_aba) > TOLERANCIA:
                adicionar(problemas, "ATENCAO", "SALARIO_CCT_DIVERGE_DA_ABA", nome_aba, r,
                          "plano=%.2f; aba SINDICATOS=%.2f" % (cct, sal_aba), **ctx)
        if cct is not None and cct <= 1.0:
            adicionar(problemas, "ERRO", "SALARIO_PLACEHOLDER", nome_aba, r,
                      "Salario CCT = %s (placeholder); valores derivados nao calculados" % cct, **ctx)
            status = "placeholder"
            cct = None

        clt_padrao = cct * FATORES_NIVEL[nivel] if (cct is not None and nivel in FATORES_NIVEL) else None

        # ---- Salario PCS CLT (K) e Rem PJ (L) --------------------------------
        clt, origem_clt, exc_clt = resolver_clt(r, ws_f.cell(r, 11).value, ws_v.cell(r, 11).value,
                                                cct, nivel, clt_padrao)
        pj, origem_pj, exc_pj = resolver_pj(r, ws_f.cell(r, 12).value, ws_v.cell(r, 12).value, clt)
        excecoes = [e for e in (exc_clt, exc_pj) if e]
        for e in excecoes:
            adicionar(problemas, "ATENCAO", "EXCECAO_" + e["campo"].upper() + "_" + e["tipo"].upper(), nome_aba, r,
                      json.dumps(e, ensure_ascii=False), **ctx)
        if clt is None and status == "ok":
            adicionar(problemas, "ERRO", "CLT_NAO_CALCULAVEL", nome_aba, r,
                      "Nao foi possivel obter o Salario PCS CLT", **ctx)

        linhas.append(OrderedDict([
            ("linha_excel", r), ("id_cargo", id_cargo), ("id_cct", id_cct), ("id_cct_obs", id_cct_obs),
            ("reduzido", reduzido), ("titulo", titulo), ("tipo", tipo), ("nivel", nivel),
            ("tabela", tabela), ("sindicato_pcs", sind_pcs), ("cargo_base", cargo_base(reduzido, nivel)),
            ("cct", cct), ("status_cct", status), ("clt", clt), ("pj", pj),
            ("origem_clt", origem_clt), ("origem_pj", origem_pj), ("excecoes", excecoes),
        ]))
    return linhas


# --------------------------------------------------------------------------
# Agrupamento: cargo -> opcoes (tabela salarial) -> niveis
# --------------------------------------------------------------------------
def agrupar(linhas, sind, problemas, aba, duplicatas):
    cargos = OrderedDict()
    vistos = {}
    ids_cargo = {}
    for L in linhas:
        chave_cargo = (L["cargo_base"], L["tipo"])
        cg = cargos.setdefault(chave_cargo, OrderedDict(
            [("nome", L["cargo_base"]), ("tipo", L["tipo"]), ("_opcoes", OrderedDict())]))
        chave_opc = (L["tabela"], L["id_cct"])
        ref = sind.get(L["id_cct"].upper()) if L["id_cct"] else None
        op = cg["_opcoes"].setdefault(chave_opc, OrderedDict([
            ("tabela_salarial", L["tabela"] or None),
            ("id_cct", L["id_cct"] or None),
            ("id_cct_obs", L["id_cct_obs"]),
            ("cargo_funcao_cct", ref["cargo_funcao"] if ref else None),
            ("sindicato_cct", (ref["sindicato"] or None) if ref else None),
            ("area_cct", (ref["area"] or None) if ref else None),
            ("obs_cct", ref["obs"] if ref else None),
            ("_sind_pcs", []),
            ("niveis", []),
        ]))
        if L["sindicato_pcs"]:
            op["_sind_pcs"].append(L["sindicato_pcs"])

        chave_dup = (chave_cargo, chave_opc, L["nivel"])
        ctx = dict(id_cct=L["id_cct"], titulo=L["titulo"], id_cargo=L["id_cargo"])
        if chave_dup in vistos:
            P = vistos[chave_dup]
            difs = [k for k in ("cct", "clt", "pj", "id_cargo") if not valores_iguais(P[k], L[k])]
            adicionar(problemas, "ERRO" if difs else "ATENCAO",
                      "LINHA_DUPLICADA_DIVERGENTE" if difs else "LINHA_DUPLICADA_IDENTICA", aba, L["linha_excel"],
                      "Repete a linha %s (descartada pelo script). Campos diferentes: %s. Ver duplicatas.csv"
                      % (P["linha_excel"], ", ".join(difs) or "nenhum"), **ctx)
            g = duplicatas.setdefault(P["linha_excel"], {"mantida": P, "repetidas": [], "difs": set()})
            g["repetidas"].append(L)
            g["difs"].update(difs)
            continue
        vistos[chave_dup] = L
        if L["id_cargo"]:
            ids_cargo.setdefault(L["id_cargo"], []).append(L["linha_excel"])

        op["niveis"].append(OrderedDict([
            ("nivel", L["nivel"]), ("linha_excel", L["linha_excel"]), ("id_cargo", L["id_cargo"]),
            ("titulo_reduzido", L["reduzido"]), ("titulo", L["titulo"]),
            ("salario_cct", arred(L["cct"])), ("salario_pcs_clt", arred(L["clt"])), ("rem_pj", arred(L["pj"])),
            ("status_salario_cct", L["status_cct"]), ("excecoes", L["excecoes"]),
        ]))

    for idc, lns in ids_cargo.items():
        if len(lns) > 1:
            adicionar(problemas, "ATENCAO", "ID_CARGO_REPETIDO", aba, lns[0],
                      "id Cargo %s aparece nas linhas %s" % (idc, lns), id_cargo=idc)

    # finaliza: ordena, define sindicato de exibicao e paradigma
    lista = []
    slugs = {}
    for (base, tipo), cg in sorted(cargos.items(), key=lambda kv: (sem_acento_upper(kv[0][0]), kv[0][1])):
        slug = slugify(base)
        if slug in slugs and slugs[slug] != (base, tipo):
            slug = slug + "-" + slugify(tipo)
        slugs[slug] = (base, tipo)
        opcoes = []
        for (tabela, id_cct), op in sorted(cg["_opcoes"].items(), key=lambda kv: (kv[0][0] == "", sem_acento_upper(kv[0][0]), kv[0][1])):
            vals = op.pop("_sind_pcs")
            sind_pcs = Counter(vals).most_common(1)[0][0] if vals else None
            primeira = op["niveis"][0]["linha_excel"] if op["niveis"] else None
            if len(set(vals)) > 1:
                adicionar(problemas, "ATENCAO", "SINDICATO_PCS_CONFLITANTE", aba, primeira,
                          "Valores diferentes na coluna Sindicato: %s" % sorted(set(vals)), id_cct=id_cct, titulo=base)
            sind_cct = op["sindicato_cct"]
            paradigma = bool(sind_pcs and sind_cct and sem_acento_upper(sind_pcs) != sem_acento_upper(sind_cct))
            if paradigma:
                adicionar(problemas, "INFO", "PARADIGMA_PROVAVEL", aba, primeira,
                          "Sindicato do cargo (%s) difere do sindicato da tabela CCT (%s)" % (sind_pcs, sind_cct),
                          id_cct=id_cct, titulo=base)
            op["niveis"].sort(key=lambda n: ORDEM_NIVEL.get(n["nivel"], 99))
            ant = None
            for n in op["niveis"]:
                v = n["salario_pcs_clt"]
                if v is not None and ant is not None and v <= ant[1] + 1e-9:
                    adicionar(problemas, "ATENCAO", "CLT_NAO_CRESCENTE", aba, n["linha_excel"],
                              "Nivel %s (%.2f) nao e maior que o nivel %s (%.2f)" % (n["nivel"], v, ant[0], ant[1]),
                              id_cct=id_cct, titulo=n["titulo"], id_cargo=n["id_cargo"] or "")
                if v is not None:
                    ant = (n["nivel"], v)
            novo = OrderedDict()
            for k, v in op.items():
                novo[k] = v
                if k == "obs_cct":
                    novo["sindicato_pcs"] = sind_pcs
                    novo["sindicato"] = sind_pcs or sind_cct
                    novo["paradigma"] = paradigma
            opcoes.append(novo)
        por_cct = {}
        for o in opcoes:
            if o["id_cct"]:
                por_cct.setdefault(o["id_cct"], []).append(o["tabela_salarial"])
        for idc, tabs in por_cct.items():
            if any(t is None for t in tabs) and any(t is not None for t in tabs):
                adicionar(problemas, "ATENCAO", "TABELA_VAZIA_E_PREENCHIDA_NO_MESMO_CCT", aba, None,
                          "Cargo tem niveis sem Tabela Salarial e outros com tabela (%s)" % [t for t in tabs if t],
                          id_cct=idc, titulo=base)
        lista.append(OrderedDict([("slug", slug), ("nome", base), ("tipo", tipo), ("opcoes", opcoes)]))
    return lista


# --------------------------------------------------------------------------
# Saidas
# --------------------------------------------------------------------------
def gravar_relatorio(caminho, problemas):
    ordem = {"ERRO": 0, "ATENCAO": 1, "INFO": 2}
    problemas = sorted(problemas, key=lambda p: (ordem.get(p["severidade"], 9), p["codigo"], p["linha"] or 0))
    campos = ["severidade", "codigo", "aba", "linha", "id_cargo", "id_cct", "titulo", "detalhe"]
    with open(caminho, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=campos, delimiter=";", quoting=csv.QUOTE_MINIMAL)
        w.writeheader()
        for p in problemas:
            w.writerow(p)


def gravar_duplicatas(caminho, grupos):
    def fmt(x):
        return "" if x is None else ("%.2f" % x).replace(".", ",")
    campos = ["grupo", "situacao", "linha_excel", "id_cargo", "id_cct", "titulo", "nivel", "tabela_salarial",
              "salario_cct", "salario_pcs_clt", "rem_pj", "campos_divergentes"]
    with open(caminho, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(campos)
        for base, g in grupos.items():
            difs = ", ".join(sorted(g["difs"])) or "nenhum"
            itens = [("PRIMEIRA (mantida pelo script)", g["mantida"])] + [("REPETIDA (descartada pelo script)", x) for x in g["repetidas"]]
            for papel, L in itens:
                w.writerow([base, papel, L["linha_excel"], L["id_cargo"] or "", L["id_cct"], L["titulo"],
                            L["nivel"], L["tabela"], fmt(L["cct"]), fmt(L["clt"]), fmt(L["pj"]), difs])


def executar(args):
    from openpyxl import load_workbook
    xlsx = Path(args.xlsx)
    if not xlsx.exists():
        raise SystemExit("Arquivo nao encontrado: %s" % xlsx)
    try:
        wb_f = load_workbook(str(xlsx), data_only=False)
        wb_v = load_workbook(str(xlsx), data_only=True)
    except PermissionError:
        raise SystemExit("Sem permissao para ler o arquivo (esta aberto no Excel?). Faca uma copia e rode na copia.")

    aba_pcs = obter_aba(wb_f, args.aba_pcs)
    aba_sind = obter_aba(wb_f, args.aba_sind)
    problemas = []
    estat = Counter()
    duplicatas = OrderedDict()

    sind = ler_sindicatos(wb_v[aba_sind], aba_sind, problemas)
    linhas = ler_plano(wb_f[aba_pcs], wb_v[aba_pcs], aba_pcs, sind, problemas, estat)
    cargos = agrupar(linhas, sind, problemas, aba_pcs, duplicatas)

    if estat["correcoes_texto"]:
        adicionar(problemas, "INFO", "CORRECAO_TEXTO_APLICADA", aba_pcs, None,
                  "%s em %d linhas (Titulo Reduzido e Titulo)" % (
                      "; ".join("%s -> %s" % t for t in CORRECOES_TEXTO), estat["correcoes_texto"]))
    for ref in sind.values():
        if not ref["usada_no_plano"]:
            adicionar(problemas, "INFO", "TABELA_SINDICAL_SEM_USO_NO_PLANO", aba_sind, ref["_linha"],
                      "Nenhum cargo do plano usa este Id CCT", id_cct=ref["id_cct"])

    tabelas_sind = [OrderedDict((k, v) for k, v in ref.items() if k != "_linha") for ref in sind.values()]
    n_opcoes = sum(len(c["opcoes"]) for c in cargos)
    n_niveis = sum(len(o["niveis"]) for c in cargos for o in c["opcoes"])
    cont = Counter(p["severidade"] for p in problemas)
    dados = OrderedDict([
        ("metadados", OrderedDict([
            ("arquivo_origem", xlsx.name),
            ("aba_plano", aba_pcs), ("aba_sindicatos", aba_sind),
            ("gerado_em", datetime.now().isoformat(timespec="seconds")),
            ("total_linhas_lidas", len(linhas)), ("total_cargos", len(cargos)),
            ("total_opcoes", n_opcoes), ("total_niveis", n_niveis),
            ("total_tabelas_sindicais", len(tabelas_sind)),
            ("problemas", OrderedDict(cont)),
            ("niveis_com_espaco_corrigidos", estat["niveis_com_espaco"]),
        ])),
        ("regras", OrderedDict([
            ("fatores_nivel", FATORES_NIVEL), ("fator_pj", FATOR_PJ),
            ("limite_titulo_reduzido", LIMITE_REDUZIDO), ("casas_decimais", 2),
            ("fonte_salario_cct", "SINDICATOS.SALARIO ATUAL"),
        ])),
        ("tabelas_sindicais", tabelas_sind),
        ("cargos", cargos),
    ])

    saida = Path(args.saida)
    saida.mkdir(parents=True, exist_ok=True)
    with open(saida / "dados_pcs.json", "w", encoding="utf-8") as fh:
        json.dump(dados, fh, ensure_ascii=False, indent=1)
    gravar_relatorio(saida / "relatorio_problemas.csv", problemas)
    gravar_duplicatas(saida / "duplicatas.csv", duplicatas)

    print("Linhas lidas do plano .......: %d" % len(linhas))
    print("Cargos / opcoes / niveis ....: %d / %d / %d" % (len(cargos), n_opcoes, n_niveis))
    print("Tabelas sindicais ...........: %d" % len(tabelas_sind))
    print("Grupos de linhas duplicadas .: %d" % len(duplicatas))
    print("Problemas: %s" % dict(cont))
    por_codigo = Counter((p["severidade"], p["codigo"]) for p in problemas)
    for (sev, cod), n in sorted(por_codigo.items(), key=lambda kv: ({"ERRO": 0, "ATENCAO": 1, "INFO": 2}.get(kv[0][0], 9), -kv[1])):
        print("  [%-7s] %-52s %5d" % (sev, cod, n))
    print("Arquivos gerados em: %s" % saida.resolve())


# --------------------------------------------------------------------------
# Autoteste (rode: python pcs_xlsx_para_json.py --autoteste)
# --------------------------------------------------------------------------
def autoteste():
    assert abs(para_float("$1.970,07") - 1970.07) < 1e-9
    assert abs(para_float(" $2.526,96 ") - 2526.96) < 1e-9
    assert abs(para_float("3,423.20") - 3423.20) < 1e-9
    assert para_float("#NOME?") is None and para_float(None) is None and para_float("AUSENTE NA CCT") is None
    assert arred(1.005) == 1.01 and arred(2068.56911625) == 2068.57

    assert cargo_base("AJUDANTE PRATICO II", "II") == "AJUDANTE PRATICO"
    assert cargo_base("EXECUTOR III", "I") == "EXECUTOR III"
    assert cargo_base("GARI I", "I") == "GARI"

    # --- coluna K: formula padrao
    fk = '=IF(ISTEXT(J8), J8, J8 * _xlfn.SWITCH(TRIM(F8), "I", 1, "II", 1.05, "III", 1.1, "IV", 1.15,"V", 1.2))'
    v, o, e = resolver_clt(8, fk, None, 1970.065825, "II", 1970.065825 * 1.05)
    assert o == "formula_padrao" and e is None and abs(v - 2068.56911625) < 1e-6
    # formula referenciando outra linha cai no caminho de formula propria
    v, o, e = resolver_clt(9, fk, None, 1970.065825, "II", 1970.065825 * 1.05)
    assert o == "formula_propria" and e is not None
    # sem base (cargo sem CCT): nao calcula
    v, o, e = resolver_clt(8, fk, None, None, "II", None)
    assert v is None and e is None

    # --- fator diferente SO em outro nivel => nao e excecao
    fk2 = '=IF(ISTEXT(J8), J8, J8 * _xlfn.SWITCH(TRIM(F8), "I", 1, "II", 1.09521, "III", 1.1, "IV", 1.15,"V", 1.2))'
    v, o, e = resolver_clt(8, fk2, None, 1000.0, "III", 1100.0)
    assert o == "formula_padrao" and e is None and abs(v - 1100.0) < 1e-9
    # ... e fator diferente no PROPRIO nivel => excecao fator_individual
    v, o, e = resolver_clt(8, fk2, None, 1000.0, "II", 1050.0)
    assert e is not None and e["tipo"] == "fator_individual" and abs(v - 1095.21) < 1e-6
    assert e["provavel_meta"] is False
    fk3 = fk2.replace("1.09521", "1.099998955")
    v, o, e = resolver_clt(8, fk3, None, 1000.0, "II", 1050.0)
    assert e["provavel_meta"] is True

    # --- progressao composta 1,05^n
    fc = '=IF(ISTEXT(J8),J8,J8*1.05^(_xlfn.SWITCH(TRIM(F8),"I",0,"II",1,"III",2,"IV",3,"V",4)))'
    v, o, e = resolver_clt(8, fc, None, 1000.0, "III", 1100.0)
    assert e is not None and e["tipo"] == "progressao_composta" and abs(v - 1102.5) < 1e-9
    v, o, e = resolver_clt(8, fc, None, 1000.0, "II", 1050.0)
    assert e is None and o == "formula_padrao"

    # --- formula simples propria e valor fixo
    v, o, e = resolver_clt(8, "=J8*1.14", None, 1000.0, "II", 1050.0)
    assert o == "formula_propria" and abs(v - 1140.0) < 1e-9 and e["tipo"] == "formula_propria"
    v, o, e = resolver_clt(8, 1200, None, 1000.0, "II", 1050.0)
    assert o == "valor_manual" and e["tipo"] == "valor_fixo"

    # --- coluna L
    fl = "=tb_PCSgeral[[#This Row],[ $3,423.20 ]]*1.75"
    v, o, e = resolver_pj(8, fl, None, 1000.0)
    assert o == "formula_padrao" and e is None and abs(v - 1750.0) < 1e-9
    v, o, e = resolver_pj(8, "=K8*1.80933", None, 1000.0)
    assert o == "formula_fator_diferente" and e["tipo"] == "fator_individual" and abs(v - 1809.33) < 1e-9
    v, o, e = resolver_pj(8, 6400, None, None)
    assert o == "valor_manual" and v == 6400.0 and e["tipo"] == "valor_fixo"

    # --- correcoes
    reg = {"id_cct": "ANALI-EMEC-ADM", "reduzido": "ANALISTA OPER II", "titulo": "ANALISTA OPER II"}
    feitos = aplicar_correcoes(122, reg, [], "PCS1.0")
    assert reg["id_cct"] == "ANALI-EMEC-OPER" and "id_cct" in feitos
    reg = {"id_cct": "X", "reduzido": "MOT MUNCK CACAMBA TRUCK IV", "titulo": "MOT MUNCK CACAMBA TRUCK IV - ROD SEACES"}
    aplicar_correcoes(1582, reg, [], "PCS1.0")
    assert reg["reduzido"].endswith(" V") and reg["titulo"] == "MOT MUNCK CACAMBA TRUCK V - ROD SEACES"
    reg = {"id_cct": "X", "reduzido": "ELETRECISTA I", "titulo": "ELETRECISTA I - ROD SELURES"}
    aplicar_correcoes(698, reg, [], "PCS1.0")
    assert reg["reduzido"] == "ELETRICISTA I" and reg["titulo"] == "ELETRICISTA I - ROD SELURES"
    reg = {"id_cct": "X", "reduzido": "OUTRO CARGO", "titulo": "OUTRO CARGO"}
    probs = []
    aplicar_correcoes(1582, reg, probs, "PCS1.0")       # valor "de" nao confere => nao aplica
    assert reg["reduzido"] == "OUTRO CARGO" and probs[0]["codigo"] == "CORRECAO_NAO_APLICADA"
    print("Autoteste OK.")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Converte a planilha PCS 2026 em JSON normalizado + relatorios.")
    ap.add_argument("xlsx", nargs="?", default="copia PCS-2026 1.0 - em revisao.xlsx", help="caminho do .xlsx")
    ap.add_argument("--saida", default="saida", help="pasta de saida (padrao: ./saida)")
    ap.add_argument("--aba-pcs", default="PCS1.0")
    ap.add_argument("--aba-sind", default="SINDICATOS")
    ap.add_argument("--autoteste", action="store_true", help="roda testes rapidos e sai")
    args = ap.parse_args()
    if args.autoteste:
        autoteste()
        return
    executar(args)


if __name__ == "__main__":
    main()
