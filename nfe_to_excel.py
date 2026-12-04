#!/usr/bin/env python3
"""Lê XML de NF-e / NFC-e e gera uma planilha Excel.

Aceita arquivos .xml, pastas (busca recursiva) e .zip com XMLs dentro.
Sem argumentos, abre uma janela para escolher os arquivos e o destino.
"""

from __future__ import annotations

import argparse
import io
import sys
import zipfile
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONTE = "Arial"
NAVY = "1F4E79"
NAVY_SOFT = "2E75B6"
ZEBRA = "F4F8FB"
TOTAL_FILL = "E8F0FE"
AMARELO = "FFF8E7"
VERMELHO_SUAVE = "FDECEC"
BRANCO = "FFFFFF"
LINHA = "D0D7E2"
VERDE = "1B7A4E"

MONEY = '#,##0.00'
QTY = '#,##0.0000'
PCT = '0.00'
DATA = 'DD/MM/YYYY'
INTEIRO = '#,##0'

TIPO_NF = {"0": "Entrada", "1": "Saída"}
FINALIDADE = {
    "1": "Normal",
    "2": "Complementar",
    "3": "Ajuste",
    "4": "Devolução",
}
MOD_FRETE = {
    "0": "Emitente (CIF)",
    "1": "Destinatário (FOB)",
    "2": "Terceiros",
    "3": "Próprio do remetente",
    "4": "Próprio do destinatário",
    "9": "Sem frete",
}
T_PAG = {
    "01": "Dinheiro",
    "02": "Cheque",
    "03": "Cartão de crédito",
    "04": "Cartão de débito",
    "05": "Crédito loja",
    "10": "Vale alimentação",
    "11": "Vale refeição",
    "12": "Vale presente",
    "13": "Vale combustível",
    "14": "Duplicata mercantil",
    "15": "Boleto",
    "16": "Depósito",
    "17": "PIX",
    "18": "Transferência / carteira digital",
    "19": "Fidelidade / cashback",
    "90": "Sem pagamento",
    "99": "Outros",
}
SIT_RESUMO = {"1": "Autorizada", "2": "Denegada", "3": "Cancelada"}


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _child(el: ET.Element | None, name: str) -> ET.Element | None:
    if el is None:
        return None
    for node in el:
        if _local(node.tag) == name:
            return node
    return None


def _children(el: ET.Element | None, name: str) -> list[ET.Element]:
    if el is None:
        return []
    return [node for node in el if _local(node.tag) == name]


def _walk(el: ET.Element | None, path: str) -> ET.Element | None:
    cur = el
    for part in path.split("/"):
        cur = _child(cur, part)
        if cur is None:
            return None
    return cur


def _text(el: ET.Element | None, path: str = "") -> str:
    node = _walk(el, path) if path else el
    if node is None or node.text is None:
        return ""
    return node.text.strip()


def _num(value: str) -> float | None:
    if not value:
        return None
    try:
        return float(Decimal(value.replace(",", ".")))
    except (InvalidOperation, ValueError):
        return None


def _data(value: str) -> datetime | None:
    if not value:
        return None
    # dhEmi: 2024-03-15T14:30:00-03:00  |  dVenc: 2024-04-15
    cabeça = value.strip()[:19].replace("T", " ")
    for fmt, tamanho in (("%Y-%m-%d %H:%M:%S", 19), ("%Y-%m-%d", 10)):
        try:
            return datetime.strptime(cabeça[:tamanho], fmt)
        except ValueError:
            continue
    return None


def _primeiro_grupo(el: ET.Element | None) -> ET.Element | None:
    if el is None:
        return None
    for node in el:
        return node
    return None


def _doc(*candidatos: str) -> str:
    for valor in candidatos:
        if valor:
            return valor
    return ""


def _icms(imposto: ET.Element | None) -> dict:
    grupo = _primeiro_grupo(_child(imposto, "ICMS"))
    if grupo is None:
        return {}
    return {
        "orig": _text(grupo, "orig"),
        "cst": _text(grupo, "CST") or _text(grupo, "CSOSN"),
        "v_bc": _num(_text(grupo, "vBC")),
        "p_icms": _num(_text(grupo, "pICMS")),
        "v_icms": _num(_text(grupo, "vICMS")),
        "v_bcst": _num(_text(grupo, "vBCST")),
        "p_icmsst": _num(_text(grupo, "pICMSST")),
        "v_icmsst": _num(_text(grupo, "vICMSST")),
        "v_fcp": _num(_text(grupo, "vFCP")),
    }


_GRUPOS = {
    "IPI": {"IPITrib", "IPINT"},
    "PIS": {"PISAliq", "PISQtde", "PISNT", "PISOutr"},
    "COFINS": {"COFINSAliq", "COFINSQtde", "COFINSNT", "COFINSOutr"},
}


def _grupo_imposto(imposto: ET.Element | None, nome: str) -> ET.Element | None:
    bloco = _child(imposto, nome)
    if bloco is None:
        return None
    esperados = _GRUPOS.get(nome, set())
    for node in bloco:
        if _local(node.tag) in esperados:
            return node
    return _primeiro_grupo(bloco)


def _imposto_simples(imposto: ET.Element | None, nome: str, tag_valor: str) -> tuple[str, float | None]:
    grupo = _grupo_imposto(imposto, nome)
    if grupo is None:
        return "", None
    return _text(grupo, "CST"), _num(_text(grupo, tag_valor))


def _chave_de(inf: ET.Element) -> str:
    bruto = inf.attrib.get("Id", "")
    if bruto.upper().startswith("NFE"):
        return bruto[3:]
    return bruto


def _parse_inf_nfe(inf: ET.Element, prot: ET.Element | None, arquivo: str, avisos: list[tuple[str, str]]) -> tuple[dict, list[dict], list[dict], list[dict]]:
    ide = _child(inf, "ide")
    emit = _child(inf, "emit")
    dest = _child(inf, "dest")
    total = _walk(inf, "total/ICMSTot")
    transp = _child(inf, "transp")
    inf_prot = _child(prot, "infProt") if prot is not None else None

    chave = _text(inf_prot, "chNFe") or _chave_de(inf)
    if not chave:
        avisos.append((arquivo, "NF-e sem chave de acesso."))

    nota = {
        "chave": chave,
        "numero": _text(ide, "nNF"),
        "serie": _text(ide, "serie"),
        "modelo": _text(ide, "mod"),
        "dh_emi": _data(_text(ide, "dhEmi") or _text(ide, "dEmi")),
        "nat_op": _text(ide, "natOp"),
        "tipo": TIPO_NF.get(_text(ide, "tpNF"), _text(ide, "tpNF")),
        "fin": FINALIDADE.get(_text(ide, "finNFe"), _text(ide, "finNFe")),
        "emit_doc": _doc(_text(emit, "CNPJ"), _text(emit, "CPF")),
        "emit_nome": _text(emit, "xNome"),
        "emit_uf": _text(emit, "enderEmit/UF"),
        "emit_ie": _text(emit, "IE"),
        "dest_doc": _doc(_text(dest, "CNPJ"), _text(dest, "CPF")),
        "dest_nome": _text(dest, "xNome"),
        "dest_uf": _text(dest, "enderDest/UF"),
        "dest_ie": _text(dest, "IE"),
        "v_prod": _num(_text(total, "vProd")),
        "v_frete": _num(_text(total, "vFrete")),
        "v_seg": _num(_text(total, "vSeg")),
        "v_desc": _num(_text(total, "vDesc")),
        "v_outro": _num(_text(total, "vOutro")),
        "v_bc": _num(_text(total, "vBC")),
        "v_icms": _num(_text(total, "vICMS")),
        "v_bcst": _num(_text(total, "vBCST")),
        "v_st": _num(_text(total, "vST")),
        "v_fcp": _num(_text(total, "vFCP")),
        "v_ipi": _num(_text(total, "vIPI")),
        "v_pis": _num(_text(total, "vPIS")),
        "v_cofins": _num(_text(total, "vCOFINS")),
        "v_nf": _num(_text(total, "vNF")),
        "mod_frete": MOD_FRETE.get(_text(transp, "modFrete"), _text(transp, "modFrete")),
        "protocolo": _text(inf_prot, "nProt"),
        "status": " ".join(
            p for p in (_text(inf_prot, "cStat"), _text(inf_prot, "xMotivo")) if p
        ),
        "inf_cpl": _text(inf, "infAdic/infCpl"),
        "arquivo": arquivo,
    }

    itens: list[dict] = []
    for det in _children(inf, "det"):
        prod = _child(det, "prod")
        imposto = _child(det, "imposto")
        icms = _icms(imposto)
        cst_ipi, v_ipi = _imposto_simples(imposto, "IPI", "vIPI")
        cst_pis, v_pis = _imposto_simples(imposto, "PIS", "vPIS")
        cst_cofins, v_cofins = _imposto_simples(imposto, "COFINS", "vCOFINS")
        itens.append(
            {
                "chave": chave,
                "numero": nota["numero"],
                "serie": nota["serie"],
                "emit_doc": nota["emit_doc"],
                "emit_nome": nota["emit_nome"],
                "dh_emi": nota["dh_emi"],
                "n_item": det.attrib.get("nItem", ""),
                "c_prod": _text(prod, "cProd"),
                "c_ean": _text(prod, "cEAN"),
                "x_prod": _text(prod, "xProd"),
                "ncm": _text(prod, "NCM"),
                "cest": _text(prod, "CEST"),
                "cfop": _text(prod, "CFOP"),
                "u_com": _text(prod, "uCom"),
                "q_com": _num(_text(prod, "qCom")),
                "v_un": _num(_text(prod, "vUnCom")),
                "v_prod": _num(_text(prod, "vProd")),
                "v_desc": _num(_text(prod, "vDesc")),
                "v_frete": _num(_text(prod, "vFrete")),
                "orig": icms.get("orig", ""),
                "cst_icms": icms.get("cst", ""),
                "v_bc": icms.get("v_bc"),
                "p_icms": icms.get("p_icms"),
                "v_icms": icms.get("v_icms"),
                "v_bcst": icms.get("v_bcst"),
                "p_icmsst": icms.get("p_icmsst"),
                "v_icmsst": icms.get("v_icmsst"),
                "cst_ipi": cst_ipi,
                "v_ipi": v_ipi,
                "cst_pis": cst_pis,
                "v_pis": v_pis,
                "cst_cofins": cst_cofins,
                "v_cofins": v_cofins,
            }
        )

    duplicatas: list[dict] = []
    for dup in _children(_child(inf, "cobr"), "dup"):
        duplicatas.append(
            {
                "chave": chave,
                "numero": nota["numero"],
                "emit_nome": nota["emit_nome"],
                "dest_nome": nota["dest_nome"],
                "n_dup": _text(dup, "nDup"),
                "d_venc": _data(_text(dup, "dVenc")),
                "v_dup": _num(_text(dup, "vDup")),
            }
        )

    pagamentos: list[dict] = []
    for det_pag in _children(_child(inf, "pag"), "detPag"):
        codigo = _text(det_pag, "tPag")
        pagamentos.append(
            {
                "chave": chave,
                "numero": nota["numero"],
                "emit_nome": nota["emit_nome"],
                "t_pag": T_PAG.get(codigo, codigo),
                "v_pag": _num(_text(det_pag, "vPag")),
                "ind_pag": {"0": "À vista", "1": "A prazo"}.get(
                    _text(det_pag, "indPag"), _text(det_pag, "indPag")
                ),
            }
        )

    return nota, itens, duplicatas, pagamentos


def _parse_resumo(root: ET.Element, arquivo: str, avisos: list[tuple[str, str]]) -> dict:
    avisos.append((arquivo, "Resumo de distribuição (resNFe): sem itens, destinatário nem impostos detalhados."))
    situacao = SIT_RESUMO.get(_text(root, "cSitNFe"), _text(root, "cSitNFe"))
    return {
        "chave": _text(root, "chNFe"),
        "numero": "",
        "serie": "",
        "modelo": "55",
        "dh_emi": _data(_text(root, "dhEmi")),
        "nat_op": "",
        "tipo": TIPO_NF.get(_text(root, "tpNF"), _text(root, "tpNF")),
        "fin": "",
        "emit_doc": _doc(_text(root, "CNPJ"), _text(root, "CPF")),
        "emit_nome": _text(root, "xNome"),
        "emit_uf": "",
        "emit_ie": _text(root, "IE"),
        "dest_doc": "",
        "dest_nome": "",
        "dest_uf": "",
        "dest_ie": "",
        "v_prod": None,
        "v_frete": None,
        "v_seg": None,
        "v_desc": None,
        "v_outro": None,
        "v_bc": None,
        "v_icms": None,
        "v_bcst": None,
        "v_st": None,
        "v_fcp": None,
        "v_ipi": None,
        "v_pis": None,
        "v_cofins": None,
        "v_nf": _num(_text(root, "vNF")),
        "mod_frete": "",
        "protocolo": _text(root, "nProt"),
        "status": situacao,
        "inf_cpl": "resNFe — documento resumido da distribuição DF-e",
        "arquivo": arquivo,
    }


def parse_xml(data: bytes, arquivo: str, avisos: list[tuple[str, str]]) -> tuple[list[dict], list[dict], list[dict], list[dict]]:
    if data.startswith(b"\xef\xbb\xbf"):
        data = data[3:]
    try:
        root = ET.fromstring(data)
    except ET.ParseError as exc:
        avisos.append((arquivo, f"XML inválido: {exc}"))
        return [], [], [], []

    nome = _local(root.tag)
    notas: list[dict] = []
    itens: list[dict] = []
    duplicatas: list[dict] = []
    pagamentos: list[dict] = []

    if nome == "resNFe":
        notas.append(_parse_resumo(root, arquivo, avisos))
        return notas, itens, duplicatas, pagamentos

    if nome in {"procEventoNFe", "resEvento", "envEvento", "evento"}:
        avisos.append((arquivo, "Evento de NF-e ignorado (não é o XML da nota)."))
        return [], [], [], []

    infs = [node for node in root.iter() if _local(node.tag) == "infNFe"]
    if not infs:
        avisos.append((arquivo, f"Nenhuma NF-e encontrada (raiz <{nome}>)."))
        return [], [], [], []

    protocolos = [node for node in root.iter() if _local(node.tag) == "infProt"]
    for inf in infs:
        nota, seus_itens, suas_dups, seus_pags = _parse_inf_nfe(inf, None, arquivo, avisos)
        chave = nota["chave"]
        prot = next(
            (node for node in protocolos if _text(node, "chNFe") == chave),
            protocolos[0] if len(protocolos) == 1 and not chave else None,
        )
        if prot is not None:
            nota["protocolo"] = _text(prot, "nProt") or nota["protocolo"]
            status = " ".join(p for p in (_text(prot, "cStat"), _text(prot, "xMotivo")) if p)
            if status:
                nota["status"] = status
            if not nota["chave"]:
                nota["chave"] = _text(prot, "chNFe")
                for linha in seus_itens + suas_dups + seus_pags:
                    linha["chave"] = nota["chave"]
        notas.append(nota)
        itens.extend(seus_itens)
        duplicatas.extend(suas_dups)
        pagamentos.extend(seus_pags)

    return notas, itens, duplicatas, pagamentos


def coletar(caminhos: list[Path]) -> list[tuple[str, bytes]]:
    achados: list[tuple[str, bytes]] = []

    def _add_xml(nome: str, data: bytes) -> None:
        if nome.lower().endswith(".xml"):
            achados.append((nome, data))

    def _add_zip(nome: str, data: bytes) -> None:
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as pacote:
                for info in pacote.infolist():
                    if info.is_dir():
                        continue
                    interno = info.filename.replace("\\", "/")
                    if interno.startswith("__MACOSX") or interno.endswith("/"):
                        continue
                    if interno.lower().endswith(".xml"):
                        achados.append((f"{nome}::{interno}", pacote.read(info)))
        except zipfile.BadZipFile:
            achados.append((nome, b""))

    def _arquivo(path: Path) -> None:
        sufixo = path.suffix.lower()
        if sufixo == ".xml":
            _add_xml(str(path), path.read_bytes())
        elif sufixo == ".zip":
            _add_zip(str(path), path.read_bytes())

    def _visitar(path: Path) -> None:
        if path.is_dir():
            for filho in sorted(path.rglob("*")):
                if filho.is_file():
                    _arquivo(filho)
            return
        if path.is_file():
            _arquivo(path)

    for caminho in caminhos:
        _visitar(caminho)
    return achados


def ler(caminhos: list[Path]) -> dict:
    avisos: list[tuple[str, str]] = []
    notas: list[dict] = []
    itens: list[dict] = []
    duplicatas: list[dict] = []
    pagamentos: list[dict] = []
    arquivos = coletar(caminhos)
    if not arquivos:
        raise FileNotFoundError("Nenhum XML encontrado nos caminhos informados.")

    for nome, data in arquivos:
        if not data:
            avisos.append((nome, "Arquivo vazio ou ZIP inválido."))
            continue
        n, i, d, p = parse_xml(data, nome, avisos)
        notas.extend(n)
        itens.extend(i)
        duplicatas.extend(d)
        pagamentos.extend(p)

    notas.sort(key=lambda row: (row["dh_emi"] or datetime.min, row["numero"], row["chave"]))
    ordem = {row["chave"]: indice for indice, row in enumerate(notas)}

    def _nitem(row: dict) -> int:
        try:
            return int(row.get("n_item") or 0)
        except (TypeError, ValueError):
            return 0

    itens.sort(key=lambda row: (ordem.get(row["chave"], 10**9), _nitem(row)))
    duplicatas.sort(key=lambda row: (ordem.get(row["chave"], 10**9), row.get("n_dup") or ""))
    pagamentos.sort(key=lambda row: (ordem.get(row["chave"], 10**9), row.get("t_pag") or ""))
    return {
        "notas": notas,
        "itens": itens,
        "duplicatas": duplicatas,
        "pagamentos": pagamentos,
        "avisos": avisos,
        "xmls": len(arquivos),
    }


# (campo, título, tipo, largura)
NOTAS_COLS = [
    ("chave", "Chave de acesso", "text", 46),
    ("numero", "Número", "text", 12),
    ("serie", "Série", "text", 10),
    ("modelo", "Modelo", "text", 10),
    ("dh_emi", "Emissão", "date", 14),
    ("nat_op", "Natureza da operação", "text", 34),
    ("tipo", "Tipo", "text", 12),
    ("fin", "Finalidade", "text", 16),
    ("emit_doc", "CNPJ/CPF emitente", "text", 22),
    ("emit_nome", "Emitente", "text", 36),
    ("emit_uf", "UF emit.", "text", 11),
    ("emit_ie", "IE emitente", "text", 16),
    ("dest_doc", "CNPJ/CPF destinatário", "text", 22),
    ("dest_nome", "Destinatário", "text", 36),
    ("dest_uf", "UF dest.", "text", 11),
    ("dest_ie", "IE destinatário", "text", 16),
    ("v_prod", "Valor produtos", "money", 16),
    ("v_frete", "Frete", "money", 14),
    ("v_seg", "Seguro", "money", 14),
    ("v_desc", "Desconto", "money", 14),
    ("v_outro", "Outras despesas", "money", 16),
    ("v_bc", "BC ICMS", "money", 14),
    ("v_icms", "ICMS", "money", 14),
    ("v_bcst", "BC ICMS ST", "money", 14),
    ("v_st", "ICMS ST", "money", 14),
    ("v_fcp", "FCP", "money", 12),
    ("v_ipi", "IPI", "money", 14),
    ("v_pis", "PIS", "money", 14),
    ("v_cofins", "COFINS", "money", 14),
    ("v_nf", "Valor da NF", "money", 16),
    ("mod_frete", "Frete por conta", "text", 24),
    ("protocolo", "Protocolo", "text", 18),
    ("status", "Status SEFAZ", "text", 28),
    ("qtd_itens", "Qtd. itens", "formula_itens", 13),
    ("qtd_dup", "Qtd. duplicatas", "formula_dup", 16),
    ("inf_cpl", "Informações complementares", "text", 42),
    ("arquivo", "Arquivo de origem", "text", 32),
]

ITENS_COLS = [
    ("chave", "Chave de acesso", "text", 46),
    ("numero", "Número", "text", 12),
    ("serie", "Série", "text", 10),
    ("emit_doc", "CNPJ/CPF emitente", "text", 22),
    ("emit_nome", "Emitente", "text", 32),
    ("dh_emi", "Emissão", "date", 14),
    ("n_item", "Item", "text", 8),
    ("c_prod", "Código", "text", 16),
    ("c_ean", "EAN", "text", 16),
    ("x_prod", "Descrição", "text", 42),
    ("ncm", "NCM", "text", 12),
    ("cest", "CEST", "text", 12),
    ("cfop", "CFOP", "text", 10),
    ("u_com", "Un.", "text", 8),
    ("q_com", "Quantidade", "qty", 14),
    ("v_un", "Valor unitário", "money4", 16),
    ("v_prod", "Valor produto", "money", 15),
    ("v_desc", "Desconto", "money", 13),
    ("v_frete", "Frete", "money", 13),
    ("orig", "Origem", "text", 10),
    ("cst_icms", "CST/CSOSN", "text", 12),
    ("v_bc", "BC ICMS", "money", 14),
    ("p_icms", "Alíq. ICMS %", "pct", 13),
    ("v_icms", "ICMS", "money", 13),
    ("v_bcst", "BC ICMS ST", "money", 14),
    ("p_icmsst", "Alíq. ST %", "pct", 12),
    ("v_icmsst", "ICMS ST", "money", 13),
    ("cst_ipi", "CST IPI", "text", 11),
    ("v_ipi", "IPI", "money", 12),
    ("cst_pis", "CST PIS", "text", 11),
    ("v_pis", "PIS", "money", 12),
    ("cst_cofins", "CST COFINS", "text", 13),
    ("v_cofins", "COFINS", "money", 13),
]

DUPS_COLS = [
    ("chave", "Chave de acesso", "text", 46),
    ("numero", "Número", "text", 12),
    ("emit_nome", "Emitente", "text", 36),
    ("dest_nome", "Destinatário", "text", 36),
    ("n_dup", "Parcela", "text", 12),
    ("d_venc", "Vencimento", "date", 14),
    ("v_dup", "Valor", "money", 16),
]

PAG_COLS = [
    ("chave", "Chave de acesso", "text", 46),
    ("numero", "Número", "text", 12),
    ("emit_nome", "Emitente", "text", 36),
    ("ind_pag", "Indicador", "text", 14),
    ("t_pag", "Meio de pagamento", "text", 32),
    ("v_pag", "Valor", "money", 16),
]


def _estilos():
    fino = Border(
        left=Side(style="thin", color=LINHA),
        right=Side(style="thin", color=LINHA),
        top=Side(style="thin", color=LINHA),
        bottom=Side(style="thin", color=LINHA),
    )
    return {
        "header_font": Font(name=FONTE, bold=True, color=BRANCO, size=10),
        "header_fill": PatternFill("solid", fgColor=NAVY),
        "cell_font": Font(name=FONTE, size=10, color="1A1A1A"),
        "formula_font": Font(name=FONTE, size=10, color=NAVY),
        "zebra": PatternFill("solid", fgColor=ZEBRA),
        "formula_fill": PatternFill("solid", fgColor=AMARELO),
        "total_fill": PatternFill("solid", fgColor=TOTAL_FILL),
        "total_font": Font(name=FONTE, bold=True, size=10, color=NAVY),
        "title_font": Font(name=FONTE, bold=True, size=16, color=NAVY),
        "sub_font": Font(name=FONTE, size=10, color="44546A"),
        "label_font": Font(name=FONTE, size=10, color="1A1A1A"),
        "section_font": Font(name=FONTE, bold=True, size=12, color=NAVY),
        "thin": fino,
        "center": Alignment(vertical="center", wrap_text=True),
        "left": Alignment(vertical="center", horizontal="left", wrap_text=True),
    }


def _formato(tipo: str) -> str:
    return {
        "money": MONEY,
        "money4": '#,##0.0000',
        "qty": QTY,
        "pct": PCT,
        "date": DATA,
        "int": INTEIRO,
        "text": "@",
    }.get(tipo, "General")


def _escrever_tabela(ws, colunas, linhas, ultima_itens: int, ultima_dup: int) -> dict[str, str]:
    estilo = _estilos()
    letras: dict[str, str] = {}
    for col, (campo, titulo, tipo, largura) in enumerate(colunas, start=1):
        cell = ws.cell(1, col, titulo)
        cell.font = estilo["header_font"]
        cell.fill = estilo["header_fill"]
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        cell.border = estilo["thin"]
        ws.column_dimensions[get_column_letter(col)].width = largura
        letras[campo] = get_column_letter(col)
        if tipo.startswith("formula"):
            cell.comment = Comment(
                "Calculado por fórmula. A faixa amarela acompanha a aba de detalhe.",
                "Leitor NF-e",
                width=240,
                height=40,
            )

    for r, linha in enumerate(linhas, start=2):
        zebra = r % 2 == 0
        for col, (campo, _titulo, tipo, _largura) in enumerate(colunas, start=1):
            cell = ws.cell(r, col)
            cell.font = estilo["formula_font"] if tipo.startswith("formula") else estilo["cell_font"]
            cell.border = estilo["thin"]
            cell.alignment = Alignment(vertical="center", horizontal="right" if tipo in {"money", "money4", "qty", "pct", "int", "date"} or tipo.startswith("formula") else "left")
            if tipo.startswith("formula"):
                cell.fill = estilo["formula_fill"]
            elif zebra:
                cell.fill = estilo["zebra"]

            if tipo == "formula_itens":
                fim = max(ultima_itens, 2)
                cell.value = f'=IF(A{r}="","",COUNTIF(Itens!$A$2:$A${fim},A{r}))'
                cell.number_format = INTEIRO
            elif tipo == "formula_dup":
                fim = max(ultima_dup, 2)
                cell.value = f'=IF(A{r}="","",COUNTIF(Duplicatas!$A$2:$A${fim},A{r}))'
                cell.number_format = INTEIRO
            else:
                valor = linha.get(campo, None)
                if tipo == "text":
                    cell.value = "" if valor is None else str(valor)
                    cell.number_format = "@"
                elif valor in ("", None):
                    cell.value = None
                    cell.number_format = _formato(tipo)
                else:
                    cell.value = valor
                    cell.number_format = _formato(tipo)

    ws.auto_filter.ref = f"A1:{get_column_letter(len(colunas))}{max(len(linhas) + 1, 1)}"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.auto_filter.ref
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.tabColor = NAVY
    ws.row_dimensions[1].height = 30
    ws.sheet_view.showGridLines = False
    ws.oddHeader.left.text = "Leitor de XML NF-e"
    ws.oddFooter.right.text = "Página &P de &N"
    return letras


def _linha_total(ws, colunas, qtd_linhas: int) -> None:
    if qtd_linhas <= 0:
        return
    estilo = _estilos()
    destino = qtd_linhas + 2
    primeira = 2
    ultima = qtd_linhas + 1
    rotulo = ws.cell(destino, 1, "Total")
    rotulo.font = estilo["total_font"]
    rotulo.fill = estilo["total_fill"]
    rotulo.border = estilo["thin"]
    rotulo.comment = Comment(
        "Soma da coluna com SUBTOTAL(109), que ignora linhas ocultas pelo filtro.",
        "Leitor NF-e",
        width=240,
        height=48,
    )
    for col, (_campo, _titulo, tipo, _largura) in enumerate(colunas, start=1):
        cell = ws.cell(destino, col)
        cell.fill = estilo["total_fill"]
        cell.border = estilo["thin"]
        cell.font = estilo["total_font"]
        if col == 1:
            continue
        if tipo in {"money", "qty"} or tipo.startswith("formula"):
            letra = get_column_letter(col)
            cell.value = f"=SUBTOTAL(109,{letra}{primeira}:{letra}{ultima})"
            if tipo.startswith("formula"):
                cell.number_format = INTEIRO
            elif tipo == "qty":
                cell.number_format = QTY
            else:
                cell.number_format = MONEY
        else:
            cell.value = None


def _aba_resumo(ws, dados: dict, letras_notas: dict[str, str], qtd_notas: int) -> None:
    estilo = _estilos()
    ws.sheet_properties.tabColor = VERDE
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    ws.merge_cells("A1:C1")
    ws["A1"] = "Leitura de XML NF-e"
    ws["A1"].font = estilo["title_font"]
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:C2")
    ws["A2"] = (
        "Valores copiados do XML (grupo total/ICMSTot da nota e grupos de imposto do item). "
        "Nada é recalculado: a conferência fica nas fórmulas desta aba e na linha Total de cada detalhe."
    )
    ws["A2"].font = estilo["sub_font"]
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 36

    ws["A4"] = "Indicador"
    ws["B4"] = "Valor"
    ws["C4"] = "Origem"
    for col in ("A", "B", "C"):
        ws[f"{col}4"].font = estilo["header_font"]
        ws[f"{col}4"].fill = estilo["header_fill"]
        ws[f"{col}4"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{col}4"].border = estilo["thin"]

    fim = max(qtd_notas + 1, 2)
    def soma(campo: str) -> str:
        letra = letras_notas[campo]
        return f"=SUM(Notas!{letra}2:{letra}{fim})"

    def conta_tipo(rotulo: str) -> str:
        letra = letras_notas["tipo"]
        return f'=COUNTIF(Notas!{letra}2:{letra}{fim},"{rotulo}")'

    indicadores = [
        ("XMLs lidos", dados["xmls"], "Contagem dos arquivos abertos nesta exportação, inclusive eventos ignorados e XMLs dentro de ZIP", "int"),
        ("Notas na planilha", f"=COUNTA(Notas!A2:A{fim})", "Uma linha por infNFe ou resNFe", "int"),
        ("Notas de saída", conta_tipo("Saída"), "tpNF = 1", "int"),
        ("Notas de entrada", conta_tipo("Entrada"), "tpNF = 0", "int"),
        ("Itens", f"=COUNTA(Itens!A2:A{max(len(dados['itens']) + 1, 2)})", "Uma linha por <det>", "int"),
        ("Duplicatas", f"=COUNTA(Duplicatas!A2:A{max(len(dados['duplicatas']) + 1, 2)})", "Grupo cobr/dup", "int"),
        ("Valor dos produtos", soma("v_prod"), "total/ICMSTot/vProd", "money"),
        ("Frete", soma("v_frete"), "total/ICMSTot/vFrete", "money"),
        ("Descontos", soma("v_desc"), "total/ICMSTot/vDesc", "money"),
        ("Base de ICMS", soma("v_bc"), "total/ICMSTot/vBC", "money"),
        ("ICMS", soma("v_icms"), "total/ICMSTot/vICMS", "money"),
        ("ICMS ST", soma("v_st"), "total/ICMSTot/vST", "money"),
        ("IPI", soma("v_ipi"), "total/ICMSTot/vIPI", "money"),
        ("PIS", soma("v_pis"), "total/ICMSTot/vPIS", "money"),
        ("COFINS", soma("v_cofins"), "total/ICMSTot/vCOFINS", "money"),
        ("Valor total das NF", soma("v_nf"), "total/ICMSTot/vNF", "money"),
    ]

    for i, (nome, valor, origem, tipo) in enumerate(indicadores):
        row = 5 + i
        zebra = PatternFill("solid", fgColor=ZEBRA) if i % 2 == 0 else PatternFill("solid", fgColor=BRANCO)
        c1 = ws.cell(row, 1, nome)
        c2 = ws.cell(row, 2, valor)
        c3 = ws.cell(row, 3, origem)
        for cell in (c1, c2, c3):
            cell.font = estilo["label_font"]
            cell.fill = zebra
            cell.border = estilo["thin"]
            cell.alignment = Alignment(vertical="center")
        c2.font = Font(name=FONTE, bold=True, size=10, color=NAVY)
        c2.number_format = INTEIRO if tipo == "int" else MONEY
        c2.alignment = Alignment(vertical="center", horizontal="right")
        if not isinstance(valor, str):
            c2.comment = Comment(
                "Número fixo da exportação: quantidade de arquivos abertos. Os demais indicadores desta aba são fórmulas.",
                "Leitor NF-e",
                width=240,
                height=50,
            )
        if nome == "Valor total das NF":
            for cell in (c1, c2, c3):
                cell.fill = estilo["total_fill"]
                cell.font = estilo["total_font"]

    nota_row = 5 + len(indicadores) + 1
    ws.merge_cells(start_row=nota_row, start_column=1, end_row=nota_row + 4, end_column=3)
    ws.cell(
        nota_row,
        1,
        "Premissas: layout da NF-e no portal fiscal (nfeProc, NFe ou resNFe). "
        "CST/CSOSN, bases e valores de imposto do item saem do primeiro grupo dentro de ICMS, IPI, PIS e COFINS. "
        "Chave com 44 dígitos gravada como texto para o Excel não converter em notação científica. "
        "CNPJ e CPF também ficam como texto. "
        "Eventos (cancelamento, carta de correção) não entram na grade — aparecem na aba Avisos. "
        "A linha Total de cada aba usa SUBTOTAL(109) e muda quando você filtra. "
        f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}.",
    )
    ws.cell(nota_row, 1).font = estilo["sub_font"]
    ws.cell(nota_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[nota_row].height = 28

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 62
    ws.row_dimensions[4].height = 22
    ws.freeze_panes = "A5"
    ws.oddFooter.right.text = "Página &P de &N"
    ws.print_title_rows = "1:4"


def _aba_avisos(ws, avisos: list[tuple[str, str]]) -> None:
    estilo = _estilos()
    ws.sheet_properties.tabColor = "C65911"
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Arquivo"
    ws["B1"] = "Aviso"
    for col in ("A", "B"):
        ws[f"{col}1"].font = estilo["header_font"]
        ws[f"{col}1"].fill = estilo["header_fill"]
        ws[f"{col}1"].border = estilo["thin"]
    if not avisos:
        ws["A2"] = "—"
        ws["B2"] = "Nenhum aviso. Todos os XMLs lidos tinham ao menos uma NF-e."
        ws["A2"].font = estilo["cell_font"]
        ws["B2"].font = estilo["cell_font"]
    for i, (arquivo, mensagem) in enumerate(avisos, start=2):
        a = ws.cell(i, 1, arquivo)
        b = ws.cell(i, 2, mensagem)
        fill = PatternFill("solid", fgColor=VERMELHO_SUAVE)
        for cell in (a, b):
            cell.font = estilo["cell_font"]
            cell.fill = fill
            cell.border = estilo["thin"]
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.column_dimensions["A"].width = 54
    ws.column_dimensions["B"].width = 88
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:B{max(len(avisos) + 1, 2)}"


def gerar_excel(dados: dict, destino: Path) -> Path:
    wb = Workbook()

    ws_itens = wb.active
    ws_itens.title = "Itens"
    _escrever_tabela(ws_itens, ITENS_COLS, dados["itens"], 0, 0)
    _linha_total(ws_itens, ITENS_COLS, len(dados["itens"]))

    ws_dup = wb.create_sheet("Duplicatas")
    _escrever_tabela(ws_dup, DUPS_COLS, dados["duplicatas"], 0, 0)
    _linha_total(ws_dup, DUPS_COLS, len(dados["duplicatas"]))

    ws_pag = wb.create_sheet("Pagamentos")
    _escrever_tabela(ws_pag, PAG_COLS, dados["pagamentos"], 0, 0)
    _linha_total(ws_pag, PAG_COLS, len(dados["pagamentos"]))

    ws_notas = wb.create_sheet("Notas", 0)
    letras = _escrever_tabela(
        ws_notas,
        NOTAS_COLS,
        dados["notas"],
        len(dados["itens"]) + 1,
        len(dados["duplicatas"]) + 1,
    )
    _linha_total(ws_notas, NOTAS_COLS, len(dados["notas"]))

    ws_resumo = wb.create_sheet("Resumo", 0)
    _aba_resumo(ws_resumo, dados, letras, len(dados["notas"]))

    ws_avisos = wb.create_sheet("Avisos")
    _aba_avisos(ws_avisos, dados["avisos"])

    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino


def executar(caminhos: list[Path], destino: Path) -> tuple[Path, dict]:
    dados = ler(caminhos)
    if not dados["notas"]:
        raise SystemExit(
            "Nenhuma NF-e encontrada. Veja se os arquivos são o XML da nota (nfeProc/NFe) e não só eventos."
        )
    caminho = gerar_excel(dados, destino)
    return caminho, dados


def _destino_padrao(caminhos: list[Path]) -> Path:
    base = caminhos[0]
    pasta = base if base.is_dir() else base.parent
    return pasta / f"nfe-{datetime.now().strftime('%Y%m%d-%H%M')}.xlsx"


def main(argv: list[str] | None = None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

    parser = argparse.ArgumentParser(
        description="Lê XML de NF-e/NFC-e e gera uma planilha Excel."
    )
    parser.add_argument(
        "caminhos",
        nargs="*",
        help="Arquivos .xml, .zip ou pastas. Sem argumentos, abre a janela.",
    )
    parser.add_argument(
        "-o",
        "--saida",
        help="Caminho do .xlsx. Padrão: nfe-AAAAMMDD-HHMM.xlsx ao lado da entrada.",
    )
    args = parser.parse_args(argv)

    if not args.caminhos:
        return _gui()

    caminhos = [Path(c) for c in args.caminhos]
    ausentes = [str(c) for c in caminhos if not c.exists()]
    if ausentes:
        print("Não encontrado: " + ", ".join(ausentes), file=sys.stderr)
        return 1

    destino = Path(args.saida) if args.saida else _destino_padrao(caminhos)
    if destino.suffix.lower() != ".xlsx":
        destino = destino.with_suffix(".xlsx")

    caminho, dados = executar(caminhos, destino)
    print(f"Notas: {len(dados['notas'])}")
    print(f"Itens: {len(dados['itens'])}")
    print(f"Duplicatas: {len(dados['duplicatas'])}")
    print(f"Pagamentos: {len(dados['pagamentos'])}")
    print(f"Avisos: {len(dados['avisos'])}")
    print(f"Arquivo: {caminho}")
    return 0


def _gui() -> int:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    escolhidos: list[Path] = []

    root = tk.Tk()
    root.title("Leitor de XML NF-e")
    root.geometry("640x420")
    root.minsize(560, 380)

    titulo = ttk.Label(root, text="XML NF-e para Excel", font=(FONTE, 16, "bold"))
    titulo.pack(anchor="w", padx=16, pady=(16, 4))
    sub = ttk.Label(
        root,
        text="Selecione XMLs, uma pasta ou um ZIP. A planilha traz notas, itens, duplicatas e pagamentos.",
        wraplength=600,
    )
    sub.pack(anchor="w", padx=16, pady=(0, 12))

    lista = tk.Listbox(root, height=12)
    lista.pack(fill="both", expand=True, padx=16)

    status = ttk.Label(root, text="Nenhum arquivo selecionado.")
    status.pack(anchor="w", padx=16, pady=8)

    def _atualizar() -> None:
        lista.delete(0, tk.END)
        for item in escolhidos:
            lista.insert(tk.END, str(item))
        status.config(text=f"{len(escolhidos)} caminho(s) selecionado(s).")

    def _add_arquivos() -> None:
        nomes = filedialog.askopenfilenames(
            title="XMLs ou ZIPs da NF-e",
            filetypes=[("XML ou ZIP", "*.xml *.zip"), ("XML", "*.xml"), ("ZIP", "*.zip")],
        )
        escolhidos.extend(Path(n) for n in nomes)
        _atualizar()

    def _add_pasta() -> None:
        nome = filedialog.askdirectory(title="Pasta com XMLs de NF-e")
        if nome:
            escolhidos.append(Path(nome))
            _atualizar()

    def _limpar() -> None:
        escolhidos.clear()
        _atualizar()

    def _gerar() -> None:
        if not escolhidos:
            messagebox.showwarning("Leitor de XML NF-e", "Selecione ao menos um XML, ZIP ou pasta.")
            return
        saida = filedialog.asksaveasfilename(
            title="Salvar planilha",
            defaultextension=".xlsx",
            initialfile=f"nfe-{datetime.now().strftime('%Y%m%d-%H%M')}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not saida:
            return
        try:
            caminho, dados = executar(escolhidos, Path(saida))
        except (SystemExit, FileNotFoundError, ET.ParseError, OSError, zipfile.BadZipFile) as exc:
            messagebox.showerror("Leitor de XML NF-e", str(exc) or "Falha ao ler os XMLs.")
            return
        messagebox.showinfo(
            "Planilha gerada",
            f"{len(dados['notas'])} notas, {len(dados['itens'])} itens.\n\n{caminho}",
        )
        status.config(text=f"Gerado: {caminho}")

    barra = ttk.Frame(root)
    barra.pack(fill="x", padx=16, pady=(0, 16))
    ttk.Button(barra, text="Adicionar XMLs", command=_add_arquivos).pack(side="left")
    ttk.Button(barra, text="Adicionar pasta", command=_add_pasta).pack(side="left", padx=8)
    ttk.Button(barra, text="Limpar", command=_limpar).pack(side="left")
    ttk.Button(barra, text="Gerar Excel", command=_gerar).pack(side="right")

    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
