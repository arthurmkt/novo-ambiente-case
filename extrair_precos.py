#!/usr/bin/env python3
"""Protótipo: tabela de preços de fornecedor (PDF) -> planilha produto / variação / preço.

Pipeline (4 camadas, cada uma barata e conferível):
  1. Texto nativo do PDF (pdfplumber)      -> páginas de tabela regular, por regex. Custo zero.
  2. Páginas em cartão / escaneadas        -> leitura por modelo de visão (aqui: JSON em
                                              extracao_visao.json, gerado pela IA com o PDF aberto).
  3. Regras do próprio documento           -> "Correções desta edição" valem sobre o impresso;
                                              promoção com data vira duas linhas com vigência.
  4. Validação determinística              -> preço fora da ordem das grades, formato suspeito,
                                              item sem preço. Vai para a fila de revisão humana.

Uso:  python3 extrair_precos.py tabela.pdf saida.xlsx
"""
import json
import re
import sys
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

GRADES = ["Grade 1", "Grade 2", "Grade 3", "Grade 4", "Couro"]
GRADE_DESC = {
    "Grade 1": "Grade 1 (linho misto e algodão)",
    "Grade 2": "Grade 2 (bouclé e chenille)",
    "Grade 3": "Grade 3 (veludo)",
    "Grade 4": "Grade 4 (linho puro)",
    "Couro": "Couro natural semianilina",
}
PRODUTOS = {  # prefixo do código -> nome (a coluna Produto só aparece na 1ª linha de cada grupo)
    "JAT": "Sofá Jatobá", "CAM": "Poltrona Cambará", "ING": "Poltrona Ingá",
    "ARO": "Chaise Aroeira", "IPE": "Sofá Ipê", "PER": "Sofá Peroba", "SEI": "Pufe Seixo",
}
NUM = r"\d{1,3}(?:\.\d{3})*,\d{2}"
TOKEN = re.compile(rf"({NUM}|—|sob consulta)")
MEDIDA = re.compile(r"(\d+ × \d+ × \d+)")
LINHA = re.compile(r"^([A-Z]{3}-\d{2}) (.*)$")


def br(txt):
    return float(txt.replace(".", "").replace(",", "."))


def camada1_tabelas(pdf):
    """Páginas 2-3: linhas 'CÓDIGO produto configuração medidas 5 preços'."""
    linhas, nota_grupo, ultimo_prefixo = [], {}, None
    for n, page in enumerate(pdf.pages, start=1):
        txt = page.extract_text() or ""
        if "Código Produto Configuração" not in txt:
            continue
        for ln in txt.splitlines():
            m = LINHA.match(ln.strip())
            if m and MEDIDA.search(m.group(2)):
                cod, resto = m.groups()
                pref = cod[:3]
                ultimo_prefixo = pref
                med = MEDIDA.search(resto)
                antes = resto[: med.start()].strip()
                produto = PRODUTOS.get(pref, "")
                config = antes.replace(produto, "").strip() if produto else antes
                toks = TOKEN.findall(resto[med.end():])
                if len(toks) != 5:
                    linhas.append(dict(pagina=n, codigo=cod, produto=produto, config=config,
                                       medidas=med.group(1), grade=None, bruto=None,
                                       erro=f"esperava 5 colunas de preço, achei {len(toks)}"))
                    continue
                for g, t in zip(GRADES, toks):
                    linhas.append(dict(pagina=n, codigo=cod, produto=produto, config=config,
                                       medidas=med.group(1), grade=g, bruto=t))
            elif ultimo_prefixo and ln.strip() and not ln.startswith(("Almofadas", "Preços", "Estofados", "Oficina", "Documento", "continua", "Código")):
                nota_grupo[ultimo_prefixo] = ln.strip()
    return linhas, nota_grupo


def camada3_regras(linhas_visao):
    """Regras lidas na página de correções (valem sobre o impresso)."""
    return {
        "CAM-01|Couro": (7940.00, "Corrigido pela tabela (p.4): valor impresso na p.2 está errado (R$ 7.490,00)."),
    }


def montar_registros(pdf, visao):
    reg = []
    linhas, notas = camada1_tabelas(pdf)
    corr = camada3_regras(visao)
    for l in linhas:
        obs = notas.get(l["codigo"][:3], "")
        if l.get("erro"):
            reg.append(dict(**{k: l.get(k) for k in ("pagina", "codigo", "produto", "config", "medidas")},
                            variacao="", preco=None, status="REVISAR", obs=l["erro"], fonte="texto PDF"))
            continue
        status, preco, o = "OK", None, obs
        t = l["bruto"]
        if t == "—":
            status, o = "INDISPONÍVEL", (obs + " Não oferecido nesta grade.").strip()
        elif t == "sob consulta":
            status, o = "SOB CONSULTA", obs
        else:
            preco = br(t)
        chave = f'{l["codigo"]}|{l["grade"]}'
        if chave in corr:
            preco, o2 = corr[chave]
            status, o = "CORRIGIDO", (obs + " " + o2).strip()
        reg.append(dict(pagina=l["pagina"], codigo=l["codigo"], produto=l["produto"], config=l["config"],
                        medidas=l["medidas"], variacao=GRADE_DESC[l["grade"]], preco=preco,
                        status=status, obs=o, fonte="texto PDF", grade=l["grade"]))
    for v in visao:  # camada 2
        v = dict(v)
        v.setdefault("fonte", "visão (cartão/escaneado)")
        reg.append(v)
    return reg


def camada4_validar(reg):
    """Ordem crescente das grades dentro de cada linha; ordens de grandeza; formato."""
    por_linha = {}
    for r in reg:
        if r.get("grade") and r.get("preco"):
            por_linha.setdefault((r["codigo"], r["config"]), {})[r["grade"]] = r
    for (_cod, _cfg), d in por_linha.items():
        seq = [(g, d[g]) for g in GRADES if g in d]
        for i, (g, r) in enumerate(seq):
            ant = seq[i - 1][1]["preco"] if i else None
            prox = seq[i + 1][1]["preco"] if i + 1 < len(seq) else None
            lo, hi = ant or 0, prox or float("inf")
            # fora de ordem e a correção por fator 10 encaixa entre os vizinhos (dígito perdido ou sobrando)
            falta = ant and r["preco"] < ant and lo <= r["preco"] * 10 <= hi
            sobra = ant and prox and r["preco"] > prox and lo <= r["preco"] / 10 <= hi
            if falta or sobra:
                sug = r["preco"] * 10 if falta else r["preco"] / 10
                r["status"] = "REVISAR"
                sug_br = f"{sug:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                r["obs"] = (r["obs"] + " Preço fora da ordem das grades; provável erro de digitação, "
                            f"sugestão R$ {sug_br} (confirmar com o fornecedor).").strip()
    return reg


def escrever_xlsx(reg, saida, meta):
    wb = Workbook()
    ws = wb.active
    ws.title = "Preços"
    cab = ["Código", "Produto", "Configuração", "Medidas (cm)", "Variação", "Preço (R$, sem IPI)",
           "Vigência", "Status", "Observação", "Fonte", "Pág."]
    ws.append(cab)
    for r in reg:
        ws.append([r["codigo"], r["produto"], r["config"], r["medidas"], r["variacao"], r["preco"],
                   r.get("vigencia", meta["vigencia"]), r["status"], r["obs"], r["fonte"], r["pagina"]])
    cores = {"OK": "E8F5E9", "CORRIGIDO": "FFF8E1", "REVISAR": "FFCDD2", "SOB CONSULTA": "E3F2FD",
             "INDISPONÍVEL": "EEEEEE", "SAI DE LINHA": "FFF3E0", "PROMOÇÃO": "FFF8E1", "APÓS PROMOÇÃO": "FFF8E1"}
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F2937")
    for row in ws.iter_rows(min_row=2):
        st = row[7].value
        row[7].fill = PatternFill("solid", fgColor=cores.get(st, "FFFFFF"))
        row[5].number_format = '#,##0.00'
        row[8].alignment = Alignment(wrap_text=True, vertical="top")
    for i, w in enumerate([10, 22, 24, 16, 30, 16, 14, 16, 70, 22, 6], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    rv = wb.create_sheet("Fila de revisão humana")
    rv.append(["Código", "Variação", "Preço lido", "Motivo / sugestão", "Decisão (preencher)"])
    for r in reg:
        if r["status"] in ("REVISAR", "SAI DE LINHA", "PROMOÇÃO", "APÓS PROMOÇÃO") or "formato" in r["obs"]:
            rv.append([r["codigo"], r["variacao"], r["preco"], r["obs"], ""])
    for c in rv[1]:
        c.font = Font(bold=True)
    for i, w in enumerate([10, 34, 12, 100, 28], start=1):
        rv.column_dimensions[get_column_letter(i)].width = w

    rg = wb.create_sheet("Regras do documento")
    rg.append(["Regra extraída do PDF", "Efeito na planilha"])
    for a, b in meta["regras"]:
        rg.append([a, b])
    rg.column_dimensions["A"].width = 80
    rg.column_dimensions["B"].width = 80
    for c in rg[1]:
        c.font = Font(bold=True)

    wb.save(saida)


def main(pdf_path, saida):
    visao = json.loads((Path(__file__).parent / "extracao_visao.json").read_text(encoding="utf-8"))
    with pdfplumber.open(pdf_path) as pdf:
        reg = montar_registros(pdf, visao["registros"])
    reg = camada4_validar(reg)
    escrever_xlsx(reg, saida, visao["meta"])
    total = len(reg)
    por = {}
    for r in reg:
        por[r["status"]] = por.get(r["status"], 0) + 1
    print(f"{total} linhas -> {saida}")
    print(por)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
