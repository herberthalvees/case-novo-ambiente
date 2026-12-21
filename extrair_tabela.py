#!/usr/bin/env python3
"""
Protótipo: tabela de preços de fornecedor (PDF) -> planilha normalizada.

Entrada : texto extraído do PDF (.txt) ou, se `pdfplumber` estiver instalado, o próprio .pdf
Saída   : planilha .xlsx (+ .csv) com uma linha por produto x variação, mais abas de
          pendências, metadados e log de validação.

Princípios do desenho
  1. Extrair -> normalizar -> VALIDAR -> só então publicar.
  2. Nada é "consertado" em silêncio: o valor impresso fica na planilha e a linha
     recebe um status (Revisar, Corrigido pela errata, Promoção...) com a observação.
  3. A errata impressa no próprio PDF é aplicada por regra e fica registrada.
  4. Tudo que o parser não entende vira pendência para a pessoa, não chute.

Uso:
    python extrair_tabela.py entrada/tabela_27_texto_extraido.txt saida/
"""
from __future__ import annotations

import csv
import re
import unicodedata
import statistics
import sys
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

# --------------------------------------------------------------------------- modelos


@dataclass
class Linha:
    codigo: str
    produto: str
    configuracao: str
    medidas: str
    variacao: str
    tipo_variacao: str
    material: str = ""
    preco: float | None = None
    valido_de: date | None = None
    valido_ate: date | None = None
    status: str = "OK"
    observacao: str = ""
    descricao: str = ""
    pagina: int | None = None
    _promo_regular: float | None = field(default=None, repr=False)  # uso interno


STATUS_OK = "OK"
STATUS_REVISAR = "Revisar"
STATUS_ERRATA = "Corrigido pela errata"
STATUS_PROMO = "Promoção"
STATUS_REGULAR = "OK (preço regular pós-promoção)"
STATUS_SAI = "Sai de linha"
STATUS_SEM_PRECO = "Sem preço (sob consulta)"
STATUS_INDISP = "Indisponível"

RE_PRECO = r"\d{1,3}(?:\.\d{3})*(?:,\d{2})?"
RE_MEDIDAS = re.compile(r"(\d+\s*[×x]\s*\d+\s*[×x]\s*\d+)")
RE_CODIGO = re.compile(r"^([A-Z]{3}-\d{2,3})\b\s*(.*)$")
RE_DATA = r"(\d{2}/\d{2}/\d{4})"


def parse_data(txt: str) -> date:
    return datetime.strptime(txt, "%d/%m/%Y").date()


def parse_preco(txt: str) -> float:
    return float(txt.replace(".", "").replace(",", "."))


def fmt_brl(v: float) -> str:
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def norm_medidas(txt: str) -> str:
    return re.sub(r"\s*[×x]\s*", " × ", txt.strip())


# --------------------------------------------------------------------------- leitura


def carregar_texto(caminho: Path) -> tuple[str, list[dict]]:
    """Devolve (texto das páginas com texto, blocos de OCR das páginas que são imagem)."""
    if caminho.suffix.lower() != ".pdf":
        return caminho.read_text(encoding="utf-8"), []
    try:
        import pdfplumber  # type: ignore
    except ImportError:  # pragma: no cover
        sys.exit("Para ler PDF direto instale: pip install pdfplumber "
                 "(ou passe o .txt com o texto extraído).")
    textos, ocr = [], []
    with pdfplumber.open(caminho) as pdf:
        for n, pg in enumerate(pdf.pages, 1):
            if pg.chars:
                # use_text_flow segue a ordem de leitura do PDF: sem isso, páginas com
                # duas colunas saem com as linhas das colunas misturadas.
                textos.append(pg.extract_text(use_text_flow=True) or "")
            elif pg.images:
                ocr.append(ocr_pagina(pg, n))
    return "\n\n".join(textos), ocr


def ocr_pagina(page, numero: int) -> dict:
    """Página que é só imagem (sem camada de texto): OCR com posição de cada trecho."""
    try:
        import numpy as np  # type: ignore
        from rapidocr_onnxruntime import RapidOCR  # type: ignore
    except ImportError:
        return {"pagina": numero, "itens": None, "altura": 0}
    img = page.to_image(resolution=200).original.convert("RGB")
    res, _ = RapidOCR()(np.array(img))
    itens = []
    for box, txt, conf in res or []:
        xs = [pt[0] for pt in box]
        ys = [pt[1] for pt in box]
        itens.append({"x": min(xs), "y": sum(ys) / len(ys), "t": txt.strip(), "c": float(conf)})
    return {"pagina": numero, "itens": itens, "altura": img.height}


def limpar(texto: str) -> list[str]:
    """Remove escapes de markdown e linhas em branco."""
    linhas = []
    for bruta in texto.splitlines():
        l = bruta.replace("\\", "").replace("(cid:127)", "•").strip()
        if l:
            linhas.append(l)
    return linhas


# --------------------------------------------------------------------------- parser


class Parser:
    def __init__(self, linhas: list[str], ocr: list[dict] | None = None):
        self.l = linhas
        self.ocr = ocr or []
        self._desc_alvo: list[Linha] | None = None
        self._desc_mesa = False
        self.rows: list[Linha] = []
        self.meta: dict[str, str] = {}
        self.condicoes: list[str] = []
        self.materiais: dict[str, str] = {}
        self.log: list[tuple[str, str]] = []  # (nível, mensagem)
        self.correcoes: list[str] = []
        self.promo_ate: date | None = None
        self.vigencia: date | None = None

    # ---- utilidades
    def info(self, m): self.log.append(("INFO", m))
    def aviso(self, m): self.log.append(("AVISO", m))

    # ---- orquestração
    def executar(self) -> "Parser":
        self._metadados()
        self._secoes()
        self._pos_processar()
        self._validar()
        return self

    # ---- metadados e condições gerais
    def _metadados(self):
        txt = "\n".join(self.l)
        m = re.search(r"Tabela de preços nº (\d+) - (.+?) \(", txt)
        if m:
            self.meta["Tabela nº"] = m.group(1)
            self.meta["Fornecedor"] = m.group(2).strip()
        else:  # cabeçalho do PDF: "<Fornecedor> TABELA DE PREÇOS Nº 27"
            m = re.search(r"TABELA DE PREÇOS N[ºO°] (\d+)", txt, re.I)
            if m:
                self.meta["Tabela nº"] = m.group(1)
            topo = self.l[:5]
            mf = re.match(r"^(.*?)\s+TABELA DE PREÇOS", topo[0] if topo else "", re.I)
            if mf:  # "<Fornecedor> TABELA DE PREÇOS Nº 27" na mesma linha
                self.meta["Fornecedor"] = mf.group(1).strip()
            elif topo and not re.search(r"\d", topo[0]) and any("TABELA DE PREÇOS" in x.upper() for x in topo):
                self.meta["Fornecedor"] = topo[0]  # nome do fornecedor na 1ª linha, título logo abaixo
        m = re.search(r"Vigência a partir de " + RE_DATA, txt, re.I)
        if m:
            self.vigencia = parse_data(m.group(1))
            self.meta["Vigência a partir de"] = m.group(1)
        m = re.search(r"Substitui a tabela nº (\d+)", txt)
        if m:
            self.meta["Substitui a tabela nº"] = m.group(1)
        m = re.search(r"IPI de (\d+)%", txt)
        if m:
            self.meta["IPI (não incluso nos preços)"] = m.group(1) + "%"
        m = re.search(r"usar o preço da Grade 1 e somar (\d+)%", txt)
        if m:
            self.meta["Tecido do cliente (COM)"] = f"Grade 1 + {m.group(1)}%"
        self.condicoes = [l for l in self.l if re.match(r"^\d\. ", l)]
        if not self.vigencia:
            self.aviso("Vigência não encontrada; colunas 'Válido de' ficarão vazias.")

    # ---- varredura por seção
    def _secoes(self):
        secao = None
        i = 0
        n = len(self.l)
        pend = None            # cabeçalho de estofado aguardando linha de configuração
        prod_atual = None      # (prefixo, produto)
        mesa = None            # (nome, descricao) da seção de mesas
        codigo_mesa = None     # (codigo, configuracao, medidas)
        while i < n:
            l = self.l[i]

            # rodapé -> carimba a página nas linhas pendentes
            mp = re.search(r"Página (\d+) de (\d+)", l)
            if mp:
                for r in self.rows:
                    if r.pagina is None:
                        r.pagina = int(mp.group(1))

            # troca de seção (linha inteira; o sumário tem pontilhado e não casa)
            if l == "Grades de tecido":
                secao = "grades"; i += 1; continue
            if l == "Nesta tabela":
                secao = None; i += 1; continue
            if l in ("Estofados", "Estofados (continuação)"):
                secao = "estofados"; i += 1; continue
            if l == "Mesas, cadeiras e aparadores":
                secao = "mesas"; i += 1; continue
            if l.startswith("Correções desta edição"):
                secao = "correcoes"; i += 1; continue
            if l == "Lançamentos 2027":
                secao = "lancamentos"; i += 1
                i = self._lancamentos(i)
                secao = None
                continue

            if secao == "grades":
                m = re.match(r"^(Grade \d|Couro)\s+(.+)$", l)
                if m:
                    self.materiais[m.group(1)] = m.group(2)
            elif secao == "estofados":
                pend, prod_atual = self._estofado(l, pend, prod_atual)
            elif secao == "mesas":
                mesa, codigo_mesa = self._mesa(l, mesa, codigo_mesa)
            elif secao == "correcoes":
                if l.startswith("•"):
                    self.correcoes.append(l.lstrip("• ").strip())
            i += 1
        for bloco in self.ocr:
            self._lancamentos_ocr(bloco)

    # ---- estofados (colunas Grade 1..4 + Couro)
    def _estofado(self, l, pend, prod_atual):
        m = RE_CODIGO.match(l)
        med = RE_MEDIDAS.search(l)
        if m and not med:  # cabeçalho de produto: "JAT-01 Sofá Jatobá"
            codigo, resto = m.groups()
            pend = {"codigo": codigo, "produto": resto.strip(), "desc": ""}
            prod_atual = (codigo.split("-")[0], resto.strip(), "")
            return pend, prod_atual
        if m and med:
            codigo, resto = m.groups()
            med = RE_MEDIDAS.search(resto)
            antes = resto[:med.start()].strip()
            depois = resto[med.end():]
            prefixo = codigo.split("-")[0]
            if prod_atual and prod_atual[0] == prefixo:
                produto, config, desc = prod_atual[1], antes, prod_atual[2]
            else:
                # produto e configuração na mesma linha: o nome do produto tem 2 palavras
                # neste fornecedor ("Pufe Seixo", "Chaise Aroeira"). Limitação conhecida.
                palavras = antes.split()
                produto, config, desc = " ".join(palavras[:2]), " ".join(palavras[2:]), ""
                prod_atual = (prefixo, produto, desc)
            novas = self._linha_estofado(codigo, produto, config, med.group(1), desc, depois)
            self._desc_alvo = novas if not desc else None
            return None, prod_atual
        if (not m and not pend and self._desc_alvo and prod_atual
                and not l.startswith(("Preços", "Código", "Almofadas", "continua", "Oficina", "Documento", "Estofados"))):
            # PDF real: a descrição vem na linha seguinte à primeira configuração
            for r in self._desc_alvo:
                r.descricao = l
            prod_atual = (prod_atual[0], prod_atual[1], l)
            self._desc_alvo = None
            return pend, prod_atual
        if pend and not m:
            med = RE_MEDIDAS.search(l)
            if med:  # linha de configuração sem código (vem depois do cabeçalho)
                antes = l[:med.start()].strip()
                depois = l[med.end():]
                self._linha_estofado(pend["codigo"], pend["produto"], antes,
                                     med.group(1), pend["desc"], depois)
                prod_atual = (prod_atual[0], prod_atual[1], pend["desc"])
                return None, prod_atual
            if not pend["desc"] and not l.startswith(("Preços", "Código", "Almofadas")):
                pend["desc"] = l
                prod_atual = (prod_atual[0], prod_atual[1], l)
        return pend, prod_atual

    def _linha_estofado(self, codigo, produto, config, medidas, desc, depois):
        valores = re.findall(r"(" + RE_PRECO + r"|(?<!\S)[—–-](?!\S)|sob consulta)", depois)
        cols = ["Grade 1", "Grade 2", "Grade 3", "Grade 4", "Couro"]
        if len(valores) != len(cols):
            self.aviso(f"{codigo}: esperava {len(cols)} valores e achei {len(valores)} "
                       f"({depois.strip()!r}); linha enviada para revisão.")
        novas = []
        for j, col in enumerate(cols):
            v = valores[j] if j < len(valores) else None
            novas.append(self._nova(codigo, produto, config, norm_medidas(medidas), col, v, desc))
        self.rows.extend(novas)
        return novas

    def _nova(self, codigo, produto, config, medidas, variacao, valor, desc=""):
        tipo = "Couro" if variacao == "Couro" else ("Tecido" if variacao.startswith("Grade") else "Acabamento")
        r = Linha(codigo, produto, config, medidas, variacao, tipo, descricao=desc,
                  valido_de=self.vigencia)
        self._valor(r, valor)
        return r

    def _valor(self, r: Linha, valor):
        if valor is None:
            r.status, r.observacao = STATUS_REVISAR, "Valor não localizado na linha do PDF."
        elif valor in ("—", "–", "-"):
            r.status, r.observacao = STATUS_INDISP, "Traço no PDF: combinação não é vendida."
        elif valor == "sob consulta":
            r.status, r.observacao = STATUS_SEM_PRECO, "PDF diz 'sob consulta': pedir preço ao fornecedor."
        else:
            r.preco = parse_preco(valor)
            if "," not in valor:
                r.status = STATUS_REVISAR
                r.observacao = (f"Valor impresso sem centavos ('R$ {valor}'): "
                                "possível corte de texto na extração do PDF.")

    # ---- mesas, cadeiras e aparadores (rótulo ........ R$ valor)
    def _mesa(self, l, mesa, cod):
        if l.startswith(("Preços", "Medidas em")):
            return mesa, cod
        m = re.match(r"^(\*)\s*Promoção válida para pedidos até " + RE_DATA, l)
        if m:
            self.promo_ate = parse_data(m.group(2))
            return mesa, cod
        m = re.match(r"^([A-Z]{3}-\d{2,3})\s*·\s*(.+)$", l)
        if m:
            codigo, spec = m.groups()
            if re.search(r"[×xØ]", spec) and re.search(r"\d", spec):
                cod = (codigo, "", norm_medidas(re.sub(r"\s*cm$", "", spec)))
            else:
                cod = (codigo, spec.strip(), "")
            return mesa, cod
        if "R$" not in l and "sob consulta" not in l:
            m = re.match(r"^(.+?)\s+((?:Tampo|Estrutura|Assento|Duas)\b.*)$", l)
            if m:  # nome e descrição na mesma linha (texto colado)
                return (m.group(1).strip(), m.group(2).strip()), cod
            if mesa and re.match(r"^(?:Tampo|Estrutura|Assento|Duas)\b", l):
                self._desc_mesa = True  # PDF real: descrição na linha de baixo do nome
                return (mesa[0], l), cod
            if mesa and self._desc_mesa and l[:1].islower():
                self._desc_mesa = False  # continuação da descrição ("preta.")
                return (mesa[0], mesa[1] + " " + l), cod
            if len(l.split()) <= 5 and re.match(r"^[A-ZÀ-Ý][^.;:0-9*·]{2,40}$", l):
                self._desc_mesa = False  # nome do produto em linha própria
                return (l, ""), cod
            return mesa, cod
        if not (mesa and cod):
            self.aviso(f"Linha de preços sem produto/código associado: {l!r}")
            return mesa, cod
        padrao = re.compile(
            r"(?P<rot>(?:(?!R\$)[^.\n])+?)\s*(?:\.\s*){3,}\s*"
            r"(?:R\$\s*(?P<p1>" + RE_PRECO + r")(?:\s+R\$\s*(?P<p2>" + RE_PRECO + r"))?"
            r"|(?P<sc>sob consulta))")
        achou = 0
        for it in padrao.finditer(l):
            achou += 1
            rot = it.group("rot").strip()
            asterisco = rot.endswith("*")
            rot = rot.rstrip("*").strip()
            r = self._nova(cod[0], mesa[0], cod[1], cod[2], rot,
                           it.group("p1") or "sob consulta", mesa[1])
            if r.tipo_variacao == "Acabamento" and r.variacao.startswith(("Freijó,", "Nogueira,")):
                r.tipo_variacao = "Acabamento + estofado"
            if it.group("p2"):
                # dois preços na mesma célula: o menor é promocional (confirmado pela errata)
                r._promo_regular = parse_preco(it.group("p2"))
            if asterisco and not it.group("p2"):
                self.aviso(f"{cod[0]} {rot}: asterisco sem segundo preço.")
            self.rows.append(r)
        if not achou:
            self.aviso(f"Não consegui interpretar a linha: {l!r}")
        return mesa, cod

    # ---- lançamentos: PDF extraído em uma célula por linha
    def _lancamentos(self, i):
        ini = len(self.rows)
        toks = []
        for l in self.l[i:]:
            if l.startswith(("Oficina Modelo Móveis Tabela", "Documento", "Página")):
                break
            toks.append(l)
        consumido = len(toks)
        k = 0
        while k < len(toks):
            if toks[k] != "Código":
                k += 1
                continue
            k += 1
            cab = []
            while k < len(toks) and not RE_CODIGO.match(toks[k]):
                cab.append(toks[k]); k += 1
            layout_grade = any(c.startswith("Grade") for c in cab)
            while k < len(toks) and toks[k] != "Código":
                m = RE_CODIGO.match(toks[k])
                if not m:
                    k += 1; continue
                codigo, resto = m.groups()
                k += 1
                if not resto:
                    resto = toks[k]; k += 1
                medidas = norm_medidas(toks[k]); k += 1
                if layout_grade:
                    cols = [c for c in cab if c.startswith("Grade") or c == "Couro"]
                    for c in cols:
                        self.rows.append(self._nova(codigo, resto, "", medidas, c, toks[k]))
                        k += 1
                else:
                    while k < len(toks) and not RE_CODIGO.match(toks[k]) and toks[k] != "Código":
                        rot, val = toks[k], toks[k + 1]
                        k += 2
                        self.rows.append(self._nova(codigo, resto, "", medidas, rot, val))
        for r in self.rows[ini:]:
            r.observacao = ("Lançamento 2027 (incluído depois do fechamento da tabela). "
                            + r.observacao).strip()
        # i -> posição do primeiro token não consumido (rodapé)
        return i + consumido

    # ---- lançamentos em página-imagem: OCR + posição (x, y) para achar a coluna de cada valor
    def _lancamentos_ocr(self, bloco: dict):
        pg, itens = bloco["pagina"], bloco["itens"]
        if itens is None:
            self.aviso(f"Página {pg} é uma imagem e não há OCR instalado "
                       "(pip install rapidocr-onnxruntime): conteúdo da página ignorado.")
            return
        vocab = self._vocabulario()
        ini = len(self.rows)
        corte = 0.9 * bloco["altura"]  # ignora o rodapé
        itens = [it for it in itens if it["y"] < corte]

        def preco_ocr(t):
            t = re.sub(r"[^0-9.,]", "", t)
            m = re.match(r"^(\d{1,3}(?:[.,]\d{3})*)[.,](\d{2})$", t)
            if not m:
                return None
            inteiro = re.sub(r"[.,]", "", m.group(1))
            return f"{int(inteiro):,}".replace(",", ".") + "," + m.group(2)

        def sem_acento(t):
            return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().lower()

        def acentuar(t):  # o OCR perde acentos: recupera os de palavras já vistas no PDF
            return " ".join(vocab.get(sem_acento(w), w) for w in t.split())

        grades = sorted((it for it in itens if re.fullmatch(r"Grade\s*\d", it["t"], re.I)),
                        key=lambda it: it["x"])
        couro = [it for it in itens if re.fullmatch(r"Couro", it["t"], re.I)]
        cab_grade = [(it["x"], re.sub(r"\s+", " ", it["t"]).title()) for it in grades] + \
                    [(it["x"], "Couro") for it in couro[:1]]
        y_grade = statistics.mean(it["y"] for it in grades) if grades else None
        acab = next((it for it in itens if "acabamento" in sem_acento(it["t"])), None)
        preco_h = next((it for it in itens if sem_acento(it["t"]) == "preco"), None)
        codigos = [it for it in itens if re.fullmatch(r"[A-Z]{3}-\d{2,3}", it["t"].replace(" ", ""))]

        def tabela_do(cod):
            ys = [(y, k) for y, k in ((y_grade, "grade"), (acab["y"] if acab else None, "acab"))
                  if y is not None and y < cod["y"]]
            return max(ys)[1] if ys else None

        def dados_da_linha(cod, x_max):
            linha = [it for it in itens if abs(it["y"] - cod["y"]) <= 30 and it is not cod and it["x"] < x_max]
            produto = medidas = ""
            for it in sorted(linha, key=lambda i: i["x"]):
                if preco_ocr(it["t"]):
                    continue
                nums = re.findall(r"\d+", it["t"])
                if len(nums) == 3 and not re.search(r"[A-Za-z]{3}", it["t"]):
                    medidas = " × ".join(nums)
                elif not nums and not produto:
                    produto = acentuar(it["t"])
            return produto, medidas

        def marcar(r, nota=""):
            r.pagina = pg
            r.status = STATUS_REVISAR
            r.observacao = ("Lançamento 2027, lido por OCR (a página é imagem, sem camada de texto): "
                            "conferir nome, medidas e valor no PDF. " + nota + r.observacao).strip()

        for cod in codigos:
            codigo = cod["t"].replace(" ", "")
            tab = tabela_do(cod)
            if tab == "grade" and cab_grade:
                x_min_col = min(x for x, _ in cab_grade)
                produto, medidas = dados_da_linha(cod, x_min_col - 60)
                precos = {}
                for it in itens:
                    v = preco_ocr(it["t"])
                    if v and abs(it["y"] - cod["y"]) <= 30 and it["x"] > x_min_col - 80:
                        col = min(cab_grade, key=lambda c: abs(c[0] - it["x"]))[1]
                        if col not in precos or it["c"] > precos[col][1]:
                            precos[col] = (v, it["c"])
                for _, col in cab_grade:
                    v = precos.get(col, (None,))[0]
                    r = self._nova(codigo, produto, "", medidas, col, v)
                    nota = "" if v else "Célula sem leitura no OCR (provável traço '-'): confirmar no PDF. "
                    marcar(r, nota)
                    if v is None:
                        r.observacao = r.observacao.replace("Valor não localizado na linha do PDF.", "").strip()
                    self.rows.append(r)
            elif tab == "acab" and acab:
                produto, medidas = dados_da_linha(cod, acab["x"] - 100)
                rotulos = [it for it in itens if abs(it["x"] - acab["x"]) <= 100 and it["y"] > acab["y"] + 25
                           and not preco_ocr(it["t"]) and re.search(r"[A-Za-z]{3}", it["t"])]
                alvo = [it for it in rotulos
                        if min(codigos, key=lambda c: abs(c["y"] - it["y"])) is cod]
                for rot in sorted(alvo, key=lambda i: i["y"]):
                    cand = [it for it in itens if preco_ocr(it["t"]) and abs(it["y"] - rot["y"]) <= 35
                            and it["x"] > rot["x"] + 200]
                    v = preco_ocr(min(cand, key=lambda i: abs(i["y"] - rot["y"]))["t"]) if cand else None
                    r = self._nova(codigo, produto, "", medidas, acentuar(rot["t"]), v)
                    marcar(r)
                    self.rows.append(r)
        n = len(self.rows) - ini
        self.info(f"Página {pg} é imagem: {n} linhas lidas por OCR e marcadas para revisão humana.")

    def _vocabulario(self) -> dict[str, str]:
        """palavra sem acento -> palavra acentuada, a partir do texto já lido do PDF."""
        vocab: dict[str, str] = {}
        for r in self.rows:
            for campo in (r.produto, r.variacao, r.configuracao):
                for w in campo.split():
                    if re.search(r"[A-Za-zÀ-ÿ]", w):
                        k = unicodedata.normalize("NFKD", w).encode("ascii", "ignore").decode().lower()
                        if k not in vocab or any(ord(ch) > 127 for ch in w):
                            vocab[k] = w
        return vocab

    # ---- aplica errata, promoções, materiais
    def _pos_processar(self):
        for r in self.rows:
            if r.variacao in self.materiais:
                r.material = self.materiais[r.variacao]
        volta = {}
        for c in self.correcoes:
            m = re.search(r"\((?P<cod>[A-Z]{3}-\d+)\),\s*(?P<var>[^:]+):\s*R\$\s*(?P<p>" + RE_PRECO + ")", c)
            if m:
                self._errata_valor(m.group("cod"), m.group("var").strip(), parse_preco(m.group("p")), c)
                continue
            m = re.search(r"em (?P<var>[\wÀ-ÿ]+) \((?P<cod>[A-Z]{3}-\d+)\) sai de linha em " + RE_DATA, c)
            if m:
                self._sai_de_linha(m.group("cod"), m.group("var"), parse_data(m.group(3)), c)
                continue
            m = re.search(r"\((?P<cod>[A-Z]{3}-\d+)\):\s*depois de " + RE_DATA +
                          r", volta a valer R\$\s*(?P<p>" + RE_PRECO + ")", c)
            if m:
                volta[m.group("cod")] = (parse_data(m.group(2)), parse_preco(m.group("p")))
                continue
            self.aviso(f"Linha de errata não reconhecida (aplicar à mão): {c!r}")
        self._promocoes(volta)

    def _achar(self, cod, var):
        return [r for r in self.rows if r.codigo == cod and r.variacao.lower() == var.lower()]

    def _errata_valor(self, cod, var, novo, texto):
        alvo = self._achar(cod, var)
        if not alvo:
            self.aviso(f"Errata aponta {cod}/{var}, mas a linha não existe: {texto!r}")
            return
        for r in alvo:
            antigo = r.preco
            r.preco, r.status = novo, STATUS_ERRATA
            r.observacao = (f"Valor impresso na tabela: {fmt_brl(antigo)}; "
                            f"errata da própria tabela (pág. 4) fixa {fmt_brl(novo)}.")
            self.info(f"Errata aplicada em {cod} {var}: {fmt_brl(antigo)} -> {fmt_brl(novo)}")

    def _sai_de_linha(self, cod, var, dt, texto):
        for r in self._achar(cod, var):
            r.valido_ate = dt
            if r.status == STATUS_OK:
                r.status = STATUS_SAI
            r.observacao = (f"Sai de linha em {dt:%d/%m/%Y}; pedidos aceitos até essa data. "
                            + r.observacao).strip()
            self.info(f"{cod} {var}: sai de linha em {dt:%d/%m/%Y}")

    def _promocoes(self, volta):
        novas = []
        for r in list(self.rows):
            if r._promo_regular is None:
                continue
            a, b = r.preco, r._promo_regular
            promo, regular = min(a, b), max(a, b)
            r.preco = promo
            r.status = STATUS_PROMO
            r.valido_ate = self.promo_ate
            r.observacao = (f"Preço promocional; no PDF aparecem {fmt_brl(regular)} e {fmt_brl(promo)} "
                            "na mesma célula (asterisco). Vale para pedidos até "
                            f"{self.promo_ate:%d/%m/%Y}." if self.promo_ate else
                            "Preço promocional; data limite não encontrada.")
            if r.codigo in volta:
                dt, p = volta[r.codigo]
                if abs(p - regular) > 0.001:
                    r.status = STATUS_REVISAR
                    r.observacao += f" ATENÇÃO: errata diz que volta a {fmt_brl(p)}, diferente de {fmt_brl(regular)}."
                    self.aviso(f"{r.codigo}: errata e tabela divergem no preço regular.")
                else:
                    self.info(f"{r.codigo}: preço regular {fmt_brl(regular)} confere com a errata (pág. 4).")
            base = self.promo_ate or self.vigencia
            reg = Linha(r.codigo, r.produto, r.configuracao, r.medidas, r.variacao, r.tipo_variacao,
                        r.material, regular, (base + timedelta(days=1)) if base else None, None,
                        STATUS_REGULAR,
                        "Preço regular depois do fim da promoção (confirmado pela errata).",
                        r.descricao, r.pagina)
            novas.append((self.rows.index(r) + 1, reg))
        for pos, reg in reversed(novas):
            self.rows.insert(pos, reg)

    # ---- validações automáticas
    def _validar(self):
        por_codigo: dict[str, list[Linha]] = {}
        for r in self.rows:
            if r.tipo_variacao in ("Tecido", "Couro") and r.preco is not None:
                por_codigo.setdefault(r.codigo, []).append(r)
        for cod, rs in por_codigo.items():
            if len(rs) < 3:
                continue
            med = statistics.median(x.preco for x in rs)
            fora = [x for x in rs if x.preco < 0.5 * med or x.preco > 2 * med]
            for x in fora:
                if x.status == STATUS_OK:
                    x.status = STATUS_REVISAR
                x.observacao = (f"Valor fora do padrão da linha (mediana {fmt_brl(med)}): "
                                f"{fmt_brl(x.preco)} é menos da metade dos demais. "
                                "Provável erro de digitação/vírgula no PDF; confirmar com o fornecedor. "
                                + x.observacao).strip()
                self.aviso(f"{cod} {x.variacao}: {fmt_brl(x.preco)} fora do padrão (mediana {fmt_brl(med)}).")
            anterior = None
            for x in rs:
                if x in fora:
                    continue
                if anterior is not None and x.preco < anterior.preco and x.variacao != "Couro":
                    if x.status == STATUS_OK:
                        x.status = STATUS_REVISAR
                    x.observacao = (f"Preço menor que {anterior.variacao} "
                                    f"({fmt_brl(anterior.preco)}); grades costumam subir. "
                                    + x.observacao).strip()
                anterior = x
        self.info(f"Total de linhas extraídas: {len(self.rows)}")
        contagem: dict[str, int] = {}
        for r in self.rows:
            contagem[r.status] = contagem.get(r.status, 0) + 1
        for k, v in sorted(contagem.items(), key=lambda kv: -kv[1]):
            self.info(f"  {k}: {v}")


# --------------------------------------------------------------------------- saída

COLUNAS = [
    ("Código", "codigo", 11), ("Produto", "produto", 22), ("Configuração", "configuracao", 24),
    ("Medidas (cm)", "medidas", 17), ("Variação", "variacao", 22), ("Tipo de variação", "tipo_variacao", 18),
    ("Material / grade", "material", 28), ("Preço (R$, sem IPI)", "preco", 17),
    ("Válido de", "valido_de", 12), ("Válido até", "valido_ate", 12), ("Status", "status", 28),
    ("Observação", "observacao", 70), ("Página", "pagina", 8),
]


def gravar_csv(rows: list[Linha], caminho: Path):
    with caminho.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([c[0] for c in COLUNAS])
        for r in rows:
            linha = []
            for _, attr, _ in COLUNAS:
                v = getattr(r, attr)
                if isinstance(v, date):
                    v = v.strftime("%d/%m/%Y")
                elif isinstance(v, float):
                    v = f"{v:.2f}".replace(".", ",")
                linha.append("" if v is None else v)
            w.writerow(linha)


def gravar_xlsx(p: Parser, caminho: Path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    cores = {
        STATUS_REVISAR: "F8D7DA", STATUS_ERRATA: "D6E4F5", STATUS_PROMO: "DDF0DD",
        STATUS_SAI: "FDE5CC", STATUS_SEM_PRECO: "E7E7E7", STATUS_INDISP: "E7E7E7",
    }
    cab_fill = PatternFill("solid", fgColor="1F3A5F")
    cab_font = Font(bold=True, color="FFFFFF")
    borda = Border(bottom=Side(style="thin", color="D0D0D0"))

    def cabecalho(ws, titulos, larguras):
        ws.append(titulos)
        for j, larg in enumerate(larguras, 1):
            c = ws.cell(row=1, column=j)
            c.fill, c.font = cab_fill, cab_font
            c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = larg
        ws.freeze_panes = "A2"
        ws.row_dimensions[1].height = 30

    def escrever(ws, rows):
        for r in rows:
            ws.append([getattr(r, a) for _, a, _ in COLUNAS])
            i = ws.max_row
            for j, (_, a, _) in enumerate(COLUNAS, 1):
                c = ws.cell(row=i, column=j)
                c.border = borda
                c.alignment = Alignment(vertical="top", wrap_text=(a in ("observacao", "material")))
                if a == "preco":
                    c.number_format = '"R$" #,##0.00'
                if a in ("valido_de", "valido_ate"):
                    c.number_format = "DD/MM/YYYY"
                if a == "status" and r.status in cores:
                    c.fill = PatternFill("solid", fgColor=cores[r.status])
        ws.auto_filter.ref = ws.dimensions

    wb = Workbook()
    ws = wb.active
    ws.title = "Preços"
    cabecalho(ws, [c[0] for c in COLUNAS], [c[2] for c in COLUNAS])
    escrever(ws, p.rows)

    pend = [r for r in p.rows if r.status not in (STATUS_OK, STATUS_REGULAR)]
    ws2 = wb.create_sheet("Pendências")
    cabecalho(ws2, [c[0] for c in COLUNAS], [c[2] for c in COLUNAS])
    escrever(ws2, pend)

    ws3 = wb.create_sheet("Metadados")
    cabecalho(ws3, ["Campo", "Valor"], [34, 60])
    for k, v in p.meta.items():
        ws3.append([k, v])
    ws3.append([])
    ws3.append(["Condições gerais da tabela (texto do PDF)", ""])
    ws3.cell(row=ws3.max_row, column=1).font = Font(bold=True)
    for c in p.condicoes:
        ws3.append([c, ""])
    ws3.append([])
    ws3.append(["Grades de tecido", ""])
    ws3.cell(row=ws3.max_row, column=1).font = Font(bold=True)
    for k, v in p.materiais.items():
        ws3.append([k, v])
    ws3.append([])
    ws3.append(["Errata aplicada / lida (pág. 4)", ""])
    ws3.cell(row=ws3.max_row, column=1).font = Font(bold=True)
    for c in p.correcoes:
        ws3.append([c, ""])
    for row in ws3.iter_rows(min_row=2):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")

    ws4 = wb.create_sheet("Log de validação")
    cabecalho(ws4, ["Nível", "Mensagem"], [10, 120])
    for nivel, msg in p.log:
        ws4.append([nivel, msg])
    wb.save(caminho)


def main(argv: list[str]) -> int:
    if len(argv) < 3:
        print(__doc__)
        return 1
    entrada, saida = Path(argv[1]), Path(argv[2])
    saida.mkdir(parents=True, exist_ok=True)
    texto, ocr = carregar_texto(entrada)
    p = Parser(limpar(texto), ocr).executar()
    forn = unicodedata.normalize("NFKD", p.meta.get("Fornecedor", "fornecedor")).encode("ascii", "ignore").decode()
    base = f"precos_{re.sub(r'[^a-z0-9]+', '_', forn.lower()).strip('_')}_tabela_{p.meta.get('Tabela nº', 'x')}"
    gravar_xlsx(p, saida / f"{base}.xlsx")
    gravar_csv(p.rows, saida / f"{base}.csv")
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    for nivel, msg in p.log:
        print(f"[{nivel}] {msg}")
    print(f"\nGerado: {saida / (base + '.xlsx')}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
