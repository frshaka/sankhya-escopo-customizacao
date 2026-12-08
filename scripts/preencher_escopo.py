"""Preenche o modelo DSTECH de Definição de Escopo de Customização v.4 a partir de um JSON.

Uso: python preencher_escopo.py <respostas.json> <saida.docx> [--modelo caminho.docx]

O layout (capa, estilos, fontes embutidas, cabeçalho/rodapé) vem do próprio modelo;
o script só troca textos, clona parágrafos/linhas e remove caixas de orientação.
"""
import argparse
import copy
import json
import re
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

MODELO_PADRAO = Path(__file__).resolve().parent.parent / "assets" / "modelo-escopo-v4.docx"
ESTILOS_LIMITE = {"Heading 1", "Heading 2", "Sankhya Rótulo"}
PREFIXO_ITEM_LISTA = "- "
PLACEHOLDER = re.compile(r"<\s[^<>]*\s>")


# ---------- utilitários de XML ----------

def tag(el):
    return el.tag.split("}")[1]


def limpar_formatacao_guia(run_el):
    """Placeholders do modelo são itálico cinza (888888); conteúdo real não."""
    rpr = run_el.find(qn("w:rPr"))
    if rpr is None:
        return
    for filho in list(rpr):
        if tag(filho) == "i" or (tag(filho) == "color" and filho.get(qn("w:val")) == "888888"):
            rpr.remove(filho)


def definir_texto(par, texto, limpar_guia=False):
    """Troca o texto do parágrafo mantendo a formatação do primeiro run."""
    runs = par._p.findall(qn("w:r"))
    if not runs:
        par.add_run(texto)
        return
    for extra in runs[1:]:
        par._p.remove(extra)
    for t in runs[0].findall(qn("w:t"))[1:]:
        runs[0].remove(t)
    runs[0].find(qn("w:t")).text = texto
    runs[0].find(qn("w:t")).set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    if limpar_guia:
        limpar_formatacao_guia(runs[0])


def definir_celula(celula, texto):
    """Escreve no último parágrafo da célula (nas células da capa o 1º é o rótulo)."""
    definir_texto(celula.paragraphs[-1], texto)


# ---------- navegação no corpo ----------

class Corpo:
    def __init__(self, doc):
        self.doc = doc
        self.body = doc.element.body

    def elementos(self):
        return [el for el in self.body.iterchildren() if tag(el) in ("p", "tbl")]

    def par(self, el):
        return Paragraph(el, self.doc)

    def estilo(self, el):
        return self.par(el).style.name if tag(el) == "p" else None

    def titulo(self, texto, estilo="Heading 1"):
        for el in self.elementos():
            if tag(el) == "p" and self.estilo(el) == estilo and self.par(el).text.strip() == texto:
                return el
        raise ValueError(f"Título não encontrado no modelo: {texto!r}")

    def tabela_apos(self, el_titulo):
        el = el_titulo.getnext()
        while el is not None and tag(el) != "tbl":
            el = el.getnext()
        if el is None:
            raise ValueError("Tabela esperada não encontrada")
        return Table(el, self.doc)

    def tabela_por_celula(self, texto_celula):
        for t in self.doc.tables:
            if t.rows[0].cells[0].text.strip().startswith(texto_celula):
                return t
        raise ValueError(f"Tabela não encontrada: {texto_celula!r}")

    def conteudo_apos(self, el_titulo):
        """Elementos de conteúdo até o próximo título/rótulo ou tabela de dados."""
        itens, el = [], el_titulo.getnext()
        while el is not None and tag(el) in ("p", "tbl"):
            if tag(el) == "p" and self.estilo(el) in ESTILOS_LIMITE:
                break
            if tag(el) == "tbl" and not eh_caixa(Table(el, self.doc)):
                break
            if tag(el) == "p" and el.xpath(".//w:drawing | .//w:sectPr"):
                break
            itens.append(el)
            el = el.getnext()
        # parágrafo vazio final separa a seção da página de encerramento: preservar
        while itens and tag(itens[-1]) == "p" and not self.par(itens[-1]).text.strip():
            itens.pop()
        return itens


def eh_caixa(tabela):
    return len(tabela.rows) == 1 and len(tabela.columns) == 1


# ---------- escrita de seções ----------

class Prototipos:
    """Parágrafos do modelo usados como molde para o conteúdo gerado."""

    def __init__(self, corpo):
        premissas = corpo.conteudo_apos(corpo.titulo("Premissas e Responsabilidades"))
        self.item_lista = copy.deepcopy(premissas[0])
        negocio = corpo.conteudo_apos(corpo.titulo("Qual é o negócio da empresa?"))
        self.texto = copy.deepcopy(negocio[0])

    def novo(self, linha):
        if linha.startswith(PREFIXO_ITEM_LISTA):
            el, texto = copy.deepcopy(self.item_lista), linha[len(PREFIXO_ITEM_LISTA):].strip()
        else:
            el, texto = copy.deepcopy(self.texto), linha
        return el, texto


def substituir_secao(corpo, protos, el_titulo, linhas):
    """Remove o conteúdo-guia após o título e insere as linhas (prefixo '- ' = item de lista)."""
    for el in corpo.conteudo_apos(el_titulo):
        el.getparent().remove(el)
    ancora = el_titulo
    for linha in linhas:
        el, texto = protos.novo(linha)
        ancora.addnext(el)
        definir_texto(corpo.par(el), texto, limpar_guia=True)
        ancora = el


def remover_secao(corpo, el_titulo):
    for el in corpo.conteudo_apos(el_titulo):
        el.getparent().remove(el)
    el_titulo.getparent().remove(el_titulo)


def remover_caixas(corpo):
    for el in corpo.elementos():
        if tag(el) == "tbl" and eh_caixa(Table(el, corpo.doc)):
            el.getparent().remove(el)
    acesso = corpo.tabela_apos(corpo.titulo("Informações de acesso à base do cliente"))
    for linha in list(acesso.rows):
        if linha.cells[0].text.strip().startswith("SEGURANÇA"):
            linha._tr.getparent().remove(linha._tr)


def preencher_linhas(tabela, linhas, inicio=1):
    """Preenche linhas a partir de `inicio`, clonando a última quando faltar; remove sobras."""
    for i, valores in enumerate(linhas):
        idx = inicio + i
        if idx >= len(tabela.rows):
            tabela._tbl.append(copy.deepcopy(tabela.rows[-1]._tr))
        celulas = unicas(tabela.rows[idx].cells)
        for celula, valor in zip(celulas, valores):
            definir_celula(celula, valor)
    for linha in list(tabela.rows)[inicio + len(linhas):]:
        tabela._tbl.remove(linha._tr)


def unicas(celulas):
    """Células mescladas aparecem repetidas no python-docx."""
    vistas, saida = set(), []
    for c in celulas:
        if id(c._tc) not in vistas:
            vistas.add(id(c._tc))
            saida.append(c)
    return saida


def valores_coluna(tabela, valores, coluna=-1):
    for linha, valor in zip(tabela.rows, valores):
        definir_celula(unicas(linha.cells)[coluna], valor)


# ---------- preenchimento por bloco ----------

def preencher_capa(corpo, r):
    for el in corpo.elementos():
        if tag(el) == "p" and corpo.par(el).text.strip() == "< Nome do projeto >":
            definir_texto(corpo.par(el), r["projeto"])
            break
    capa = corpo.tabela_por_celula("CLIENTE\n")
    valores = [r["cliente"], r["versao"], r["data"], r["responsavel"]["nome"]]
    for celula, valor in zip(capa.rows[0].cells, valores):
        definir_celula(celula, valor)


def preencher_controle(corpo, r):
    resp = r["responsavel"]
    controle = corpo.tabela_apos(corpo.titulo("documento", "Sankhya Título Linha 2"))
    valores_coluna(controle, [r["cliente"], r["projeto"], "Definição de Escopo de Customização",
                              r["versao"], r["data"], f"{resp['nome']} — {resp['email']}"])
    historico = corpo.tabela_apos(corpo.titulo("Histórico de versões", "Sankhya Rótulo"))
    linhas = [[h["versao"], h["data"], h["autor"], h["descricao"]] for h in r["historico"]]
    preencher_linhas(historico, linhas)


def preencher_secoes_texto(corpo, protos, r):
    secoes = {
        "Qual é o negócio da empresa?": r["negocio"],
        "Qual a demanda solicitada?": r["demanda"],
        "Como é realizado esse processo atualmente?": r["processo_atual"],
        "Por que o nativo não atende o processo?": r["nativo_nao_atende"],
        "Quais os benefícios esperados?": r["beneficios"],
        "Observações Técnicas, Gerais e Links de Referência": r["observacoes"],
    }
    for titulo, linhas in secoes.items():
        substituir_secao(corpo, protos, corpo.titulo(titulo), linhas)
    for chave, titulo in (("premissas", "Premissas e Responsabilidades"),
                          ("testes", "Testes e Homologação")):
        if r.get(chave):
            substituir_secao(corpo, protos, corpo.titulo(titulo), r[chave])


def preencher_solucao(corpo, protos, r):
    sol = r["solucao"]
    substituir_secao(corpo, protos, corpo.titulo("Como gostaria que fosse?"), sol["descricao"])
    for chave, titulo in (("integracao", "Integração"), ("regra_negocio", "Regra de negócio")):
        el = corpo.titulo(titulo, "Heading 2")
        if sol.get(chave):
            substituir_secao(corpo, protos, el, sol[chave])
        else:
            remover_secao(corpo, el)


def preencher_tabelas(corpo, r):
    ident = corpo.tabela_apos(corpo.titulo("Identificação"))
    valores_coluna(ident, [r["parceiro"]["codigo"], r["parceiro"]["nome"]])
    pe = r["personalizacao_existente"]
    existente = corpo.tabela_apos(corpo.titulo("Personalização existente", "Sankhya Rótulo"))
    valores_coluna(existente, [pe["possui"], pe["qual"], pe["id_solicitacao"]])
    pl = r["plataforma"]
    plataforma = corpo.tabela_apos(corpo.titulo("Plataforma de Personalização ou Componentes de BI"))
    valores_coluna(plataforma, [pl["plataforma_personalizacao"], pl["editor_dashboard"],
                                pl["dashviewer"], pl["formviewer"]])
    ac = r["acesso"]
    acesso = corpo.tabela_apos(corpo.titulo("Informações de acesso à base do cliente"))
    valores_coluna(acesso, [ac["forma"], ac["producao"], ac["teste"], ac["banco"]])
    contatos = corpo.tabela_apos(corpo.titulo("Contato dos atores e Fornecedores"))
    preencher_linhas(contatos, [[c["papel"], c["nome"], c["email"]] for c in r["contatos"]])


def preencher_encerramento(corpo, r):
    resp = r["responsavel"]
    trocas = {"< nome.sobrenome@sankhya.com.br >": resp["email"],
              "< (XX) 99999-9999 >": resp["telefone"]}
    for el in corpo.elementos():
        if tag(el) == "p" and corpo.par(el).text.strip() in trocas:
            definir_texto(corpo.par(el), trocas[corpo.par(el).text.strip()])


def pedir_atualizacao_sumario(doc):
    """O sumário é campo TOC: o Word o recalcula ao abrir com updateFields."""
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        el = settings.makeelement(qn("w:updateFields"), {qn("w:val"): "true"})
        settings.append(el)


def placeholders_restantes(doc):
    textos = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for linha in t.rows:
            textos.extend(c.text for c in linha.cells)
    return sorted({m for txt in textos for m in PLACEHOLDER.findall(txt)})


def gerar(respostas, saida, modelo=MODELO_PADRAO):
    doc = docx.Document(str(modelo))
    corpo = Corpo(doc)
    protos = Prototipos(corpo)
    remover_caixas(corpo)
    preencher_capa(corpo, respostas)
    preencher_controle(corpo, respostas)
    preencher_tabelas(corpo, respostas)
    preencher_secoes_texto(corpo, protos, respostas)
    preencher_solucao(corpo, protos, respostas)
    preencher_encerramento(corpo, respostas)
    pedir_atualizacao_sumario(doc)
    doc.core_properties.title = f"Definição de Escopo de Customização — {respostas['projeto']}"
    doc.save(str(saida))
    return placeholders_restantes(docx.Document(str(saida)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("respostas")
    ap.add_argument("saida")
    ap.add_argument("--modelo", default=str(MODELO_PADRAO))
    a = ap.parse_args()
    respostas = json.loads(Path(a.respostas).read_text(encoding="utf-8"))
    restantes = gerar(respostas, a.saida, a.modelo)
    if restantes:
        print("ATENÇÃO: placeholders não preenchidos:", *restantes, sep="\n  ")
        sys.exit(2)
    print(f"OK: {a.saida}")


if __name__ == "__main__":
    main()
