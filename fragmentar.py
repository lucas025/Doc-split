#!/usr/bin/env python3
"""
Fragmentador de Apostilas Word por Capítulo
============================================
Recebe um arquivo .docx e gera um arquivo .docx separado para cada capítulo,
excluindo sumário, listas de figuras/tabelas e outros elementos pré-textuais.

Uso:
    python3 fragmentar.py apostila.docx
    python3 fragmentar.py apostila.docx --saida pasta_destino
    python3 fragmentar.py apostila.docx --nivel 1       # só Heading 1
    python3 fragmentar.py apostila.docx --nivel 1,2     # Heading 1 e 2
    python3 fragmentar.py apostila.docx --prompt         # gera prompts de pesquisa
"""

import argparse
import re
import sys
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


# ---------------------------------------------------------------------------
# Detecção de conteúdo a excluir (sumário, listas, capa, etc.)
# ---------------------------------------------------------------------------

EXCLUIR_PADROES = [
    r"(?i)^sum[aá]rio$",
    r"(?i)^table\s+of\s+contents$",
    r"(?i)^lista\s+de\s+(figuras|tabelas|quadros|abreviaturas|siglas|s[ií]mbolos)",
    r"(?i)^refer[eê]ncias(\s+(bibliogr[aá]ficas|consultadas|recomendadas).*)?$",
    r"(?i)^bibliografia$",
    r"(?i)^ap[eê]ndice",
    r"(?i)^anexo",
    r"(?i)^[ií]ndice(\s+remissivo)?$",
    r"(?i)^fluxograma",
    r"(?i)^glossário",
]


def eh_secao_excluida(texto: str) -> bool:
    """Verifica se o título indica uma seção a ser excluída."""
    texto = texto.strip()
    return any(re.match(p, texto) for p in EXCLUIR_PADROES)


def eh_sumario_automatico(paragrafo) -> bool:
    """Detecta parágrafos de sumário automático do Word (campo TOC)."""
    xml = paragrafo._element.xml
    return "w:fldChar" in xml and "TOC" in xml


def eh_campo_toc(paragrafo) -> bool:
    """Detecta linhas que fazem parte de um Table of Contents."""
    # Estilo de TOC
    style = (paragrafo.style.name or "").lower()
    if style.startswith("toc") or style.startswith("sumário") or style.startswith("sumario"):
        return True
    # Campos TOC no XML
    for run in paragrafo.runs:
        xml = run._element.xml
        if "TOC" in xml or 'w:fldChar' in xml:
            return True
    return False


# ---------------------------------------------------------------------------
# Cópia de elementos preservando formatação
# ---------------------------------------------------------------------------

def copiar_paragrafo(paragrafo, doc_destino):
    """Copia um parágrafo completo preservando formatação e imagens."""
    novo = doc_destino.add_paragraph()
    # Copiar XML do parágrafo inteiro (preserva runs, imagens, formatação)
    novo._element.clear()
    for child in paragrafo._element:
        novo._element.append(deepcopy(child))
    # Copiar estilo
    if paragrafo.style:
        try:
            novo.style = paragrafo.style.name
        except (KeyError, ValueError):
            pass
    return novo


def copiar_tabela(tabela, doc_destino):
    """Copia uma tabela preservando estrutura e formatação."""
    tbl_element = deepcopy(tabela._element)
    doc_destino.element.body.append(tbl_element)


def obter_nivel_heading(paragrafo) -> int | None:
    """Retorna o nível do heading (1-9) ou None se não for heading."""
    style_name = paragrafo.style.name or ""
    match = re.match(r"Heading\s+(\d+)", style_name, re.IGNORECASE)
    if match:
        return int(match.group(1))
    # Tentar pelo outline level no XML
    pPr = paragrafo._element.find(qn("w:pPr"))
    if pPr is not None:
        outlineLvl = pPr.find(qn("w:outlineLvl"))
        if outlineLvl is not None:
            val = outlineLvl.get(qn("w:val"))
            if val is not None:
                return int(val) + 1
    return None


# ---------------------------------------------------------------------------
# Fragmentação principal
# ---------------------------------------------------------------------------

def fragmentar_documento(caminho_docx: str, pasta_saida: str, niveis: set[int],
                         gerar_prompt: bool):
    doc = Document(caminho_docx)
    nome_apostila = Path(caminho_docx).stem
    pasta = Path(pasta_saida)
    pasta.mkdir(parents=True, exist_ok=True)

    # Iterar por todos os elementos do body (parágrafos e tabelas em ordem)
    body = doc.element.body
    elementos = list(body)

    # Mapear elementos para parágrafos/tabelas do python-docx
    para_idx = 0
    tab_idx = 0
    items = []  # lista de (tipo, objeto) — tipo: 'para' ou 'tabela'

    for elem in elementos:
        if elem.tag == qn("w:p"):
            if para_idx < len(doc.paragraphs):
                items.append(("para", doc.paragraphs[para_idx]))
            para_idx += 1
        elif elem.tag == qn("w:tbl"):
            if tab_idx < len(doc.tables):
                items.append(("tabela", doc.tables[tab_idx]))
            tab_idx += 1

    # Separar capítulos
    capitulos = []  # lista de dicts: {titulo, numero, items}
    capitulo_atual = None
    dentro_excluido = False
    pre_textual = True  # antes do primeiro heading de capítulo

    for tipo, obj in items:
        if tipo == "para":
            nivel = obter_nivel_heading(obj)
            texto = obj.text.strip()

            # Detectar TOC
            if eh_campo_toc(obj):
                continue

            # Heading no nível de corte (ignorar headings vazios)
            if nivel is not None and nivel in niveis and texto:
                pre_textual = False

                if eh_secao_excluida(texto):
                    dentro_excluido = True
                    # Salvar capítulo anterior se existir
                    if capitulo_atual and capitulo_atual["items"]:
                        capitulos.append(capitulo_atual)
                        capitulo_atual = None
                    continue

                dentro_excluido = False

                # Salvar capítulo anterior
                if capitulo_atual and capitulo_atual["items"]:
                    capitulos.append(capitulo_atual)

                capitulo_atual = {
                    "titulo": texto,
                    "numero": len(capitulos) + 1,
                    "items": [(tipo, obj)],
                }
                continue

            # Se é heading de nível inferior ao corte e estamos excluindo, continuar
            if dentro_excluido:
                continue

            # Pular pré-textuais
            if pre_textual:
                continue

        else:  # tabela
            if dentro_excluido or pre_textual:
                continue

        # Adicionar ao capítulo atual
        if capitulo_atual is not None:
            capitulo_atual["items"].append((tipo, obj))

    # Salvar último capítulo
    if capitulo_atual and capitulo_atual["items"]:
        capitulos.append(capitulo_atual)

    if not capitulos:
        print("Nenhum capítulo encontrado. Verifique se o documento usa estilos Heading.")
        print("Dica: use --nivel 1,2 para considerar também Heading 2 como divisor.")
        sys.exit(1)

    # Gerar arquivos
    print(f"\nApostila: {nome_apostila}")
    print(f"Capítulos encontrados: {len(capitulos)}\n")

    arquivos_gerados = []

    for cap in capitulos:
        # Nome limpo para arquivo
        titulo_limpo = re.sub(r"[^\w\s-]", "", cap["titulo"])
        titulo_limpo = re.sub(r"\s+", "_", titulo_limpo).strip("_")
        if not titulo_limpo:
            titulo_limpo = f"capitulo_{cap['numero']}"
        nome_arquivo = f"{cap['numero']:02d}_{titulo_limpo}.docx"
        caminho_saida = pasta / nome_arquivo

        doc_cap = Document()

        # Copiar estilos de seção do doc original (margens, etc.)
        for section in doc_cap.sections:
            orig_section = doc.sections[0]
            try:
                section.page_width = orig_section.page_width
                section.page_height = orig_section.page_height
                section.left_margin = orig_section.left_margin
                section.right_margin = orig_section.right_margin
                section.top_margin = orig_section.top_margin
                section.bottom_margin = orig_section.bottom_margin
            except (ValueError, TypeError):
                pass  # margens com valores não-padrão, usar defaults

        # Remover parágrafo vazio padrão
        if doc_cap.paragraphs:
            doc_cap.paragraphs[0]._element.getparent().remove(
                doc_cap.paragraphs[0]._element
            )

        for tipo, obj in cap["items"]:
            if tipo == "para":
                copiar_paragrafo(obj, doc_cap)
            elif tipo == "tabela":
                copiar_tabela(obj, doc_cap)

        doc_cap.save(str(caminho_saida))
        arquivos_gerados.append((cap, caminho_saida))
        print(f"  ✓ {nome_arquivo} ({len(cap['items'])} elementos)")

    # Gerar prompts de pesquisa
    if gerar_prompt:
        gerar_prompts_pesquisa(nome_apostila, capitulos, pasta)

    print(f"\n{len(capitulos)} capítulos salvos em: {pasta.resolve()}")
    return arquivos_gerados


# ---------------------------------------------------------------------------
# Geração de prompts para pesquisa com IA
# ---------------------------------------------------------------------------

def gerar_prompts_pesquisa(nome_apostila: str, capitulos: list, pasta: Path):
    """Gera um arquivo com prompts prontos para pesquisa de atualizações."""

    linhas = [
        f"# Prompts de Pesquisa — {nome_apostila}",
        f"# Gerado automaticamente pelo Fragmentador de Apostilas",
        "",
        "=" * 70,
        "",
    ]

    prompt_template = """## Capítulo {num}: {titulo}

### Prompt para Deep Research / Pesquisa de Atualizações:

---

Estou revisando material didático sobre o tema abaixo. Preciso que você:

1. **Analise o conteúdo** do capítulo em anexo (ou colado abaixo)
2. **Identifique informações desatualizadas**, como:
   - Legislação revogada ou alterada
   - Dados estatísticos antigos
   - Teorias ou classificações superadas
   - Referências bibliográficas com edições mais recentes
   - Mudanças em normas técnicas, protocolos ou diretrizes
3. **Aponte atualizações relevantes** publicadas nos últimos 2 anos, incluindo:
   - Novas leis, regulamentos ou jurisprudência
   - Artigos científicos recentes sobre o tema
   - Mudanças em consensos acadêmicos ou profissionais
4. **Sugira complementações** ao conteúdo, se houver tópicos importantes que não foram abordados
5. **Forneça as fontes** de cada atualização sugerida (com links quando possível)

**Disciplina/Apostila:** {apostila}
**Capítulo:** {titulo}

[Cole aqui o conteúdo do arquivo {arquivo} ou anexe-o]

---

### Prompt alternativo (mais curto, para perguntas rápidas):

---

Considerando o tema "{titulo}" no contexto de "{apostila}", quais foram as principais mudanças, atualizações legislativas, novos entendimentos ou publicações relevantes nos últimos 2 anos? Liste com fontes.

---

"""

    for cap in capitulos:
        titulo_limpo = re.sub(r"[^\w\s-]", "", cap["titulo"])
        titulo_limpo = re.sub(r"\s+", "_", titulo_limpo).strip("_")
        nome_arquivo = f"{cap['numero']:02d}_{titulo_limpo}.docx"

        linhas.append(prompt_template.format(
            num=cap["numero"],
            titulo=cap["titulo"],
            apostila=nome_apostila,
            arquivo=nome_arquivo,
        ))

    caminho_prompts = pasta / "PROMPTS_PESQUISA.md"
    caminho_prompts.write_text("\n".join(linhas), encoding="utf-8")
    print(f"\n  📝 Prompts salvos em: {caminho_prompts.name}")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Fragmenta apostilas Word (.docx) por capítulo.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemplos:
  python3 fragmentar.py apostila.docx
  python3 fragmentar.py apostila.docx --saida capitulos/ --prompt
  python3 fragmentar.py apostila.docx --nivel 1,2
        """,
    )
    parser.add_argument("arquivo", help="Caminho do arquivo .docx da apostila")
    parser.add_argument(
        "--saida", "-s",
        default=None,
        help="Pasta de saída (padrão: nome_do_arquivo_capitulos/)",
    )
    parser.add_argument(
        "--nivel", "-n",
        default="1",
        help="Níveis de Heading para dividir, separados por vírgula (padrão: 1)",
    )
    parser.add_argument(
        "--prompt", "-p",
        action="store_true",
        help="Gerar arquivo com prompts de pesquisa para cada capítulo",
    )

    args = parser.parse_args()

    caminho = Path(args.arquivo)
    if not caminho.exists():
        print(f"Erro: arquivo não encontrado: {caminho}")
        sys.exit(1)
    if caminho.suffix.lower() != ".docx":
        print(f"Erro: o arquivo deve ser .docx (recebido: {caminho.suffix})")
        sys.exit(1)

    pasta_saida = args.saida or f"{caminho.stem}_capitulos"
    niveis = {int(n.strip()) for n in args.nivel.split(",")}

    fragmentar_documento(str(caminho), pasta_saida, niveis, args.prompt)


if __name__ == "__main__":
    main()
