# anonimiza.py
"""
Módulo principal de anonimização de textos jurídicos.

Aqui implementamos três técnicas:
- Supressão (remoção/substituição de dados sensíveis)
- Hashing (substituição determinística com SHA-256)
- Ruído Laplace (alteração numérica com privacidade diferencial aproximada)

Todas as funções trabalham sobre um TEXTO já carregado e salvam um PDF
anonimizado na pasta de saída informada.

Além disso, este módulo suporta um arquivo de configuração JSON
(`config_anonimizacao.json`) para adicionar termos sensíveis extras
sem precisar alterar o código.
"""

from __future__ import annotations

from pathlib import Path
from typing import Dict, Any, Tuple, List, Callable

import re
import json
import hashlib

import docx
import numpy as np
import pandas as pd
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from collections import Counter

# docx2pdf é opcional: se não estiver instalado, usamos fallback de texto simples
try:
    from docx2pdf import convert as docx2pdf_convert
except ImportError:  # type: ignore[assignment]
    docx2pdf_convert = None


# ---------------------------------------------------------------------------
# Configuração baseada em JSON
# ---------------------------------------------------------------------------

# Nome padrão do arquivo de configuração (na mesma pasta do anonimiza.py)
CONFIG_ANONIMIZACAO = "config_anonimizacao.json"


def _carregar_config_anonimizacao(
    caminho_config: str | Path | None = None
) -> Dict[str, Any]:
    """
    Carrega o arquivo JSON de configuração, se existir.

    Estrutura sugerida do JSON:
    {
        "termos_sensiveis_extra": [
            "termo 1",
            "termo 2"
        ]
    }

    Se o arquivo não existir ou estiver inválido, retorna um dicionário vazio.
    """
    if caminho_config is None:
        base_dir = Path(__file__).parent
        caminho_config = base_dir / CONFIG_ANONIMIZACAO
    else:
        caminho_config = Path(caminho_config)

    if not caminho_config.exists():
        return {}

    try:
        with caminho_config.open("r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except Exception:
        # Em produção poderíamos logar, aqui só ignoramos e seguimos com defaults.
        pass

    return {}


def _obter_termos_sensiveis_extra(config: Dict[str, Any]) -> List[str]:
    """
    Extrai a lista de termos sensíveis extras da configuração.

    Espera encontrar em config["termos_sensiveis_extra"] uma lista de strings.
    Retorna sempre uma lista (podendo ser vazia).
    """
    brutos = config.get("termos_sensiveis_extra", [])
    if not isinstance(brutos, list):
        return []

    termos_limpinhos: List[str] = []
    vistos_lower: set[str] = set()

    for item in brutos:
        if not isinstance(item, str):
            continue
        termo = item.strip()
        if not termo:
            continue
        chave = termo.lower()
        if chave in vistos_lower:
            continue
        vistos_lower.add(chave)
        termos_limpinhos.append(termo)

    return termos_limpinhos


# ---------------------------------------------------------------------------
# Funções utilitárias gerais
# ---------------------------------------------------------------------------


def carregar_texto_docx(caminho: str | Path) -> str:
    """
    Lê um arquivo .docx e devolve o texto concatenado com quebras de linha.
    """
    caminho = Path(caminho)
    doc = docx.Document(str(caminho))
    paragrafos = [p.text for p in doc.paragraphs]
    # Junta os parágrafos com quebras de linha para preservar minimamente a estrutura
    return "\n".join(paragrafos)


def _aplicar_transformacao_em_docx(
    caminho_docx_original: str | Path,
    func_transform: Callable[[str], str],
) -> docx.Document:
    """
    Abre um DOCX, aplica uma função de transformação de texto em
    todos os parágrafos e células de tabela, e retorna o Document modificado.

    A função `func_transform` deve receber uma string e devolver uma string.
    """
    doc_orig = docx.Document(str(caminho_docx_original))

    # Parágrafos "soltos"
    for p in doc_orig.paragraphs:
        if p.text:
            p.text = func_transform(p.text)

    # Parágrafos dentro de tabelas
    for table in doc_orig.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.text:
                        p.text = func_transform(p.text)

    return doc_orig


def _converter_docx_para_pdf(caminho_docx: Path, caminho_pdf: Path) -> None:
    """
    Converte um DOCX em PDF mantendo o layout original.

    Usa docx2pdf se estiver disponível. Se não estiver, levanta uma exceção
    para que o chamador possa fazer fallback para o PDF de texto simples.
    """
    if docx2pdf_convert is None:
        raise RuntimeError(
            "docx2pdf não está instalado. Instale com `pip install docx2pdf` "
            "ou use o fallback _salvar_pdf()."
        )

    caminho_pdf.parent.mkdir(parents=True, exist_ok=True)
    docx2pdf_convert(str(caminho_docx), str(caminho_pdf))


def _quebrar_linha_por_largura(
    linha: str,
    c,
    largura_max: float,
    fonte: str,
    tamanho: int,
) -> List[str]:
    """
    Quebra uma string longa em várias linhas, respeitando largura_max.

    Tenta quebrar por palavras; se uma palavra for maior que a largura,
    faz uma quebra "forçada" dentro dela.
    """
    palavras = linha.split(" ")
    linhas: List[str] = []
    atual = ""

    for palavra in palavras:
        if not palavra:
            continue

        candidato = palavra if not atual else f"{atual} {palavra}"
        largura_cand = c.stringWidth(candidato, fonte, tamanho)

        if largura_cand <= largura_max:
            # ainda cabe na mesma linha
            atual = candidato
        else:
            # fecha a linha atual
            if atual:
                linhas.append(atual)

            # se a palavra sozinha já é maior que a largura, quebra dentro dela
            if c.stringWidth(palavra, fonte, tamanho) > largura_max:
                pedaço = ""
                for ch in palavra:
                    cand = pedaço + ch
                    if c.stringWidth(cand, fonte, tamanho) <= largura_max:
                        pedaço = cand
                    else:
                        if pedaço:
                            linhas.append(pedaço)
                        pedaço = ch
                if pedaço:
                    atual = pedaço
                else:
                    atual = ""
            else:
                # começa nova linha com essa palavra
                atual = palavra

    if atual:
        linhas.append(atual)

    return linhas


def _salvar_pdf(texto: str, caminho_pdf: Path) -> None:
    """
    Converte um texto simples em um PDF A4.

    Agora com quebra automática de linha:
    - respeita margens laterais
    - mantém as quebras de linha originais como parágrafos
    """
    caminho_pdf.parent.mkdir(parents=True, exist_ok=True)

    c = canvas.Canvas(str(caminho_pdf), pagesize=A4)
    largura, altura = A4

    fonte = "Helvetica"
    tamanho_fonte = 11

    margem_esquerda = 50
    margem_direita = 50
    margem_superior = 50
    margem_inferior = 50

    altura_linha = 15
    largura_util = largura - margem_esquerda - margem_direita

    c.setFont(fonte, tamanho_fonte)

    y = altura - margem_superior

    for linha_original in texto.splitlines():
        # quebra a linha em múltiplas linhas se necessário
        linhas_quebradas = _quebrar_linha_por_largura(
            linha_original,
            c,
            largura_util,
            fonte,
            tamanho_fonte,
        )

        # linha em branco → parágrafo em branco
        if not linhas_quebradas:
            y -= altura_linha
            if y < margem_inferior:
                c.showPage()
                c.setFont(fonte, tamanho_fonte)
                y = altura - margem_superior
            continue

        for linha in linhas_quebradas:
            if y < margem_inferior:
                c.showPage()
                c.setFont(fonte, tamanho_fonte)
                y = altura - margem_superior

            try:
                c.drawString(margem_esquerda, y, linha)
            except Exception:
                # fallback simples para caracteres problemáticos de encoding
                c.drawString(
                    margem_esquerda,
                    y,
                    "Erro ao renderizar caracteres desta linha.",
                )
            y -= altura_linha

    c.save()


def _nome_base_arquivo(caminho: str | Path) -> str:
    """Retorna apenas o nome base do DOCX (sem extensão)."""
    return Path(caminho).stem


# ---------------------------------------------------------------------------
# 1) Técnica de SUPRESSÃO
# ---------------------------------------------------------------------------

# Padrões de supressão configuráveis
PADROES_SUPRESSAO = [
    # CPF com máscara 000.000.000-00
    (r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b", "[CPF_SUPRIMIDO]", "CPF"),

    # CPF seco com 11 dígitos
    (r"(?<!\d)\d{11}(?!\d)", "[CPF_SUPRIMIDO]", "CPF"),

    # RG no formato 12.345.678-X
    (r"\b\d{1,2}\.\d{3}\.\d{3}-?\w?\b", "[RG_SUPRIMIDO]", "RG"),

    # Datas no formato dd/mm/aaaa
    (r"\b\d{2}/\d{2}/\d{4}\b", "[DATA_SUPRIMIDA]", "Data Nascimento"),

    # Emails
    (
        r"[A-Za-z0-9_.+-]+@[A-Za-z0-9-]+\.[A-Za-z0-9-.]+",
        "[EMAIL_SUPRIMIDO]",
        "Email",
    ),
]

# termos base internos; o cliente pode adicionar mais via JSON
TERMOS_SENSIVEIS_BASE = [
    "filiação",
]

# Prefixos que NÃO queremos tratar como pessoa (minúsculo / título)
PREFIXOS_NAO_PESSOA = {
    "Lei",
    "Programa",
    "Portaria",
    "Fundação",
    "Fundacentro",
    "Edital",
    "Plano",
    "Decreto",
    "Resolução",
    "Instrucao",
    "Instrução",
    "Tabela",
    "Quadro",
    "Anexo",
    "Capítulo",
    "Capitulo",
    "Seção",
    "Secao",
    "Secretaria",
    "Ministério",
    "Ministerio",
    "Comitê",
    "Comite",
    "Comissão",
    "Comissao",
    "Artigo",
    "Item",
    # Instituições adicionais para reduzir falso positivo em caixa alta
    "Universidade",
    "Instituto",
    "Associação",
    "Associacao",
    "Cooperativa",
    "Confederação",
    "Confederacao",
    "Federação",
    "Federacao",
    "Organização",
    "Organizacao",
    "Empresa",
    "Sociedade",
    "Sindicato",
    "Conselho",
    "República",
    "Republica",
}

# Versão em CAIXA ALTA (pra nomes/grupos em caps lock)
PREFIXOS_NAO_PESSOA_UPPER = {p.upper() for p in PREFIXOS_NAO_PESSOA}


def _supressao_regex(
    texto: str,
    termos_sensiveis_extra: List[str] | None = None,
) -> Tuple[str, Counter, int, int]:
    """
    Aplica supressão de dados sensíveis usando expressões regulares.

    Retorna:
    - texto suprimido
    - métricas por categoria (Counter)
    - total de caracteres original
    - total de caracteres após supressão
    """
    metricas = Counter()
    texto_suprimido = texto
    total_chars_original = len(texto)

    # 1) Supressão de padrões estruturados (CPF, RG, datas, e-mails)
    for pattern, replacement, categoria in PADROES_SUPRESSAO:
        ocorrencias = len(re.findall(pattern, texto_suprimido))
        if ocorrencias:
            metricas[categoria] += ocorrencias
            texto_suprimido = re.sub(pattern, replacement, texto_suprimido)

    # 1a) RG (somente números): suprime apenas o número, mantendo o rótulo
    # Ex.: "RG (somente números): 123456789" -> "RG (somente números): [RG_SUPRIMIDO]"
    padrao_rg_numerico = re.compile(
        r"(RG\s*\(somente números\)\s*:\s*)(\d{5,12})",
        flags=re.IGNORECASE,
    )

    def substituir_rg_numerico(match: re.Match) -> str:
        prefixo = match.group(1)
        metricas["RG"] += 1
        return f"{prefixo}[RG_SUPRIMIDO]"

    texto_suprimido = padrao_rg_numerico.sub(substituir_rg_numerico, texto_suprimido)

    # 1b) NOMES APENAS APÓS RÓTULOS
    # Ex.: "Nome:", "Nome completo:", "Nome civil:", "Nome do candidato:" etc.
    rotulo_nome_regex = re.compile(
        r"(?i)\b("
        r"nome|nome completo|nome civil|"
        r"nome do candidato|nome da candidata|"
        r"nome social"
        r")\s*:\s*([^\n]+)"
    )

    def substituir_nome_rotulado(match: re.Match) -> str:
        rotulo = match.group(1)  # texto do rótulo
        metricas["Nome com Rótulo"] += 1
        return f"{rotulo}: [NOME_COMPLETO_SUPRIMIDO]"

    texto_suprimido = rotulo_nome_regex.sub(
        substituir_nome_rotulado,
        texto_suprimido,
    )

    # 1c) NOMES COMPLETOS EM CAIXA ALTA (para listas de candidatos etc.)
    #
    # Ex.: "MARIA DA SILVA SANTOS"
    # Critérios:
    #   - só letras maiúsculas (A-Z + acentos) e espaços/conectores
    #   - pelo menos 2 palavras
    #   - ignora prefixos de instituições/leis (FUNDAÇÃO, MINISTÉRIO, LEI, PROGRAMA...)
    #
    nome_caixa_alta_regex = re.compile(
        r"\b(?:[A-ZÀ-Ú]{2,}(?:\s+(?:DE|DA|DO|DAS|DOS))?)(?:\s+[A-ZÀ-Ú]{2,}(?:\s+(?:DE|DA|DO|DAS|DOS))?)+\b"
    )

    def substituir_nome_caixa_alta(match: re.Match) -> str:
        nome = match.group(0)

        # segurança extra: só letras maiúsculas e espaços
        if re.search(r"[^A-ZÀ-Ú\s]", nome):
            return nome

        partes = nome.split()
        if len(partes) < 2:
            return nome

        primeira = partes[0]
        if primeira in PREFIXOS_NAO_PESSOA_UPPER:
            # FUNDAÇÃO, MINISTÉRIO, LEI, PROGRAMA, EDITAL etc. → mantém
            return nome

        metricas["Nome Caixa Alta"] += 1
        return "[NOME_COMPLETO_SUPRIMIDO]"

    texto_suprimido = nome_caixa_alta_regex.sub(
        substituir_nome_caixa_alta,
        texto_suprimido,
    )

    # 2) Supressão de termos sensíveis (base + extras do JSON)
    termos_sensiveis: List[str] = list(TERMOS_SENSIVEIS_BASE)

    if termos_sensiveis_extra:
        # Evita duplicados (case-insensitive) ao mesclar base + extras
        vistos = {t.lower() for t in termos_sensiveis}
        for termo in termos_sensiveis_extra:
            if not isinstance(termo, str):
                continue
            t = termo.strip()
            if not t:
                continue
            if t.lower() in vistos:
                continue
            vistos.add(t.lower())
            termos_sensiveis.append(t)

    for termo in termos_sensiveis:
        ocorrencias = len(
            re.findall(re.escape(termo), texto_suprimido, flags=re.IGNORECASE)
        )
        if ocorrencias:
            metricas["Termos Sensíveis"] += ocorrencias
            texto_suprimido = re.sub(
                re.escape(termo),
                "[DADO_SENSIVEL_SUPRIMIDO]",
                texto_suprimido,
                flags=re.IGNORECASE,
            )

    total_chars_pos_supressao = len(texto_suprimido)
    return texto_suprimido, metricas, total_chars_original, total_chars_pos_supressao


def _supressao_texto_simples(
    texto: str,
    termos_sensiveis_extra: List[str] | None = None,
) -> str:
    """
    Aplica a mesma lógica de supressão, mas retorna apenas o texto,
    sem métricas (usado para transformar o DOCX).
    """
    texto_suprimido, _, _, _ = _supressao_regex(
        texto,
        termos_sensiveis_extra=termos_sensiveis_extra,
    )
    return texto_suprimido


def _aplicar_supressao_em_docx(
    caminho_docx_original: str | Path,
    termos_sensiveis_extra: List[str] | None,
) -> docx.Document:
    """
    Cria um Document com o conteúdo suprimido, preservando layout do DOCX.
    """
    return _aplicar_transformacao_em_docx(
        caminho_docx_original,
        lambda t: _supressao_texto_simples(
            t,
            termos_sensiveis_extra=termos_sensiveis_extra,
        ),
    )


def aplicar_supressao(
    texto: str,
    output_dir: str | Path,
    nome_documento: str = "documento",
    termos_sensiveis_extra: List[str] | None = None,
    caminho_docx_original: str | Path | None = None,
) -> Tuple[Dict[str, Any], Path]:
    """
    Aplica a técnica de supressão ao texto fornecido e salva um PDF.

    Se `caminho_docx_original` for fornecido e docx2pdf estiver disponível,
    o PDF será gerado a partir de um DOCX suprimido, preservando layout.
    Caso contrário, cai no fallback de PDF texto simples (_salvar_pdf).
    """
    (
        texto_suprimido,
        metricas_categorias,
        chars_original,
        chars_pos_supressao,
    ) = _supressao_regex(texto, termos_sensiveis_extra=termos_sensiveis_extra)

    total_itens_suprimidos = int(sum(metricas_categorias.values()))

    if chars_original > 0:
        # Percentual de texto PRESERVADO (não afetado pelas substituições)
        percentual_preservado = (chars_pos_supressao / chars_original) * 100.0
        # Percentual de texto MODIFICADO (impacto da supressão)
        percentual_modificacao = 100.0 - percentual_preservado
    else:
        percentual_preservado = 0.0
        percentual_modificacao = 0.0

    saida_dir = Path(output_dir) / "supressao"
    saida_dir.mkdir(parents=True, exist_ok=True)
    saida_pdf = saida_dir / f"{nome_documento}_SUPRIMIDO.pdf"

    if caminho_docx_original is not None:
        try:
            doc_sup = _aplicar_supressao_em_docx(
                caminho_docx_original,
                termos_sensiveis_extra=termos_sensiveis_extra,
            )
            caminho_docx_saida = saida_dir / f"{nome_documento}_SUPRIMIDO.docx"
            doc_sup.save(str(caminho_docx_saida))
            _converter_docx_para_pdf(caminho_docx_saida, saida_pdf)
        except Exception:
            _salvar_pdf(texto_suprimido, saida_pdf)
    else:
        _salvar_pdf(texto_suprimido, saida_pdf)

    metricas: Dict[str, Any] = {
        "tecnica": "Supressao",
        "total_itens_suprimidos": total_itens_suprimidos,
        "percentual_modificacao_texto": percentual_modificacao,
        "percentual_texto_preservado": percentual_preservado,
        "chars_original": chars_original,
        "chars_pos_supressao": chars_pos_supressao,
        "detalhe_categorias": dict(metricas_categorias),
    }
    return metricas, saida_pdf


# ---------------------------------------------------------------------------
# 2) Técnica de HASHING
# ---------------------------------------------------------------------------

# Padrões de dados que fazem sentido serem hashados
# (focando em identificadores numéricos para reduzir falsos positivos)
_REGEX_HASHING = [
    # CPF com máscara 000.000.000-00
    (re.compile(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b"), "CPF"),

    # CPF apenas com dígitos (11 números seguidos)
    # Ex.: 12312312344
    (re.compile(r"(?<!\d)\d{11}(?!\d)"), "CPF"),

    # RG com pontos e opcional dígito verificador
    # Ex.: 12.345.678-9
    (re.compile(r"\b\d{1,2}\.\d{3}\.\d{3}-?\w?\b"), "RG"),

    # RG apenas com dígitos (9 números seguidos)
    # Ex.: 123456789
    (re.compile(r"(?<!\d)\d{9}(?!\d)"), "RG"),
]


def _hash_sha256(valor: str) -> str:
    """Converte o valor em um hash SHA-256 hexadecimal (64 caracteres)."""
    return hashlib.sha256(valor.encode("utf-8")).hexdigest()


def _aplicar_hashing_texto(texto: str) -> Tuple[str, Dict[str, Any]]:
    """
    Aplica hashing aos padrões definidos e calcula métricas básicas.

    Retorna:
    - texto anonimizado
    - dicionário com métricas (contagens, tamanhos etc.)
    """
    stats: Dict[str, Any] = {
        "total_detectado": 0,
        "total_hashado": 0,
        "tamanhos_originais": [],
        "tamanhos_hashes": [],
        "chars_afetados": 0,
        "tokens_originais": [],
    }

    categoria_map: Counter = Counter()
    texto_anon = texto

    for regex, categoria in _REGEX_HASHING:

        def substituir(match: re.Match) -> str:
            original = match.group(0)

            # registra métrica de detecção
            stats["total_detectado"] += 1
            stats["tamanhos_originais"].append(len(original))
            stats["tokens_originais"].append(original)

            # aplica hashing determinístico
            hashed = _hash_sha256(original)

            stats["total_hashado"] += 1
            stats["tamanhos_hashes"].append(len(hashed))
            # diferença de caracteres (hash sempre maior que o original)
            stats["chars_afetados"] += len(hashed) - len(original)
            categoria_map[categoria] += 1

            return hashed

        texto_anon = regex.sub(substituir, texto_anon)

    stats["categoria_map"] = categoria_map
    return texto_anon, stats


def _hashing_texto_simples(texto: str) -> str:
    """
    Versão simplificada: aplica hashing e devolve apenas o texto anonimizado.
    Métricas são ignoradas (já calculadas em _aplicar_hashing_texto).
    """
    texto_hash, _ = _aplicar_hashing_texto(texto)
    return texto_hash


def _aplicar_hashing_em_docx(
    caminho_docx_original: str | Path,
) -> docx.Document:
    """
    Aplica hashing diretamente sobre o DOCX, preservando layout.
    """
    return _aplicar_transformacao_em_docx(
        caminho_docx_original,
        _hashing_texto_simples,
    )


def aplicar_hashing(
    texto: str,
    output_dir: str | Path,
    nome_documento: str = "documento",
    caminho_docx_original: str | Path | None = None,
) -> Tuple[Dict[str, Any], Path]:
    """
    Aplica a técnica de hashing (SHA-256) e salva um PDF anonimizado.

    Se `caminho_docx_original` for fornecido e docx2pdf estiver disponível,
    preserva o layout do DOCX no PDF final.
    """
    texto_hash, stats = _aplicar_hashing_texto(texto)

    total_chars_original = len(texto)
    total_chars_anonimizado = len(texto_hash)

    total_hashes = int(stats["total_hashado"])
    tokens_distintos = len(set(stats["tokens_originais"]))
    total_detectado = int(stats["total_detectado"])

    # Para hashing, a modificação textual (tamanho) não é um bom
    # indicador de anonimização, mas ainda deixamos registrado.
    if total_chars_original > 0:
        percentual_modificacao = (
            abs(total_chars_anonimizado - total_chars_original)
            / total_chars_original
            * 100.0
        )
    else:
        percentual_modificacao = 0.0

    if total_detectado > 0:
        taxa_anonimizacao = (total_hashes / total_detectado) * 100.0
    else:
        taxa_anonimizacao = 0.0

    saida_dir = Path(output_dir) / "hashing"
    saida_dir.mkdir(parents=True, exist_ok=True)
    saida_pdf = saida_dir / f"{nome_documento}_HASHING.pdf"

    if caminho_docx_original is not None:
        try:
            doc_hash = _aplicar_hashing_em_docx(caminho_docx_original)
            caminho_docx_saida = saida_dir / f"{nome_documento}_HASHING.docx"
            doc_hash.save(str(caminho_docx_saida))
            _converter_docx_para_pdf(caminho_docx_saida, saida_pdf)
        except Exception:
            _salvar_pdf(texto_hash, saida_pdf)
    else:
        _salvar_pdf(texto_hash, saida_pdf)

    metricas: Dict[str, Any] = {
        "tecnica": "Hashing",
        "total_hashes": total_hashes,
        "qtd_tokens_distintos": tokens_distintos,
        "percentual_modificacao_texto": percentual_modificacao,
        "chars_original": total_chars_original,
        "chars_pos_hashing": total_chars_anonimizado,
        "taxa_anonimizacao": taxa_anonimizacao,
        "chars_afetados": stats["chars_afetados"],
        "detalhe_categorias": dict(stats["categoria_map"]),
    }
    return metricas, saida_pdf


# ---------------------------------------------------------------------------
# 3) Técnica de RUÍDO LAPLACE
# ---------------------------------------------------------------------------


def _aplicar_ruido_laplace_texto(
    texto: str,
    epsilon: float,
    max_len_numero: int = 10,
    sensitivity: float = 1.0,
) -> Tuple[str, List[float], List[float]]:
    """
    Aplica ruído de Laplace a todos os números inteiros encontrados no texto.

    - Números com mais de max_len_numero dígitos são ignorados (ex.: hashes, IDs longos).
    - sensitivity controla a escala do ruído (scale = sensitivity / epsilon).

    Retorna:
    - texto modificado
    - lista de valores originais
    - lista de valores com ruído
    """
    originais: List[float] = []
    modificados: List[float] = []

    def substituir(match: re.Match) -> str:
        valor_str = match.group(0)

        # ignora números muito longos (ex.: identificadores, hashes etc.)
        if len(valor_str) > max_len_numero:
            return valor_str

        original = float(valor_str)

        # ruído de Laplace com sensibilidade configurável
        scale = float(sensitivity) / float(epsilon)
        ruido = np.random.laplace(loc=0.0, scale=scale)
        valor_mod = original + ruido

        # evita gerar valores negativos quando o original era não-negativo
        if original >= 0 and valor_mod < 0:
            valor_mod = 0.0

        originais.append(original)
        modificados.append(valor_mod)
        return f"{valor_mod:.2f}"

    texto_mod = re.sub(r"\b\d+\b", substituir, texto)
    return texto_mod, originais, modificados


def _ruido_texto_simples(
    texto: str,
    epsilon: float,
    max_len_numero: int = 10,
    sensitivity: float = 1.0,
) -> str:
    """
    Aplica ruído Laplace e devolve apenas o texto modificado.
    Métricas não são retornadas (já calculadas em _aplicar_ruido_laplace_texto).
    """
    texto_mod, _, _ = _aplicar_ruido_laplace_texto(
        texto,
        epsilon=epsilon,
        max_len_numero=max_len_numero,
        sensitivity=sensitivity,
    )
    return texto_mod


def _aplicar_ruido_em_docx(
    caminho_docx_original: str | Path,
    epsilon: float,
    sensitivity: float = 1.0,
) -> docx.Document:
    """
    Aplica ruído Laplace diretamente sobre o DOCX.
    """
    return _aplicar_transformacao_em_docx(
        caminho_docx_original,
        lambda t: _ruido_texto_simples(
            t,
            epsilon=epsilon,
            max_len_numero=10,
            sensitivity=sensitivity,
        ),
    )


def aplicar_ruido_laplace(
    texto: str,
    output_dir: str | Path,
    epsilon: float,
    label_eps: str,
    nome_documento: str = "documento",
    sensitivity: float = 1.0,
    caminho_docx_original: str | Path | None = None,
) -> Tuple[Dict[str, Any], Path]:
    """
    Aplica ruído de Laplace aos números do texto e salva um PDF.

    Parameters
    ----------
    texto : str
        Texto de entrada, já carregado do DOCX.
    output_dir : str | Path
        Pasta raiz onde será criada a subpasta "ruido/".
    epsilon : float
        Parâmetro de privacidade. Quanto menor, maior o ruído.
    label_eps : str
        Rótulo amigável para o epsilon (usado no nome do PDF).
    nome_documento : str, optional
        Nome base do arquivo de saída (sem extensão).
    sensitivity : float, optional
        Sensibilidade dos dados (escala do ruído). Default = 1.0.
    """
    texto_mod, originais, modificados = _aplicar_ruido_laplace_texto(
        texto,
        epsilon=epsilon,
        max_len_numero=10,
        sensitivity=sensitivity,
    )

    # Medida de "quanto do conteúdo foi alterado" (mesma lógica do hashing)
    total_chars_original = len(texto)
    total_chars_modificado = len(texto_mod)
    if total_chars_original > 0:
        percentual_modificacao = (
            abs(total_chars_modificado - total_chars_original)
            / total_chars_original
            * 100.0
        )
    else:
        percentual_modificacao = 0.0

    qtd_valores = len(originais)
    if qtd_valores > 0:
        orig_arr = np.array(originais, dtype=float)
        mod_arr = np.array(modificados, dtype=float)
        diffs = orig_arr - mod_arr

        mse = float(np.mean(diffs ** 2))
        media_desvio_abs = float(np.mean(np.abs(diffs)))
        desvio_padrao_ruido = float(np.std(diffs))
        max_desvio_abs = float(np.max(np.abs(diffs)))
    else:
        mse = 0.0
        media_desvio_abs = 0.0
        desvio_padrao_ruido = 0.0
        max_desvio_abs = 0.0

    saida_dir = Path(output_dir) / "ruido"
    saida_dir.mkdir(parents=True, exist_ok=True)
    saida_pdf = saida_dir / f"{nome_documento}_RUIDO_{label_eps}.pdf"

    if caminho_docx_original is not None:
        try:
            doc_ruido = _aplicar_ruido_em_docx(
                caminho_docx_original,
                epsilon=epsilon,
                sensitivity=sensitivity,
            )
            caminho_docx_saida = saida_dir / f"{nome_documento}_RUIDO_{label_eps}.docx"
            doc_ruido.save(str(caminho_docx_saida))
            _converter_docx_para_pdf(caminho_docx_saida, saida_pdf)
        except Exception:
            _salvar_pdf(texto_mod, saida_pdf)
    else:
        _salvar_pdf(texto_mod, saida_pdf)

    metricas: Dict[str, Any] = {
        "tecnica": f"Ruido (eps={label_eps})",
        "epsilon": float(epsilon),
        "sensitivity": float(sensitivity),
        "mse": mse,
        "qtd_valores_alterados": qtd_valores,
        # impacto no conteúdo textual como um todo
        "percentual_modificacao_texto": percentual_modificacao,
        "chars_original": total_chars_original,
        "chars_pos_ruido": total_chars_modificado,
        # métricas adicionais de apoio à análise
        "media_desvio_absoluto": media_desvio_abs,
        "desvio_padrao_ruido": desvio_padrao_ruido,
        "max_desvio_absoluto": max_desvio_abs,
    }
    return metricas, saida_pdf


# ---------------------------------------------------------------------------
# 4) Indicadores agregados (nível, precisão, perda) + gráficos
# ---------------------------------------------------------------------------


def calcular_indicadores(df_metricas: pd.DataFrame) -> pd.DataFrame:
    """
    Recebe um DataFrame de métricas por técnica (uma linha por técnica) e
    devolve um novo DataFrame com colunas extras normalizadas entre 0 e 1:

    - nivel_anonimizacao: baseado na quantidade relativa de itens sensíveis
      modificados (CPF, RG, nomes, valores numéricos etc.).
    - perda_informacao: combinação de (a) intensidade de modificação textual
      e (b) quantidade relativa de itens afetados; para ruído, leva em conta
      também o MSE normalizado.
    - precisao: definida como 1 - perda_informacao (maior perda → menor precisão).

    As fórmulas são heurísticas, pensadas para comparação entre técnicas
    em um mesmo documento, não como medida absoluta universal.
    """
    # Garante que temos a coluna 'tecnica'
    df = df_metricas.copy()
    if "tecnica" not in df.columns:
        if df.index.name == "tecnica":
            df = df.reset_index()
        else:
            raise ValueError("DataFrame de métricas precisa da coluna 'tecnica'.")

    # 1) Itens afetados: usamos a maior métrica disponível em cada linha
    base_cols_itens = [
        "total_itens_suprimidos",
        "total_hashes",
        "qtd_valores_alterados",
    ]

    itens_afetados: List[float] = []
    for _, row in df.iterrows():
        valor = 0.0
        for col in base_cols_itens:
            if col in df.columns:
                bruto = row.get(col, 0.0)
                if pd.notna(bruto):
                    try:
                        valor = max(valor, float(bruto))
                    except Exception:
                        pass
        itens_afetados.append(valor)

    df["itens_afetados"] = itens_afetados
    max_itens = max(itens_afetados) if itens_afetados else 0.0
    if max_itens > 0:
        df["nivel_anonimizacao"] = df["itens_afetados"] / max_itens
    else:
        df["nivel_anonimizacao"] = 0.0

    # 2) Impacto textual relativo (diferença de tamanho do texto).
    impactos: List[float] = []
    mses: List[float] = []

    for _, row in df.iterrows():
        tecnica_lower = str(row.get("tecnica", "")).lower()
        chars_original = float(row.get("chars_original", 0) or 0)

        if "supressao" in tecnica_lower:
            chars_pos = float(row.get("chars_pos_supressao", chars_original) or chars_original)
        elif "hash" in tecnica_lower:
            chars_pos = float(row.get("chars_pos_hashing", chars_original) or chars_original)
        elif "ruido" in tecnica_lower or "ruído" in tecnica_lower:
            chars_pos = float(row.get("chars_pos_ruido", chars_original) or chars_original)
        else:
            chars_pos = chars_original

        if chars_original > 0:
            impacto = abs(chars_pos - chars_original) / chars_original
        else:
            impacto = 0.0
        impactos.append(float(impacto))

        try:
            mse_val = float(row.get("mse", 0.0) or 0.0)
        except Exception:
            mse_val = 0.0
        mses.append(mse_val)

    df["impacto_textual"] = impactos
    df["mse"] = mses
    max_mse = max(mses) if mses else 0.0

    # 3) Perda de informação
    perdas: List[float] = []
    for _, row in df.iterrows():
        tecnica_lower = str(row.get("tecnica", "")).lower()
        impacto = float(row.get("impacto_textual", 0.0) or 0.0)
        itens_rel = (
            float(row.get("itens_afetados", 0.0) or 0.0) / max_itens
            if max_itens > 0
            else 0.0
        )
        mse_val = float(row.get("mse", 0.0) or 0.0)

        if "ruido" in tecnica_lower or "ruído" in tecnica_lower:
            # Para ruído: combinamos o impacto textual (tamanho quase não muda)
            # com o MSE normalizado dos valores numéricos.
            if max_mse > 0:
                mse_norm = mse_val / max_mse
            else:
                mse_norm = 0.0
            raw_perda = 0.6 * impacto + 0.4 * mse_norm
        else:
            # Para supressão e hashing: perda ligada principalmente
            # à quantidade de itens afetados, com ajuste pelo impacto textual.
            raw_perda = 0.7 * itens_rel + 0.3 * impacto

        raw_perda = max(0.0, min(1.0, float(raw_perda)))
        perdas.append(raw_perda)

    df["perda_informacao"] = perdas

    # 4) Precisão = 1 - perda (mais perda ⇒ menos precisão)
    df["precisao"] = [1.0 - p for p in perdas]

    return df


def gerar_graficos_indicadores(
    df_indicadores: pd.DataFrame,
    output_dir: str | Path,
    prefix: str | None = None,
) -> Dict[str, Path]:
    """
    Gera arquivos PNG com os gráficos:

    - <prefix>grafico_nivel_anonimizacao.png
    - <prefix>grafico_precisao.png
    - <prefix>grafico_perda_informacao.png
    - <prefix>grafico_radar_indicadores.png

    Retorna um dicionário {nome_grafico: caminho_arquivo}.
    """
    import matplotlib.pyplot as plt

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Garante que a coluna "tecnica" exista (pode estar como índice)
    df = df_indicadores.copy()
    if "tecnica" not in df.columns:
        if df.index.name == "tecnica":
            df = df.reset_index()
        else:
            raise ValueError("DataFrame de indicadores precisa da coluna 'tecnica'.")

    for col in ["nivel_anonimizacao", "precisao", "perda_informacao"]:
        if col not in df.columns:
            raise ValueError(f"Coluna esperada não encontrada no DataFrame: {col}")

    tecnicas = df["tecnica"].tolist()
    x_positions = np.arange(len(tecnicas))

    def _fname(base: str) -> Path:
        if prefix:
            return output_dir / f"{prefix}{base}"
        return output_dir / base

    caminhos: Dict[str, Path] = {}

    # 1) Gráfico – Nível de anonimização
    fig1, ax1 = plt.subplots(figsize=(6, 4))
    ax1.bar(x_positions, df["nivel_anonimizacao"])
    ax1.set_xticks(x_positions)
    ax1.set_xticklabels(tecnicas, rotation=0)
    ax1.set_ylim(0, 1)
    ax1.set_ylabel("Nível de anonimização (0–1)")
    ax1.set_title("Nível de anonimização por técnica")
    ax1.grid(axis="y", linestyle="--", alpha=0.4)

    caminho1 = _fname("grafico_nivel_anonimizacao.png")
    fig1.tight_layout()
    fig1.savefig(caminho1, dpi=150)
    plt.close(fig1)
    caminhos["nivel_anonimizacao"] = caminho1

    # 2) Gráfico – Precisão
    fig2, ax2 = plt.subplots(figsize=(6, 4))
    ax2.bar(x_positions, df["precisao"])
    ax2.set_xticks(x_positions)
    ax2.set_xticklabels(tecnicas, rotation=0)
    ax2.set_ylim(0, 1)
    ax2.set_ylabel("Precisão (0–1)")
    ax2.set_title("Precisão das técnicas de anonimização")
    ax2.grid(axis="y", linestyle="--", alpha=0.4)

    caminho2 = _fname("grafico_precisao.png")
    fig2.tight_layout()
    fig2.savefig(caminho2, dpi=150)
    plt.close(fig2)
    caminhos["precisao"] = caminho2

    # 3) Gráfico – Perda de informação
    fig3, ax3 = plt.subplots(figsize=(6, 4))
    ax3.bar(x_positions, df["perda_informacao"])
    ax3.set_xticks(x_positions)
    ax3.set_xticklabels(tecnicas, rotation=0)
    ax3.set_ylim(0, 1)
    ax3.set_ylabel("Perda de informação (0–1)")
    ax3.set_title("Perda de informação por técnica")
    ax3.grid(axis="y", linestyle="--", alpha=0.4)

    caminho3 = _fname("grafico_perda_informacao.png")
    fig3.tight_layout()
    fig3.savefig(caminho3, dpi=150)
    plt.close(fig3)
    caminhos["perda_informacao"] = caminho3

    # 4) Gráfico – Radar com as três dimensões
    categorias = ["nivel_anonimizacao", "precisao", "perda_informacao"]
    num_vars = len(categorias)

    angles = np.linspace(0, 2 * np.pi, num_vars, endpoint=False).tolist()
    angles += angles[:1]  # fecha o círculo

    fig4 = plt.figure(figsize=(6, 6))
    ax4 = fig4.add_subplot(111, polar=True)

    for _, row in df.iterrows():
        values = [row[c] for c in categorias]
        values += values[:1]
        ax4.plot(angles, values, linewidth=2, label=row["tecnica"])
        ax4.fill(angles, values, alpha=0.15)

    ax4.set_xticks(angles[:-1])
    ax4.set_xticklabels(["Nível", "Precisão", "Perda"])
    ax4.set_ylim(0, 1)
    ax4.set_title("Comparação das técnicas (Radar)")
    ax4.legend(loc="upper right", bbox_to_anchor=(1.3, 1.1))

    caminho4 = _fname("grafico_radar_indicadores.png")
    fig4.tight_layout()
    fig4.savefig(caminho4, dpi=150)
    plt.close(fig4)
    caminhos["radar"] = caminho4

    return caminhos


def gerar_grafico_categorias_por_tecnica(
    df_metricas: pd.DataFrame,
    output_dir: str | Path,
    prefix: str | None = None,
) -> Path:
    """
    Gera um gráfico comparando, por tipo de dado sensível (CPF, RG, Nome),
    quantos itens foram anonimizados por cada técnica (Supressão x Hashing).

    Fica visualmente parecido com o desenho do cliente: grupos CPF/RG/Nome
    e, em cada grupo, barras para cada algoritmo.
    """
    import matplotlib.pyplot as plt

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Garantimos que temos a coluna 'tecnica'
    df = df_metricas.copy()
    if "tecnica" not in df.columns:
        if df.index.name == "tecnica":
            df = df.reset_index()
        else:
            raise ValueError("DataFrame precisa da coluna 'tecnica'.")

    categorias = ["CPF", "RG", "Nome"]
    tecnicas_interesse = ["Supressao", "Hashing"]
    valores_por_tecnica = {tec: [0.0, 0.0, 0.0] for tec in tecnicas_interesse}

    for _, row in df.iterrows():
        nome_tec = str(row.get("tecnica", ""))
        if nome_tec not in tecnicas_interesse:
            continue

        detalhe = row.get("detalhe_categorias", {}) or {}
        if not isinstance(detalhe, dict):
            detalhe = {}

        # CPF
        cpf = float(detalhe.get("CPF", 0) or 0)
        # RG
        rg = float(detalhe.get("RG", 0) or 0)
        # Nome = Nome com rótulo + Nome caixa alta
        nome_rotulo = float(detalhe.get("Nome com Rótulo", 0) or 0)
        nome_caixa = float(detalhe.get("Nome Caixa Alta", 0) or 0)
        nome_total = nome_rotulo + nome_caixa

        valores_por_tecnica[nome_tec] = [cpf, rg, nome_total]

    x = np.arange(len(categorias))
    width = 0.35

    fig, ax = plt.subplots(figsize=(7, 4))

    vals_sup = valores_por_tecnica["Supressao"]
    vals_hash = valores_por_tecnica["Hashing"]

    ax.bar(x - width / 2, vals_sup, width, label="Supressão")
    ax.bar(x + width / 2, vals_hash, width, label="Hashing")

    ax.set_xticks(x)
    ax.set_xticklabels(categorias)
    ax.set_ylabel("Quantidade de itens anonimizados")
    ax.set_title("CPF, RG e Nome anonimizados por técnica")
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    ax.legend()

    if prefix:
        caminho = output_dir / f"{prefix}grafico_categorias_tecnicas.png"
    else:
        caminho = output_dir / "grafico_categorias_tecnicas.png"

    fig.tight_layout()
    fig.savefig(caminho, dpi=150)
    plt.close(fig)

    return caminho


def gerar_relatorio_metricas(
    df_indicadores: pd.DataFrame,
    caminhos_graficos: Dict[str, Path],
    output_pdf: str | Path,
) -> Path:
    """
    Gera um PDF consolidando:

    - resumo numérico das técnicas e indicadores
    - texto interpretativo automático (nível, precisão, perda)
    - os gráficos gerados (nível, precisão, perda, radar)
    - opcionalmente, o gráfico por categoria (CPF / RG / Nome)

    Ideal para entregar junto com os PDFs anonimizados.
    """
    output_pdf = Path(output_pdf)
    c = canvas.Canvas(str(output_pdf), pagesize=A4)
    largura, altura = A4

    # Normaliza df: garante que 'tecnica' seja coluna
    df = df_indicadores.copy()
    if "tecnica" not in df.columns:
        if df.index.name == "tecnica":
            df = df.reset_index()
        else:
            raise ValueError("DataFrame de indicadores precisa da coluna 'tecnica'.")

    # Helper interno para escrever parágrafo com quebra de linha
    def escrever_paragrafo(
        texto: str,
        x_inicial: float,
        y_inicial: float,
        largura_max: float,
        altura_linha: float = 14,
        fonte: str = "Helvetica",
        tamanho: int = 10,
    ) -> float:
        c.setFont(fonte, tamanho)
        y = y_inicial
        for linha in _quebrar_linha_por_largura(texto, c, largura_max, fonte, tamanho):
            if y < 2 * cm:
                c.showPage()
                y = altura - 2 * cm
                c.setFont(fonte, tamanho)
            c.drawString(x_inicial, y, linha)
            y -= altura_linha
        return y

    # =======================
    # Página 1 – Texto
    # =======================
    margem_esq = 2 * cm
    largura_util = largura - 2 * margem_esq

    # Título
    c.setFont("Helvetica-Bold", 14)
    c.drawString(margem_esq, altura - 2 * cm, "Relatório de Métricas de Anonimização")

    y = altura - 3 * cm

    # 1) Resumo numérico em bullets
    c.setFont("Helvetica-Bold", 11)
    c.drawString(margem_esq, y, "Resumo por técnica:")
    y -= 0.6 * cm

    c.setFont("Helvetica", 10)
    for _, row in df.iterrows():
        linha = (
            f"- {row['tecnica']}: "
            f"Nível={row['nivel_anonimizacao']:.2f}, "
            f"Precisão={row['precisao']:.2f}, "
            f"Perda={row['perda_informacao']:.2f}"
        )
        c.drawString(margem_esq, y, linha)
        y -= 0.45 * cm

    y -= 0.5 * cm

    # 2) Texto interpretativo automático

    # Melhor / pior em cada dimensão
    linha_nivel_max = df.loc[df["nivel_anonimizacao"].idxmax()]
    linha_nivel_min = df.loc[df["nivel_anonimizacao"].idxmin()]

    linha_prec_max = df.loc[df["precisao"].idxmax()]
    linha_prec_min = df.loc[df["precisao"].idxmin()]

    linha_perda_max = df.loc[df["perda_informacao"].idxmax()]
    linha_perda_min = df.loc[df["perda_informacao"].idxmin()]

    def pct(x: float) -> str:
        return f"{x * 100:.1f}%"

    texto_1 = (
        "Neste documento foram avaliadas diferentes técnicas de anonimização, "
        "comparando três dimensões principais: nível de anonimização, precisão "
        "e perda de informação. Os valores apresentados nos gráficos variam "
        "de 0 a 1, onde valores mais próximos de 1 indicam melhor desempenho "
        "para nível e precisão, e maior impacto para a medida de perda."
    )

    texto_2 = (
        f"Ao analisar o nível de anonimização, a técnica "
        f"{linha_nivel_max['tecnica']} apresentou o melhor resultado "
        f"({pct(linha_nivel_max['nivel_anonimizacao'])}), "
        f"indicando que foi a que mais modificou ou protegeu os dados sensíveis "
        f"no conjunto avaliado. Em contraste, a técnica "
        f"{linha_nivel_min['tecnica']} obteve o menor nível "
        f"({pct(linha_nivel_min['nivel_anonimizacao'])}), refletindo um grau "
        f"mais moderado de proteção nesse eixo específico."
    )

    texto_3 = (
        f"Do ponto de vista de perda de informação, o comportamento é complementar: "
        f"{linha_perda_max['tecnica']} é a técnica com maior perda "
        f"({pct(linha_perda_max['perda_informacao'])}), o que significa maior "
        f"alteração ou remoção de conteúdo original. Já "
        f"{linha_perda_min['tecnica']} apresentou a menor perda "
        f"({pct(linha_perda_min['perda_informacao'])}), preservando melhor o texto "
        f"enquanto ainda garante um grau adequado de anonimização. "
        f"Como a precisão é definida como 1 menos a perda, a técnica "
        f"{linha_prec_max['tecnica']} alcançou a melhor precisão "
        f"({pct(linha_prec_max['precisao'])}), ao passo que "
        f"{linha_prec_min['tecnica']} ficou com a menor "
        f"({pct(linha_prec_min['precisao'])})."
    )

    texto_4 = (
        "Em síntese, a escolha da técnica mais adequada depende do equilíbrio "
        "entre proteção dos dados pessoais e preservação do conteúdo para fins "
        "de transparência e análise. O gráfico em formato radar, presente nas "
        "páginas seguintes, facilita essa comparação visual, permitindo identificar "
        "rapidamente qual abordagem entrega o melhor compromisso entre nível de "
        "anonimização, precisão dos resultados e impacto na informação disponível."
    )

    y = escrever_paragrafo(texto_1, margem_esq, y, largura_util)
    y -= 0.3 * cm
    y = escrever_paragrafo(texto_2, margem_esq, y, largura_util)
    y -= 0.3 * cm
    y = escrever_paragrafo(texto_3, margem_esq, y, largura_util)
    y -= 0.3 * cm
    escrever_paragrafo(texto_4, margem_esq, y, largura_util)

    c.showPage()

    # =======================
    # Página 2 – Gráficos
    # =======================
    c.setFont("Helvetica-Bold", 12)
    c.drawString(2 * cm, altura - 2 * cm, "Gráficos comparativos")

    max_width = (largura / 2) - 3 * cm
    max_height = (altura / 2) - 3 * cm

    def desenhar_imagem(path: Path, x: float, y: float, max_w: float, max_h: float):
        if path is None or not Path(path).exists():
            return
        try:
            from PIL import Image
        except ImportError:
            return

        with Image.open(path) as img:
            w, h = img.size
        if w == 0 or h == 0:
            return

        ratio = min(max_w / w, max_h / h)
        new_w = w * ratio
        new_h = h * ratio
        c.drawImage(
            str(path),
            x,
            y,
            width=new_w,
            height=new_h,
            preserveAspectRatio=True,
            mask="auto",
        )

    # linha 1: nivel + precisão
    x_left = 2 * cm
    x_right = largura / 2 + 0.5 * cm
    y_row1 = altura / 2 + 1 * cm

    desenhar_imagem(
        caminhos_graficos.get("nivel_anonimizacao"),
        x_left,
        y_row1,
        max_width,
        max_height,
    )
    desenhar_imagem(
        caminhos_graficos.get("precisao"),
        x_right,
        y_row1,
        max_width,
        max_height,
    )

    # linha 2: perda + radar
    y_row2 = 2 * cm
    desenhar_imagem(
        caminhos_graficos.get("perda_informacao"),
        x_left,
        y_row2,
        max_width,
        max_height,
    )
    desenhar_imagem(
        caminhos_graficos.get("radar"),
        x_right,
        y_row2,
        max_width,
        max_height,
    )

    c.showPage()

    # =======================
    # Página 3 – gráfico por categoria (opcional)
    # =======================
    caminho_cat = caminhos_graficos.get("categorias")
    if caminho_cat is not None and Path(caminho_cat).exists():
        c.setFont("Helvetica-Bold", 12)
        c.drawString(
            2 * cm,
            altura - 2 * cm,
            "Comparação por tipo de dado sensível (CPF / RG / Nome)",
        )

        max_w = largura - 4 * cm
        max_h = altura - 4 * cm
        desenhar_imagem(
            Path(caminho_cat),
            2 * cm,
            2 * cm,
            max_w,
            max_h,
        )
        c.showPage()

    c.save()
    return output_pdf


# ---------------------------------------------------------------------------
# 5) Pipeline orquestrador
# ---------------------------------------------------------------------------


def rodar_todas_tecnicas(
    caminho_docx: str | Path,
    pasta_saida: str | Path,
    epsilon_ruido: float | None = None,
    label_eps: str | None = None,
    caminho_config: str | Path | None = None,
) -> pd.DataFrame:
    """
    Executa as três técnicas de anonimização sobre um DOCX e devolve um DataFrame
    com as métricas de cada técnica + indicadores agregados.

    Também gera os PDFs anonimizados dentro de pasta_saida em subpastas:
    - supressao/
    - hashing/
    - ruido/

    E, adicionalmente:
    - gera gráficos comparativos (nível, precisão, perda, radar)
    - gera um gráfico por categoria (CPF / RG / Nome) comparando Supressão x Hashing
    - gera um PDF de relatório de métricas em
      pasta_saida/<nome>_relatorio_metricas.pdf
    """
    texto = carregar_texto_docx(caminho_docx)
    nome_base = _nome_base_arquivo(caminho_docx)
    arquivo_nome = Path(caminho_docx).name
    pasta_saida = Path(pasta_saida)

    # Carrega configurações (se houver) e extrai termos extras
    config = _carregar_config_anonimizacao(caminho_config)
    termos_extra = _obter_termos_sensiveis_extra(config)

    resultados_metricas: List[Dict[str, Any]] = []

    # 1) Supressão
    metricas_sup, pdf_sup = aplicar_supressao(
        texto,
        pasta_saida,
        nome_documento=nome_base,
        termos_sensiveis_extra=termos_extra,
        caminho_docx_original=caminho_docx,
    )
    metricas_sup["pdf_saida"] = str(pdf_sup)
    metricas_sup["arquivo"] = arquivo_nome
    resultados_metricas.append(metricas_sup)

    # 2) Hashing
    metricas_hash, pdf_hash = aplicar_hashing(
        texto,
        pasta_saida,
        nome_documento=nome_base,
        caminho_docx_original=caminho_docx,
    )
    metricas_hash["pdf_saida"] = str(pdf_hash)
    metricas_hash["arquivo"] = arquivo_nome
    resultados_metricas.append(metricas_hash)

    # 3) Ruído Laplace
    if epsilon_ruido is None:
        # valor padrão: ln(2)
        epsilon_ruido = float(np.log(2.0))
    if label_eps is None:
        label_eps = "ln2"

    metricas_ruido, pdf_ruido = aplicar_ruido_laplace(
        texto,
        pasta_saida,
        epsilon=epsilon_ruido,
        label_eps=label_eps,
        nome_documento=nome_base,
        # sensitivity pode ser ajustado futuramente se quiser
        sensitivity=1.0,
        caminho_docx_original=caminho_docx,
    )
    metricas_ruido["pdf_saida"] = str(pdf_ruido)
    metricas_ruido["arquivo"] = arquivo_nome
    resultados_metricas.append(metricas_ruido)

    # DataFrame bruto de métricas
    df_metricas = pd.DataFrame(resultados_metricas)

    # Calcula indicadores agregados (nível, precisão, perda)
    df_indicadores = calcular_indicadores(df_metricas)

    # Gera gráficos e relatório (sem quebrar o pipeline se der erro)
    try:
        pasta_graficos = pasta_saida / "graficos"
        caminhos_graficos = gerar_graficos_indicadores(
            df_indicadores,
            pasta_graficos,
            prefix=f"{nome_base}_",
        )

        # Gráfico específico: CPF / RG / Nome por técnica
        caminho_cat = gerar_grafico_categorias_por_tecnica(
            df_metricas,
            pasta_graficos,
            prefix=f"{nome_base}_",
        )
        caminhos_graficos["categorias"] = caminho_cat

        relatorio_pdf = pasta_saida / f"{nome_base}_relatorio_metricas.pdf"
        gerar_relatorio_metricas(df_indicadores, caminhos_graficos, relatorio_pdf)
    except Exception:
        # Em produção, ideal seria logar o erro.
        pass

    # Mantém a coluna 'tecnica', mas usa também como índice para compatibilidade
    df_indicadores.set_index("tecnica", inplace=True)
    return df_indicadores