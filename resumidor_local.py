"""Local extractive summaries for Portuguese legal-document text."""

from collections import Counter
from functools import lru_cache
import re
import unicodedata
from collections.abc import Callable, Iterable


@lru_cache(maxsize=1)
def _carregar_modelo():
    try:
        import spacy
    except ImportError as erro:
        raise RuntimeError(
            "Resumo local indisponível: instale as dependências de "
            "requirements-resumo-local.txt."
        ) from erro

    try:
        return spacy.load("pt_core_news_sm")
    except OSError as erro:
        raise RuntimeError(
            "Resumo local indisponível: instale o modelo spaCy "
            "pt_core_news_sm com 'python -m spacy download pt_core_news_sm'."
        ) from erro


def _normalizar(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", str(texto or "").lower())
    texto = "".join(caractere for caractere in texto if not unicodedata.combining(caractere))
    return " ".join(re.sub(r"[^a-z0-9]+", " ", texto).split())


def _limpar_espacos(texto: str) -> str:
    return " ".join(str(texto or "").split())


def _truncar_resumo(texto: str, limite_caracteres: int) -> str:
    texto = _limpar_espacos(texto)
    if limite_caracteres <= 0 or len(texto) <= limite_caracteres:
        return texto
    corte = texto[: max(1, limite_caracteres - 3)].rstrip()
    if " " in corte:
        corte = corte.rsplit(" ", 1)[0].rstrip(" ,;:-")
    return f"{corte}..."


def resumir_texto(
    texto: str,
    palavras_pertinentes: Iterable[str] = (),
    num_sentencas: int = 3,
    normalizador: Callable[[str], str] | None = None,
    limite_caracteres: int = 500,
) -> str:
    """Select the most informative sentences, boosting module-relevant phrases."""
    texto = _limpar_espacos(texto)
    if not texto or num_sentencas <= 0:
        return ""

    doc = _carregar_modelo()(texto)
    normalizar = normalizador or _normalizar
    termos_pertinentes = {
        termo for termo in (normalizar(palavra) for palavra in palavras_pertinentes) if termo
    }
    palavras_frequentes = {
        palavra
        for palavra, _ in Counter(
            token.text.lower()
            for token in doc
            if token.pos_ in ("NOUN", "ADJ") and token.is_alpha
        ).most_common(10)
    }

    sentencas = []
    for indice, sentenca in enumerate(doc.sents):
        texto_sentenca = _limpar_espacos(sentenca.text)
        if not texto_sentenca:
            continue

        texto_normalizado = normalizar(texto_sentenca)
        ocorrencias_pertinentes = sum(
            termo in texto_normalizado for termo in termos_pertinentes
        )
        pontuacao = sum(
            token.text.lower() in palavras_frequentes
            for token in sentenca
            if token.is_alpha
        )
        pontuacao += ocorrencias_pertinentes * 10
        if len(texto_sentenca.split()) > 20:
            pontuacao *= 0.8
        sentencas.append((pontuacao, indice, texto_sentenca))

    selecionadas = sorted(
        sorted(sentencas, key=lambda item: (item[0], -item[1]), reverse=True)[:num_sentencas],
        key=lambda item: item[1],
    )
    resumo = _limpar_espacos(" ".join(item[2] for item in selecionadas))
    return _truncar_resumo(resumo, limite_caracteres)
