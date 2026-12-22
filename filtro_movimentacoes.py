import re
from datetime import date, datetime


def parse_data_movimentacao(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor

    texto = str(valor or "").strip()
    formatos = (
        (r"\b(\d{1,2}/\d{1,2}/\d{4})\b", "%d/%m/%Y"),
        (r"\b(\d{1,2}-\d{1,2}-\d{4})\b", "%d-%m-%Y"),
        (r"\b(\d{4}-\d{1,2}-\d{1,2})\b", "%Y-%m-%d"),
    )
    for padrao, formato in formatos:
        correspondencia = re.search(padrao, texto)
        if not correspondencia:
            continue
        try:
            return datetime.strptime(correspondencia.group(1), formato).date()
        except ValueError:
            return None
    return None


def movimentacao_no_corte(data_movimentacao, ultima_data_word) -> bool:
    if not str(ultima_data_word or "").strip():
        return True

    data_corte = parse_data_movimentacao(ultima_data_word)
    if data_corte is None:
        raise ValueError(f"Data de análise no Word inválida: {ultima_data_word!r}.")

    data_mov = parse_data_movimentacao(data_movimentacao)
    return data_mov is not None and data_mov >= data_corte


def motivo_data_corte_invalida(ultima_data_word, hoje=None) -> str:
    """Devolve o motivo se a data de corte do Word não puder ser usada; vazio se estiver OK.

    Uma data de corte no futuro faria o filtro descartar movimentações reais como
    "anteriores ao corte" e o Word registrar o ID como já revisado.
    """
    texto = str(ultima_data_word or "").strip()
    if not texto:
        return ""
    data_corte = parse_data_movimentacao(texto)
    if data_corte is None:
        return f"Data de análise no Word inválida: {ultima_data_word!r}."
    hoje = hoje or date.today()
    if data_corte > hoje:
        return (
            f"Data de análise no Word ({texto}) está no futuro (hoje: {hoje:%d/%m/%Y}); "
            "corrija a data no Word antes de reprocessar para não descartar movimentações."
        )
    return ""
