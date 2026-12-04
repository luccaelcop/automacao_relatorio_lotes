"""Lote do dia pela escala de Baixa Tensão. O mesmo número vale nos dois meses."""
from datetime import date, datetime
from pathlib import Path
import openpyxl

PASTA = Path(__file__).resolve().parent
ARQUIVO = PASTA / "escala" / "escala-2026.xlsx"
ABAS = {
    1: "Jan", 2: "Fev", 3: "Mar", 4: "Abr", 5: "Mai", 6: "Jun",
    7: "Jul", 8: "Ago", 9: "Set", 10: "Out", 11: "Nov", 12: "Dez",
}


def _dia(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    return None


def leituras_baixa_tensao(ano, mes, arquivo=None):
    arquivo = Path(arquivo) if arquivo else ARQUIVO
    if not arquivo.exists():
        raise FileNotFoundError(f"Não achei a escala em {arquivo}")
    wb = openpyxl.load_workbook(arquivo, read_only=True, data_only=True)
    try:
        ws = wb[ABAS[mes]]
        secao = ""
        achadas = []
        for row in ws.iter_rows(max_col=6, values_only=True):
            texto = "" if row[0] is None else str(row[0]).strip()
            if texto == "Baixa Tensão":
                secao = texto
                continue
            if secao != "Baixa Tensão":
                continue
            if not (isinstance(row[0], (int, float)) or texto.isdigit()):
                continue
            leitura = _dia(row[4])
            if leitura is None:
                continue
            achadas.append((int(float(row[0])), leitura))
    finally:
        wb.close()
    if not achadas:
        raise ValueError(f"A aba {ABAS[mes]} não tem lotes de Baixa Tensão.")
    return achadas


def lote_do_dia(hoje=None, arquivo=None):
    """Lote de Baixa Tensão cuja leitura é hoje. Se hoje não tem leitura, o último que já passou."""
    hoje = hoje or date.today()
    pares = leituras_baixa_tensao(hoje.year, hoje.month, arquivo)
    no_dia = [lote for lote, leitura in pares if leitura == hoje]
    if no_dia:
        return no_dia[0], hoje
    anteriores = [(lote, leitura) for lote, leitura in pares if leitura <= hoje]
    if anteriores:
        lote, leitura = max(anteriores, key=lambda item: item[1])
        return lote, leitura
    lote, leitura = min(pares, key=lambda item: item[1])
    return lote, leitura
