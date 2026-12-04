"""Supervisores que aparecem como leiturista. Não entram nos 15 piores."""
import unicodedata

NOMES = (
    "JOAO GUILHERME ALVES DA SILVA",
    "ALISSON MATIAS DA SILVA",
    "JANINE DE MENEZES CORREIA PAES",
    "ANDERSON ROBERT ALVES",
    "THAYANE AGUIAR SABINO",
    "WELLINGTON BORBOREMA DE SOUZA",
    "GIOVANNA GUTIERRES DA SILVA",
    "FELIPE FERREIRA DE OLIVEIRA",
    "DANILO CENTURION DIAS",
    "ALEXANDRE CAMPOS DOS SANTOS",
    "NATHALIA APARECIDA CESAR DE SO",
    "FERNANDA SILVA LOPES",
    "LEVI NEGRAO DO ESPIRITO SANTO",
    "ROBSON DE OLIVEIRA DA SILVA",
    "GABRIEL SOUZA AMPARO DA SILVA",
    "PEDRO EDUARDO ALVES MAIA SECAF",
    "RAPHAEL DA SILVA FERREIRA",
    "MARCOS SOUZA DA SILVA",
    "EDIVALDO LOPES DE OLIVEIRA",
    "EDISIO FERREIRA DA SILVA JUNIO",
    "BRUNO CARDOSO DE ALMEIDA",
    "ROBERTO CESAR SLONZON DIAS",
    "DAVID CORREA DOS SANTOS",
    "LEONARDO DE ASSIS RAIMUNDO",
    "ANDRE GONCALVES CARDOZO",
    "SAMUEL FERREIRA LIMA",
    "NILDEXON DOS SANTOS ROSSI MOTA",
    "MARIANA DE SOUZA",
)


def norm(valor):
    if valor is None:
        return ""
    texto = unicodedata.normalize("NFKD", str(valor))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return " ".join(texto.replace("\u00a0", " ").upper().split())


SUPERVISORES = tuple(norm(nome) for nome in NOMES)


def eh_supervisor(valor):
    """A planilha corta o nome em 30 letras. O começo igual só vale se for a mesma pessoa."""
    nome = norm(valor)
    if len(nome) < 8:
        return False
    for supervisor in SUPERVISORES:
        if nome == supervisor:
            return True
        if (nome.startswith(supervisor) or supervisor.startswith(nome)) and min(len(nome), len(supervisor)) >= 20:
            return True
    return False
