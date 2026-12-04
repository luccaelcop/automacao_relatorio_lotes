"""
ELCOP - Gera os PNGs "Acompanhamento de livros com baixa efetividade".
Os números são os da aba Dashboard Roteiros: filtra a aba Roteiros por base,
lote e volume mínimo, e mostra os 15 piores em efetividade.
Uso:  python gerar_relatorios.py
      python gerar_relatorios.py --lote 2
      python gerar_relatorios.py --base Cajati --lote 2
Sem --lote, o número sai da escala de Baixa Tensão. O título é o mês anterior.
Esta automação só lê a aba Roteiros. Não altera a Base atual.
Sem IA: roda 100% local, custo zero.
"""
import argparse, os, shutil, subprocess, sys, tempfile
from datetime import date
from pathlib import Path
import pandas as pd

PASTA = Path(__file__).resolve().parent
import sys
sys.path.insert(0, str(PASTA.parent))
from calendario_lotes import lote_do_dia
from supervisores import eh_supervisor
TEMPLATE = (PASTA / "template.html").read_text(encoding="utf-8")

ABA = "Roteiros"
C_BASE, C_LOTE, C_LIVRO = "Base", "Lote", "Livro/roteiro"
C_QTD, C_LIQ, C_EF = "Quantidade F", "Leituras líquidas", "Efetividade"
C_EMP, C_322, C_LEIT = "Notas empresa", "Notas 322x", "Leiturista"
MESES = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def mes_anterior(hoje=None):
    """O relatório dos 15 piores é do mês anterior. O título segue o calendário."""
    hoje = hoje or date.today()
    if hoje.month == 1:
        return 12, hoje.year - 1
    return hoje.month - 1, hoje.year


def periodo(hoje=None):
    mes, ano = mes_anterior(hoje)
    return f"{MESES[mes]}/{ano}"


def br_pct(v):
    return f"{v*100:.2f}%".replace(".", ",")


def br_int(v):
    return f"{int(round(v)):,}".replace(",", ".")


def achar_navegador():
    candidatos = [
        shutil.which("chrome"), shutil.which("google-chrome"), shutil.which("msedge"),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for c in candidatos:
        if c and os.path.exists(c):
            return c
    sys.exit("Não achei Chrome nem Edge instalado.")


def render(html, destino, nav):
    with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as f:
        f.write(html)
        tmp = f.name
    subprocess.run([nav, "--headless=new", "--disable-gpu", "--hide-scrollbars",
                    "--force-device-scale-factor=2", "--window-size=1024,576",
                    f"--screenshot={destino}", Path(tmp).as_uri()],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=False)
    os.remove(tmp)


def lote_txt(v):
    if pd.isna(v):
        return ""
    try:
        n = float(v)
        if n.is_integer():
            return str(int(n))
    except (TypeError, ValueError):
        pass
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def carregar(arquivo):
    df = pd.read_excel(arquivo, sheet_name=ABA, header=27)
    df = df.dropna(subset=[C_BASE, C_LIVRO])
    df[C_LOTE] = df[C_LOTE].map(lote_txt)
    for c in (C_QTD, C_LIQ, C_EF, C_EMP, C_322):
        df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def filtrar(df, base, lote, vol_min):
    # Igual à coluna de ranking da aba Dashboard Roteiros:
    # base, lote, Quantidade F acima do volume e efetividade maior que zero.
    f = df[(df[C_BASE] == base) & (df[C_QTD] > vol_min) & (df[C_EF] > 0)]
    if lote is not None:
        f = f[f[C_LOTE] == lote_txt(lote)]
    return f


def gerar(df, base, lote, vol_min, top, pasta_saida, nav, mes_ano):
    f = filtrar(df, base, lote, vol_min)
    if f.empty:
        print(f"  - {base}: sem dados no filtro, pulei")
        return
    ordem = f.sort_values(C_EF, kind="stable")
    supervisor = ordem[C_LEIT].map(eh_supervisor)
    if supervisor.any():
        print(f"  {base}: {int(supervisor.sum())} livro(s) de supervisor ficaram de fora do ranking")
    ranking = ordem[~supervisor].head(top)
    qtd_sum = f[C_QTD].sum()
    liq_sum = f[C_LIQ].sum()
    linhas = []
    for i, (_, r) in enumerate(ranking.iterrows(), 1):
        nome = str(r[C_LEIT]).replace("\u00a0", " ").split("\n")[0].strip()[:30]
        linhas.append(
            f"<tr><td class=c><b>{i}</b></td><td>{r[C_LIVRO]}</td><td>{nome}</td>"
            f"<td class=c>{br_int(r[C_QTD])}</td><td class='c ef'>{br_pct(r[C_EF])}</td>"
            f"<td class=c>{br_int(r[C_EMP])}</td><td class=c>{br_int(r[C_322])}</td></tr>")
    sub = f"{base} &bull; " + (f"Lote {lote}" if lote is not None else "Todos os lotes") + f" &bull; {mes_ano}"
    efetividade = br_pct(liq_sum / qtd_sum) if qtd_sum else "—"
    html = TEMPLATE.format(subtitulo=sub, efetividade=efetividade,
                           notas_empresa=br_int(f[C_EMP].sum()), notas_322x=br_int(f[C_322].sum()),
                           volume_minimo=vol_min, linhas="".join(linhas))
    nome = f"ELCOP_{base}" + (f"_Lote{lote}" if lote is not None else "") + ".png"
    render(html, str(pasta_saida / nome.replace(" ", "_")), nav)
    print(f"  ok {nome}")


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--arquivo", default=None, help="xlsx (padrão: o mais recente da pasta)")
    p.add_argument("--base", default=None, help="uma base só (padrão: todas)")
    p.add_argument("--lote", default=None, help="lote do mês anterior; sem isso, usa a escala de Baixa Tensão")
    p.add_argument("--volume", type=int, default=70)
    p.add_argument("--top", type=int, default=15)
    a = p.parse_args()

    if a.arquivo:
        arq = Path(a.arquivo)
    else:
        candidatos = [x for x in PASTA.glob("*.xlsx") if not x.name.startswith("~$") and "Dashboard" in x.name]
        if not candidatos:
            sys.exit("Não achei o Excel do dashboard nesta pasta.")
        arq = max(candidatos, key=os.path.getmtime)
    if a.lote is None:
        a.lote, leitura = lote_do_dia()
        print(f"Escala: lote {a.lote}, leitura em {leitura.strftime('%d/%m/%Y')}")
    mes_ano = periodo()
    print(f"Horizontal: aba Roteiros, {mes_ano}, lote {lote_txt(a.lote)}. A Base atual não entra neste relatório.")
    print(f"Lendo {arq.name}...")
    df = carregar(arq)
    pasta = date.today().strftime("%d-%m-%Y")
    if a.lote is not None:
        pasta += f"-Lote{lote_txt(a.lote)}"
    saida = PASTA / "saida" / pasta
    saida.mkdir(parents=True, exist_ok=True)
    nav = achar_navegador()
    if a.base:
        bases = [a.base]
    else:
        universo = df[df[C_LOTE] == lote_txt(a.lote)] if a.lote is not None else df
        bases = sorted(universo[C_BASE].dropna().unique())
    for b in bases:
        gerar(df, b, a.lote, a.volume, a.top, saida, nav, mes_ano)
    print(f"Pronto! Imagens em: {saida}")


if __name__ == "__main__":
    main()
