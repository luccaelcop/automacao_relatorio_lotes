"""
ELCOP - Gera o PNG vertical "Efetividade — evolução dos mesmos 15 livros" (comparativo mensal).
Replica a aba "Comparativo Mensal": ranking fixado no mês anterior (aba "Historico Livros")
e acompanhamento dos mesmos livros no mês atual (aba "Base atual").
Uso:  python gerar_comparativo.py
      python gerar_comparativo.py --lote 2
      python gerar_comparativo.py --base Guarapiranga --lote 2
Sem --lote, o número sai da escala de Baixa Tensão.
O mesmo número é lido no Historico Livros (mês anterior) e na Base atual (mês de hoje).
Sem IA: roda 100% local, custo zero.
"""
import argparse, os, shutil, subprocess, sys, tempfile
from datetime import date
from pathlib import Path
from string import Template
import pandas as pd
import openpyxl

PASTA = Path(__file__).resolve().parent
import sys
sys.path.insert(0, str(PASTA.parent))
from calendario_lotes import lote_do_dia
TEMPLATE = Template((PASTA / "template_comparativo.html").read_text(encoding="utf-8"))
ABA_HIST, ABA_ATUAL = "Historico Livros", "Base atual"
TOP = 15
MENOS = "\u2212"  # sinal de menos tipográfico
EXTENSO = ["nenhum", "um", "dois", "três", "quatro", "cinco", "seis", "sete", "oito", "nove", "dez",
           "onze", "doze", "treze", "quatorze", "quinze"]
MINUSC = {"da", "de", "do", "das", "dos", "e"}
MESES = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def meses_comparados(hoje=None):
    """Coluna da direita: mês de hoje. Coluna da esquerda: o mês anterior."""
    hoje = hoje or date.today()
    if hoje.month == 1:
        anterior = date(hoje.year - 1, 12, 1)
    else:
        anterior = date(hoje.year, hoje.month - 1, 1)
    return (MESES[anterior.month], str(anterior.year)), (MESES[hoje.month], str(hoje.year))


# ---------------- leitura ----------------
def ler_aba(arquivo, aba, coluna_chave):
    bruto = pd.read_excel(arquivo, sheet_name=aba, header=None, nrows=15)
    linha = next(i for i in range(len(bruto)) if coluna_chave in bruto.iloc[i].astype(str).tolist())
    titulo = str(bruto.iloc[0, 0] or "")
    return pd.read_excel(arquivo, sheet_name=aba, header=linha), titulo


def num(s):
    return pd.to_numeric(s, errors="coerce").fillna(0)


def chave_lote(v):
    try:
        return str(int(float(v)))
    except (TypeError, ValueError):
        return str(v).strip()


def carregar_atual(arquivo):
    """A aba inteira é o mês de hoje. O mês anterior fica na aba Historico Livros."""
    df, titulo = ler_aba(arquivo, ABA_ATUAL, "Unidade de Leitura")
    df = df[df["Leiturista"].notna() & (df["Leiturista"].astype(str).str.strip() != "")].copy()
    # mesmas fórmulas das colunas "... para análise" da planilha
    F, I, J = num(df["Leituras"]), num(df["Nota Cliente"]), num(df["Nota 322X"])
    L, M = num(df["Nota Empresa"]), num(df["Leituras não executadas"])
    df["exec"] = F - M
    df["cli"] = F * I
    df["emp"] = F * L - M
    df["n322"] = F * J
    df["liq"] = df["exec"] - df["cli"] - df["emp"]
    df["leit"] = F
    df["k_base"] = df["Base"].astype(str).str.strip()
    df["k_lote"] = df["Lote"].map(chave_lote)
    df["k_livro"] = df["Unidade de Leitura"].astype(str).str.strip()
    df = df.reset_index(drop=True)
    return df, titulo


def carregar_hist(arquivo):
    df, titulo = ler_aba(arquivo, ABA_HIST, "Livro/roteiro")
    df = df.reset_index(drop=True)
    df["k_base"] = df["Base"].astype(str).str.strip()
    df["k_lote"] = df["Lote"].map(chave_lote)
    df["k_livro"] = df["Livro/roteiro"].astype(str).str.strip()
    df["exec"] = num(df["Executadas"])
    df["ef"] = num(df["Efetividade"])
    return df, titulo


# ---------------- cálculo (igual à aba Comparativo Mensal) ----------------
def calcular(hist, atual, base, lote, vol_min):
    f = hist[hist["exec"] > vol_min]
    if base.lower() != "todas":
        f = f[f["k_base"].str.lower() == base.lower()]
    if str(lote).lower() != "todos":
        f = f[f["k_lote"] == chave_lote(lote)]
    # SMALL(efetividade + linha/1e10): menor efetividade primeiro, empate pela ordem da planilha
    ranking = f.sort_values("ef", kind="stable").head(TOP)
    livros = []
    for _, r in ranking.iterrows():
        m = atual[(atual["k_base"] == r["k_base"]) & (atual["k_lote"] == r["k_lote"]) & (atual["k_livro"] == r["k_livro"])]
        d = dict(livro=r["k_livro"], f=r["exec"], g=r["ef"], i=None, j=None, k=None, leit="")
        ac = m["leit"].sum()
        d["ab"] = m["liq"].sum()
        if ac != 0:
            d["i"] = m["exec"].sum()
            if d["i"] != 0:
                d["j"] = d["ab"] / d["i"]
                d["k"] = (d["j"] - d["g"]) * 100
                maior = m["exec"].max()
                d["leit"] = str(m[m["exec"] == maior].iloc[0]["Leiturista"]).strip()
            else:
                d["leit"] = "Sem execução"
        livros.append(d)
    if not livros:
        return None
    sf = sum(x["f"] for x in livros)
    ef_ant = sum(x["f"] * x["g"] for x in livros) / sf if sf else None
    com = [x for x in livros if x["i"]]
    si = sum(x["i"] for x in com)
    ef_atu = sum(x["ab"] for x in livros) / si if si else None
    evol = None
    if si:
        sf_c = sum(x["f"] for x in com)
        evol = (ef_atu - sum(x["f"] * x["g"] for x in com) / sf_c) * 100
    return dict(livros=livros, ef_ant=ef_ant, ef_atu=ef_atu, evol=evol, comparados=len(com),
                melhoraram=sum(1 for x in com if x["k"] > 0), pioraram=sum(1 for x in com if x["k"] < 0),
                estaveis=sum(1 for x in com if x["k"] == 0))


# ---------------- formatação ----------------
def br_pct(v):
    return "—" if v is None else f"{v*100:.2f}%".replace(".", ",")


def br_pp(v, sinal_mais=False):
    s = f"{abs(v):.2f}".replace(".", ",") + " p.p."
    if round(v, 2) < 0:
        return MENOS + s
    return ("+" + s) if sinal_mais and round(v, 2) > 0 else s


def extenso(n):
    return EXTENSO[n] if n < len(EXTENSO) else str(n)


def titulo_nome(nome):
    nome = nome.split("\n")[0].strip()
    return " ".join(p.lower() if p.lower() in MINUSC and i else p.capitalize() for i, p in enumerate(nome.split()))


def textos(r):
    mel, pio, est, evol = r["melhoraram"], r["pioraram"], r["estaveis"], r["evol"] or 0
    placar = (f"{mel} livro melhorou" if mel == 1 else f"{mel} livros melhoraram") + f" &bull; {pio} " + \
             ("piorou" if pio == 1 else "pioraram")
    if est:
        placar += f" &bull; {est} " + ("estável" if est == 1 else "estáveis")
    livros_pio = "um livro regrediu e exige" if pio == 1 else f"{extenso(pio)} livros regrediram e exigem"
    if r["comparados"] == 0:
        return ("Sem execução no mês atual", "Ainda não há execução no mês atual para os livros do ranking.",
                "Acompanhar a execução dos livros do ranking assim que os dados do mês forem atualizados.")
    if evol > 0 and pio:
        frase = f"Houve melhora geral, mas {livros_pio} atuação dos supervisores."
        rodape = "Melhora parcial não encerra o plano: acompanhar os livros que regrediram e os menores resultados."
    elif evol > 0:
        frase = "Houve melhora geral e nenhum livro regrediu. O foco agora é consolidar a evolução e elevar os menores resultados."
        rodape = "Melhora parcial não encerra o plano: manter o acompanhamento e elevar os menores resultados."
    elif evol < 0 and pio:
        frase = f"A efetividade geral caiu e {livros_pio} atuação imediata dos supervisores."
        rodape = "Queda na efetividade exige plano imediato: atuar nos livros que regrediram e nos menores resultados."
    elif evol < 0:
        frase = "A efetividade geral caiu, mesmo sem livros com regressão individual. Exige atuação dos supervisores."
        rodape = "Queda na efetividade exige plano imediato: acompanhar de perto os menores resultados."
    else:
        frase = "A efetividade geral ficou estável" + (f", mas {livros_pio} atuação dos supervisores." if pio else ".")
        rodape = "Resultado estável não encerra o plano: acompanhar os livros que regrediram e os menores resultados."
    return placar, frase, rodape


def montar_html(r, base, lote, mes_ant, mes_atu):
    pio = sorted([x for x in r["livros"] if x["k"] is not None and x["k"] < 0], key=lambda x: x["k"])
    if pio:
        linhas = "".join(f"<tr><td class=b>{x['livro']}</td><td>{br_pct(x['g'])}</td><td>{br_pct(x['j'])}</td>"
                         f"<td class=neg>{br_pp(x['k'])}</td></tr>" for x in pio)
        p1 = ("<table><colgroup><col width=28%><col width=24%><col width=24%><col width=24%></colgroup>"
              "<thead><tr><th>Livro</th><th>" + mes_ant[0] + "</th><th>" + mes_atu[0] +
              "</th><th>Variação</th></tr></thead><tbody>" + linhas + "</tbody></table>")
    else:
        p1 = "<div class='vazio c'>Nenhum livro piorou no período comparado.</div>"
    menores = sorted([x for x in r["livros"] if x["j"] is not None], key=lambda x: x["j"])[:3]
    p2 = "".join(f"<div>{x['livro']}&nbsp; — &nbsp;{br_pct(x['j'])}&nbsp; — &nbsp;{titulo_nome(x['leit'])}</div>"
                 for x in menores) or "<div>Sem execução no mês atual.</div>"
    placar, frase, rodape = textos(r)
    evol = r["evol"]
    altura = 1052 + 32 * (max(len(pio), 1) - 4) - (0 if pio else 0) - 34 * (3 - max(len(menores), 1))
    html = TEMPLATE.substitute(
        altura=altura, qtd_livros=len(r["livros"]), base=base, lote=lote,
        mes_ant=f"{mes_ant[0]}/{mes_ant[1]}", mes_atu=f"{mes_atu[0]}/{mes_atu[1]}",
        nome_ant=mes_ant[0].lower(), nome_atu=mes_atu[0].lower(), card_ant=mes_ant[0], card_atu=mes_atu[0],
        ef_ant=br_pct(r["ef_ant"]), ef_atu=br_pct(r["ef_atu"]),
        evolucao="—" if evol is None else br_pp(evol, True),
        evo_cls="" if evol is None or round(evol, 2) == 0 else ("pos" if evol > 0 else "neg"),
        comparados=r["comparados"], placar=placar, frase=frase, prioridade1=p1, prioridade2=p2, rodape=rodape)
    return html, altura


# ---------------- renderização ----------------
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


def render(html, destino, altura, nav):
    with tempfile.NamedTemporaryFile("w", suffix=".html", delete=False, encoding="utf-8") as f:
        f.write(html)
        tmp = f.name
    subprocess.run([nav, "--headless=new", "--disable-gpu", "--hide-scrollbars",
                    "--force-device-scale-factor=2", f"--window-size=683,{altura}",
                    "--virtual-time-budget=4000",
                    f"--screenshot={destino}", Path(tmp).as_uri()],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=False)
    os.remove(tmp)


def ler_lista(caminho):
    import csv
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        linhas = list(csv.reader(f, delimiter=";"))
    pares = []
    for ln in linhas[1:]:
        if len(ln) >= 2 and ln[0].strip() and ln[1].strip():
            pares.append((ln[0].strip(), ln[1].strip()))
    return pares


def gerar_um(hist, atual, meses, base_in, lote, volume, saida, nav):
    base = next((b for b in hist["k_base"].unique() if b.lower() == base_in.strip().lower()), base_in.strip())
    r = calcular(hist, atual, base, lote, volume)
    if r is None:
        print(f"  - {base} / lote {lote}: sem livros acima de {volume}, pulei")
        return False
    html, altura = montar_html(r, base, chave_lote(lote), meses[0], meses[1])
    destino = saida / f"ELCOP_Comparativo_{base.replace(' ', '_')}_Lote{chave_lote(lote)}.png"
    render(html, str(destino), altura, nav)
    print(f"  ok {destino.name}  ({meses[0][0]} {br_pct(r['ef_ant'])} -> {meses[1][0]} {br_pct(r['ef_atu'])}, "
          f"{br_pp(r['evol'] or 0, True)}, {r['melhoraram']} melhoraram, {r['pioraram']} pioraram)")
    return True


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--arquivo", default=None, help="xlsx (padrão: o mais recente da pasta)")
    p.add_argument("--base", default=None, help="uma base só; exige --lote")
    p.add_argument("--lote", default=None, help="sem --base: uma imagem por base desse lote na planilha")
    p.add_argument("--lista", default=str(PASTA / "lista.csv"))
    p.add_argument("--volume", type=int, default=70)
    p.add_argument("--saida", default=None, help="pasta de saída (padrão: saida\\DD-MM-AAAA-LoteN)")
    a = p.parse_args()

    if a.lote is None:
        a.lote, leitura = lote_do_dia()
        print(f"Escala: lote {a.lote}, leitura em {leitura.strftime('%d/%m/%Y')}")

    if a.arquivo:
        arq = Path(a.arquivo)
    else:
        xls = [x for x in PASTA.glob("*.xlsx") if not x.name.startswith("~$")]
        if not xls:
            sys.exit("Coloque o arquivo .xlsx nesta pasta.")
        arq = max(xls, key=os.path.getmtime)
    print(f"Lendo {arq.name}...")
    hist, _titulo_hist = carregar_hist(arq)       # Excel lido uma vez só
    atual, _titulo_atual = carregar_atual(arq)
    meses = meses_comparados()
    print(
        f"Vertical: lote {chave_lote(a.lote)}. "
        f"Esquerda {meses[0][0]}/{meses[0][1]} na aba Historico Livros. "
        f"Direita {meses[1][0]}/{meses[1][1]} na aba Base atual."
    )

    if a.base:
        pares = [(a.base, a.lote)]
    elif a.lote is not None:
        alvo = chave_lote(a.lote)
        f = hist[(hist["k_lote"] == alvo) & (hist["exec"] > a.volume)]
        bases = sorted(set(f["k_base"]), key=str.lower)
        if not bases:
            sys.exit(f"Nenhuma base com lote {alvo} e executadas acima de {a.volume}.")
        pares = [(b, alvo) for b in bases]
        print(f"Lote {alvo}: {len(pares)} base(s) na planilha")
    else:
        if not Path(a.lista).exists():
            sys.exit(f"Não achei {a.lista}.")
        pares = ler_lista(a.lista)
        print(f"Modo lote: {len(pares)} linha(s) em {Path(a.lista).name}")
    pasta = date.today().strftime("%d-%m-%Y")
    if a.lote is not None:
        pasta += f"-Lote{chave_lote(a.lote)}"
    saida = Path(a.saida) if a.saida else PASTA / "saida" / pasta
    saida.mkdir(parents=True, exist_ok=True)
    nav = achar_navegador()                 # navegador localizado uma vez só

    ok = 0
    for base, lote in pares:
        try:
            ok += gerar_um(hist, atual, meses, base, lote, a.volume, saida, nav)
        except Exception as e:
            print(f"  ERRO em {base} / lote {lote}: {e}")
    print(f"Pronto! {ok} de {len(pares)} imagem(ns) em: {saida}")


if __name__ == "__main__":
    main()
