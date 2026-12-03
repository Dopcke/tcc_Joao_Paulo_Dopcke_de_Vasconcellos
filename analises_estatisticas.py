#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Análises estatísticas do TCC "LLMs e aprendizado de POO" (João Vasconcellos, Ibmec, 2026).

Reproduz todos os números estatísticos citados nos capítulos 3 e 4 do TCC
(versão com a análise estatística simplificada).

ENTRADAS (planilhas da pasta 02-Estudo):
  1) Notas_Recorrecao_Estudo.xlsx                 -> notas, AP1, autoavaliações, tempos
  2) Respostas — Exercício Patinete (Etapa 1).xlsx -> turma, carimbo de hora, código
                                                     entregue e perfil (formulário inicial)

USO:
  pip install openpyxl scipy numpy
  python analises_estatisticas.py \
      --recorrecao "Notas_Recorrecao_Estudo.xlsx" \
      --etapa1 "Respostas — Exercício Patinete (Etapa 1).xlsx" \
      --saida relatorio_estatistico.md          (opcional; sem ela, só imprime na tela)

TÉCNICAS USADAS (as mesmas descritas na Seção "Análise dos dados" do TCC):
  - Estatística descritiva: média, desvio-padrão, mediana, mínimo e máximo.
  - Mann-Whitney (U), bilateral: compara os dois grupos sem exigir distribuição normal.
  - d de Cohen (Grupo A menos Grupo B, desvio-padrão combinado): tamanho da diferença.
  - Correlação de Spearman (rho): calibração (autoavaliação x nota) e AP1 x nota da Etapa 2.
  - Poder estatístico: menor efeito detectável com 80% de poder (n = 9 e n = 11).
  - Nível de significância: alfa = 0,05.

REGRAS DE ANÁLISE:
  - B07 é excluído de tudo (não consentiu com o uso dos dados).
  - A08 declarou ajuda fora das regras: a nota da Etapa 2 é comparada com e sem ele.
  - Tempo da Etapa 1 = carimbo de envio do formulário menos o início da atividade:
    11h00 (turma da manhã) e 14h50 (turma da tarde).
  - Tempo da Etapa 2 vem da planilha de recorreção (início 11h00 manhã e 17h00 tarde).
"""

import argparse
import datetime as dt
import sys
import unicodedata

import numpy as np
import openpyxl
from scipy import stats
from scipy.optimize import brentq

INICIO_E1 = {"manha": dt.time(11, 0), "tarde": dt.time(14, 50)}
EXCLUIDOS = {"B07"}
ALUNO_AJUDA = "A08"
ALFA = 0.05

# Tipos de pedido feitos à IA (classificação qualitativa das conversas, Seção 4.6)
TIPOS_PEDIDO = {
    "Geração integral": ["B03", "B08", "B10", "B11"],
    "Geração modular": ["B04", "B05", "B12"],
    "Depuração/validação": ["B01", "B06", "B09"],
}

saida = []


def out(txt=""):
    print(txt)
    saida.append(txt)


def norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return " ".join(s.lower().split())


def num(x):
    if x is None or x == "":
        return None
    return float(x)


def fmt(x, casas=2):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "-"
    return f"{x:.{casas}f}".replace(".", ",")


def fmt_p(p):
    return "< 0,001" if p < 0.001 else "= " + fmt(p, 3)


# ----------------------------------------------------------------------------
# Leitura dos dados
# ----------------------------------------------------------------------------
def ler_recorrecao(caminho):
    ws = openpyxl.load_workbook(caminho, data_only=True)["Notas recorreção"]
    linhas = list(ws.iter_rows(values_only=True))
    cab = linhas[0]
    return [dict(zip(cab, l)) for l in linhas[1:] if l[0]]


def ler_etapa1(caminho):
    ws = openpyxl.load_workbook(caminho, data_only=True)["Form Responses 1"]
    linhas = list(ws.iter_rows(values_only=True))
    cab = linhas[0]
    return [dict(zip(cab, l)) for l in linhas[1:] if l[0]]


def col(d, inicio):
    """Pega a coluna do formulário cujo título começa com `inicio`."""
    for k in d:
        if k and str(k).startswith(inicio):
            return d[k]
    raise KeyError(inicio)


def casar_etapa1(alunos, form):
    """Associa cada aluno da recorreção à sua resposta da Etapa 1, pelo nome."""
    por_nome = {norm(f["Nome completo"]): f for f in form}
    for a in alunos:
        n = norm(a["Nome"])
        f = por_nome.get(n)
        if f is None:  # nome digitado de forma diferente: casa pelo 1º e último nome
            partes = n.split()
            cand = [v for k, v in por_nome.items() if partes[0] in k and partes[-1] in k]
            f = cand[0] if len(cand) == 1 else None
        if f is None:
            sys.exit(f"ERRO: não encontrei {a['Código']} ({a['Nome']}) no formulário da Etapa 1.")
        a["_form1"] = f
        turno = "manha" if "manh" in norm(f["Turma"]) else "tarde"
        carimbo = f["Timestamp"]
        inicio = dt.datetime.combine(carimbo.date(), INICIO_E1[turno])
        a["tempo_e1"] = (carimbo - inicio).total_seconds() / 60
        a["turno"] = turno


def loc(codigo):
    """Linhas não vazias de um trecho de código."""
    if not codigo:
        return 0
    return sum(1 for l in str(codigo).splitlines() if l.strip())


# ----------------------------------------------------------------------------
# Funções estatísticas
# ----------------------------------------------------------------------------
def descr(v):
    v = np.array(v, dtype=float)
    return dict(n=len(v), media=v.mean(), dp=v.std(ddof=1) if len(v) > 1 else np.nan,
                mediana=np.median(v), min=v.min(), max=v.max())


def cohen_d(a, b):
    a, b = np.array(a, float), np.array(b, float)
    na, nb = len(a), len(b)
    sp = np.sqrt(((na - 1) * a.var(ddof=1) + (nb - 1) * b.var(ddof=1)) / (na + nb - 2))
    return (a.mean() - b.mean()) / sp


def comparar(titulo, a, b, unidade="", casas=2):
    """Tabela descritiva + Mann-Whitney + d de Cohen (Grupo A x Grupo B)."""
    da, db = descr(a), descr(b)
    u = stats.mannwhitneyu(a, b, alternative="two-sided")
    d = cohen_d(a, b)
    out(f"\n### {titulo}")
    out("| Grupo | n | Média ± DP | Mediana | Mín – Máx |")
    out("|---|---|---|---|---|")
    for nome, x in (("A – Sem IA", da), ("B – Com IA", db)):
        out(f"| {nome} | {x['n']} | {fmt(x['media'], casas)} ± {fmt(x['dp'], casas)}{unidade} | "
            f"{fmt(x['mediana'], casas)} | {fmt(x['min'], casas)} – {fmt(x['max'], casas)} |")
    out(f"Mann-Whitney: U = {fmt(u.statistic, 1)}; p {fmt_p(u.pvalue)}  |  d de Cohen = {fmt(d)}")
    return u, d


def spearman(titulo, x, y):
    r = stats.spearmanr(x, y)
    out(f"{titulo}: rho = {fmt(r.statistic)}; p {fmt_p(r.pvalue)} (n = {len(x)})")
    return r


def poder_t(d, n1, n2, alfa=ALFA):
    """Poder do teste t bilateral para duas amostras independentes."""
    gl = n1 + n2 - 2
    ncp = d * np.sqrt(n1 * n2 / (n1 + n2))
    tc = stats.t.ppf(1 - alfa / 2, gl)
    return (1 - stats.nct.cdf(tc, gl, ncp)) + stats.nct.cdf(-tc, gl, ncp)


# ----------------------------------------------------------------------------
# Análises (na ordem do Capítulo 4)
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--recorrecao", required=True)
    ap.add_argument("--etapa1", required=True)
    ap.add_argument("--saida")
    args = ap.parse_args()

    todos = ler_recorrecao(args.recorrecao)
    alunos = [a for a in todos if a["Código"] not in EXCLUIDOS]
    casar_etapa1(alunos, ler_etapa1(args.etapa1))

    A = [a for a in alunos if a["Grupo"] == "A"]
    B = [a for a in alunos if a["Grupo"] == "B"]
    # nota da Etapa 2 em 0 a 10, calculada a partir dos pontos (0 a 16) para evitar arredondamento
    nota = lambda a: None if num(a["QLC (0–16)"]) is None else num(a["QLC (0–16)"]) / 16 * 10
    E2 = [a for a in alunos if nota(a) is not None]          # presentes na Etapa 2
    A2 = [a for a in E2 if a["Grupo"] == "A"]
    B2 = [a for a in E2 if a["Grupo"] == "B"]

    out("# Relatório estatístico – TCC João Vasconcellos")
    out(f"Gerado em {dt.date.today():%d/%m/%Y}. Excluídos: {', '.join(sorted(EXCLUIDOS))}.")

    # --- 4.1 Amostra -------------------------------------------------------
    out("\n## 4.1 Amostra e perfil")
    out(f"Etapa 1: {len(A)} no Grupo A e {len(B)} no Grupo B.")
    out(f"Etapa 2: {len(A2)} no Grupo A e {len(B2)} no Grupo B. "
        f"Ausentes: {', '.join(a['Código'] for a in alunos if nota(a) is None)}.")
    out(f"AP1 média entre os presentes na Etapa 2: Grupo A = {fmt(np.mean([num(a['AP1']) for a in A2]))}; "
        f"Grupo B = {fmt(np.mean([num(a['AP1']) for a in B2]))}.")
    out("AP1 dos ausentes: " + ", ".join(f"{a['Código']} = {fmt(num(a['AP1']))}"
                                         for a in alunos if nota(a) is None))

    perguntas = [("Quantas vezes", "Frequência na disciplina"),
                 ("Antes desta disciplina", "Experiência prévia com OO"),
                 ("Fora da aula", "Uso habitual de IA")]
    for prefixo, rotulo in perguntas:
        out(f"\n**{rotulo}**")
        cats = sorted({str(col(a["_form1"], prefixo)) for a in alunos})
        for c in cats:
            na = sum(str(col(a["_form1"], prefixo)) == c for a in A)
            nb = sum(str(col(a["_form1"], prefixo)) == c for a in B)
            out(f"- {c}: A = {na} ({fmt(100 * na / len(A), 1)}%); B = {nb} ({fmt(100 * nb / len(B), 1)}%)")
    seg = lambda g: [num(col(a["_form1"], "Antes de começar")) for a in g]
    comparar("Segurança prévia (1 a 5)", seg(A), seg(B))

    # --- 4.2 Etapa 1 ---------------------------------------------------------
    out("\n## 4.2 Etapa 1")
    out("\n### Taxa de conclusão (autodeclarada)")
    for nome, g in (("A", A), ("B", B)):
        cont = {k: sum(a["Terminou (autodecl.)"] == k for a in g) for k in ("Sim", "Parcialmente", "Não")}
        out(f"- Grupo {nome}: " + "; ".join(f"{k} = {v} ({fmt(100 * v / len(g), 1)}%)" for k, v in cont.items()))

    out("\n### Linhas de código não vazias (apenas descritivo)")
    out("| Classe | Grupo A (média ± DP) | Grupo B (média ± DP) | Diferença |")
    out("|---|---|---|---|")
    classes = [("Patinete", "Código da classe Patinete"), ("Usuario", "Código da classe Usuario"),
               ("Main", "Código da classe Main")]
    for a in alunos:
        a["_loc"] = {c: loc(col(a["_form1"], p)) for c, p in classes}
        a["_loc"]["Total"] = sum(a["_loc"].values())
    for c in ["Patinete", "Usuario", "Main", "Total"]:
        la = [a["_loc"][c] for a in A]
        lb = [a["_loc"][c] for a in B]
        out(f"| {c} | {fmt(np.mean(la), 1)} ± {fmt(np.std(la, ddof=1), 1)} | "
            f"{fmt(np.mean(lb), 1)} ± {fmt(np.std(lb, ddof=1), 1)} | {fmt(np.mean(lb) - np.mean(la), 1)} |")
    dif_t = [a["Código"] for a in alunos if abs(num(a["Tempo E1 (min)"]) - a["tempo_e1"]) > 0.11]
    if dif_t:
        out(f"Atenção: Tempo E1 da planilha difere do calculado pelos carimbos para: {', '.join(dif_t)}")
    dif = [a["Código"] for a in alunos if num(a["LOC total"]) != a["_loc"]["Total"]]
    if dif:
        out(f"Atenção: LOC total da planilha difere da contagem do formulário para: {', '.join(dif)}")

    comparar("Tempo de resolução na Etapa 1 (min)",
             [a["tempo_e1"] for a in A], [a["tempo_e1"] for a in B], casas=1)
    comparar("Nota do código-fonte (0 a 5)",
             [num(a["Nota código (0–5)"]) for a in A], [num(a["Nota código (0–5)"]) for a in B])

    # --- 4.3 Etapa 2 ---------------------------------------------------------
    out("\n## 4.3 Etapa 2")
    comparar("Tempo de preenchimento da Etapa 2 (min)",
             [num(a["Tempo E2 (min)"]) for a in A2], [num(a["Tempo E2 (min)"]) for a in B2], casas=1)
    comparar("Nota da Etapa 2 (QLC, 0 a 10) – resultado principal",
             [nota(a) for a in A2], [nota(a) for a in B2])
    comparar(f"Nota da Etapa 2 sem o aluno {ALUNO_AJUDA} (robustez)",
             [nota(a) for a in A2 if a["Código"] != ALUNO_AJUDA], [nota(a) for a in B2])
    out("")
    spearman("AP1 x nota da Etapa 2 (todos os presentes)",
             [num(a["AP1"]) for a in E2], [nota(a) for a in E2])

    out("\n### Nota média por questão (0 a 2)")
    out("| Questão | Grupo A | Grupo B | Diferença (B − A) |")
    out("|---|---|---|---|")
    for q in [f"Q{i}" for i in range(1, 9)] + ["QLC (0–16)"]:
        ma = np.mean([num(a[q]) for a in A2])
        mb = np.mean([num(a[q]) for a in B2])
        out(f"| {q} | {fmt(ma)} | {fmt(mb)} | {fmt(mb - ma)} |")

    # --- 4.4 Escrever x explicar --------------------------------------------
    out("\n## 4.4 Escrever x explicar o código")
    out("\n### Quadrantes (alta produtividade = terminou integralmente; alta compreensão = nota ≥ 5)")
    quad = {(True, True): "Q1 Domínio real", (True, False): "Q2 Conhecimento frágil",
            (False, True): "Q3 Gargalo de implementação", (False, False): "Q4 Dificuldade geral"}
    for chave, nome in quad.items():
        membros = [f"{a['Código']} ({fmt(nota(a))})" for a in E2
                   if (a["Terminou (autodecl.)"] == "Sim", nota(a) >= 5) == chave]
        out(f"- {nome}: {', '.join(membros) or '-'}")
    out("\n### Código (nota × 2) e explicação na mesma escala (0 a 10)")
    for nome, g, g2 in (("A", A, A2), ("B", B, B2)):
        cod = [2 * num(a["Nota código (0–5)"]) for a in g]
        exp_ = [nota(a) for a in g2]
        out(f"- Grupo {nome}: código {fmt(np.mean(cod))} ± {fmt(np.std(cod, ddof=1))} (n = {len(cod)}); "
            f"explicação {fmt(np.mean(exp_))} ± {fmt(np.std(exp_, ddof=1))} (n = {len(exp_)}); "
            f"diferença {fmt(np.mean(cod) - np.mean(exp_))}")

    # --- 4.5 Autoavaliação --------------------------------------------------
    out("\n## 4.5 Autoavaliação e desempenho real (presentes nas duas etapas)")
    likert10 = lambda x: (x - 1) / 4 * 10
    for nome, g in (("A", A2), ("B", B2)):
        e1 = [num(a["Auto E1 (1–5)"]) for a in g]
        e2 = [num(a["Auto E2 (1–5)"]) for a in g]
        nt = [nota(a) for a in g]
        out(f"\n**Grupo {nome}** (n = {len(g)})")
        out(f"- Autoavaliação E1: {fmt(np.mean(e1))} ± {fmt(np.std(e1, ddof=1))}")
        out(f"- Autoavaliação E2: {fmt(np.mean(e2))} ± {fmt(np.std(e2, ddof=1))} "
            f"(queda de {fmt(np.mean(e1) - np.mean(e2))} ponto)")
        out(f"- Autoavaliação E2 normalizada (0 a 10): {fmt(np.mean([likert10(x) for x in e2]))}; "
            f"nota real: {fmt(np.mean(nt))} ± {fmt(np.std(nt, ddof=1))}")
        spearman("- Autoavaliação E2 x nota real", e2, nt)

    # --- 4.6 Formas de uso (somente descritivo) -----------------------------
    out("\n## 4.6 Formas de uso da IA no Grupo B (somente descritivo, sem teste)")
    out("| Subgrupo | n | AP1 | LOC | Tempo E1 | Tempo E2 | Auto E2 | Nota E2 |")
    out("|---|---|---|---|---|---|---|---|")
    m = lambda g, f: f"{fmt(np.mean([f(a) for a in g]), 2)}" + (
        f" ± {fmt(np.std([f(a) for a in g], ddof=1), 2)}" if len(g) > 1 else "")
    for sg, rot in (("B1", "B1 Complementação"), ("B2", "B2 Substituição"), ("NC", "Não classificado")):
        g = [a for a in B if a["Subgrupo"] == sg]
        out(f"| {rot} | {len(g)} | {fmt(np.mean([num(a['AP1']) for a in g]))} | "
            f"{m(g, lambda a: a['_loc']['Total'])} | {m(g, lambda a: a['tempo_e1'])} | "
            f"{m(g, lambda a: num(a['Tempo E2 (min)']))} | {m(g, lambda a: num(a['Auto E2 (1–5)']))} | "
            f"{m(g, nota)} |")
    b2nc = [a for a in B if a["Subgrupo"] in ("B2", "NC")]
    out(f"Nota E2 do B2 incluindo o não classificado: {fmt(np.mean([nota(a) for a in b2nc]))}")
    out("\n**Tipos de pedido**")
    por_cod = {a["Código"]: a for a in B}
    for tipo, cods in TIPOS_PEDIDO.items():
        g = [por_cod[c] for c in cods]
        out(f"- {tipo} ({', '.join(cods)}): nota E2 média {fmt(np.mean([nota(a) for a in g]))}; "
            f"AP1 média {fmt(np.mean([num(a['AP1']) for a in g]))}")

    # --- Poder estatístico --------------------------------------------------
    n1, n2 = len(A2), len(B2)
    d_min = brentq(lambda d: poder_t(d, n1, n2) - 0.80, 0.01, 3)
    out("\n## Poder estatístico (Etapa 2)")
    out(f"Com n = {n1} e n = {n2}: poder para d = 0,5 = {fmt(100 * poder_t(0.5, n1, n2), 0)}%; "
        f"menor efeito detectável com 80% de poder: d ≈ {fmt(d_min)}.")

    if args.saida:
        with open(args.saida, "w", encoding="utf-8") as f:
            f.write("\n".join(saida) + "\n")
        print(f"\nRelatório salvo em {args.saida}")


if __name__ == "__main__":
    main()
