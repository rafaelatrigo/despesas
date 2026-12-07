"""
Títulos LANÇADOS (contas a pagar em aberto no Sienge) -> planilhas na pasta DESPESAS\\LANCADOS

Entrada: os CSV do "Relatório de Contas a Pagar" do Sienge (Grupo de empresa 1 - GRUPO CAROZZO,
vencimento do dia 1º do mês até 31/12/2050, apropriações financeiras marcadas):
  - "todos":        Autorização = Todos
  - "autorizados":  Autorização = Somente autorizadas (opcional; marca a coluna AUTORIZADO)

Saída (pasta LANCADOS):
  - TITULOS LANCADOS AAAA-MM-DD.xlsx   foto do dia (aba Lancados + aba De-para + aba Regras)
  - HISTORICO TITULOS LANCADOS.xlsx    todas as fotos acumuladas (uma linha por título/parcela/apropriação/dia)
  - csv\\                               cópia dos CSV de cada dia

Regras (colunas visíveis na planilha):
  - CODIGO CONTA: dígitos da conta do plano financeiro da apropriação (2.01.28.10 -> 2012810).
  - GRUPO FECHAMENTO / DRE / TIPO FINANCEIRO: de-para pela CODIGO_PLANO FINANCEIRO da aba Realizado da
    BASE TEMPLATE mais recente (classificação mais usada para aquela conta). Sem histórico -> "SEM CLASSIFICAÇÃO".
  - NO REALIZADO: "S" se a mesma empresa + título + parcela já está na aba Realizado da BASE TEMPLATE.
  - TIPO DOCUMENTO: sigla do documento do título (PRV, NFS, BLT, PCT...).
  - ENTRA NO PAINEL: "S" quando NO REALIZADO = "N" (todos os tipos de documento, inclusive PRV e PCT; --excluir-doc tira algum tipo).

Uso: python lancados.py --csv <todos.csv> [--csv-aut <autorizados.csv>] --despesas <pasta DESPESAS> [--data AAAA-MM-DD]
"""
import argparse, csv, datetime, glob, io, os, re, shutil, sys, collections
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ap = argparse.ArgumentParser()
ap.add_argument("--csv", required=True)
ap.add_argument("--csv-aut")
ap.add_argument("--despesas", required=True)
ap.add_argument("--data")
ap.add_argument("--padrao-budget", default="BASE TEMPLATE BUDGET*.xlsx")
ap.add_argument("--excluir-doc", default="", help="tipos de documento que NAO entram no painel, separados por virgula (padrao: nenhum)")
ap.add_argument("--tipos-doc", default="*", help="tipos de documento que entram no painel, separados por vírgula; * = todos (padrão)")
a = ap.parse_args()
hoje = datetime.date.fromisoformat(a.data) if a.data else datetime.date.today()
TIPOS = {t.strip().upper() for t in a.tipos_doc.split(",") if t.strip()}
TODOS = "*" in TIPOS
EXCLUIR = {t.strip().upper() for t in a.excluir_doc.split(",") if t.strip()}
pasta_out = os.path.join(a.despesas, "LANCADOS"); os.makedirs(os.path.join(pasta_out, "csv"), exist_ok=True)

def ler_texto(p):
    b = open(p, "rb").read()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try: return b.decode(enc)
        except UnicodeDecodeError: pass

def num_br(s):
    s = (s or "").strip().replace(".", "").replace(",", ".")
    try: return float(s)
    except ValueError: return 0.0

def data_br(s):
    try: return datetime.datetime.strptime(s.strip(), "%d/%m/%Y").date()
    except Exception: return None

RE_LANC = re.compile(r"^\s*(\d+)\s*/\s*(\d+)\s*$")
def parse_relatorio(p):
    """Lê o CSV em formato de relatório do Sienge: blocos por Empresa > Data de vencimento > título > Apropriações > Obs."""
    linhas = list(csv.reader(io.StringIO(ler_texto(p)), delimiter=";", quotechar='"'))
    out, emp, venc, cur = [], "", None, None
    for r in linhas:
        if not r: continue
        c0 = (r[0] or "").strip()
        if c0 == "Empresa" and len(r) > 1:
            emp = re.sub(r"^\s*\d+\s*-\s*", "", r[1]).strip(); continue
        if c0 == "Data de vencimento" and len(r) > 1:
            venc = data_br(r[1]); continue
        if c0 == "Apropriações:" and cur is not None:
            cc = r[1].strip() if len(r) > 1 else ""; conta = r[2].strip() if len(r) > 2 else ""
            pct = num_br((r[3] if len(r) > 3 else "100").replace("%", "")) or 100.0
            cur["aprop"].append((cc, conta, pct)); continue
        if c0.startswith("Obs:") and cur is not None:
            cur["obs"] = c0[4:].strip(); continue
        if len(r) >= 10 and RE_LANC.match(r[2] or ""):
            t, pc = RE_LANC.match(r[2]).groups()
            cur = {"empresa": emp, "vencimento": venc, "credor": r[0].strip(), "documento": r[1].strip(),
                   "titulo": t, "parcela": pc, "valor_venc": num_br(r[6]), "acrescimo": num_br(r[7]),
                   "desconto": num_br(r[8]), "total": num_br(r[9]), "aprop": [], "obs": ""}
            out.append(cur)
    return out

titulos = parse_relatorio(a.csv)
if not titulos: sys.exit(f"Nenhum título lido de {a.csv} - confira o CSV")
aut = set()
if a.csv_aut and os.path.exists(a.csv_aut):
    aut = {(x["empresa"], x["titulo"], x["parcela"]) for x in parse_relatorio(a.csv_aut)}

# ---------- BASE TEMPLATE: de-para da conta e chaves do Realizado ----------
budgets = [f for f in glob.glob(os.path.join(a.despesas, a.padrao_budget)) if not os.path.basename(f).startswith("~$")]
if not budgets: sys.exit("BASE TEMPLATE não encontrada na pasta DESPESAS")
f_bud = max(budgets, key=os.path.getmtime)
wb = openpyxl.load_workbook(f_bud, read_only=True, data_only=True)
rows = wb["Realizado"].iter_rows(values_only=True)
cab = [str(c).strip() if c is not None else "" for c in next(rows)]; ix = {c: i for i, c in enumerate(cab)}
cont = collections.defaultdict(collections.Counter); nome_conta = {}; chaves = {}
txt = lambda v: "" if v is None else re.sub(r"\.0$", "", str(v).strip())
for r in rows:
    cod = re.sub(r"\D", "", txt(r[ix["CODIGO_PLANO FINANCEIRO"]]))
    if cod and r[ix["GRUPO FECHAMENTO"]]:
        cont[cod][(txt(r[ix["GRUPO FECHAMENTO"]]), txt(r[ix["DRE"]]), txt(r[ix["TIPO FINANCEIRO"]]))] += 1
        nome_conta[cod] = txt(r[ix["CONTA DO PLANO FINANCEIRO"]])
    t = txt(r[ix["TITULO"]])
    if t:
        k = (txt(r[ix["NOME DA EMPRESA"]]), t, txt(r[ix["PARCELA"]]))
        chaves[k] = "S" if txt(r[ix["CONCILIADO"]]) == "S" or chaves.get(k) == "S" else "N"
wb.close()
depara = {cod: c.most_common(1)[0][0] for cod, c in cont.items()}

# ---------- linhas (uma por apropriação) ----------
COLS = ["DATA EXTRACAO", "EMPRESA", "CREDOR", "DOCUMENTO", "TIPO DOCUMENTO", "TITULO", "PARCELA", "VENCIMENTO", "VALOR TITULO",
        "CENTRO DE CUSTO", "CODIGO CONTA", "CONTA DO PLANO FINANCEIRO", "% APROPRIACAO", "VALOR",
        "GRUPO FECHAMENTO", "DRE", "TIPO FINANCEIRO", "AUTORIZADO", "NO REALIZADO", "CONCILIADO NO REALIZADO",
        "ENTRA NO PAINEL", "OBSERVACAO"]
linhas = []
for x in titulos:
    k = (x["empresa"], x["titulo"], x["parcela"])
    no_real = "S" if k in chaves else "N"
    tdoc = re.split(r"[.\s]", x["documento"].strip())[0].upper() if x["documento"] else ""
    aps = x["aprop"] or [("", "", 100.0)]
    for cc, conta, pct in aps:
        cod = re.sub(r"\D", "", conta.split(" - ")[0]) if conta else ""
        g, dre, tipo = depara.get(cod, ("SEM CLASSIFICAÇÃO", "", ""))
        linhas.append([hoje, x["empresa"], x["credor"], x["documento"], tdoc, x["titulo"], x["parcela"], x["vencimento"],
                       x["total"], cc, cod, conta.split(" - ", 1)[1] if " - " in conta else conta, pct / 100,
                       round(x["total"] * pct / 100, 2), g, dre, tipo, ("S" if k in aut else "N") if a.csv_aut else "",
                       no_real, chaves.get(k, ""), "S" if (no_real == "N" and (TODOS or tdoc in TIPOS) and tdoc not in EXCLUIR) else "N", x["obs"]])

# ---------- planilhas ----------
VERDE = PatternFill("solid", fgColor="04452F"); BR = Font(bold=True, color="FFFFFF")
FMT = {"VENCIMENTO": "dd/mm/yyyy", "DATA EXTRACAO": "dd/mm/yyyy", "VALOR TITULO": "#,##0.00", "VALOR": "#,##0.00", "% APROPRIACAO": "0.00%"}
LARG = {"EMPRESA": 34, "CREDOR": 38, "DOCUMENTO": 16, "CENTRO DE CUSTO": 30, "CONTA DO PLANO FINANCEIRO": 34,
        "GRUPO FECHAMENTO": 30, "DRE": 24, "OBSERVACAO": 60}
def aba(ws, cols, dados):
    ws.append(cols)
    for c in ws[1]: c.fill, c.font = VERDE, BR
    for d in dados: ws.append(d)
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = LARG.get(c, 14)
        if c in FMT:
            for (cel,) in ws.iter_rows(min_row=2, min_col=i, max_col=i): cel.number_format = FMT[c]
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(2, len(dados) + 1)}"

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Lancados"; aba(ws, COLS, linhas)
dp = wb.create_sheet("De-para")
aba(dp, ["CODIGO CONTA", "CONTA DO PLANO FINANCEIRO", "GRUPO FECHAMENTO", "DRE", "TIPO FINANCEIRO", "LANCAMENTOS NA BASE"],
    [[cod, nome_conta.get(cod, ""), *depara[cod], sum(cont[cod].values())] for cod in sorted(depara)])
rg = wb.create_sheet("Regras")
for linha in [["Regras desta planilha"],
              ["Origem", f"Sienge > Relatório de Contas a Pagar (CSV), extraído em {hoje:%d/%m/%Y}: {os.path.basename(a.csv)}"],
              ["Classificação", f"Coluna CODIGO CONTA procurada na aba De-para, montada da aba Realizado de {os.path.basename(f_bud)} (classificação mais usada para a conta)"],
              ["NO REALIZADO", "S quando empresa + título + parcela já existem na aba Realizado da BASE TEMPLATE"],
              ["TIPO DOCUMENTO", "Sigla do documento do título no Sienge (PRV = documento de previsão, NFS, BLT, PCT...)"],
              ["ENTRA NO PAINEL", ("S quando NO REALIZADO = N e TIPO DOCUMENTO diferente de " + (", ".join(sorted(EXCLUIR)) or "-") + " (entram os demais tipos, inclusive PRV = documentos de previsão)" if TODOS else f"S quando TIPO DOCUMENTO = {', '.join(sorted(TIPOS))} e NO REALIZADO = N")],
              ["AUTORIZADO", "S quando o título aparece no mesmo relatório com Autorização = Somente autorizadas"],
              ["VALOR", "VALOR TITULO x % APROPRIACAO (títulos rateados viram uma linha por apropriação)"]]:
    rg.append(linha)
rg["A1"].font = Font(bold=True); rg.column_dimensions["A"].width = 18; rg.column_dimensions["B"].width = 120
foto = os.path.join(pasta_out, f"TITULOS LANCADOS {hoje:%Y-%m-%d}.xlsx"); wb.save(foto)

# histórico: acumula as fotos (substitui o próprio dia se rodar de novo)
hist = os.path.join(pasta_out, "HISTORICO TITULOS LANCADOS.xlsx"); antigos = []
if os.path.exists(hist):
    wh = openpyxl.load_workbook(hist, read_only=True)
    it = wh["Historico"].iter_rows(values_only=True); next(it, None)
    for r in it:
        d = r[0].date() if isinstance(r[0], datetime.datetime) else r[0]
        if d != hoje: antigos.append(list(r))
    wh.close()
wb2 = openpyxl.Workbook(); w2 = wb2.active; w2.title = "Historico"; aba(w2, COLS, antigos + linhas)
tmp = hist + ".tmp.xlsx"; wb2.save(tmp); os.replace(tmp, hist)

for p, suf in ((a.csv, "todos"), (a.csv_aut, "autorizados")):
    dst = os.path.join(pasta_out, "csv", f"contas_a_pagar_{hoje:%Y-%m-%d}_{suf}.csv")
    if p and os.path.exists(p) and os.path.abspath(p) != os.path.abspath(dst): shutil.copyfile(p, dst)

iE, iR, iV, iG = COLS.index("ENTRA NO PAINEL"), COLS.index("NO REALIZADO"), COLS.index("VALOR"), COLS.index("GRUPO FECHAMENTO")
entra = [l for l in linhas if l[iE] == "S"]
print(f"Títulos lidos: {len(titulos)} ({len(linhas)} linhas de apropriação) | já no Realizado: {sum(1 for l in linhas if l[iR]=='S')} linhas"
      f" | entram no painel (PRV: {sum(1 for l in entra if l[4]=='PRV')}): {len(entra)} linhas, R$ {sum(l[iV] for l in entra):,.2f}"
      f" | sem classificação (entre os que entram): {sum(1 for l in entra if l[iG]=='SEM CLASSIFICAÇÃO')}"
      f" | autorizados: {len(aut)}")
print(f"OK: {foto}\n    {hist}")
