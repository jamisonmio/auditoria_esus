# agente_auditoria.py – Auditoria de Visitas Domiciliares (e-SUS APS/PEC)
import re
from pathlib import Path

import pandas as pd
from sqlalchemy import create_engine
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ===================== CONFIGURAÇÃO =====================
DB_USER = "auditor_ro"
DB_PASS = "troque_esta_senha"
DB_HOST = "localhost"
DB_PORT = "5433"
DB_NAME = "esus"

SAIDA = Path(r"C:\auditoria_esus\relatorios")

LIMITE_RECUSA = 20     # % de recusas aceitável
LIMITE_GPS = 0.20      # fração de visitas sem GPS aceitável
LIMITE_DUPLIC = 5      # nº de duplicidades aceitável
LIMITE_CRITICO = 15    # % de visitas com problema = Crítico
LIMITE_ATENCAO = 5     # % de visitas com problema = Atenção
MASCARAR_DOC = False   # True = esconde parte do CPF/CNS (para apresentações)

# Nomes possíveis das colunas na view vw_audit_visitas (o primeiro encontrado é usado)
CAND_DATA = ["dt_visita", "dt_ficha", "dt_atendimento", "dt_registro", "data_visita", "dt"]
CAND_CIDADAO = ["nu_cpf_cidadao", "nu_cns_cidadao", "nu_cpf", "nu_cns", "cpf", "cns"]
CAND_MICRO = ["nu_micro_area", "nu_microarea", "microarea", "micro_area"]
# ========================================================

ENGINE = create_engine(
    f"postgresql+psycopg2://{DB_USER}:{DB_PASS}@{DB_HOST}:{DB_PORT}/{DB_NAME}")
SAIDA.mkdir(parents=True, exist_ok=True)

LEGENDA = {
    "e_cidadao":   ("Erro",   "Visita sem identificação do cidadão"),
    "e_microarea": ("Erro",   "Microárea não informada"),
    "e_cbo":       ("Erro",   "Ocupação (CBO) incompatível com visita domiciliar"),
    "e_motivo":    ("Erro",   "Motivo da visita não informado"),
    "e_desfecho":  ("Erro",   "Desfecho da visita não informado"),
    "a_gps":       ("Alerta", "Visita sem localização GPS"),
    "a_fa":        ("Alerta", "Visita fora da área/microárea do ACS"),
    "a_domingo":   ("Alerta", "Visita registrada em domingo"),
    "a_duplicada": ("Alerta", "Possível visita duplicada"),
}

COMO_CORRIGIR = {
    "e_cidadao":   "Abrir a ficha de visita e informar o CPF ou CNS do cidadão",
    "e_microarea": "Abrir a ficha e preencher o campo Microárea",
    "e_cbo":       "Verificar a lotação do profissional no PEC (CBO deve ser de ACS/ACE)",
    "e_motivo":    "Abrir a ficha e marcar pelo menos um Motivo da visita",
    "e_desfecho":  "Abrir a ficha e preencher o campo Desfecho (realizada, recusada ou ausente)",
    "a_gps":       "Ativar a localização do tablet/celular antes de registrar as próximas visitas",
    "a_fa":        "Confirmar se o domicílio pertence à microárea do ACS ou atualizar o cadastro",
    "a_domingo":   "Confirmar com o ACS se a visita aconteceu mesmo no domingo",
    "a_duplicada": "Conferir se a visita foi lançada duas vezes e excluir a repetida",
}

AZUL = PatternFill("solid", fgColor="1F4E78")
SALMAO = PatternFill("solid", fgColor="F8CBAD")
AMARELO = PatternFill("solid", fgColor="FFE699")
VERDE = PatternFill("solid", fgColor="C6EFCE")


def flags(df):
    """Colunas de erro (e_) e alerta (a_)."""
    return [c for c in df.columns if c.startswith(("e_", "a_"))]


def num(df, cols):
    """Converte colunas para número (vazio/texto vira 0)."""
    for c in cols:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)
    return df


def v(r, col):
    """Valor numérico seguro de uma linha."""
    try:
        x = r[col] if col in r.index else 0
        return 0 if pd.isna(x) else int(round(float(x)))
    except (TypeError, ValueError):
        return 0


def nome_arquivo(txt):
    """Remove caracteres inválidos para nome de arquivo no Windows."""
    return re.sub(r'[\\/:*?"<>|]', "", str(txt)).strip().replace(" ", "_")


def achar(df, candidatos, rotulo):
    """Retorna o primeiro nome de coluna existente; avisa se nenhum existir."""
    for c in candidatos:
        if c in df.columns:
            return c
    print(f"⚠ Coluna de {rotulo} não encontrada. Colunas disponíveis: {list(df.columns)}")
    return None


def mascarar(doc):
    """Formata CPF/CNS. Mascara só se MASCARAR_DOC = True."""
    if doc is None or pd.isna(doc):
        return "Não informado"
    d = re.sub(r"\D", "", str(doc).split(".")[0])
    if not d:
        return "Não informado"
    if not MASCARAR_DOC:
        if len(d) == 11:
            return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
        return d
    if len(d) == 11:
        return f"***.{d[3:6]}.{d[6:9]}-**"
    return "*" * (len(d) - 4) + d[-4:]

def formatar(ws, df, destacar=True):
    """Cabeçalho azul, filtro, largura e destaque de erros/alertas."""
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = AZUL
        cell.alignment = Alignment(horizontal="center")
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "B2"

    for i, col in enumerate(df.columns, start=1):
        tam = max([len(str(col))] + [len(str(x)) for x in df[col].head(200)])
        ws.column_dimensions[get_column_letter(i)].width = min(tam + 3, 60)
        if not destacar:
            continue
        if col.startswith(("e_", "a_")):
            fill, lim = (SALMAO if col.startswith("e_") else AMARELO), 0
        elif col == "pct_recusa":
            fill, lim = AMARELO, LIMITE_RECUSA
        else:
            continue
        for row in range(2, len(df) + 2):
            c = ws.cell(row=row, column=i)
            try:
                if c.value is not None and float(c.value) > lim:
                    c.fill = fill
            except (TypeError, ValueError):
                pass


def gerar_resumo(caminho, equipe, df_cons, df_pend):
    """Cria a aba 'Resumo' (1ª aba) em linguagem simples."""
    total_geral = int(df_cons["total"].sum())
    n_prob = int(df_cons["visitas_c_problema"].sum())
    pct_geral = round(100 * n_prob / total_geral, 1) if total_geral else 0

    def q(n, sing, plur):
        return f"{n} {sing if n == 1 else plur}"

    linhas = []
    for _, r in df_cons.iterrows():
        total = v(r, "total")
        n_pend = v(r, "visitas_c_problema")
        pct = round(100 * n_pend / total, 1) if total else 0
        recusa = float(r["pct_recusa"]) if "pct_recusa" in r.index and pd.notna(r["pct_recusa"]) else 0

        p = []
        if v(r, "e_cbo"):
            p.append(q(v(r, "e_cbo"), "visita com ocupação (CBO) errada – não conta para produção",
                                      "visitas com ocupação (CBO) errada – não contam para produção"))
        if v(r, "e_microarea"):
            p.append(q(v(r, "e_microarea"), "visita sem microárea informada", "visitas sem microárea informada"))
        if v(r, "e_cidadao"):
            p.append(q(v(r, "e_cidadao"), "visita sem identificar o cidadão", "visitas sem identificar o cidadão"))
        if v(r, "e_motivo"):
            p.append(q(v(r, "e_motivo"), "visita sem motivo", "visitas sem motivo"))
        if v(r, "e_desfecho"):
            p.append(q(v(r, "e_desfecho"), "visita sem desfecho", "visitas sem desfecho"))
        if v(r, "a_duplicada") > LIMITE_DUPLIC:
            p.append(q(v(r, "a_duplicada"), "visita repetida (possível duplicidade)",
                                            "visitas repetidas (possível duplicidade)"))
        if total and v(r, "a_gps") > total * LIMITE_GPS:
            p.append(q(v(r, "a_gps"), "visita sem localização GPS", "visitas sem localização GPS"))
        if recusa > LIMITE_RECUSA:
            p.append(f"{recusa:.1f}".replace(".", ",") + f"% de recusas – acima do esperado ({LIMITE_RECUSA}%)")

        if pct > LIMITE_CRITICO or v(r, "e_cbo"):
            sit, fill = "🔴 Crítico", SALMAO
        elif pct > LIMITE_ATENCAO or p:
            sit, fill = "🟡 Atenção", AMARELO
        else:
            sit, fill = "🟢 OK", VERDE
        linhas.append(([r["no_profissional"], sit, total, round(pct / 100, 3),
                        "; ".join(p) or "Nenhuma correção necessária"], fill))

    wb = load_workbook(caminho)
    if "Resumo" in wb.sheetnames:
        del wb["Resumo"]
    ws = wb.create_sheet("Resumo", 0)

    ws["A1"] = f"Auditoria de Visitas Domiciliares – {equipe}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"Foram analisadas {total_geral} visitas. {n_prob} "
                f"({str(pct_geral).replace('.', ',')}%) têm algum erro de registro e precisam ser corrigidas. "
                f"Veja a aba 'Detalhes' para a lista de cada visita.")

    ws.append([])
    ws.append(["Profissional", "Situação", "Visitas", "% com problema", "O que corrigir"])
    for c in ws[4]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = AZUL

    for valores, fill in linhas:
        ws.append(valores)
        for c in ws[ws.max_row]:
            c.fill = fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=ws.max_row, column=4).number_format = "0.0%"

    for col, w in zip("ABCDE", [32, 14, 10, 16, 90]):
        ws.column_dimensions[col].width = w
    wb.save(caminho)


def gerar_detalhes(caminho, df_pend):
    """Cria a aba 'Detalhes' (2ª aba): uma linha por problema de cada visita."""
    c_data = achar(df_pend, CAND_DATA, "data")
    c_cid = achar(df_pend, CAND_CIDADAO, "cidadão")
    c_micro = achar(df_pend, CAND_MICRO, "microárea")
    fv = flags(df_pend)

    linhas = []
    for _, r in df_pend.iterrows():
        data = pd.to_datetime(r[c_data], errors="coerce") if c_data else pd.NaT
        data = None if pd.isna(data) else data.date()
        cid = mascarar(r[c_cid]) if c_cid else "—"
        micro = r[c_micro] if c_micro and pd.notna(r[c_micro]) and str(r[c_micro]).strip() else "Não informada"
        for c in fv:
            if r[c] > 0:
                tipo, desc = LEGENDA.get(c, ("", c))
                linhas.append([r["no_profissional"], data, cid, micro, tipo, desc,
                               COMO_CORRIGIR.get(c, "")])

    cols = ["Profissional", "Data da visita", "Cidadão (CPF/CNS)", "Microárea",
            "Tipo", "Problema", "Como corrigir no PEC"]
    det = pd.DataFrame(linhas, columns=cols)
    if not det.empty:
        det["_ord"] = det["Tipo"].map({"Erro": 0, "Alerta": 1})
        det = det.sort_values(["Profissional", "_ord", "Data da visita"],
                              na_position="last").drop(columns="_ord")

    wb = load_workbook(caminho)
    if "Detalhes" in wb.sheetnames:
        del wb["Detalhes"]
    ws = wb.create_sheet("Detalhes", 1)
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = AZUL
        c.alignment = Alignment(horizontal="center")

    if det.empty:
        ws.append(["Nenhuma visita com problema nesta equipe."])
    for valores in det.itertuples(index=False):
        ws.append(list(valores))
        fill = SALMAO if valores[4] == "Erro" else AMARELO
        for c in ws[ws.max_row]:
            c.fill = fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=ws.max_row, column=2).number_format = "DD/MM/YYYY"

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "B2"
    for col, w in zip("ABCDEFG", [32, 14, 20, 12, 9, 45, 70]):
        ws.column_dimensions[col].width = w

    wb.active = 0
    for s in wb.worksheets:
        s.sheet_view.tabSelected = (s.title == "Resumo")
    wb.save(caminho)


def main():
    resumo = pd.read_sql(
        "SELECT * FROM audit_sint.vw_audit_resumo_mensal "
        "ORDER BY no_equipe, no_profissional, nu_ano, nu_mes", ENGINE)
    visitas = pd.read_sql("SELECT * FROM audit_sint.vw_audit_visitas", ENGINE)

    fv = flags(visitas)
    visitas = num(visitas, fv)
    pend = visitas[visitas[fv].sum(axis=1) > 0].copy()
    pend["problemas"] = pend[fv].apply(
        lambda r: "; ".join(LEGENDA.get(c, ("", c))[1] for c in fv if r[c] > 0), axis=1)

    fr = flags(resumo)
    resumo = num(resumo, fr + ["total"])
    leg = pd.DataFrame([(k, t, d) for k, (t, d) in LEGENDA.items()],
                       columns=["coluna", "tipo", "descrição"])

    agg = {"total": "sum", **{c: "sum" for c in fr}}
    if "pct_recusa" in resumo:
        agg["pct_recusa"] = "max"

    for equipe, r_eq in resumo.groupby("no_equipe"):
        p_eq = pend[pend["no_equipe"] == equipe] if "no_equipe" in pend else pend

        consol = r_eq.groupby("no_profissional").agg(agg).reset_index()
        consol["total_erros"] = consol[[c for c in fr if c.startswith("e_")]].sum(axis=1)

        # Conta cada visita UMA vez, e só se tiver pelo menos um ERRO (alertas não entram)
        fe = [c for c in fv if c.startswith("e_")]
        com_erro = p_eq[p_eq[fe].sum(axis=1) > 0] if fe else p_eq.iloc[0:0]
        n_pend = com_erro.groupby("no_profissional").size()

        consol["visitas_c_problema"] = consol["no_profissional"].map(n_pend).fillna(0).astype(int)
        consol["pct_erro"] = (consol["visitas_c_problema"] /
                              consol["total"].replace(0, pd.NA) * 100).astype(float).round(1).fillna(0)
        consol = consol.sort_values("pct_erro", ascending=False)

        arq = SAIDA / f"auditoria_{nome_arquivo(equipe)}.xlsx"
        try:
            with pd.ExcelWriter(arq, engine="openpyxl") as xw:
                for nome, df, dest in [("Consolidado", consol, True), ("Mensal", r_eq, True),
                                       ("Pendencias", p_eq, True), ("Legenda", leg, False)]:
                    df.to_excel(xw, sheet_name=nome, index=False)
                    formatar(xw.sheets[nome], df, dest)
            gerar_resumo(arq, equipe, consol, p_eq)
            gerar_detalhes(arq, p_eq)
        except PermissionError:
            print(f"✖ {arq} está aberto no Excel. Feche e rode de novo.")
            continue
        print(f"✔ {arq}  ({len(p_eq)} pendências)")


if __name__ == "__main__":
    main()
