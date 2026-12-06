import glob, os, re, sys
import pandas as pd

INICIO = pd.Timestamp(sys.argv[1] if len(sys.argv) > 1 else "2026-09-01")
FIM = pd.Timestamp(sys.argv[2] if len(sys.argv) > 2 else "2026-11-30")
CODIGO = re.compile(r"^[ae]_[a-z_]+$")  # ex.: e_cbo_nao_acs_ace, a_fora_area

arquivos = glob.glob("relatorios/**/*.xlsx", recursive=True)
if not arquivos:
    sys.exit("Nenhum Excel encontrado em relatorios/")

# Valida os relatórios gerados na última execução (um por equipe)
ultimo = max(os.path.getmtime(a) for a in arquivos)
recentes = [a for a in arquivos if ultimo - os.path.getmtime(a) < 300]

erros = 0
for arquivo in sorted(recentes):
    print(f"\n===== {arquivo}")
    for aba, df in pd.read_excel(arquivo, sheet_name=None).items():
        print(f"--- Aba: {aba} ({len(df)} linhas)")

        # Teste A: datas fora do período
        for col in df.columns:
            if "data" in str(col).lower() or str(col).lower().startswith("dt_"):
                datas = pd.to_datetime(df[col], errors="coerce").dropna()
                fora = datas[(datas < INICIO) | (datas > FIM + pd.Timedelta(days=1))]
                if len(fora):
                    erros += 1
                    print(f"  [ERRO] {len(fora)} datas fora do período em '{col}' "
                          f"(ex.: {fora.iloc[0].date()})")

        # Teste B: códigos de regra sem tradução (só nas abas para leitura)
        if aba in ("Resumo", "Detalhes"):
            for col in df.columns:
                crus = df[col].astype(str).str.strip()
                crus = crus[crus.str.match(CODIGO)]
                if len(crus):
                    erros += 1
                    print(f"  [ERRO] Códigos sem tradução em '{col}': {sorted(set(crus))}")

        # Teste C: mensagem genérica "com o ACS"
        for col in df.columns:
            if "corrigir" in str(col).lower():
                gen = df[df[col].astype(str).str.contains("com o ACS", na=False)]
                if len(gen):
                    print(f"  [CONFERIR] {len(gen)} linhas com 'com o ACS' em '{col}'")

print("\nRESULTADO:", "APROVADO" if erros == 0 else f"{erros} problema(s)")
