# ==============================================================================
#  POSITLY — RELATÓRIO MENSAL AUTOMÁTICO DE RUNS (VSCode / terminal local)
# ==============================================================================
#  O que este script faz, em TODOS os CSVs de uma vez:
#    1. Abre uma janela para você selecionar os arquivos (Ctrl + clique).
#    2. Pede a faixa de datas no formato  mm/dd/aaaa - mm/dd/aaaa
#       -> valida a coluna "Published at (utc)" e ALERTA no terminal toda linha
#          fora da faixa (a linha CONTINUA sendo contada — é auditoria).
#    3. Projects Created ............. total de linhas da coluna "Status"
#    4. Runs Published ............... linhas com Status != "Draft"
#    5. Unique Users Publishing Runs   usuários únicos (coluna "User") com
#       Status != "Draft", contados DENTRO de cada arquivo e SOMADOS.
#
#  O resultado final é a SOMA de todos os arquivos — sem trabalho manual.
#
#  Como usar no VSCode:
#      pip install pandas
#      python positly_report.py
#  (ou abra o arquivo e tecle F5 / clique em "Run Python File")
# ==============================================================================

import builtins
import os
import re
import sys
import unicodedata
from datetime import datetime, time

import pandas as pd


# --------------------------------------------------------------- CONSOLE ---
def _configurar_console():
    """O terminal do Windows costuma ser cp1252 e estoura em '✓', '⚠', '→'.
    Primeiro tenta ligar o UTF-8; se ainda assim não der, devolve uma tabela
    para trocar os símbolos por equivalentes ASCII."""
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleOutputCP(65001)
        except Exception:                                 # noqa: BLE001
            pass
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:                                 # noqa: BLE001
            pass
    try:
        "✓ ⚠ ✗ → • 📄 —".encode(sys.stdout.encoding or "utf-8")
        return None
    except (UnicodeEncodeError, LookupError):
        return str.maketrans({"✓": "OK", "⚠": "!", "✗": "X", "→": "->",
                              "•": "-", "📄": ">>", "—": "-", "–": "-"})


_TRADUCAO = _configurar_console()


def print(*args, **kwargs):                # noqa: A001 — console sem UTF-8
    if _TRADUCAO is not None:
        args = [str(a).translate(_TRADUCAO) for a in args]
    builtins.print(*args, **kwargs)


# ------------------------------------------------------------------ CONFIG ---
STATUS_EXCLUIDO = "draft"        # status que NÃO entra em "Runs Published"
COL_STATUS      = "status"
COL_DATA        = "published at (utc)"
COL_USER        = "user"
MAX_ALERTAS     = 50             # nº de alertas exibidos no terminal
LARGURA         = 78             # (a lista COMPLETA vai para alertas_datas.csv)
PASTA_SAIDA     = os.path.dirname(os.path.abspath(__file__))
# ------------------------------------------------------------------------------


# ============================== UTILITÁRIOS ===================================
def titulo(texto, char="="):
    print("\n" + char * LARGURA)
    print(texto)
    print(char * LARGURA)


def normalizar_cabecalho(nome):
    """'  Published At (UTC) ' -> 'published at (utc)' (tolera BOM/acentos)."""
    if nome is None:
        return ""
    nome = unicodedata.normalize("NFKC", str(nome))
    nome = nome.replace("﻿", "").replace("\xa0", " ")
    return re.sub(r"\s+", " ", nome).strip().lower()


def achar_coluna(df, alvo, alternativas=()):
    """Localiza a coluna real a partir do nome normalizado.
    Os exports do Positly variam de schema entre si, então a busca é tolerante:
    match exato -> match por 'começa com' -> match por 'contém'."""
    mapa = {normalizar_cabecalho(c): c for c in df.columns}
    for candidato in (alvo,) + tuple(alternativas):
        if candidato in mapa:
            return mapa[candidato]
    for chave, original in mapa.items():                 # ex.: "published at"
        if chave.startswith(alvo) or alvo.startswith(chave):
            return original
    for chave, original in mapa.items():
        if alvo.split(" (")[0] in chave:
            return original
    return None


def ler_csv(caminho):
    """Lê o CSV tentando os encodings mais comuns de export."""
    ultimo_erro = None
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return pd.read_csv(caminho, encoding=enc, dtype=str,
                               keep_default_na=False, na_values=[""])
        except Exception as e:                            # noqa: BLE001
            ultimo_erro = e
    raise RuntimeError(f"não foi possível ler o arquivo: {ultimo_erro}")


def parse_data(valor):
    """'2025-12-24 09:38:29 UTC' -> Timestamp. Retorna None se não parsear."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return None
    texto = str(valor).strip()
    if not texto:
        return None
    texto = re.sub(r"\s*(UTC|GMT|Z)\s*$", "", texto, flags=re.IGNORECASE).strip()
    ts = pd.to_datetime(texto, errors="coerce")
    if pd.isna(ts):
        ts = pd.to_datetime(texto, errors="coerce", dayfirst=False,
                            format="mixed")
    if pd.isna(ts):
        return None
    return ts.tz_localize(None) if ts.tzinfo is not None else ts


# =============================== PASSO 1 ======================================
def selecionar_arquivos():
    """Abre a janela do Windows para escolher vários CSVs (Ctrl + clique).
    Se não houver ambiente gráfico, cai para a digitação dos caminhos."""
    titulo("PASSO 1 — ANEXAR OS ARQUIVOS CSV")
    print("Abrindo a janela de seleção... Selecione TODOS os CSVs de uma vez")
    print("(Ctrl + clique para marcar vários).")

    caminhos = []
    try:
        import tkinter as tk
        from tkinter import filedialog

        raiz = tk.Tk()
        raiz.withdraw()
        raiz.attributes("-topmost", True)                 # janela vem pra frente
        caminhos = list(filedialog.askopenfilenames(
            parent=raiz,
            title="Selecione os CSVs do Positly (Ctrl + clique para vários)",
            filetypes=[("Arquivos CSV", "*.csv"), ("Todos os arquivos", "*.*")],
        ))
        raiz.destroy()
    except Exception as e:                                # noqa: BLE001
        print(f"\n⚠  Não foi possível abrir a janela de seleção ({e}).")
        caminhos = digitar_caminhos()

    if not caminhos:
        print("\n⚠  Nenhum arquivo selecionado. Vou pedir os caminhos "
              "manualmente (ou tecle Enter vazio para sair).")
        caminhos = digitar_caminhos()

    csvs, ignorados, inexistentes = [], [], []
    for c in caminhos:
        c = os.path.abspath(c)
        if not os.path.isfile(c):
            inexistentes.append(c)
        elif not c.lower().endswith(".csv"):
            ignorados.append(c)
        elif c not in csvs:
            csvs.append(c)

    for c in inexistentes:
        print(f"⚠  Arquivo não encontrado, ignorado: {c}")
    for c in ignorados:
        print(f"⚠  Não é .csv, ignorado: {os.path.basename(c)}")

    if not csvs:
        print("\n⚠  Nenhum arquivo .csv foi anexado. Rode o script de novo.")
        sys.exit(1)

    print(f"\n✓ {len(csvs)} arquivo(s) CSV recebido(s):")
    for c in csvs:
        print(f"   • {os.path.basename(c)}")
    return sorted(csvs, key=lambda p: os.path.basename(p).lower())


def digitar_caminhos():
    """Fallback: arrastar os arquivos para o terminal ou colar os caminhos."""
    print("\nArraste os CSVs para dentro do terminal (ou cole os caminhos),")
    print("um por linha. Linha vazia = terminei.")
    caminhos = []
    while True:
        linha = input("> ").strip()
        if not linha:
            break
        # o Windows envolve caminhos com espaço em aspas ao arrastar
        for parte in re.findall(r'"([^"]+)"|(\S+)', linha):
            alvo = parte[0] or parte[1]
            if alvo:
                caminhos.append(alvo)
    return caminhos


# =============================== PASSO 2 ======================================
def pedir_faixa_de_datas():
    """Lê 'mm/dd/aaaa - mm/dd/aaaa' e devolve (inicio 00:00:00, fim 23:59:59)."""
    titulo("PASSO 2 — PERÍODO ANALISADO")
    print("Informe a faixa de datas no formato:  mm/dd/aaaa - mm/dd/aaaa")
    print("Exemplo: 12/01/2026 - 12/31/2026")
    while True:
        bruto = input("\nPeríodo: ").strip()
        partes = [p for p in re.split(r"\s*(?:-|—|–|até|a)\s*", bruto) if p]
        if len(partes) != 2:
            print("  ⚠  Formato inválido. Use: mm/dd/aaaa - mm/dd/aaaa")
            continue
        try:
            d1 = datetime.strptime(partes[0].strip(), "%m/%d/%Y")
            d2 = datetime.strptime(partes[1].strip(), "%m/%d/%Y")
        except ValueError:
            print("  ⚠  Data inválida. Use mês/dia/ano, ex.: 12/01/2025")
            continue
        if d2 < d1:
            print("  ⚠  A data final é anterior à inicial. Tente de novo.")
            continue
        inicio = pd.Timestamp(datetime.combine(d1.date(), time.min))
        fim = pd.Timestamp(datetime.combine(d2.date(), time.max))
        print(f"\n  ✓ Período aceito: {inicio:%m/%d/%Y} 00:00:00  →  "
              f"{fim:%m/%d/%Y} 23:59:59 (UTC)")
        return inicio, fim


# ============================ PROCESSAMENTO ===================================
def processar_arquivo(caminho, inicio, fim):
    """Executa os passos 3, 4 e 5 em UM arquivo e devolve o resumo + alertas."""
    nome = os.path.basename(caminho)
    df = ler_csv(caminho)

    # remove linhas 100% vazias (o export costuma trazer linha final em branco)
    df = df.dropna(how="all").reset_index(drop=True)

    c_status = achar_coluna(df, COL_STATUS)
    c_data = achar_coluna(df, COL_DATA, ("published at",))
    c_user = achar_coluna(df, COL_USER, ("user email", "email"))

    faltando = [n for n, c in (("Status", c_status),
                               ("Published at (utc)", c_data),
                               ("User", c_user)) if c is None]
    if faltando:
        return {"arquivo": nome, "erro": "coluna(s) ausente(s): "
                + ", ".join(faltando)}, []

    # ---- linhas válidas: precisam ter Status preenchido ---------------------
    status = df[c_status].fillna("").astype(str).str.strip()
    validas = status != ""
    dados = df.loc[validas].copy()
    status = status.loc[validas]

    # ---- PASSO 3: Projects Created -----------------------------------------
    projects_created = int(len(dados))

    # ---- PASSO 4: Runs Published (tudo, exceto "Draft") --------------------
    nao_draft = status.str.lower() != STATUS_EXCLUIDO
    runs_published = int(nao_draft.sum())

    # ---- PASSO 5: usuários únicos que publicaram (não-Draft) ---------------
    usuarios = (dados.loc[nao_draft, c_user]
                .fillna("").astype(str).str.strip().str.lower())
    usuarios = usuarios[usuarios != ""]
    unicos = sorted(set(usuarios))

    # ---- PASSO 2: validação das datas (alerta, sem remover linhas) ---------
    alertas = []
    for idx, valor in dados[c_data].items():
        ts = parse_data(valor)
        linha_csv = idx + 2                    # +1 header, +1 base 1
        if ts is None:
            bruto = "" if pd.isna(valor) else str(valor).strip()
            alertas.append((nome, linha_csv, bruto or "(vazio)",
                            "data ausente ou ilegível"))
        elif ts < inicio or ts > fim:
            alertas.append((nome, linha_csv, f"{ts:%m/%d/%Y %H:%M:%S}",
                            "fora do período informado"))

    resumo = {
        "arquivo": nome,
        "erro": None,
        "projects_created": projects_created,
        "runs_published": runs_published,
        "unique_users": len(unicos),
        "usuarios": unicos,
        "drafts": projects_created - runs_published,
    }
    return resumo, alertas


# ================================ RELATÓRIO ===================================
def imprimir_relatorio(resumos, alertas, inicio, fim):
    ok = [r for r in resumos if not r["erro"]]
    falhos = [r for r in resumos if r["erro"]]

    # ------------------------------- alertas de data ------------------------
    titulo("VALIDAÇÃO DE DATAS — coluna 'Published at (utc)'")
    if not alertas:
        print(f"✓ Todas as linhas estão dentro de {inicio:%m/%d/%Y} a "
              f"{fim:%m/%d/%Y}. Nenhum problema encontrado.")
    else:
        print(f"⚠  {len(alertas)} linha(s) com data fora do período "
              f"({inicio:%m/%d/%Y} a {fim:%m/%d/%Y}) ou inválida.")
        print("   (Conforme combinado, essas linhas CONTINUAM sendo contadas "
              "nos totais.)\n")
        print(f"   {'ARQUIVO':<34} {'LINHA':>6}  {'DATA':<21} MOTIVO")
        print("   " + "-" * (LARGURA - 3))
        for arq, linha, data, motivo in alertas[:MAX_ALERTAS]:
            nome = arq if len(arq) <= 34 else arq[:31] + "..."
            print(f"   {nome:<34} {linha:>6}  {data:<21} {motivo}")
        destino = os.path.join(PASTA_SAIDA, "alertas_datas.csv")
        if len(alertas) > MAX_ALERTAS:
            print(f"\n   ... e mais {len(alertas) - MAX_ALERTAS} linha(s) não "
                  f"exibida(s) aqui.")
        pd.DataFrame(alertas, columns=["Arquivo", "Linha no CSV",
                                       "Published at", "Motivo"]) \
          .to_csv(destino, index=False, encoding="utf-8-sig")
        print(f"\n   Lista COMPLETA ({len(alertas)}) salva em: {destino}")

    # ------------------------------- por arquivo ----------------------------
    titulo("RESULTADO POR ARQUIVO")
    print(f"{'ARQUIVO':<38}{'Projects':>10}{'Runs':>8}{'Unique':>8}")
    print(f"{'':<38}{'Created':>10}{'Publ.':>8}{'Users':>8}")
    print("-" * LARGURA)
    for r in ok:
        nome = r["arquivo"] if len(r["arquivo"]) <= 38 else r["arquivo"][:35] + "..."
        print(f"{nome:<38}{r['projects_created']:>10}"
              f"{r['runs_published']:>8}{r['unique_users']:>8}")
    for r in falhos:
        nome = r["arquivo"] if len(r["arquivo"]) <= 38 else r["arquivo"][:35] + "..."
        print(f"{nome:<38}  ✗ {r['erro']}")

    # ------------------------------- totais ---------------------------------
    total_projects = sum(r["projects_created"] for r in ok)
    total_runs = sum(r["runs_published"] for r in ok)
    total_drafts = sum(r["drafts"] for r in ok)
    # soma simples: únicos de cada planilha somados
    total_users = sum(r["unique_users"] for r in ok)
    usuarios_distintos = len({u for r in ok for u in r["usuarios"]})

    titulo("RESULTADO FINAL (SOMA DE TODOS OS ARQUIVOS)")
    print(f"Arquivos processados ........... {len(ok)}"
          + (f"  ({len(falhos)} com erro)" if falhos else ""))
    print(f"Período ........................ {inicio:%m/%d/%Y} a {fim:%m/%d/%Y}\n")
    print(f"  Projects Created:              {total_projects}")
    print(f"  Runs Published:                {total_runs}")
    print(f"  Unique Users Publishing Runs:  {total_users}")
    print("\n" + "-" * LARGURA)
    print(f"(informativo) Drafts excluídos de Runs Published: {total_drafts}")
    print(f"(informativo) Usuários distintos sem duplicar entre arquivos: "
          f"{usuarios_distintos}")
    if total_users != usuarios_distintos:
        print(f"(informativo) {total_users - usuarios_distintos} usuário(s) "
              f"publicaram em mais de um arquivo e contam mais de uma vez "
              f"na soma acima.")
    print("=" * LARGURA)

    return pd.DataFrame(
        [{"Arquivo": r["arquivo"],
          "Projects Created": r["projects_created"],
          "Runs Published": r["runs_published"],
          "Unique Users Publishing Runs": r["unique_users"]} for r in ok]
        + [{"Arquivo": "TOTAL",
            "Projects Created": total_projects,
            "Runs Published": total_runs,
            "Unique Users Publishing Runs": total_users}]
    )


# ================================== MAIN ======================================
def main():
    titulo("POSITLY — RELATÓRIO MENSAL DE RUNS", "#")

    caminhos = selecionar_arquivos()
    inicio, fim = pedir_faixa_de_datas()

    titulo("PASSO 3 — PROCESSANDO TODOS OS ARQUIVOS")
    resumos, alertas = [], []
    for caminho in caminhos:
        try:
            resumo, alertas_arq = processar_arquivo(caminho, inicio, fim)
        except Exception as e:                              # noqa: BLE001
            resumo, alertas_arq = {"arquivo": os.path.basename(caminho),
                                   "erro": str(e)}, []
        resumos.append(resumo)
        alertas.extend(alertas_arq)
        print(f"  {'✗' if resumo['erro'] else '✓'} {resumo['arquivo']}")

    tabela = imprimir_relatorio(resumos, alertas, inicio, fim)

    saida = os.path.join(PASTA_SAIDA, "relatorio_positly.csv")
    tabela.to_csv(saida, index=False, encoding="utf-8-sig")
    print(f"\n📄 Resumo salvo em: {saida}")
    return tabela


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nInterrompido pelo usuário.")
