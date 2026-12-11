"""
Automação FGTS
--------------
Lê as planilhas de controle de FGTS (ex.: "controle_fgts.xlsx", com uma aba
por ano e um bloco por funcionário), consolida os lançamentos numa base e
aponta pagamentos em duplicidade.

Layout suportado (cabeçalho pode se repetir a cada bloco de funcionário):
    FUNCIONÁRIO | ADMISSÃO | FGTS (competência) | VALOR DEVIDO | DATA DE RECOLHIMENTO

O que faz a cada execução:
1. Lê todos os Excel da pasta ENTRADA (todas as abas, todos os blocos).
2. Sincroniza a base consolidada (base_fgts.xlsx):
   - arquivo sem alteração desde a última execução -> ignorado;
   - arquivo alterado -> insere só os lançamentos NOVOS e remove os que
     foram apagados/corrigidos na planilha de origem.
3. Duplicidade = mesmo funcionário + mesma competência lançado mais de uma vez
   (na mesma aba, em abas diferentes ou em arquivos diferentes).
4. Gera as abas: Base | Duplicidades | Resumo por Funcionário | Arquivos Processados

Uso:  python fgts_automacao.py
      python fgts_automacao.py --entrada "C:/FGTS/entrada" --base "C:/FGTS/base_fgts.xlsx"
Requisitos: pip install pandas openpyxl
"""

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ============================================================================
# CONFIGURAÇÃO
# ============================================================================
PASTA_SCRIPT = Path(__file__).resolve().parent
PASTA_ENTRADA_PADRAO = PASTA_SCRIPT / "entrada"
ARQUIVO_BASE_PADRAO = PASTA_SCRIPT / "base_fgts.xlsx"

# Quando uma linha conta como lançamento:
#   "valor_ou_data" -> tem VALOR DEVIDO ou DATA DE RECOLHIMENTO preenchido
#   "data"          -> só conta se tiver DATA DE RECOLHIMENTO (pagamento efetivado)
CRITERIO_LANCAMENTO = "valor_ou_data"

# Nomes de cabeçalho aceitos (sem acento / minúsculo). A ordem importa:
# campos de cima têm prioridade quando um cabeçalho serviria para dois campos.
SINONIMOS = {
    "matricula": ["matricula", "mat", "registro", "cod funcionario", "codigo funcionario",
                  "id funcionario", "chapa"],
    "cpf": ["cpf", "cpf funcionario", "cpf do funcionario"],
    "nome": ["funcionario", "nome", "nome funcionario", "nome do funcionario",
             "colaborador", "empregado", "trabalhador", "nome completo"],
    "competencia": ["fgts", "competencia", "mes", "mes referencia", "mes de referencia",
                    "referencia", "periodo", "mes ano", "mes/ano", "comp"],
    "valor": ["valor devido", "valor", "valor fgts", "valor pago", "vlr", "valor recolhido",
              "valor do fgts", "valor deposito"],
    "admissao": ["admissao", "data admissao", "data de admissao", "dt admissao"],
    "data_pagamento": ["data de recolhimento", "data recolhimento", "data pagamento",
                       "data de pagamento", "dt pagamento", "dt pgto", "data pgto",
                       "recolhimento", "pagamento", "data"],
}
CAMPOS_OBRIGATORIOS = ["nome", "competencia"]

COLUNAS_BASE = ["Matrícula", "CPF", "Nome", "Admissão", "Competência", "Valor",
                "Data Pagamento", "Arquivo Origem", "Aba", "Linha", "Data Importação"]
COLUNAS_LOG = ["Arquivo", "Hash", "Data Importação", "Lançamentos no Arquivo",
               "Novos Inseridos", "Removidos/Alterados"]

MESES = {"jan": 1, "fev": 2, "mar": 3, "abr": 4, "mai": 5, "jun": 6,
         "jul": 7, "ago": 8, "set": 9, "out": 10, "nov": 11, "dez": 12,
         "feb": 2, "apr": 4, "may": 5, "aug": 8, "sep": 9, "oct": 10, "dec": 12}


# ============================================================================
# Conversões
# ============================================================================

def vazio(v) -> bool:
    try:
        return v is None or bool(pd.isna(v)) or str(v).strip() == ""
    except (TypeError, ValueError):
        return False


def normalizar_texto(txt) -> str:
    if vazio(txt):
        return ""
    txt = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode()
    txt = re.sub(r"[^a-z0-9/ ]", " ", txt.lower())
    return re.sub(r"\s+", " ", txt).strip()


def mapear_colunas(cabecalhos) -> dict:
    """Retorna {campo: índice_coluna} reconhecendo sinônimos."""
    normalizados = [normalizar_texto(c) for c in cabecalhos]
    mapa = {}
    for modo in ("exato", "contem"):
        for campo, sinonimos in SINONIMOS.items():
            if campo in mapa:
                continue
            for i, cab in enumerate(normalizados):
                if not cab or i in mapa.values():
                    continue
                if (modo == "exato" and cab in sinonimos) or (
                        modo == "contem" and any(re.search(rf"\b{re.escape(s)}\b", cab) for s in sinonimos)):
                    mapa[campo] = i
                    break
    return mapa


def eh_cabecalho(valores):
    m = mapear_colunas(valores)
    return m if all(c in m for c in CAMPOS_OBRIGATORIOS) else None


def converter_competencia(valor):
    """Converte vários formatos para 'MM/AAAA' (jan/26, 01/2026, data, 202601...)."""
    if vazio(valor):
        return None
    if isinstance(valor, (datetime, pd.Timestamp)):
        return f"{valor.month:02d}/{valor.year}"
    txt = str(valor).strip().lower()
    if re.fullmatch(r"\d{6}(\.0)?", txt):
        txt = txt[:6]
        if txt[:2] in ("19", "20") and 1 <= int(txt[4:]) <= 12:
            return f"{txt[4:]}/{txt[:4]}"
        if 1 <= int(txt[:2]) <= 12:
            return f"{txt[:2]}/{txt[2:]}"
    m = re.fullmatch(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})", txt)          # dd/mm/aaaa
    if m:
        return f"{int(m.group(2)):02d}/{m.group(3)}"
    m = re.match(r"(\d{4})[/\-.](\d{1,2})", txt)                              # aaaa-mm
    if m:
        return f"{int(m.group(2)):02d}/{m.group(1)}"
    m = re.fullmatch(r"(\d{1,2})[/\-.](\d{2,4})", txt)                        # mm/aaaa
    if m and 1 <= int(m.group(1)) <= 12:
        ano = m.group(2)
        return f"{int(m.group(1)):02d}/{'20' + ano if len(ano) == 2 else ano}"
    m = re.search(r"([a-zç]{3})[a-zç]*\W*(?:de\s*)?(\d{2,4})", txt)           # jan/26
    if m and m.group(1) in MESES:
        ano = m.group(2)
        return f"{MESES[m.group(1)]:02d}/{'20' + ano if len(ano) == 2 else ano}"
    return None


def converter_valor(v):
    if vazio(v):
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    txt = re.sub(r"[^\d,.\-]", "", str(v))
    if "," in txt:
        txt = txt.replace(".", "").replace(",", ".")
    try:
        return round(float(txt), 2)
    except ValueError:
        return None


def converter_data(v):
    if vazio(v):
        return None
    if isinstance(v, (datetime, pd.Timestamp)):
        return pd.Timestamp(v).normalize()
    d = pd.to_datetime(str(v), dayfirst=True, errors="coerce")
    return None if pd.isna(d) else d.normalize()


def so_digitos(v):
    if vazio(v):
        return ""
    txt = str(v).strip()
    if re.fullmatch(r"\d+\.0", txt):
        txt = txt[:-2]
    return re.sub(r"\D", "", txt)


def limpar_nome(v):
    return "" if vazio(v) else re.sub(r"\s+", " ", str(v)).strip().upper()


def hash_arquivo(caminho: Path) -> str:
    return hashlib.sha256(caminho.read_bytes()).hexdigest()


# ============================================================================
# Leitura das planilhas
# ============================================================================

def ler_planilha(caminho: Path):
    """Lê todas as abas; reconhece cada bloco de funcionário pelo cabeçalho repetido."""
    avisos, registros = [], []
    abas = pd.read_excel(caminho, sheet_name=None, header=None, dtype=object)
    for nome_aba, bruto in abas.items():
        bruto = bruto.dropna(how="all")
        ano_aba = re.search(r"(?:19|20)\d{2}", str(nome_aba))
        ano_aba = ano_aba.group(0) if ano_aba else None
        mapa, nome_atual = None, ""
        sem_comp, fora_do_ano, achou_cab = 0, 0, False

        for idx, linha in bruto.iterrows():
            vals = linha.tolist()
            m = eh_cabecalho(vals)
            if m:                       # início de um novo bloco
                mapa, nome_atual, achou_cab = m, "", True
                continue
            if mapa is None:
                continue
            g = lambda campo: vals[mapa[campo]] if campo in mapa else None

            nome = limpar_nome(g("nome")) or nome_atual   # suporta célula mesclada
            if not nome or nome.startswith("TOTAL"):
                continue
            nome_atual = nome

            valor = converter_valor(g("valor"))
            data_pg = converter_data(g("data_pagamento"))
            preenchido = data_pg is not None if CRITERIO_LANCAMENTO == "data" \
                else (valor is not None or data_pg is not None)
            if not preenchido:          # mês ainda sem lançamento
                continue

            comp = converter_competencia(g("competencia"))
            if comp is None:
                sem_comp += 1
                continue
            if ano_aba and comp[3:] != ano_aba:
                fora_do_ano += 1

            registros.append({
                "Matrícula": so_digitos(g("matricula")),
                "CPF": (lambda c: c.zfill(11) if c else "")(so_digitos(g("cpf"))),
                "Nome": nome,
                "Admissão": converter_data(g("admissao")),
                "Competência": comp,
                "Valor": valor,
                "Data Pagamento": data_pg,
                "Aba": str(nome_aba),
                "Linha": int(idx) + 1,
            })

        if not achou_cab and not bruto.empty:
            avisos.append(f"    [aviso] aba '{nome_aba}': cabeçalho (Funcionário + FGTS/Competência) não encontrado — ignorada")
        if sem_comp:
            avisos.append(f"    [aviso] aba '{nome_aba}': {sem_comp} linha(s) com valor/data mas competência inválida — ignoradas")
        if fora_do_ano:
            avisos.append(f"    [atenção] aba '{nome_aba}': {fora_do_ano} lançamento(s) com competência de outro ano")

    return pd.DataFrame(registros, columns=[c for c in COLUNAS_BASE
                                            if c not in ("Arquivo Origem", "Data Importação")]), avisos


# ============================================================================
# Base consolidada
# ============================================================================

def carregar_base(caminho: Path):
    if not caminho.exists():
        return pd.DataFrame(columns=COLUNAS_BASE), pd.DataFrame(columns=COLUNAS_LOG)
    base = pd.read_excel(caminho, sheet_name="Base", dtype={"Matrícula": str, "CPF": str})
    for c in ("Matrícula", "CPF"):
        base[c] = base[c].fillna("").astype(str)
    for c in ("Admissão", "Data Pagamento", "Data Importação"):
        base[c] = pd.to_datetime(base[c], errors="coerce")
    try:
        log = pd.read_excel(caminho, sheet_name="Arquivos Processados", dtype=str)
    except ValueError:
        log = pd.DataFrame(columns=COLUNAS_LOG)
    return base[COLUNAS_BASE], log


def assinatura(df: pd.DataFrame) -> pd.Series:
    """Identifica um lançamento (sem usar o nº da linha, que muda se inserir linhas)."""
    s = (df["Aba"].astype(str) + "|" + df["Nome"].astype(str) + "|" + df["Competência"].astype(str) + "|"
         + df["Valor"].map(lambda v: "" if vazio(v) else f"{float(v):.2f}") + "|"
         + df["Data Pagamento"].map(lambda d: "" if vazio(d) else pd.Timestamp(d).strftime("%Y%m%d")))
    # numera repetições para comparar como multiconjunto
    return s + "#" + s.groupby(s).cumcount().astype(str)


def sincronizar(base, novo, nome_arquivo, agora):
    """Substitui as linhas do arquivo na base, preservando a data de importação das já existentes."""
    antigos = base[base["Arquivo Origem"] == nome_arquivo]
    resto = base[base["Arquivo Origem"] != nome_arquivo]
    novo = novo.copy()
    novo["Arquivo Origem"] = nome_arquivo
    sig_novo, sig_antigo = assinatura(novo), assinatura(antigos)
    datas_antigas = dict(zip(sig_antigo, antigos["Data Importação"]))
    ja_existia = sig_novo.isin(datas_antigas.keys())
    novo["Data Importação"] = [datas_antigas[s] if e else agora for s, e in zip(sig_novo, ja_existia)]
    removidos = int((~sig_antigo.isin(set(sig_novo))).sum())
    return pd.concat([resto, novo[COLUNAS_BASE]], ignore_index=True), int((~ja_existia).sum()), removidos


def chave_funcionario(df: pd.DataFrame) -> pd.Series:
    """CPF > Matrícula > Nome (sem acento/espaços extras)."""
    return df.apply(lambda r: f"CPF:{r['CPF']}" if r["CPF"] else
                    (f"MAT:{r['Matrícula']}" if r["Matrícula"] else f"NOME:{normalizar_texto(r['Nome'])}"),
                    axis=1)


def ordem_comp(serie):
    return serie.map(lambda c: c[3:] + c[:2] if isinstance(c, str) and len(c) == 7 else "")


# ============================================================================
# Duplicidades
# ============================================================================

def analisar_duplicidades(base: pd.DataFrame):
    b = base.copy()
    b["_chave"] = chave_funcionario(b)
    b["_qtd"] = b.groupby(["_chave", "Competência"])["Nome"].transform("size")
    mascara = b["_qtd"] > 1
    dups = b[mascara].copy()

    cols_det = ["Nome", "Matrícula", "CPF", "Competência", "Qtd. Lançamentos",
                "Qtd. Falhas (lançamentos a mais)", "Valor Total", "Valor Pago a Mais",
                "Datas de Recolhimento", "Onde está (aba / linha)", "Arquivos"]
    cols_res = ["Nome", "Matrícula", "CPF", "Qtd. Meses com Duplicidade", "Total de Falhas",
                "Valor Pago a Mais", "Competências Afetadas"]
    if dups.empty:
        return mascara, pd.DataFrame(columns=cols_det), pd.DataFrame(columns=cols_res)

    def fmt_datas(s):
        return ", ".join(d.strftime("%d/%m/%Y") for d in sorted({d for d in s if pd.notna(d)})) or "-"

    dups["_local"] = dups["Aba"].astype(str) + " / L" + dups["Linha"].astype(int).astype(str)
    det = dups.groupby(["_chave", "Competência"]).agg(**{
        "Nome": ("Nome", "first"),
        "Matrícula": ("Matrícula", "first"),
        "CPF": ("CPF", "first"),
        "Qtd. Lançamentos": ("Nome", "size"),
        "Valor Total": ("Valor", "sum"),
        "_vmin": ("Valor", "min"),
        "Datas de Recolhimento": ("Data Pagamento", fmt_datas),
        "Onde está (aba / linha)": ("_local", lambda s: ", ".join(s)),
        "Arquivos": ("Arquivo Origem", lambda s: ", ".join(sorted(set(s)))),
    }).reset_index()
    det["Qtd. Falhas (lançamentos a mais)"] = det["Qtd. Lançamentos"] - 1
    det["Valor Pago a Mais"] = (det["Valor Total"] - det["_vmin"].fillna(0)).round(2)
    det["_ord"] = ordem_comp(det["Competência"])
    det = det.sort_values(["Nome", "_ord"])

    res = det.groupby("_chave").agg(**{
        "Nome": ("Nome", "first"),
        "Matrícula": ("Matrícula", "first"),
        "CPF": ("CPF", "first"),
        "Qtd. Meses com Duplicidade": ("Competência", "size"),
        "Total de Falhas": ("Qtd. Falhas (lançamentos a mais)", "sum"),
        "Valor Pago a Mais": ("Valor Pago a Mais", "sum"),
        "Competências Afetadas": ("Competência", lambda s: ", ".join(s)),
    }).reset_index().sort_values(["Total de Falhas", "Nome"], ascending=[False, True])

    # remove colunas de CPF/Matrícula se a planilha não tem esses dados
    for df in (det, res):
        for c in ("Matrícula", "CPF"):
            if (df[c].astype(str) == "").all():
                df.drop(columns=c, inplace=True)
    return mascara, det[[c for c in cols_det if c in det]], res[[c for c in cols_res if c in res]]


# ============================================================================
# Gravação
# ============================================================================

def formatar(caminho: Path, linhas_dup):
    wb = load_workbook(caminho)
    cab_fill, dup_fill = PatternFill("solid", fgColor="595959"), PatternFill("solid", fgColor="F8CBAD")
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = cab_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        if ws.max_row > 1:
            ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            titulo = str(col[0].value or "")
            larg = max([len(titulo) // 2 + 4] + [len(str(c.value)) for c in col[1:300] if c.value is not None])
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(larg + 2, 10), 60)
            for c in col[1:]:
                if "Valor" in titulo:
                    c.number_format = 'R$ #,##0.00'
                elif titulo.startswith("Data") or titulo == "Admissão":
                    c.number_format = "dd/mm/yyyy"
    for i in linhas_dup:
        for c in wb["Base"][i + 2]:
            c.fill = dup_fill
    wb.save(caminho)


def salvar(caminho, base, log, det, res, mascara):
    with pd.ExcelWriter(caminho, engine="openpyxl") as w:
        base.to_excel(w, sheet_name="Base", index=False)
        det.to_excel(w, sheet_name="Duplicidades", index=False)
        res.to_excel(w, sheet_name="Resumo por Funcionário", index=False)
        log.to_excel(w, sheet_name="Arquivos Processados", index=False)
    formatar(caminho, [i for i, d in enumerate(mascara.tolist()) if d])


# ============================================================================
# Principal
# ============================================================================

def main(argv=None):
    """Executa a verificação. Retorna um resumo (usado pela janela "Verificar FGTS.pyw")."""
    ap = argparse.ArgumentParser(description="Consolida lançamentos de FGTS e verifica duplicidades.")
    ap.add_argument("--entrada", type=Path, default=PASTA_ENTRADA_PADRAO)
    ap.add_argument("--base", type=Path, default=ARQUIVO_BASE_PADRAO)
    args = ap.parse_args(argv)
    args.entrada.mkdir(parents=True, exist_ok=True)
    print(f"Pasta de entrada: {args.entrada}\nBase: {args.base}\n")

    base, log = carregar_base(args.base)
    agora = pd.Timestamp.now().normalize()
    arquivos = sorted(p for p in args.entrada.iterdir()
                      if p.suffix.lower() in (".xlsx", ".xlsm", ".xls")
                      and not p.name.startswith("~$") and p.resolve() != args.base.resolve())
    if not arquivos:
        print("Nenhum Excel na pasta de entrada.")

    total_novos = 0
    for arq in arquivos:
        h = hash_arquivo(arq)
        hist = log[log["Arquivo"] == arq.name]
        if not hist.empty and hist["Hash"].iloc[-1] == h:
            print(f"- {arq.name}: sem alterações desde a última execução")
            continue
        try:
            df, avisos = ler_planilha(arq)
        except Exception as e:
            print(f"- {arq.name}: ERRO ao ler ({e}). Se estiver aberto no Excel, feche e rode de novo.")
            continue
        base, novos, removidos = sincronizar(base, df, arq.name, agora)
        total_novos += novos
        log = pd.concat([log, pd.DataFrame([{
            "Arquivo": arq.name, "Hash": h, "Data Importação": datetime.now().strftime("%d/%m/%Y %H:%M"),
            "Lançamentos no Arquivo": str(len(df)), "Novos Inseridos": str(novos),
            "Removidos/Alterados": str(removidos)}])], ignore_index=True)
        extra = f", {removidos} removido(s)/alterado(s)" if removidos else ""
        print(f"- {arq.name}: {len(df)} lançamento(s) lidos, {novos} novo(s) inserido(s){extra}")
        for a in avisos:
            print(a)

    if base.empty:
        print("\nNenhum lançamento encontrado.")
        return {"novos": total_novos, "total": 0, "falhas": 0, "funcionarios": 0, "base": args.base}

    base["_o"] = ordem_comp(base["Competência"])
    base = base.sort_values(["Nome", "_o", "Data Pagamento"], kind="stable").drop(columns="_o").reset_index(drop=True)
    mascara, det, res = analisar_duplicidades(base)

    try:
        salvar(args.base, base, log, det, res, mascara)
    except PermissionError:
        sys.exit(f"\nERRO: feche o arquivo '{args.base.name}' no Excel e rode novamente.")

    print(f"\nNovos lançamentos nesta execução: {total_novos}  |  Total na base: {len(base)}")
    if det.empty:
        print("Nenhuma duplicidade encontrada.")
    else:
        print(f"\nDUPLICIDADES: {int(det['Qtd. Falhas (lançamentos a mais)'].sum())} falha(s) em "
              f"{len(det)} competência(s) de {len(res)} funcionário(s)\n")
        print(det[["Nome", "Competência", "Qtd. Lançamentos", "Qtd. Falhas (lançamentos a mais)",
                   "Onde está (aba / linha)"]].to_string(index=False))
    print(f"\nRelatório salvo em: {args.base}")
    falhas = 0 if det.empty else int(det["Qtd. Falhas (lançamentos a mais)"].sum())
    return {"novos": total_novos, "total": len(base), "falhas": falhas,
            "funcionarios": len(res), "base": args.base}


if __name__ == "__main__":
    main()
