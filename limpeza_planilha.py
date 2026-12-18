"""Limpeza e relatório de planilha de clientes/vendas.

Lê um CSV "bagunçado" (espaços extras, duplicados, valores em texto,
datas em formatos mistos), limpa os dados e gera um relatório em Excel
com uma aba de dados limpos e uma aba de resumo por categoria.

Uso:
    python limpeza_planilha.py dados_exemplo.csv relatorio.xlsx
"""

import sys

import pandas as pd


def limpar(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    # Nomes de colunas padronizados
    df.columns = [c.strip().lower() for c in df.columns]
    # Remove linhas totalmente vazias
    df = df.dropna(how="all")
    # Texto sem espaços nas bordas (antes de deduplicar)
    for col in df.select_dtypes(include="object"):
        df[col] = df[col].astype(str).str.strip().replace({"nan": None, "": None})
    df = df.drop_duplicates()
    # Valor: "R$ 1.234,56" -> 1234.56
    if "valor" in df.columns:
        df["valor"] = (
            df["valor"]
            .astype(str)
            .str.replace("R$", "", regex=False)
            .str.replace(".", "", regex=False)
            .str.replace(",", ".", regex=False)
            .str.strip()
        )
        df["valor"] = pd.to_numeric(df["valor"], errors="coerce")
    # Data em formatos mistos -> datetime
    if "data" in df.columns:
        df["data"] = pd.to_datetime(
            df["data"], errors="coerce", dayfirst=True, format="mixed"
        )
    # Sem cliente ou sem valor não entra no relatório
    df = df.dropna(subset=[c for c in ("cliente", "valor") if c in df.columns])
    return df.sort_values("data") if "data" in df.columns else df


def gerar_relatorio(entrada: str, saida: str) -> None:
    bruto = pd.read_csv(entrada, sep=None, engine="python", dtype=str)
    limpo = limpar(bruto)

    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        limpo.to_excel(writer, sheet_name="dados_limpos", index=False)
        if "categoria" in limpo.columns and "valor" in limpo.columns:
            resumo = (
                limpo.groupby("categoria")["valor"]
                .agg(quantidade="count", total="sum", media="mean")
                .round(2)
                .reset_index()
            )
            resumo.to_excel(writer, sheet_name="resumo", index=False)

    print(f"Linhas lidas: {len(bruto)} | Linhas no relatório: {len(limpo)}")
    print(f"Relatório salvo em: {saida}")


if __name__ == "__main__":
    entrada = sys.argv[1] if len(sys.argv) > 1 else "dados_exemplo.csv"
    saida = sys.argv[2] if len(sys.argv) > 2 else "relatorio.xlsx"
    gerar_relatorio(entrada, saida)
