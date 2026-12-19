"""Limpeza e relatório de planilha de clientes/vendas.

Lê um CSV "bagunçado" (espaços extras, duplicados, valores em texto,
datas em formatos mistos), limpa os dados e gera um relatório em Excel
(aba de dados limpos + aba de resumo por categoria) ou em CSV
(arquivo de dados limpos + arquivo ``<nome>_resumo.csv``).

Uso:
    python limpeza_planilha.py dados_exemplo.csv relatorio.xlsx
    python limpeza_planilha.py dados_exemplo.csv relatorio.csv
    python limpeza_planilha.py --help
"""

import argparse
import logging
import re
import sys
from pathlib import Path

import pandas as pd

logger = logging.getLogger(__name__)


class ErroPlanilha(Exception):
    """Erro de entrada/processamento da planilha (mensagem amigável)."""


def _converter_valor(valor) -> float | None:
    """Converte um valor em texto para ``float`` (``None`` se inválido).

    Aceita o formato brasileiro (``"R$ 1.234,56"`` -> ``1234.56``),
    o formato com ponto decimal (``"1234.56"`` -> ``1234.56``) e
    números já numéricos. Sem vírgula, um agrupamento de milhar puro
    como ``"1.234"`` também é entendido como ``1234.0``.
    """
    if valor is None:
        return None
    if isinstance(valor, (int, float)):
        return None if pd.isna(valor) else float(valor)

    texto = (
        str(valor)
        .replace("R$", "")
        .replace("\xa0", "")
        .replace(" ", "")
        .strip()
    )
    if not texto or texto.lower() in {"nan", "none", "-"}:
        return None
    if "," in texto:
        # Formato brasileiro: ponto é milhar, vírgula é decimal.
        texto = texto.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3})+", texto):
        # Sem vírgula e só agrupamentos de milhar: "1.234" -> 1234.
        texto = texto.replace(".", "")
    # Caso contrário o ponto já é o separador decimal: "1234.56".
    try:
        return float(texto)
    except ValueError:
        return None


def limpar(df: pd.DataFrame) -> pd.DataFrame:
    """Padroniza e limpa o DataFrame bruto lido do CSV."""
    df = df.copy()
    # Nomes de colunas padronizados
    df.columns = [str(c).strip().lower() for c in df.columns]
    # Remove linhas totalmente vazias
    df = df.dropna(how="all")
    # Texto sem espaços nas bordas (antes de deduplicar)
    for col in df.select_dtypes(include="object"):
        df[col] = df[col].astype(str).str.strip().replace({"nan": None, "": None})
    df = df.drop_duplicates()
    # Valor: "R$ 1.234,56" ou "1234.56" -> 1234.56
    if "valor" in df.columns:
        df["valor"] = pd.to_numeric(
            df["valor"].apply(_converter_valor), errors="coerce"
        )
    # Data em formatos mistos -> datetime
    if "data" in df.columns:
        df["data"] = pd.to_datetime(
            df["data"], errors="coerce", dayfirst=True, format="mixed"
        )
    # Sem cliente ou sem valor não entra no relatório
    df = df.dropna(subset=[c for c in ("cliente", "valor") if c in df.columns])
    return df.sort_values("data") if "data" in df.columns else df


def resumir(df: pd.DataFrame) -> pd.DataFrame:
    """Resumo por categoria: quantidade, total e média de ``valor``.

    Sem as colunas ``categoria``/``valor`` (ou sem linhas), devolve um
    DataFrame vazio já com as colunas do resumo.
    """
    colunas = ["categoria", "quantidade", "total", "media"]
    if df.empty or not {"categoria", "valor"}.issubset(df.columns):
        return pd.DataFrame(columns=colunas)
    return (
        df.groupby("categoria")["valor"]
        .agg(quantidade="count", total="sum", media="mean")
        .round(2)
        .reset_index()
    )


def _ler_entrada(entrada: Path) -> pd.DataFrame:
    if not entrada.is_file():
        raise ErroPlanilha(f"Arquivo de entrada não encontrado: {entrada}")
    if entrada.stat().st_size == 0:
        raise ErroPlanilha(f"Arquivo de entrada vazio: {entrada}")
    try:
        bruto = pd.read_csv(entrada, sep=None, engine="python", dtype=str)
    except pd.errors.EmptyDataError as exc:
        raise ErroPlanilha(f"Arquivo de entrada vazio: {entrada}") from exc
    except (pd.errors.ParserError, UnicodeDecodeError) as exc:
        raise ErroPlanilha(f"Não foi possível ler o CSV {entrada}: {exc}") from exc
    if bruto.empty:
        raise ErroPlanilha(f"Arquivo sem linhas de dados: {entrada}")
    logger.debug("Lidas %d linhas de %s", len(bruto), entrada)
    logger.debug("Colunas encontradas: %s", list(bruto.columns))
    return bruto


def gerar_relatorio(
    entrada: str | Path,
    saida: str | Path,
    formato: str | None = None,
) -> dict:
    """Limpa ``entrada`` e grava o relatório em ``saida``.

    ``formato`` é ``"xlsx"`` ou ``"csv"``; se omitido, é inferido da
    extensão de ``saida`` (``.csv`` gera CSV, qualquer outra gera XLSX).
    No formato CSV, o resumo vai para ``<nome>_resumo.csv`` ao lado da
    saída. Devolve ``{"lidas": int, "relatorio": int, "saida": str}``.
    Levanta :class:`ErroPlanilha` se a entrada não existir, estiver
    vazia ou não tiver nenhuma linha válida após a limpeza.
    """
    entrada = Path(entrada)
    saida = Path(saida)
    if formato is None:
        formato = "csv" if saida.suffix.lower() == ".csv" else "xlsx"
    if formato not in {"xlsx", "csv"}:
        raise ErroPlanilha(f"Formato não suportado: {formato!r} (use xlsx ou csv)")

    bruto = _ler_entrada(entrada)
    limpo = limpar(bruto)
    if limpo.empty:
        raise ErroPlanilha(
            "Nenhuma linha válida após a limpeza "
            f"(lidas {len(bruto)}; confira cliente/valor em {entrada})"
        )
    resumo = resumir(limpo)
    logger.debug(
        "Formato %s: %d linhas no relatório, %d categorias no resumo",
        formato,
        len(limpo),
        len(resumo),
    )

    try:
        if formato == "csv":
            limpo.to_csv(saida, index=False)
            caminho_resumo = saida.with_name(f"{saida.stem}_resumo.csv")
            resumo.to_csv(caminho_resumo, index=False)
            print(f"Resumo salvo em: {caminho_resumo}")
        else:
            with pd.ExcelWriter(saida, engine="openpyxl") as writer:
                limpo.to_excel(writer, sheet_name="dados_limpos", index=False)
                resumo.to_excel(writer, sheet_name="resumo", index=False)
    except OSError as exc:
        raise ErroPlanilha(f"Não foi possível gravar {saida}: {exc}") from exc

    print(f"Linhas lidas: {len(bruto)} | Linhas no relatório: {len(limpo)}")
    print(f"Relatório salvo em: {saida}")
    return {"lidas": len(bruto), "relatorio": len(limpo), "saida": str(saida)}


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="limpeza_planilha.py",
        description=(
            "Limpa um CSV bagunçado (espaços extras, duplicados, valores "
            "em texto, datas mistas) e gera um relatório em Excel ou CSV "
            "com dados limpos e resumo por categoria."
        ),
        epilog=(
            "Exemplos:\n"
            "  python limpeza_planilha.py dados_exemplo.csv relatorio.xlsx\n"
            "  python limpeza_planilha.py dados_exemplo.csv relatorio.csv\n"
            "  python limpeza_planilha.py -v dados.csv saida.xlsx"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "entrada",
        nargs="?",
        default="dados_exemplo.csv",
        help="CSV de entrada (padrão: dados_exemplo.csv)",
    )
    parser.add_argument(
        "saida",
        nargs="?",
        default="relatorio.xlsx",
        help="arquivo de saída (padrão: relatorio.xlsx)",
    )
    parser.add_argument(
        "--formato",
        choices=["xlsx", "csv"],
        default=None,
        help=(
            "formato da saída (padrão: inferido da extensão de SAIDA; "
            "csv também gera <nome>_resumo.csv)"
        ),
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="mostra mensagens de diagnóstico (logging em DEBUG)",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    """Ponto de entrada da CLI. Devolve 0 em sucesso e 1 em erro."""
    args = _parser().parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.WARNING,
        format="%(levelname)s %(name)s: %(message)s",
    )
    try:
        gerar_relatorio(args.entrada, args.saida, formato=args.formato)
    except ErroPlanilha as exc:
        print(f"Erro: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
