"""
Copia as suspeitas novas da planilha de carga para a planilha de histórico.

- Lê a aba "Suspeita" da planilha de carga.
- Acrescenta ao histórico apenas os ID_SUSPEITA que ainda não estão lá.
  Linhas que já existem no histórico não são alteradas.
- Cada linha nova recebe a coluna DATA_CARGA (data/hora em que entrou no histórico).

Uso:
    python atualizar_historico.py
        -> usa o arquivo "carga*.xlsx" mais recente desta pasta

    python atualizar_historico.py --carga "caminho/da/carga.xlsx" --historico "caminho/historico.xlsx"
"""

from __future__ import annotations

import argparse
import shutil
import sys
import warnings
from datetime import datetime
from pathlib import Path

import pandas as pd

PASTA = Path(__file__).resolve().parent
ABA_CARGA = "Suspeita"
ABA_HISTORICO = "Suspeita"
CHAVE = "ID_SUSPEITA"
COLUNA_DATA_CARGA = "DATA_CARGA"
HISTORICO_PADRAO = PASTA / "historico_suspeita.xlsx"

COLUNAS_ESPERADAS = [
    "ID_SUSPEITA", "ARMARIO", "ESTADO", "USUARIO", "ORIGEM", "REDE",
    "DATA_SUSPEITA_PROMESSA", "DATA_SUSPEITA_FINAL", "DATA_SUSPEITA",
    "MUNICIPIO", "UF", "AFETACAO",
]

# O openpyxl avisa sobre segmentações de dados (slicers) da planilha de carga; não afeta a leitura.
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


def achar_carga_mais_recente() -> Path:
    candidatos = [
        p for p in PASTA.glob("carga*.xlsx")
        if not p.name.startswith("~$")  # arquivo temporário do Excel aberto
    ]
    if not candidatos:
        sys.exit(f"Nenhum arquivo 'carga*.xlsx' encontrado em {PASTA}. Use --carga para informar o arquivo.")
    return max(candidatos, key=lambda p: p.stat().st_mtime)


def ler_carga(caminho: Path) -> pd.DataFrame:
    print(f"Lendo carga: {caminho.name} (aba '{ABA_CARGA}')...")
    df = pd.read_excel(caminho, sheet_name=ABA_CARGA, engine="openpyxl")

    faltando = [c for c in COLUNAS_ESPERADAS if c not in df.columns]
    if faltando:
        sys.exit(f"A aba '{ABA_CARGA}' não tem as colunas esperadas: {faltando}")

    df = df[COLUNAS_ESPERADAS]
    df = df.dropna(how="all")
    df = df.dropna(subset=[CHAVE])
    df[CHAVE] = df[CHAVE].astype("int64")

    repetidos = df[CHAVE].duplicated().sum()
    if repetidos:
        print(f"  Aviso: {repetidos} ID_SUSPEITA repetidos na carga; mantida a primeira ocorrência.")
        df = df.drop_duplicates(subset=[CHAVE], keep="first")

    print(f"  {len(df):,} linhas na carga.".replace(",", "."))
    return df


def ler_historico(caminho: Path) -> pd.DataFrame | None:
    if not caminho.exists():
        print(f"Histórico ainda não existe; será criado: {caminho.name}")
        return None
    print(f"Lendo histórico: {caminho.name}...")
    df = pd.read_excel(caminho, sheet_name=ABA_HISTORICO, engine="openpyxl")
    df[CHAVE] = df[CHAVE].astype("int64")
    print(f"  {len(df):,} linhas no histórico.".replace(",", "."))
    return df


def salvar_historico(df: pd.DataFrame, caminho: Path) -> None:
    # Grava primeiro num arquivo temporário e só depois troca, para não corromper o histórico se der erro.
    temporario = caminho.with_name(caminho.stem + ".tmp.xlsx")
    with pd.ExcelWriter(
        temporario,
        engine="openpyxl",
        datetime_format="DD/MM/YYYY HH:MM:SS",
        date_format="DD/MM/YYYY",
    ) as writer:
        df.to_excel(writer, sheet_name=ABA_HISTORICO, index=False, freeze_panes=(1, 0))
        planilha = writer.sheets[ABA_HISTORICO]
        planilha.auto_filter.ref = planilha.dimensions
        for coluna in planilha.columns:
            planilha.column_dimensions[coluna[0].column_letter].width = max(12, len(str(coluna[0].value)) + 4)

    if caminho.exists():
        shutil.copy2(caminho, caminho.with_name(caminho.stem + "_backup.xlsx"))
    try:
        temporario.replace(caminho)
    except PermissionError:
        sys.exit(
            f"Não foi possível salvar '{caminho.name}': o arquivo provavelmente está aberto no Excel. "
            f"Feche e rode de novo. (Os dados novos ficaram em '{temporario.name}'.)"
        )


def main() -> None:
    parser = argparse.ArgumentParser(description="Acrescenta as suspeitas novas da carga ao histórico.")
    parser.add_argument("--carga", type=Path, help="Planilha de carga (padrão: carga*.xlsx mais recente da pasta)")
    parser.add_argument("--historico", type=Path, default=HISTORICO_PADRAO, help="Planilha de histórico")
    args = parser.parse_args()

    caminho_carga = args.carga or achar_carga_mais_recente()
    caminho_historico = args.historico

    carga = ler_carga(caminho_carga)
    historico = ler_historico(caminho_historico)

    if historico is None:
        novos = carga
        base = None
    else:
        novos = carga[~carga[CHAVE].isin(historico[CHAVE])]
        base = historico

    if novos.empty:
        print("Nenhuma suspeita nova. Histórico não foi alterado.")
        return

    novos = novos.copy()
    novos[COLUNA_DATA_CARGA] = datetime.now().replace(microsecond=0)

    resultado = novos if base is None else pd.concat([base, novos], ignore_index=True)

    print(f"Gravando {len(novos):,} linhas novas...".replace(",", "."))
    salvar_historico(resultado, caminho_historico)
    print(f"Pronto. Histórico agora tem {len(resultado):,} linhas: {caminho_historico}".replace(",", "."))


if __name__ == "__main__":
    main()
