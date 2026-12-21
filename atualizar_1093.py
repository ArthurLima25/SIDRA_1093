#!/usr/bin/env python3
"""Baixa a tabela 1093 do SIDRA/IBGE, converte para base mensal e salva em saida/.

Parâmetros da consulta (path da API):
    t/1093            -> tabela 1093
    p/all             -> todos os períodos (trimestres)
    v/284,285         -> variáveis 284 e 285
    n3/29             -> nível territorial 3 (UF), código 29
    C12716/115233,... -> classificação 12716 (referência temporal), categorias 115233-115235

Conversão para mensal:
    "Trimestre (Código)"  ex.: 202603 -> ano = 2026 (4 primeiros dígitos)
                                         trimestre = 3 (2 últimos dígitos)
    "Referência temporal" -> mês dentro do trimestre (1, 2 ou 3)
    mês do ano = (trimestre - 1) * 3 + mês no trimestre

Dependências: pip install requests pandas openpyxl
"""

import re
import time
from pathlib import Path

import numpy as np
import pandas as pd
import requests

BASE = "https://apisidra.ibge.gov.br/values"
PARAMETROS = "t/1093/p/all/v/284,285/n3/29/C12716/115233,115234,115235"
URL = f"{BASE}/{PARAMETROS}"

SAIDA = Path("saida")
NOME = "tabela_1093_mensal"

COL_TRIMESTRE = "Trimestre (Código)"
COL_REF_COD = "Referência temporal (Código)"
COL_REF = "Referência temporal"
COL_VAR_COD = "Variável (Código)"
COL_VAR = "Variável"
COL_UNIDADE_COD = "Unidade de Medida (Código)"
COL_UNIDADE = "Unidade de Medida"

COL_PESO = "Peso total das carcaças (Quilogramas)"
COL_CABECAS = "Animais abatidos (Cabeças)"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; sidra-1093/1.0)",
    "Accept": "application/json",
}

ORDINAIS = {"primeiro": 1, "segundo": 2, "terceiro": 3}


def baixar(url: str, tentativas: int = 5) -> list[dict]:
    """GET com retry e backoff exponencial."""
    for i in range(1, tentativas + 1):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=120)
            resp.raise_for_status()
            return resp.json()
        except requests.RequestException as erro:
            if i == tentativas:
                raise
            espera = 2**i
            print(f"Tentativa {i}/{tentativas} falhou ({erro}). Aguardando {espera}s...")
            time.sleep(espera)


def para_dataframe(dados: list[dict]) -> pd.DataFrame:
    """A 1ª linha da API traz os rótulos das colunas; as demais são os dados."""
    if len(dados) < 2:
        raise ValueError("A API não retornou dados para esses parâmetros.")
    df = pd.DataFrame(dados[1:]).rename(columns=dados[0])
    # Valores ausentes/sigilosos do IBGE ("-", "...", "X", "..") viram NaN
    df["Valor"] = pd.to_numeric(df["Valor"], errors="coerce")
    return df


def mes_no_trimestre(rotulo: str) -> int | None:
    """Lê o mês (1, 2 ou 3) do rótulo, ex.: '1º mês', 'Mês 2', 'Terceiro mês'."""
    texto = str(rotulo).lower()
    achado = re.search(r"[123]", texto)
    if achado:
        return int(achado.group())
    for palavra, numero in ORDINAIS.items():
        if palavra in texto:
            return numero
    return None


def para_mensal(df: pd.DataFrame) -> pd.DataFrame:
    faltando = [c for c in (COL_TRIMESTRE, COL_REF) if c not in df.columns]
    if faltando:
        raise KeyError(f"Colunas não encontradas: {faltando}. Disponíveis: {list(df.columns)}")

    df = df.copy()
    df["ano"] = df[COL_TRIMESTRE].str[:4].astype(int)
    df["trimestre"] = df[COL_TRIMESTRE].str[-2:].astype(int)
    df["mes_no_trimestre"] = df[COL_REF].map(mes_no_trimestre)

    sem_mes = df.loc[df["mes_no_trimestre"].isna(), COL_REF].unique()
    if len(sem_mes):
        raise ValueError(f"Não consegui identificar o mês nestes rótulos: {list(sem_mes)}")

    df["mes"] = (df["trimestre"] - 1) * 3 + df["mes_no_trimestre"]
    df["data"] = pd.to_datetime(
        df[["ano", "mes"]].rename(columns={"ano": "year", "mes": "month"}).assign(day=1)
    )
    return df.sort_values(["data"]).reset_index(drop=True)


def para_largo(df: pd.DataFrame) -> pd.DataFrame:
    """Uma linha por mês e uma coluna por variável, ex.: 'Animais abatidos (Cabeças)'."""
    faltando = [c for c in (COL_VAR, COL_UNIDADE) if c not in df.columns]
    if faltando:
        raise KeyError(f"Colunas não encontradas: {faltando}. Disponíveis: {list(df.columns)}")

    df = df.copy()
    df["indicador"] = df[COL_VAR] + " (" + df[COL_UNIDADE] + ")"

    # Tudo que não é valor, variável ou unidade identifica a linha (mês, UF, etc.)
    nao_indice = {"Valor", COL_VAR_COD, COL_VAR, COL_UNIDADE_COD, COL_UNIDADE, "indicador"}
    indice = [c for c in df.columns if c not in nao_indice]

    # pivot (e não pivot_table) para manter meses com valor ausente e acusar duplicatas
    largo = df.pivot(index=indice, columns="indicador", values="Valor")
    largo.columns.name = None
    largo = largo.reset_index().sort_values("data").reset_index(drop=True)

    temporais = ["data", "ano", "trimestre", "mes_no_trimestre", "mes"]
    outras = [c for c in largo.columns if c not in temporais]
    resultado = largo[temporais + outras]

    # Garante que pesopercapita seja a última coluna, evitando divisão por zero
    if COL_PESO in resultado.columns and COL_CABECAS in resultado.columns:
        divisor = resultado[COL_CABECAS].replace(0, np.nan)
        resultado["pesopercapita"] = (resultado[COL_PESO] / divisor).round(4)

    return resultado


def salvar(df: pd.DataFrame) -> None:
    SAIDA.mkdir(exist_ok=True)
    base = SAIDA / NOME
    # CSV e TSV com vírgula decimal para o Excel PT-BR não estourar "E+16"
    df.to_csv(f"{base}.csv", index=False, sep=";", decimal=",", encoding="utf-8-sig")
    df.to_csv(f"{base}.tsv", index=False, sep="\t", decimal=",", encoding="utf-8")
    df.to_json(f"{base}.json", orient="records", force_ascii=False, indent=2, date_format="iso")
    df.to_excel(f"{base}.xlsx", index=False)


def main() -> None:
    print(f"Baixando {URL}")
    longo = para_mensal(para_dataframe(baixar(URL)))

    # Para conferir se o mês foi lido corretamente de cada categoria
    cols_map = [c for c in (COL_REF_COD, COL_REF) if c in longo.columns] + ["mes_no_trimestre"]
    print("\nMapeamento da referência temporal:")
    print(longo[cols_map].drop_duplicates().to_string(index=False))

    df = para_largo(longo)
    salvar(df)
    print(f"\n{len(df)} linhas salvas em {SAIDA.resolve()}")
    print(df.head(6).to_string(index=False))


if __name__ == "__main__":
    main()
