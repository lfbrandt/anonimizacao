from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd  # para combinar métricas de vários arquivos

from anonimizador.anonimiza import rodar_todas_tecnicas


def _descobrir_arquivos_docx(
    docx_arg: str | None,
    entrada_dir_arg: str,
) -> list[Path]:
    """
    Resolve quais arquivos .docx serão processados, a partir de:
    - um único arquivo informado em --docx, ou
    - todos os .docx encontrados em --entrada-dir.
    """
    if docx_arg is not None:
        caminho_docx = Path(docx_arg)
        if not caminho_docx.exists():
            raise FileNotFoundError(
                f"Arquivo DOCX não encontrado em: {caminho_docx}. "
                "Verifique o caminho informado em --docx."
            )
        return [caminho_docx]

    entrada_dir = Path(entrada_dir_arg)
    if not entrada_dir.exists():
        raise FileNotFoundError(
            f"Pasta de entrada não encontrada: {entrada_dir}. "
            "Crie a pasta ou ajuste o parâmetro --entrada-dir."
        )

    arquivos = sorted(entrada_dir.glob("*.docx"))
    if not arquivos:
        raise FileNotFoundError(
            f"Nenhum arquivo .docx encontrado em: {entrada_dir}. "
            "Coloque seus arquivos DOCX nessa pasta ou use --docx para um arquivo específico."
        )

    return arquivos


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Executa as três técnicas de anonimização (supressão, hashing e "
            "ruído Laplace) sobre arquivos DOCX e gera PDFs + métricas."
        )
    )

    parser.add_argument(
        "--docx",
        type=str,
        default=None,
        help=(
            "Caminho para um arquivo DOCX específico. "
            "Se não for informado, o script processa TODOS os .docx encontrados "
            "na pasta indicada em --entrada-dir."
        ),
    )

    parser.add_argument(
        "--entrada-dir",
        dest="entrada_dir",
        type=str,
        default="exemplos",
        help=(
            "Pasta onde serão procurados arquivos .docx quando --docx não for "
            "informado. Padrão: exemplos/"
        ),
    )

    parser.add_argument(
        "--saida",
        type=str,
        default="resultados",
        help="Pasta onde os PDFs e as métricas serão salvos. Padrão: resultados/",
    )

    parser.add_argument(
        "--epsilon",
        type=float,
        default=None,
        help=(
            "Valor de epsilon para o ruído Laplace. "
            "Se não for informado, usa ln(2)."
        ),
    )

    parser.add_argument(
        "--config",
        type=str,
        default=None,
        help=(
            "Caminho opcional para o arquivo JSON de configuração de anonimização "
            "(ex.: config_anonimizacao.json). Se não for informado, o script "
            "procura um arquivo padrão na mesma pasta do anonimiza.py."
        ),
    )

    args = parser.parse_args()

    pasta_saida = Path(args.saida)
    pasta_saida.mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------------
    # Descobrir quais DOCX serão processados
    # ------------------------------------------------------------------
    arquivos_docx = _descobrir_arquivos_docx(args.docx, args.entrada_dir)

    print("\nArquivos que serão processados:")
    for doc in arquivos_docx:
        print(" -", doc)

    # ------------------------------------------------------------------
    # Rodar o pipeline para cada DOCX e acumular métricas
    # ------------------------------------------------------------------
    todas_metricas: list[pd.DataFrame] = []

    for caminho_docx in arquivos_docx:
        print(f"\n>>> Processando arquivo: {caminho_docx}")

        df_metricas = rodar_todas_tecnicas(
            caminho_docx=caminho_docx,
            pasta_saida=pasta_saida,
            epsilon_ruido=args.epsilon,
            label_eps="custom" if args.epsilon is not None else None,
            caminho_config=args.config,
        )

        # df_metricas já vem com:
        # - índice = tecnica
        # - coluna "arquivo" preenchida dentro do anonimiza.py
        # Aqui só garantimos que a coluna 'arquivo' está presente e correta
        df_metricas = df_metricas.copy()
        df_metricas["arquivo"] = caminho_docx.name

        # resetamos o índice (técnica) para concatenar bonitinho
        df_metricas_reset = df_metricas.reset_index()  # coluna "tecnica" volta a ser coluna
        todas_metricas.append(df_metricas_reset)

    # ------------------------------------------------------------------
    # Combinar tudo em um único DataFrame
    # ------------------------------------------------------------------
    df_final = pd.concat(todas_metricas, ignore_index=True)

    # índice hierárquico: (arquivo, técnica)
    df_final.set_index(["arquivo", "tecnica"], inplace=True)

 #desativado o csv creio que não seja necessario... 

    print("\n=== Métricas de anonimização (todos os arquivos) ===")
    print(df_final)

    # Resumo médio por técnica (focado nos índices 0–1)
    col_indicadores = [
        col
        for col in ["nivel_anonimizacao", "precisao", "perda_informacao"]
        if col in df_final.columns
    ]
    if col_indicadores:
        resumo = (
            df_final.reset_index()
            .groupby("tecnica")[col_indicadores]
            .mean()
            .sort_values(by="nivel_anonimizacao", ascending=False)
        )
        print("\n=== Resumo médio por técnica (0–1) ===")
        print(resumo)

    print("\nPDFs anonimizados gerados dentro da pasta:", pasta_saida.resolve())


if __name__ == "__main__":
    main()