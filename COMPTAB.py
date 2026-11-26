import unicodedata
import pandas as pd


def normalizar_texto(texto: str) -> str:
    """Remove acentos, espaços extras e padroniza para minúsculas."""
    if not isinstance(texto, str):
        return ""
    sem_acentos = "".join(
        c
        for c in unicodedata.normalize("NFKD", texto)
        if not unicodedata.combining(c)
    )
    return " ".join(sem_acentos.lower().strip().split())


def padronizar_chave_comparacao(valor) -> str:
    """Padroniza valores para comparação exata entre planilhas."""
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    # Evita que números inteiros virem '31995011552.0' ao ler do Excel
    if texto.endswith(".0"):
        texto = texto[:-2]
    return normalizar_texto(texto)


def carregar_planilha_filtrada(caminho_arquivo: str, colunas_alvo: list[str]) -> pd.DataFrame:
    """Lê uma planilha Excel e mantém apenas as colunas-alvo presentes."""
    df = pd.read_excel(caminho_arquivo)

    # Mapeia nomes normalizados -> nome original na planilha
    mapa_colunas = {normalizar_texto(col): col for col in df.columns}
    colunas_encontradas = {}

    for alvo in colunas_alvo:
        if alvo in mapa_colunas:
            colunas_encontradas[alvo] = mapa_colunas[alvo]
        else:
            print(f"[Aviso] Coluna '{alvo}' não encontrada em '{caminho_arquivo}'. Ignorando...")

    if not colunas_encontradas:
        raise ValueError(
            f"Nenhuma das colunas esperadas {colunas_alvo} foi encontrada em '{caminho_arquivo}'."
        )

    df_filtrado = df[list(colunas_encontradas.values())].copy()
    # Renomeia para o padrão exato: 'nome', 'numero', 'valores'
    renomear = {orig: padrao for padrao, orig in colunas_encontradas.items()}
    df_filtrado.rename(columns=renomear, inplace=True)

    return df_filtrado


def consolidar_por_valores_comuns(
    caminho_t1: str,
    caminho_t2: str,
    caminho_saida: str = "tabela_final.xlsx",
) -> pd.DataFrame:
    colunas_alvo = ["nome", "numero", "valores"]

    df1 = carregar_planilha_filtrada(caminho_t1, colunas_alvo)
    df2 = carregar_planilha_filtrada(caminho_t2, colunas_alvo)

    # Garante que todas as 3 colunas existam nos dois DataFrames (mesmo vazias)
    for col in colunas_alvo:
        if col not in df1.columns:
            df1[col] = pd.NA
        if col not in df2.columns:
            df2[col] = pd.NA

    registros_alinhados = []
    vistas = set()

    # Para cada coluna ('nome', 'numero', 'valores'), encontra interseção de valores
    for col in colunas_alvo:
        s1 = df1[col].apply(padronizar_chave_comparacao)
        s2 = df2[col].apply(padronizar_chave_comparacao)

        valores_comuns = {v for v in s1.unique() if v != ""} & {
            v for v in s2.unique() if v != ""
        }

        for chave in sorted(valores_comuns):
            linhas_1 = df1[s1 == chave]
            linhas_2 = df2[s2 == chave]

            for _, r1 in linhas_1.iterrows():
                for _, r2 in linhas_2.iterrows():
                    # Prioriza o valor preenchido da tabela 1; se ausente, usa o da tabela 2
                    nome_val = r1["nome"] if pd.notna(r1["nome"]) and str(r1["nome"]).strip() != "" else r2["nome"]
                    numero_val = r1["numero"] if pd.notna(r1["numero"]) and str(r1["numero"]).strip() != "" else r2["numero"]
                    valores_val = r1["valores"] if pd.notna(r1["valores"]) and str(r1["valores"]).strip() != "" else r2["valores"]

                    assinatura = (
                        padronizar_chave_comparacao(nome_val),
                        padronizar_chave_comparacao(numero_val),
                        padronizar_chave_comparacao(valores_val),
                    )

                    if assinatura not in vistas:
                        vistas.add(assinatura)
                        registros_alinhados.append(
                            {
                                "nome": nome_val,
                                "numero": numero_val,
                                "valores": valores_val,
                            }
                        )

    df_final = pd.DataFrame(registros_alinhados, columns=colunas_alvo)
    df_final.to_excel(caminho_saida, index=False)
    print(f"Arquivo gerado com sucesso em: {caminho_saida}")
    return df_final


if __name__ == "__main__":
    resultado = consolidar_por_valores_comuns(
        caminho_t1="tabela1.xlsx",
        caminho_t2="tabela2.xlsx",
        caminho_saida="tabela_final.xlsx",
    )
    print(resultado.to_string(index=False))