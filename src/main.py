
from pathlib import Path
import re
import unicodedata

# Extensões aceitas
EXTENSOES = {".doc", ".docx", ".pdf"}


def normalizar_nome(nome):
    caminho = Path(nome)

    extensao = caminho.suffix
    nome_base = caminho.stem

    # Localiza número da portaria e ano, mesmo com separadores diferentes
    padrao = re.search(
        r"PORTARIA\s*N[º°O]?\s*[-_ ]*(\d+)\s*[-_ ]+(\d{4})",
        nome_base,
        re.IGNORECASE
    )

    if not padrao:
        return None

    numero = int(padrao.group(1))
    ano = padrao.group(2)

    # Obtém o restante do nome
    restante = nome_base[padrao.end():]

    # Remove expressões iniciais desnecessárias
    restante = re.sub(
        r"^\s*[-_ ]*(NOMEIA|NOMEAR)\b",
        "",
        restante,
        flags=re.IGNORECASE
    )

    # Normaliza underscores e separadores
    restante = re.sub(r"_+", " - ", restante)
    restante = re.sub(r"\s*-\s*", " - ", restante)

    # Remove espaços duplicados
    restante = re.sub(r"\s+", " ", restante)

    # Remove separadores excedentes
    restante = restante.strip(" -_")

    # Padroniza letras maiúsculas
    restante = restante.upper()

    # Monta o nome final
    novo_nome = f"PORTARIA {numero:03d}-{ano}"

    if restante:
        novo_nome += f" - {restante}"

    return novo_nome + extensao


def nome_disponivel(caminho):
    """Evita sobrescrever arquivos existentes."""

    if not caminho.exists():
        return caminho

    contador = 1

    while True:
        novo = caminho.with_name(
            f"{caminho.stem} ({contador}){caminho.suffix}"
        )

        if not novo.exists():
            return novo

        contador += 1


def normalizar_pasta(pasta, simular=True):

    pasta = Path(pasta)

    if not pasta.is_dir():
        print("Pasta não encontrada.")
        return

    arquivos = [
        arquivo for arquivo in pasta.iterdir()
        if arquivo.is_file()
        and arquivo.suffix.lower() in EXTENSOES
    ]

    alterados = 0
    ignorados = 0

    print("\n--- NORMALIZAÇÃO DE ARQUIVOS ---\n")

    for arquivo in arquivos:

        novo_nome = normalizar_nome(arquivo.name)

        if not novo_nome:
            print(f"[IGNORADO] {arquivo.name}")
            ignorados += 1
            continue

        if novo_nome == arquivo.name:
            continue

        destino = nome_disponivel(
            arquivo.with_name(novo_nome)
        )

        print(f"ORIGINAL: {arquivo.name}")
        print(f"NOVO:     {destino.name}")
        print("-" * 70)

        if not simular:
            arquivo.rename(destino)

        alterados += 1

    print("\n--- RESULTADO ---")
    print(f"Arquivos encontrados: {len(arquivos)}")
    print(f"Arquivos alterados: {alterados}")
    print(f"Arquivos ignorados: {ignorados}")

    if simular:
        print("\nSIMULAÇÃO: nenhum arquivo foi renomeado.")
        print("Altere simular=True para simular=False após conferir.")


if __name__ == "__main__":

    pasta = input("Informe o caminho da pasta: ").strip().strip('"')

    normalizar_pasta(
        pasta=pasta,
        simular=True
    )
