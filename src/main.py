from pathlib import Path
import argparse
import re

EXTENSOES = {".doc", ".docx", ".pdf"}
PREPOSICOES = {"de", "dos", "das", "da", "do"}


def capitalizar_nome(texto):
    """Deixa cada palavra com inicial maiúscula e preposições em minúsculas."""
    palavras = texto.lower().split()
    return " ".join(
        palavra if palavra in PREPOSICOES else palavra.capitalize()
        for palavra in palavras
    )


def normalizar_nome(nome):
    caminho = Path(nome)
    extensao = caminho.suffix
    nome_base = caminho.stem

    padrao = re.search(
        r"PORTARIA\s*N?[º°O]?\s*[-_ ]*(\d+)\s*[-_ ]+(\d{4})",
        nome_base,
        re.IGNORECASE,
    )
    if not padrao:
        return None

    numero = int(padrao.group(1))
    ano = padrao.group(2)
    restante = nome_base[padrao.end():]
    restante = re.sub(r"^\s*[-_ ]*(NOMEIA|NOMEAR)\b", "", restante, flags=re.IGNORECASE)
    restante = re.sub(r"_+", " - ", restante)
    restante = re.sub(r"\s*-\s*", " - ", restante)
    restante = re.sub(r"\s+", " ", restante).strip(" -_")
    restante = capitalizar_nome(restante)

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
        novo = caminho.with_name(f"{caminho.stem} ({contador}){caminho.suffix}")
        if not novo.exists():
            return novo
        contador += 1


def renomear_sem_colisao_case(arquivo, destino):
    """Permite renomear apenas diferenças de maiúsculas/minúsculas no Windows."""
    if arquivo.name.casefold() == destino.name.casefold():
        temporario = arquivo.with_name(f"{arquivo.name}.renomeando")
        contador = 1
        while temporario.exists():
            temporario = arquivo.with_name(f"{arquivo.name}.renomeando{contador}")
            contador += 1
        arquivo.rename(temporario)
        temporario.rename(destino)
        return
    arquivo.rename(destino)


def normalizar_pasta(pasta, simular=False):
    pasta = Path(pasta)
    if not pasta.is_dir():
        print(f"Pasta não encontrada: {pasta}")
        return False

    arquivos = [
        arquivo for arquivo in pasta.iterdir()
        if arquivo.is_file() and arquivo.suffix.lower() in EXTENSOES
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

        destino_base = arquivo.with_name(novo_nome)
        mesma_localizacao = arquivo.name.casefold() == destino_base.name.casefold()
        destino = destino_base if mesma_localizacao else nome_disponivel(destino_base)
        print(f"ORIGINAL: {arquivo.name}")
        print(f"NOVO:     {destino.name}")
        print("-" * 70)
        if not simular:
            renomear_sem_colisao_case(arquivo, destino)
        alterados += 1

    print("\n--- RESULTADO ---")
    print(f"Arquivos encontrados: {len(arquivos)}")
    print(f"Arquivos alterados: {alterados}")
    print(f"Arquivos ignorados: {ignorados}")
    if simular:
        print("\nSIMULAÇÃO: nenhum arquivo foi renomeado.")
    return True


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Normaliza os nomes de portarias em uma pasta.")
    parser.add_argument("pasta", help="caminho da pasta que contém os arquivos")
    parser.add_argument(
        "--simular", action="store_true",
        help="mostra as alterações sem renomear os arquivos",
    )
    args = parser.parse_args()
    sucesso = normalizar_pasta(args.pasta, simular=args.simular)
    raise SystemExit(0 if sucesso else 1)
