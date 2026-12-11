"""Formatação de nomes e setores inspirada no normalizador do PortariaSarh."""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path


SECTORS = {
    "SEMS", "SEDUC", "SEMOSP", "SEFIN", "SARH", "SECOM", "SEDEC", "SEMAP",
    "SEMOB", "SESP", "SEMCI", "SEDESO", "SEGOV", "PGM", "SEMMADA", "SEPLAN",
    "SESMT", "SELTC", "SEMA", "SIC", "SEMASCAD",
}

SECTOR_ALIASES = {
    "SEMS": ("secretaria municipal de saude", "municipal de saude"),
    "SEDUC": ("secretaria municipal de educacao", "municipal de educacao"),
    "SEMOSP": ("obras e servicos publicos", "municipal de obras"),
    "SEFIN": ("fazenda", "financas"),
    "SARH": ("administracao e recursos humanos", "municipal de administracao"),
    "SECOM": ("municipal de comunicacao", "comunicacao social"),
    "SEDEC": ("desenvolvimento economico",),
    "SEMAP": ("agricultura e pecuaria",),
    "SEMOB": ("mobilidade urbana", "seguranca publica e mobilidade urbana"),
    "SESP": ("municipal de esportes",),
    "SEMCI": ("municipal de controle interno", "controle interno"),
    "SEDESO": ("desenvolvimento social",),
    "SEGOV": ("municipal de governo", "governo"),
    "PGM": ("procuradoria geral do municipio", "procuradoria-geral do municipio"),
    "SEMMADA": ("meio ambiente e defesa animal", "meio ambiente"),
    "SEPLAN": ("secretaria municipal de planejamento", "de planejamento"),
    "SESMT": ("sesmt",),
    "SELTC": ("lazer turismo e cultura", "lazer turismo", "turismo e cultura", "cultura lazer e turismo", "cultura, lazer e turismo"),
}

NAME_PARTICLES = {"de", "da", "do", "das", "dos", "e", "em", "na", "no", "nas", "nos"}


def fold(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text)
    return "".join(char for char in normalized if not unicodedata.combining(char)).casefold()


def normalize_person(name: str) -> str:
    name = re.sub(r"\s*_\s*", " - ", name)
    name = re.sub(r"\(([^()]*)\)", r" - \1 - ", name)
    name = re.sub(r"\s*-\s*", " - ", name)
    name = re.sub(r"(?:\s+-\s+)+", " - ", name).strip(" -")
    words = re.sub(r"\s+", " ", name).strip().casefold().title().split()
    return " ".join(word.casefold() if word.casefold() in NAME_PARTICLES else word for word in words)


def split_person_observation(value: str) -> tuple[str, str | None]:
    parts = [part.strip() for part in normalize_person(value).split(" - ") if part.strip()]
    if not parts:
        return "", None
    return parts[0], " - ".join(parts[1:]) or None


def format_name_sector_observation(person: str, sector: str | None,
                                   observation: str | None = None) -> str:
    name, embedded_observation = split_person_observation(person)
    raw_observations = [embedded_observation, observation]
    observations = []
    embedded_sector = None
    for value in raw_observations:
        if not value:
            continue
        for part in re.split(r"\s*[_()]\s*|\s+-\s+", value):
            part = part.strip()
            if not part:
                continue
            recognized = normalize_sector(part)
            if recognized and not embedded_sector:
                embedded_sector = recognized
            elif not recognized:
                observations.append(part)
    canonical_sector = normalize_sector(sector) if sector else embedded_sector
    pieces = [name]
    if canonical_sector:
        pieces.append(canonical_sector)
    pieces.extend(observations)
    return " - ".join(pieces)

def normalize_sector(value: str) -> str | None:
    key = fold(value).strip().strip(" .-")
    if key.upper() in SECTORS:
        return key.upper()
    for sector, aliases in SECTOR_ALIASES.items():
        if any(key == fold(alias) or key.endswith(" " + fold(alias)) for alias in aliases):
            return sector
    if key == "seg":
        return "SEGOV"  # Forma abreviada encontrada na portaria 001/2009.
    return None


def extract_sector(text: str) -> str | None:
    folded = fold(text)

    # Prioriza o setor explicitamente associado à pessoa nomeada.
    assigned = re.search(r"\blotad[oa](?:\(a\))?\s+(?:na|no)\s+([^,.;]{2,100})", folded)
    if assigned:
        target = assigned.group(1).strip()
        if re.search(r"\bsema\b", target):
            return "SEMA"
        for code in sorted(SECTORS, key=len, reverse=True):
            if re.search(rf"(?<![a-z0-9]){code.casefold()}(?![a-z0-9])", target):
                return code
        for code, aliases in SECTOR_ALIASES.items():
            if any(fold(alias) in target for alias in aliases):
                return code
        if re.search(r"\bseg\b", target):
            return "SEGOV"
        if "procuradoria" in target:
            return "PGM"
        # Preserva siglas explícitas usadas em documentos antigos fora da lista atual do SARH.
        if re.fullmatch(r"[a-z]{2,10}", target):
            return target.upper()

    # Fallback: sigla explícita ou nome oficial reconhecível no texto.
    for code in sorted(SECTORS, key=len, reverse=True):
        if re.search(rf"(?<![a-z0-9]){code.casefold()}(?![a-z0-9])", folded):
            return code
    for code, aliases in SECTOR_ALIASES.items():
        if any(fold(alias) in folded for alias in aliases):
            return code
    if re.search(r"(?<![a-z0-9])seg(?![a-z0-9])|\bgoverno\b", folded):
        return "SEGOV"
    return None


def build_filename(number: str, year: str, kind: str, person: str, sector: str,
                   period: str | None = None, contract: bool = False,
                   extension: str = ".pdf", copy_number: int | None = None) -> str:
    normalized_number = f"{int(number):03d}"
    name = f"Portaria nº {normalized_number}-{year} - {kind} - {format_name_sector_observation(person, sector)}"
    if period:
        # O separador / não é permitido em nomes de arquivo do Windows.
        period = normalize_person(period)
        period = re.sub(r"(?<=\d)/(?=\d)", ".", period)
        name += f" - {period}"
    if contract:
        name += " - CONTRATO"
    if copy_number:
        name += f" ({copy_number})"
    if not extension.startswith("."):
        extension = "." + extension
    return name + extension


def parse_standard_filename(filename: str) -> dict | None:
    """Lê um nome completo já no padrão PortariaSarh para nomeações."""
    stem = Path(filename).stem
    duplicate = re.search(r"\s+\((\d+)\)$", stem)
    copy_number = int(duplicate.group(1)) if duplicate else None
    if duplicate:
        stem = stem[:duplicate.start()]
    parts = [part.strip() for part in stem.split(" - ")]
    if len(parts) < 4:
        return None
    header = re.fullmatch(r"Portaria\s+n[ºo°]?\s*(\d{1,5})\s*[-/]\s*(20\d{2})", parts[0], re.I)
    if not header:
        return None
    if fold(parts[1]) not in {"nomeacao", "nomear", "nomeia"}:
        return None
    sector = normalize_sector(parts[3])
    if not sector or len(parts[2].split()) < 2:
        return None
    extras = parts[4:]
    contract = bool(extras and extras[-1].casefold() == "contrato")
    if contract:
        extras = extras[:-1]
    if len(extras) > 1:
        return None
    period = extras[0] if extras else None
    if period and not re.fullmatch(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}\s+a\s+\d{1,2}[./-]\d{1,2}[./-]\d{4}", fold(period)):
        return None
    return {
        "number": str(int(header.group(1))),
        "year": header.group(2),
        "type": "Nomeação",
        "person": normalize_person(parts[2]),
        "sector": sector,
        "period": period,
        "contract": contract,
        "extension": Path(filename).suffix or ".pdf",
        "copy_number": copy_number,
    }
