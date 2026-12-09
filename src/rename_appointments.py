"""Identifica portarias de nomeação pelo conteúdo do PDF e sugere nomes seguros."""

from __future__ import annotations

import argparse
import json
import os
import re
import struct
import subprocess
import tempfile
from dataclasses import asdict, dataclass, field
from datetime import date
from pathlib import Path

try:
    from .naming import build_filename, extract_sector, fold, normalize_person, parse_standard_filename
except ImportError:
    from naming import build_filename, extract_sector, fold, normalize_person, parse_standard_filename


ROOT = Path(__file__).resolve().parents[1]
TESSERACT_DIR = ROOT / "tesseract"
TESSERACT_EXE = TESSERACT_DIR / "tesseract.exe"


@dataclass
class Result:
    source: str
    method: str = ""
    number: str | None = None
    year: str | None = None
    signed_date: str | None = None
    person: str | None = None
    position: str | None = None
    agency: str | None = None
    sector: str | None = None
    kind: str | None = None
    period: str | None = None
    contract: bool = False
    copy_number: int | None = None
    confidence: int = 0
    status: str = "revisar"
    suggested: str | None = None
    reason: str = ""
    warnings: list[str] = field(default_factory=list)


def normalize_text(text: str) -> str:
    text = text.replace("\x00", " ").replace("\u00ad", "")
    return re.sub(r"\s+", " ", text).strip()


def format_person(name: str) -> str:
    return normalize_person(name)


def configure_tesseract() -> None:
    if not TESSERACT_EXE.is_file():
        raise FileNotFoundError(f"Tesseract local não encontrado: {TESSERACT_EXE}")


def extract_pdf(path: Path) -> tuple[str, str]:
    try:
        import pymupdf
    except ImportError as exc:
        raise RuntimeError("Dependência ausente; instale com: pip install -r requirements.txt") from exc

    chunks: list[str] = []
    methods: set[str] = set()
    with pymupdf.open(path) as pdf:
        if pdf.is_encrypted and not pdf.authenticate(""):
            raise ValueError("PDF protegido por senha")
        if not pdf.page_count:
            return "", "PDF vazio"
        for page in pdf:
            direct = page.get_text("text").strip()
            if len(direct) >= 80:
                chunks.append(direct)
                methods.add("texto PDF")
                continue
            configure_tesseract()
            pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False)
            with tempfile.TemporaryDirectory(prefix="portaria_ocr_") as tmp:
                image_path = Path(tmp) / "page.png"
                pix.save(image_path)
                env = os.environ.copy()
                env["TESSDATA_PREFIX"] = str(TESSERACT_DIR / "tessdata")
                proc = subprocess.run(
                    [str(TESSERACT_EXE), str(image_path), "stdout", "-l", "por", "--psm", "3"],
                    capture_output=True, text=True, encoding="utf-8", errors="replace",
                    env=env, check=False,
                )
                if proc.returncode:
                    raise RuntimeError(proc.stderr.strip() or "Falha no Tesseract")
                chunks.append(proc.stdout)
                methods.add("Tesseract OCR")
    method = " + ".join(sorted(methods))
    return "\n".join(chunks), method


def extract_doc(path: Path) -> tuple[str, str]:
    """Extrai texto do WordDocument usando a tabela de peças do formato .doc."""
    try:
        import olefile
    except ImportError as exc:
        raise RuntimeError("Dependência ausente para .doc legado; instale com: pip install -r requirements.txt") from exc

    if not olefile.isOleFile(str(path)):
        raise ValueError("Arquivo .doc não tem estrutura OLE reconhecida")
    with olefile.OleFileIO(str(path)) as ole:
        if not ole.exists("WordDocument"):
            raise ValueError("Fluxo WordDocument ausente no arquivo")
        raw = ole.openstream("WordDocument").read()
        flags = int.from_bytes(raw[10:12], "little")
        table_name = "1Table" if flags & 0x0200 else "0Table"
        if not ole.exists(table_name):
            raise ValueError("Tabela de texto Word ausente")
        table = ole.openstream(table_name).read()

    # FibRgFcLcb97 index 33 stores fcClx/lcbClx. The CLX PCD table maps
    # character positions to compressed (Windows-1252) or UTF-16 text pieces.
    try:
        csw = int.from_bytes(raw[32:34], "little")
        cursor = 34 + 2 * csw
        cslw = int.from_bytes(raw[cursor:cursor + 2], "little")
        cursor += 2 + 4 * cslw
        pair_count = int.from_bytes(raw[cursor:cursor + 2], "little")
        cursor += 2
        if pair_count <= 33:
            raise ValueError("Tabela FIB sem referência CLX")
        fc_clx = int.from_bytes(raw[cursor + 33 * 8:cursor + 33 * 8 + 4], "little")
        lcb_clx = int.from_bytes(raw[cursor + 33 * 8 + 4:cursor + 33 * 8 + 8], "little")
        clx = table[fc_clx:fc_clx + lcb_clx]
        pos = 0
        while pos < len(clx) and clx[pos] == 0x01:
            grpprl_size = int.from_bytes(clx[pos + 1:pos + 3], "little")
            pos += 3 + grpprl_size
        if pos >= len(clx) or clx[pos] != 0x02:
            raise ValueError("Tabela CLX do Word inválida")
        plc_size = int.from_bytes(clx[pos + 1:pos + 5], "little")
        plc = clx[pos + 5:pos + 5 + plc_size]
        piece_count, remainder = divmod(len(plc) - 4, 12)
        if remainder or piece_count < 1:
            raise ValueError("Tabela PCD do Word inválida")
        cp_start = [int.from_bytes(plc[i * 4:(i + 1) * 4], "little") for i in range(piece_count + 1)]
        pcd_start = 4 * (piece_count + 1)
        chunks = []
        for i in range(piece_count):
            pcd = pcd_start + i * 8
            fc_value = int.from_bytes(plc[pcd + 2:pcd + 6], "little")
            compressed = bool(fc_value & 0x40000000)
            fc_text = (fc_value & 0x3FFFFFFF) >> 1 if compressed else fc_value & 0x3FFFFFFF
            char_count = cp_start[i + 1] - cp_start[i]
            byte_count = char_count if compressed else char_count * 2
            piece = raw[fc_text:fc_text + byte_count]
            chunks.append(piece.decode("cp1252" if compressed else "utf-16le", errors="replace"))
        text = "\n".join(chunks)
        if re.search(r"\b(?:relotar|portaria|resolve)\b", fold(text)):
            return text, "texto DOC (tabela de peças Word; sem OCR)"
    except (IndexError, struct.error, ValueError):
        pass

    # Fallback for malformed legacy files whose piece table cannot be read.
    chunks = [chunk.decode("cp1252", errors="replace")
              for chunk in re.findall(rb"[\x20-\x7e\x80-\xff]{8,}", raw)]
    relevant = [chunk.strip() for chunk in chunks if re.search(
        r"\b(?:PORTARIA|RESOLVE|NOMEAR|NOMEIA|Dado e passado|Prefeito Municipal)\b|^\s*\d{1,3}\s*[–—-]",
        chunk, re.I,
    )]
    if not relevant:
        raise ValueError("Nenhum texto de portaria legível no fluxo WordDocument")
    return "\n".join(relevant), "texto DOC (fluxo Word; sem OCR)"


def extract_number_year(text: str) -> tuple[str | None, str | None]:
    # Aceita variações do ordinal e separadores, corrigindo O isolado por 0.
    pattern = re.compile(
        r"\bportaria\s*(?:n(?:[. ]?[º°ªo.]|[uú]mero)?\s*)?([0-9o]{1,5})\s*[-/\u2013]\s*(20[0-9o]{2})\b",
        re.I,
    )
    found = pattern.search(text)
    if not found:
        return None, None
    number = found.group(1).upper().replace("O", "0")
    year = found.group(2).upper().replace("O", "0")
    return (str(int(number)), year) if year.isdigit() else (None, None)


def extract_date(text: str) -> str | None:
    normalized = fold(text)
    months = "janeiro fevereiro marco abril maio junho julho agosto setembro outubro novembro dezembro".split()
    # Datas efetivas podem aparecer antes da assinatura; prioriza o fecho do ato.
    closing = re.search(r"\b(?:dado e passado|assinado|lavrado)\b(.{0,350})", normalized)
    relevant = closing.group(1) if closing else normalized
    numeric = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](20\d{2})\b", relevant)
    if numeric:
        try:
            return date(int(numeric[3]), int(numeric[2]), int(numeric[1])).isoformat()
        except ValueError:
            return None
    day_words = {
        "primeiro": 1, "um": 1, "dois": 2, "tres": 3, "quatro": 4,
        "cinco": 5, "seis": 6, "sete": 7, "oito": 8, "nove": 9,
        "dez": 10, "onze": 11, "doze": 12, "treze": 13, "quatorze": 14,
        "catorze": 14, "quinze": 15, "dezesseis": 16, "dezessete": 17,
        "dezoito": 18, "dezenove": 19, "vinte": 20, "trinta": 30,
    }
    day_pattern = "|".join(sorted(day_words, key=len, reverse=True))
    signature = re.search(
        r"\b(?:ao|aos|no dia|em)\s+(" + day_pattern + r"|\d{1,2})\s+dias?\s+do mes de\s+(" + "|".join(months) + r")",
        relevant,
    )
    if signature:
        day = int(signature[1]) if signature[1].isdigit() else day_words[signature[1]]
        try:
            return date(2009, months.index(signature[2]) + 1, day).isoformat()
        except ValueError:
            return None
    return None


def extract_person_position(text: str) -> tuple[str | None, str | None]:
    words = r"[A-ZÀ-Ý][A-ZÀ-Ýa-zà-ÿ'’-]*\.?"
    person_words = rf"{words}(?:\s+(?:de|da|do|das|dos|e|{words})){{1,11}}?"
    action = re.search(r"\b(?:nomear|nomeia|nomeio|designar|designa)\b", text, re.I)
    if not action:
        return None, None
    appointment = text[action.end():]

    # Nomeações de cargos efetivos listam o candidato em item numerado.
    candidate = re.search(
        rf"\b\d{{1,3}}\s*[–—-]\s*({person_words})\s*[–—-]\s*\d{{1,3}}\s*[ºª]",
        appointment, re.I,
    )
    if candidate:
        person = candidate.group(1).strip()
        role = re.search(r"\bpara\s+exercer\s+o\s+cargo\s+(?:de\s+)?(.+?)(?=,\s*lotad[oa]|\bvirtude\b)", appointment, re.I)
        if role and len(person.split()) >= 2:
            return person, clean_position(role.group(1))

    # Formato antigo: cargo descrito primeiro, pessoa indicada depois.
    role_first = re.search(
        rf"\bcargo\s+(?:de\s+)?(.{{3,180}}?),\s*(?:o|a)\s+(?:servidor(?:a)?|dr\.?|dra\.?|sr\.?|sra\.?)\s+({person_words})(?=,|\s+(?:lotad[oa]|a partir|com efeitos))",
        appointment, re.I,
    )
    if role_first and len(role_first.group(2).split()) >= 2:
        return role_first.group(2).strip(), clean_position(role_first.group(1))

    # Formato comum: pessoa primeiro, seguida do cargo.
    person_first = re.search(
        rf"\b(?:servidor(?:a)?|dr\.?|dra\.?|sr\.?|sra\.?|srta\.?)\s+({person_words})(?=,|\s*[–—-]\s*(?:crc|oab|crea)\b|\s+(?:para\s+)?(?:ocupar|exercer)\b|\s+para\s+(?:o\s+)?cargo\b|\s*,?\s+(?:do|no)\s+cargo\b)",
        appointment, re.I,
    )
    role = re.search(
        r"\b(?:(?:para\s+)?(?:ocupar|exercer)\s+o|para\s+o|do|no)\s+cargo\s+(?:de\s+)?(.+?)(?=,\s*lotad[oa]|,\s*em virtude|\s+lotad[oa]|\s+a partir|\s+com efeitos|$)",
        appointment, re.I,
    )
    if person_first and role and len(person_first.group(1).split()) >= 2:
        return person_first.group(1).strip(), clean_position(role.group(1))
    return None, None


def clean_position(value: str) -> str | None:
    value = normalize_text(value).strip(" ,.;:-")
    value = re.sub(r"^Agente Pol[ií]tico(?:\s+de)?\s+", "", value, flags=re.I)
    value = re.sub(r"^provimento\s+(?:em\s+comiss[aã]o|efetivo)\s+de\s+", "", value, flags=re.I)
    value = re.sub(r"\s+da\s+Secretaria Municipal\b.*$", "", value, flags=re.I)
    value = re.sub(r"\s+-\s+[A-Z]{2,8}$", "", value)
    return format_person(value) if value else None


def extract_agency(text: str) -> str | None:
    match = re.search(r"\bSecretaria Municipal de\s+([^,.;]{2,80})", text, re.I)
    if match:
        return normalize_text(match.group(1)).strip(" -")
    match = re.search(r"\blotad[oa](?:\(a\))?\s+na\s+([A-Z]{2,10})\b", text)
    if match:
        return match.group(1)
    match = re.search(r"\bProcuradoria Geral do Munic[ií]pio\b", text, re.I)
    return "Procuradoria Geral do Município" if match else None


def analyze_text(text: str, source: str, method: str) -> Result:
    result = Result(source=source, method=method)
    normalized = normalize_text(text)
    folded = fold(normalized)
    result.number, result.year = extract_number_year(normalized)
    filename_number_year = extract_number_year(Path(source).stem)
    if any(filename_number_year):
        filename_number, filename_year = filename_number_year
        if (result.number and filename_number != result.number) or (result.year and filename_year != result.year):
            result.warnings.append("Número/ano do conteúdo priorizado sobre o nome original")
        result.number = result.number or filename_number
        result.year = result.year or filename_year
    result.signed_date = extract_date(normalized)
    result.person, result.position = extract_person_position(normalized)
    if result.person:
        result.person = format_person(result.person)
    result.agency = extract_agency(normalized)
    result.sector = extract_sector(normalized)
    cues = sum(bool(re.search(p, folded)) for p in (
        r"\bportaria\b", r"\bresolve\b", r"\bno\s+cargo\b",
        r"\bpara\s+(?:exercer|ocupar)\b",
    ))
    has_appointment_verb = bool(re.search(r"\b(?:nomear|nomeia|nomeio)\b", folded))
    result.kind = "Nomeação" if has_appointment_verb and cues >= 2 else None
    result.confidence = (15 if result.number else 0) + (15 if result.year else 0) + \
                        (15 if result.person else 0) + (15 if result.position else 0) + \
                        (15 if result.sector else 0) + (15 if result.kind else 0) + min(10, cues * 2)
    if result.reason:
        pass
    elif not result.year:
        result.reason = "Ano da portaria não identificado no conteúdo nem no nome do arquivo"
    elif cues < 2 or not has_appointment_verb:
        result.reason = "Evidências combinadas insuficientes para classificar como nomeação"
    elif not all((result.number, result.person, result.position, result.sector, result.kind)):
        missing = [label for label, value in (("número", result.number), ("nome", result.person), ("cargo", result.position), ("tipo", result.kind), ("setor", result.sector)) if not value]
        result.reason = "Dados ausentes ou ambíguos: " + ", ".join(missing)
    else:
        result.status = "identificado"
        result.suggested = build_filename(
            result.number, result.year, result.kind, result.person, result.sector,
            extension=Path(source).suffix or ".pdf",
        )
    return result


def analyze(path: Path) -> Result:
    standard = parse_standard_filename(path.name)
    if standard:
        suggested = build_filename(
            standard["number"], standard["year"], standard["type"],
            standard["person"], standard["sector"], standard["period"], standard["contract"],
            standard["extension"], standard["copy_number"],
        )
        return Result(
            source=path.name, method="nome padronizado", number=standard["number"],
            year=standard["year"], person=standard["person"], kind=standard["type"],
            sector=standard["sector"], period=standard["period"], contract=standard["contract"],
            copy_number=standard["copy_number"],
            confidence=100, status="identificado", suggested=suggested,
        )
    # Os arquivos antigos de exoneração costumam ter os dados no próprio nome;
    # o fluxo binário desses .doc frequentemente não preserva o texto do ato.
    dismissal = parse_dismissal_filename(path.name)
    if dismissal:
        number, year, person, sector = dismissal
        suggested = f"Portaria nº {int(number):03d}-{year} - Exoneração - {normalize_person(person)}"
        if sector:
            suggested += f" - {sector}"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (exoneração)", number=number,
            year=year, person=normalize_person(person), sector=sector,
            kind="Exoneração", confidence=90 if sector else 80,
            status="identificado", suggested=suggested,
        )
    appointment = parse_appointment_filename(path.name)
    if appointment:
        number, year, person, sector = appointment
        suggested = f"Portaria nº {int(number):03d}-{year} - Nomeação - {normalize_person(person)}"
        if sector:
            suggested += f" - {sector}"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (nomeação)", number=number,
            year=year, person=normalize_person(person), sector=sector,
            kind="Nomeação", confidence=90 if sector else 80,
            status="identificado", suggested=suggested,
        )
    group_appointment = parse_group_appointment_filename(path.name)
    if group_appointment:
        # A few one-person files describe only the position in the filename; use the
        # document text when it contains a complete, unambiguous appointment.
        if path.suffix.casefold() == ".doc":
            try:
                text, method = extract_doc(path)
                content_result = analyze_text(text, path.name, method)
                if content_result.status == "identificado" and content_result.person and content_result.position:
                    return content_result
            except Exception:
                pass
        number, year, description, sector = group_appointment
        suggested = f"Portaria nº {int(number):03d}-{year} - Nomeação - {description}"
        if sector:
            suggested += f" - {sector}"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (nomeação coletiva)",
            number=number, year=year, position=description, sector=sector,
            kind="Nomeação", confidence=90 if sector else 80,
            status="identificado", suggested=suggested,
        )
    abono = parse_abono_filename(path.name)
    if abono:
        number, year, person = abono
        suggested = f"Portaria nº {int(number):03d}-{year} - Abono de Permanência - {normalize_person(person)}{path.suffix or '.doc'}"
        return Result(
            source=path.name, method="nome original (abono de permanência)",
            number=number, year=year, person=normalize_person(person),
            kind="Abono de Permanência", confidence=85,
            status="identificado", suggested=suggested,
        )
    leave = parse_temporary_leave_filename(path.name)
    if leave:
        number, year, person = leave
        suggested = f"Portaria nº {int(number):03d}-{year} - Afastamento Temporário - {normalize_person(person)}{path.suffix or '.doc'}"
        return Result(
            source=path.name, method="nome original (afastamento temporário)",
            number=number, year=year, person=normalize_person(person),
            kind="Afastamento Temporário", confidence=85,
            status="identificado", suggested=suggested,
        )
    commission = parse_commission_filename(path.name)
    if commission:
        number, year, description = commission
        suggested = f"Portaria nº {int(number):03d}-{year} - Comissão - {description}{path.suffix or '.doc'}"
        return Result(
            source=path.name, method="nome original (comissão)",
            number=number, year=year, kind="Comissão", confidence=85,
            status="identificado", suggested=suggested,
        )
    vacation = parse_vacation_premium_filename(path.name)
    if vacation:
        number, year, kind, person, sector = vacation
        suggested = f"Portaria nº {int(number):03d}-{year} - Férias Prêmio - {normalize_person(person)}"
        if sector:
            suggested += f" - {sector}"
        if kind == "Conversão de Férias-Prêmio":
            suggested += " - Conversão"
        elif kind == "Interrupção de Férias-Prêmio":
            suggested += " - Interrupção"
        elif kind == "Descanso de Férias-Prêmio":
            suggested += " - Descanso"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (férias-prêmio)",
            number=number, year=year, person=normalize_person(person),
            sector=sector, kind=kind, confidence=90 if sector else 85,
            status="identificado", suggested=suggested,
        )
    gratified = parse_gratified_function_filename(path.name)
    if gratified:
        number, year, person, function_level, sector = gratified
        suggested = f"Portaria nº {int(number):03d}-{year} - Função Gratificada - {normalize_person(person)}"
        if sector:
            suggested += f" - {sector}"
        suggested += f" - FG {function_level}"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (função gratificada)",
            number=number, year=year, person=normalize_person(person),
            position=f"FG {function_level}", sector=sector,
            kind="Função Gratificada", confidence=90 if sector else 85,
            status="identificado", suggested=suggested,
        )
    leave = parse_health_leave_filename(path.name)
    if leave:
        number, year, person, sectors, observation = leave
        license_type = "Licença Doença Família" if observation else "Licença Saúde"
        suggested = f"Portaria nº {int(number):03d}-{year} - {license_type} - {normalize_person(person)}"
        if sectors:
            suggested += f" - {sectors}"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (licença de saúde)",
            number=number, year=year, person=normalize_person(person),
            sector=sectors, kind=license_type,
            confidence=90 if sectors else 85, status="identificado", suggested=suggested,
        )
    relocation = parse_relocation_filename(path.name)
    if relocation:
        number, year, person, observation = relocation
        sectors = extract_relocation_sectors(path)
        suggested = f"Portaria nº {int(number):03d}-{year} - Relotação - {normalize_person(person)}"
        if sectors:
            suggested += f" - {sectors}"
        elif observation:
            suggested += f" - {observation}"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (relotação)",
            number=number, year=year, person=normalize_person(person),
            sector=sectors, kind="Relotação", period=observation, confidence=95 if sectors else 90,
            status="identificado", suggested=suggested,
        )
    varied = parse_varied_filename(path.name)
    if varied:
        number, year, kind, description = varied
        suggested = f"Portaria nº {int(number):03d}-{year} - {kind}"
        if description:
            suggested += f" - {description}"
        suggested += path.suffix or ".doc"
        return Result(
            source=path.name, method="nome original (ato diverso)",
            number=number, year=year, kind=kind, person=description or None,
            confidence=85, status="identificado", suggested=suggested,
        )
    try:
        if path.suffix.casefold() == ".doc":
            text, method = extract_doc(path)
        else:
            text, method = extract_pdf(path)
        return analyze_text(text, path.name, method)
    except Exception as exc:
        result = Result(source=path.name)
        result.reason = str(exc)
        return result


def parse_dismissal_filename(filename: str) -> tuple[str, str, str, str | None] | None:
    """Extrai número, ano e pessoa de nomes históricos de exoneração."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    if not re.search(r"(?<![a-z])exonera(?:r|cao)?(?![a-z])", fold(tail)):
        return None
    action = re.search(r"(?<![a-z])exonera(?:r|cao)?(?![a-z])", fold(tail))
    tail = tail[action.end():]
    tail = re.sub(r"^\s*(?:a\s+pedido)?\s*[_\s-]*", "", tail, flags=re.I)
    # Cargo costuma vir depois do nome em caixa alta ou colado a ele.
    folded_tail = fold(tail)
    role_markers = (
        "fiscal", "auxiliar", "enfermeir", "professor", "coordenador", "chefe",
        "supervisor", "tesoureiro", "assessor", "assistente", "diretor", "fg ",
        "vice diretor", "secretario", "sec controle", "sec adj", "secret", "doc",
    )
    stops = [folded_tail.find(marker) for marker in role_markers if folded_tail.find(marker) >= 0]
    if stops:
        tail = tail[:min(stops)]
    # Remove siglas e observações no fim do nome, como (SEPLAN) ou "SIC doc".
    sector = extract_sector(stem)
    tail = re.sub(r"\([^)]*\)|\b(?:SEMS|SEDUC|SEPLAN|SEMAP|SEG|SIC)\b", " ", tail, flags=re.I)
    person = re.sub(r"[_\s.-]+$", "", tail).strip(" _-.")
    person = re.sub(r"\s+", " ", person)
    if len(person.split()) < 2 or not re.search(r"[A-Za-zÀ-ÿ]", person):
        return None
    return str(int(header.group(1))), header.group(2), person, sector


def parse_appointment_filename(filename: str) -> tuple[str, str, str, str | None] | None:
    """Lê nomeações antigas cujo nome e setor aparecem no próprio nome do arquivo."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    action = re.match(r"\s*[-_ ]*nomeia\b\s*", fold(tail), re.I)
    if not action:
        return None
    tail = tail[action.end():].strip(" _-")
    sector_match = re.search(r"\s*\(([^()]*)\)(?:\s+II)?\s*$", tail, re.I)
    sector = None
    if sector_match:
        sector_text = sector_match.group(1).strip()
        # Preserve historical abbreviations that are no longer in the active sector list.
        sector = extract_sector(sector_text) or (sector_text.upper() if re.fullmatch(r"[A-Za-z]{2,12}", sector_text) else None)
        tail = tail[:sector_match.start()].strip(" _-")

    # Individual names occur as Person_Role or Role_Person.
    pieces = re.split(r"\s*[_]\s*|\s+-\s+", tail, maxsplit=1)
    role_words = r"(?:prof|professor|pni|pnii|ajud|assist|motorista|superv|coordenador|coorden|diretor|assessor|fisioterapeuta|servid|enfermeir|vigia|zelador)"
    person = None
    if len(pieces) == 2:
        left, right = (re.sub(r"\s+", " ", piece).strip(" _-") for piece in pieces)
        left_is_role = bool(re.search(rf"\b{role_words}", fold(left)))
        right_is_role = bool(re.search(rf"\b{role_words}", fold(right)))
        candidate = right if left_is_role else left if right_is_role else None
        if candidate:
            candidate = re.sub(r"^\d+\s*", "", candidate).strip()
            if len(candidate.split()) >= 2 and re.search(r"[A-Za-zÀ-ÿ]", candidate):
                person = candidate
    if not person:
        return None
    return str(int(header.group(1))), header.group(2), person, sector


def parse_group_appointment_filename(filename: str) -> tuple[str, str, str, str | None] | None:
    """Lê nomeações coletivas que listam quantidade/cargo, mas não o nome das pessoas."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    action = re.match(r"\s*[-_ ]*nomeia\b\s*", fold(tail), re.I)
    if not action:
        return None
    tail = tail[action.end():].strip(" _-")
    sector_match = re.search(r"\s*\(([^()]*)\)(?:\s+II)?\s*$", tail, re.I)
    sector = None
    if sector_match:
        sector_text = sector_match.group(1).strip()
        sector = extract_sector(sector_text) or (sector_text.upper() if re.fullmatch(r"[A-Za-z]{2,12}", sector_text) else None)
        tail = tail[:sector_match.start()].strip(" _-")
    description = re.sub(r"\s+", " ", tail.replace("_", " ")).strip(" _-")
    group_role = re.sub(r"\s+", " ", re.sub(r"^\d{1,2}\s*", "", fold(description))).strip(" -")
    if not re.fullmatch(
        r"(?:prof(?:essores?)?\s+pn\s*i{1,2}(?:\s+(?:geograf|historia|ciencias|ingles|matematica|portugues|ed fisica))?|"
        r"ajud\s+serv\s+gerais(?:\s*-\s*deficientes)?|aux\s+enfermagem|dentistas?|pni\s*-\s*deficientes)",
        group_role,
    ):
        return None
    return str(int(header.group(1))), header.group(2), description, sector


def parse_abono_filename(filename: str) -> tuple[str, str, str] | None:
    """Extrai dados de portarias antigas de concessão de abono de permanência."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = fold(stem[header.end():])
    marker = re.search(r"\b(?:concede|concess[aã]o|conceder)\s+abono\s+(?:de\s+)?perman[eê]ncia\s*[-_:]*\s*", tail, re.I)
    if not marker:
        marker = re.search(r"\babono\s+(?:de\s+)?permanencia\s*[-_:]*\s*", tail, re.I)
    if not marker:
        return None
    person = re.sub(r"\s+", " ", tail[marker.end():]).strip(" _-.")
    if len(person.split()) < 2:
        return None
    return str(int(header.group(1))), header.group(2), person


def parse_temporary_leave_filename(filename: str) -> tuple[str, str, str] | None:
    """Extrai dados de portarias que autorizam afastamento temporário."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    match = re.search(r"\bautorizar\s+(.+?)\s+a\s+desempenhar\b", fold(tail), re.I)
    if not match:
        return None
    person = re.sub(r"\s+", " ", tail[match.start(1):match.end(1)]).strip(" _-.")
    if len(person.split()) < 2:
        return None
    return str(int(header.group(1))), header.group(2), person


def parse_commission_filename(filename: str) -> tuple[str, str, str] | None:
    """Padroniza portarias de designação e composição de comissões."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = re.sub(r"^[\s_-]+", "", stem[header.end():]).strip()
    folded = fold(tail)
    if not any(word in folded for word in ("comissao", "substitui membro", "substitutos", "processo administrativo", "institui", "desiganr")):
        return None
    description = re.sub(r"[_\s]+", " ", tail).strip(" -_.")
    description = re.sub(r"[<>:\"/\\|?*]", "", description)
    description = re.sub(r"\s+", " ", description)
    if not description:
        return None
    return str(int(header.group(1))), header.group(2), description


def parse_vacation_premium_filename(filename: str) -> tuple[str, str, str, str, str | None] | None:
    """Extrai portarias de conversão, concessão ou interrupção de férias-prêmio."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    folded = fold(tail)
    # Formato histórico de 2008: "CONCEDE FÉRIAS PRÊMIO EM DESCANSO - Pessoa (Setor)".
    conceded_rest = re.search(
        r"\bconcede\s+ferias\s+premio\s+em\s+descanso\s*[-_:]*\s*(.+)$",
        folded, re.I,
    )
    if conceded_rest:
        person = tail[conceded_rest.start(1):conceded_rest.end(1)].strip(" _-.")
        sector_match = re.search(r"\(([^()]*)\)\s*$", person)
        sector = None
        if sector_match:
            sector_text = sector_match.group(1).strip()
            sector = extract_sector(sector_text) or (sector_text.upper() if re.fullmatch(r"[A-Za-z]{2,12}", sector_text) else None)
            person = person[:sector_match.start()].strip(" _-.")
        if len(person.split()) >= 2:
            return str(int(header.group(1))), header.group(2), "Descanso de Férias-Prêmio", person, sector
    # Padrão já normalizado: Férias-Prêmio - Pessoa - Conversão/Interrupção.
    canonical = re.search(
        r"ferias[- ]premio\s*-\s*(.+?)(?:\s*-\s*(sems|seduc|sesp|sefin))?\s*-\s*(conversao|interrupcao|descanso)(?:\s*-\s*(sems|seduc|sesp|sefin))?\s*$",
        folded, re.I,
    )
    if canonical:
        person = tail[canonical.start(1):canonical.end(1)].strip(" _-.")
        sector_value = canonical.group(2) or canonical.group(4)
        sector = sector_value.upper() if sector_value else None
        kind_key = canonical.group(3).casefold()
        kind = {"conversao": "Conversão de Férias-Prêmio", "interrupcao": "Interrupção de Férias-Prêmio", "descanso": "Descanso de Férias-Prêmio"}[kind_key]
        return str(int(header.group(1))), header.group(2), kind, person, sector
    old_canonical = re.search(
        r"(?:conversao de ferias-premio|interrupcao de ferias-premio)\s*-\s*(.+?)(?:\s*-\s*(sems|seduc|sesp|sefin))?\s*$",
        folded, re.I,
    )
    if old_canonical:
        person = tail[old_canonical.start(1):old_canonical.end(1)].strip(" _-.")
        sector = old_canonical.group(2).upper() if old_canonical.group(2) else None
        kind = "Interrupção de Férias-Prêmio" if folded.lstrip(" -_").startswith("interrupcao") else "Conversão de Férias-Prêmio"
        return str(int(header.group(1))), header.group(2), kind, person, sector
    plain_canonical = re.search(
        r"ferias[- ]premio\s*-\s*(.+?)(?:\s*-\s*(sems|seduc|sesp|sefin))?\s*$",
        folded, re.I,
    )
    if plain_canonical:
        person = tail[plain_canonical.start(1):plain_canonical.end(1)].strip(" _-.")
        sector = plain_canonical.group(2).upper() if plain_canonical.group(2) else None
        return str(int(header.group(1))), header.group(2), "Descanso de Férias-Prêmio", person, sector
    patterns = (
        (r"interromper\s+ferias\s+premio\s*[-_:]*\s*(.+)$", "Interrupção de Férias-Prêmio"),
        (r"conversao\s+ferias\s+premio(?:\s+em\s+especie)?\s*[-_:]*\s*(.+)$", "Conversão de Férias-Prêmio"),
        (r"ferias\s+premio\s*[_-]+\s*(.+)$", "Descanso de Férias-Prêmio"),
    )
    match = None
    kind = ""
    for pattern, candidate_kind in patterns:
        match = re.search(pattern, folded, re.I)
        if match:
            kind = candidate_kind
            break
    if not match:
        return None
    person = tail[match.start(1):match.end(1)]
    person = re.sub(r"\bmat\.?\s*\d+\b", " ", person, flags=re.I)
    sector_matches = re.findall(r"\b(SEMS|SEDUC|SESP|SEFIN)\b", person, re.I)
    sector = sector_matches[0].upper() if len(set(s.upper() for s in sector_matches)) == 1 else None
    person = re.sub(r"\([^)]*\)", " ", person)
    person = re.sub(r"\b(?:SEMS|SEDUC|SESP|SEFIN)\b", " ", person, flags=re.I)
    person = re.sub(r"\s+", " ", person).strip(" _-.")
    if len(person.split()) < 2:
        return None
    return str(int(header.group(1))), header.group(2), kind, person, sector


def parse_gratified_function_filename(filename: str) -> tuple[str, str, str, str, str | None] | None:
    """Lê nomes históricos de portarias que nomeiam pessoas para FG."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    folded = fold(tail)
    canonical = re.search(
        r"^\s*[-_]*\s*funcao gratificada\s*-\s*(.+?)(?:\s*-\s*(seplan|sefin|seduc|sedeso|semosp|sems|segov))?\s*-\s*fg\s*(\d{1,2})(?:\s*-\s*(seplan|sefin|seduc|sedeso|semosp|sems|segov))?\s*$",
        folded, re.I,
    )
    if canonical:
        person = tail[canonical.start(1):canonical.end(1)].strip(" _-.")
        sector_value = canonical.group(2) or canonical.group(4)
        sector = sector_value.upper() if sector_value else None
        return str(int(header.group(1))), header.group(2), person, canonical.group(3).zfill(2), sector
    function = re.search(r"\bfg\s*(\d{1,2})\s*[_-]+\s*", folded, re.I)
    if not function:
        return None
    person_start = function.end()
    person_end = len(tail)
    sector = None
    sector_match = re.search(r"(?:\(|-)\s*(seplan|sefin|seduc|sedeso|semosp|sem[s]?|seg|saude)\s*\)?\s*$", folded, re.I)
    if sector_match:
        person_end = sector_match.start()
        sector_code = sector_match.group(1).casefold()
        sector = "SEMS" if sector_code in {"sem", "sems", "saude"} else "SEGOV" if sector_code == "seg" else sector_code.upper()
    person = re.sub(r"\s+", " ", tail[person_start:person_end]).strip(" _-.")
    if len(person.split()) < 2:
        return None
    return str(int(header.group(1))), header.group(2), person, function.group(1).zfill(2), sector


def parse_health_leave_filename(filename: str) -> tuple[str, str, str, str | None, str | None] | None:
    """Extrai licenças de saúde e licenças por doença na família do nome original."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    folded = fold(tail)
    # Reprocessa os nomes normalizados, inclusive a antiga anotação final.
    canonical = re.search(r"licenca\s+(saude|doenca\s+familia)\s*[-_:]+\s*(.+)$", folded, re.I)
    if canonical:
        body_start = canonical.start(2)
        body_end = len(tail)
        body_folded = canonical.group(2).strip()
        observation = "Doença na Família" if canonical.group(1).startswith("doenca") else None
        old_observation = re.search(r"\s*-\s*doenca\s+na\s+familia\s*$", body_folded, re.I)
        if old_observation:
            body_end = body_start + old_observation.start()
            observation = "Doença na Família"
        body = tail[body_start:body_end].strip(" _-.")
        sector_codes = {
            "sems": "SEMS", "sefin": "SEFIN", "seduc": "SEDUC", "sesp": "SESP",
            "sarh": "SARH", "seg": "SEGOV", "segov": "SEGOV", "semap": "SEMAP",
            "sedeso": "SEDESO", "semosp": "SEMOSP", "seplan": "SEPLAN", "sic": "SIC",
        }
        parts = [part.strip() for part in body.split("-") if part.strip()]
        sectors = []
        while parts and parts[-1].casefold() in sector_codes:
            sectors.insert(0, sector_codes[parts.pop().casefold()])
        person = re.sub(r"\s+", " ", " ".join(parts)).strip(" _-.")
        if len(person.split()) >= 2:
            return str(int(header.group(1))), header.group(2), person, " - ".join(dict.fromkeys(sectors)) or None, observation
    action = re.search(r"licenca\s+(por\s+doenca\s+na\s+familia|saude)", folded, re.I)
    if not action:
        return None
    observation = "Doença na Família" if action.group(1).startswith("por") else None
    person_start = action.end()
    person_tail = tail[person_start:].strip(" _-.")
    sector_codes = {
        "sems": "SEMS", "sefin": "SEFIN", "seduc": "SEDUC", "sesp": "SESP",
        "sarh": "SARH", "seg": "SEGOV", "segov": "SEGOV", "semap": "SEMAP",
        "sedeso": "SEDESO", "semosp": "SEMOSP", "seplan": "SEPLAN", "sic": "SIC",
    }
    sectors = [sector_codes[code.casefold()] for code in re.findall(
        r"\(\s*(SEMS|SEFIN|SEDUC|SESP|SARH|SEGOV|SEG|SEMAP|SEDESO|SEMOSP|SEPLAN|SIC)\s*\)",
        person_tail, re.I,
    )]
    person_tail = re.sub(r"\(\s*(?:SEMS|SEFIN|SEDUC|SESP|SARH|SEGOV|SEG|SEMAP|SEDESO|SEMOSP|SEPLAN|SIC)\s*\)", " ", person_tail, flags=re.I)
    person = re.sub(r"\s+", " ", person_tail).strip(" _-.")
    if len(person.split()) < 2:
        return None
    unique_sectors = list(dict.fromkeys(sectors))
    return str(int(header.group(1))), header.group(2), person, " - ".join(unique_sectors) if unique_sectors else None, observation


def parse_relocation_filename(filename: str) -> tuple[str, str, str, str | None] | None:
    """Extrai relotações a partir dos nomes originais dos documentos."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})\s*[-_]\s*(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():]
    folded = fold(tail)
    action = re.search(r"relotacao\s*[_-]*\s*", folded, re.I)
    if not action:
        return None
    person_tail = tail[action.end():].strip(" _-.")
    person_tail = re.sub(r"\s+doc$", "", person_tail, flags=re.I).strip(" _-.")
    observation = None
    movement = re.search(r"\bsemci\s+para\s+seg(?:\s+c)?\s*$", fold(person_tail), re.I)
    if movement:
        observation = "SEMCI para SEG"
        person_tail = person_tail[:movement.start()].strip(" _-.")
    else:
        health = re.search(r"\s*[-_]\s*saude\s*$", fold(person_tail), re.I)
        if health:
            observation = "Saúde"
            person_tail = person_tail[:health.start()].strip(" _-.")
    person = re.sub(r"\s+", " ", person_tail).strip(" _-.")
    if len(person.split()) < 2:
        return None
    return str(int(header.group(1))), header.group(2), person, observation


def parse_varied_filename(filename: str) -> tuple[str, str, str, str] | None:
    """Padroniza os atos diversos cujo tipo e descrição constam no nome original."""
    stem = Path(filename).stem
    header = re.match(r"\s*portaria\s+n[º°o]?\s*(\d{1,5})(?:\s*[-_]\s*|\s+)(20\d{2})(?!\d)", stem, re.I)
    if not header:
        return None
    tail = stem[header.end():].strip(" _-.")
    folded = fold(tail)
    canonical = re.match(r"(abono de permanencia|afastamento temporario)\s*-\s*(.+)$", folded, re.I)
    if canonical:
        description = tail[canonical.start(2):canonical.end(2)].strip(" _-.")
        kind = "Abono de Permanência" if canonical.group(1).startswith("abono") else "Afastamento Temporário"
        return str(int(header.group(1))), header.group(2), kind, normalize_person(description)
    actions = (
        (r"concede\s+afast\s+temporario", "Afastamento Temporário"),
        (r"interrompe\s+afast\s+temporario", "Interrupção de Afastamento Temporário"),
        (r"licenca\s+ativ(?:idade)?\s+politica", "Licença para Atividade Política"),
        (r"licenca\s+acid\s+trabalho", "Licença por Acidente de Trabalho"),
        (r"licenca\s+adocao", "Licença Adoção"),
        (r"aposenta\s+idade", "Aposentadoria por Idade"),
        (r"aposenta\s+compulsoria", "Aposentadoria Compulsória"),
        (r"aposenta\s+invalidez", "Aposentadoria por Invalidez"),
        (r"advertencia", "Advertência"),
        (r"(?:distituir|destituir)", "Destituição"),
        (r"substituicao", "Substituição"),
        (r"averba\s+tempo\s+servico\s+militar", "Averbação de Tempo de Serviço Militar"),
        (r"(?:exonerar|exonera|exoenra)", "Exoneração"),
        (r"determinacao\s+reenquadramento", "Determinação de Reenquadramento"),
        (r"suspensao\s+convertida\s+em\s+multa", "Suspensão Convertida em Multa"),
        (r"suspensao\s+e\s+ressarcimento", "Suspensão e Ressarcimento"),
        (r"suspessao\s+dos\s+efeitos", "Suspensão dos Efeitos"),
        (r"designa", "Designação"),
        (r"prorroga", "Prorrogação"),
        (r"interrompe\s+licenca\s+sem\s+remuneracao", "Interrupção de Licença sem Remuneração"),
        (r"licenca\s+por\s+acidente\s+de\s+trabalho", "Licença por Acidente de Trabalho"),
        (r"licenca\s+acidente\s+de\s+trabalho", "Licença por Acidente de Trabalho"),
        (r"licenca\s+sem\s+remuneracao", "Licença sem Remuneração"),
        (r"licenca\s+gestacao", "Licença Gestação"),
        (r"licenca\s+remunerada", "Licença Remunerada"),
        (r"torn(?:a|ar)\s+sem\s+efeito", "Tornar sem Efeito"),
        (r"declara\s+vago", "Declaração de Vacância"),
        (r"concede\s+apostilamento", "Apostilamento"),
        (r"reenquadra", "Reenquadramento"),
        (r"disponibiliza", "Disponibilização"),
        (r"demite", "Demissão"),
        (r"reintegra", "Reintegração"),
        (r"revoga", "Revogação"),
        (r"retificar?", "Retificação"),
        (r"pensao", "Pensão"),
        (r"repreensao", "Repreensão"),
        (r"designar", "Designação"),
        (r"readaptar", "Readaptação"),
        (r"abono\s+de\s+permanencia", "Abono de Permanência"),
        (r"afastamento\s+temporario", "Afastamento Temporário"),
    )
    for pattern, kind in actions:
        action = re.match(pattern, folded, re.I)
        if not action:
            continue
        description = tail[action.end():].strip(" _-.")
        description = re.sub(r"\s+doc$", "", description, flags=re.I).strip(" _-.")
        description = re.sub(r"[_\s]+", " ", description).strip()
        description = re.sub(r"\s+modelo$", "", description, flags=re.I).strip(" _-.")
        if description:
            sector_map = {
                "sems": "SEMS", "sefin": "SEFIN", "seduc": "SEDUC", "sesp": "SESP",
                "sarh": "SARH", "seg": "SEGOV", "segov": "SEGOV", "semap": "SEMAP",
                "sedeso": "SEDESO", "semosp": "SEMOSP", "seplan": "SEPLAN", "semci": "SEMCI",
                "sic": "SIC", "secom": "SECOM", "seltc": "SELTC", "sema": "SEMA",
                "semma": "SEMMA", "semascad": "SEMASCAD", "semear": "SEMEAR", "sedes": "SEDES",
            }
            found_sectors = list(dict.fromkeys(
                sector_map[code.casefold()] for code in re.findall(
                    r"\b(SEMS|SEFIN|SEDUC|SESP|SARH|SEGOV|SEG|SEMAP|SEDESO|SEMOSP|SEPLAN|SEMCI|SIC|SECOM|SELTC|SEMA|SEMMA|SEMASCAD|SEMEAR|SEDES)\b",
                    fold(description), re.I,
                )
            ))
            sector_suffix = r"(?:\s*[-_()]?\s*(?:SEMS|SEFIN|SEDUC|SESP|SARH|SEGOV|SEG|SEMAP|SEDESO|SEMOSP|SEPLAN|SEMCI|SIC|SECOM|SELTC|SEMA|SEMMA|SEMASCAD|SEMEAR|SEDES)\s*[-_()]*)+$"
            description = re.sub(sector_suffix, "", description, flags=re.I).strip(" _-.")
            if kind == "Demissão":
                description = re.sub(r"^a\s+pedido\s*[_\s-]*", "", description, flags=re.I)
                roles = ("fiscal", "enfermeir", "auxiliar", "coordenador", "chefe", "supervisor", "tesoureiro", "assessor", "assistente", "professor")
                folded_description = fold(description)
                role_positions = [folded_description.find(role) for role in roles if folded_description.find(role) >= 0]
                if role_positions:
                    description = description[:min(role_positions)].strip(" _-.")
            description = normalize_person(description)
            if found_sectors:
                description += " - " + " - ".join(found_sectors)
        return str(int(header.group(1))), header.group(2), kind, description
    return None


def extract_relocation_sectors(path: Path) -> str | None:
    """Lê as secretarias de origem e destino descritas no texto da relotação."""
    if path.suffix.casefold() != ".doc":
        return None
    try:
        text, _ = extract_doc(path)
    except Exception:
        return None
    folded = fold(text)
    codes = "procuradoria(?: geral(?: do municipio)?)?|educacao|saude|semma|sema|sem[m]?ada|seltc|sems|sefin|seduc|sesp|sarh|segov|seg|semap|sedeso|semosp|seplan|semci|sic|secom|sedec"
    match = re.search(rf"\b(?:de|do|da)\s+({codes})\s+para\s+(?:a\s+|o\s+)?({codes})\b", folded)
    if not match:
        return None
    aliases = {
        "procuradoria": "PGM", "procuradoria geral": "PGM", "procuradoria geral do municipio": "PGM",
        "educacao": "SEDUC", "saude": "SEMS", "semma": "SEMA",
    }
    origin = aliases.get(match.group(1), match.group(1).upper())
    destination = aliases.get(match.group(2), match.group(2).upper())
    return f"{origin} - {destination}"


def available_destination(source: Path, name: str) -> Path | None:
    candidate = source.with_name(name)
    if candidate.name.casefold() == source.name.casefold():
        return candidate
    if candidate.exists():
        return None
    return candidate


def identical_doc_text(first: Path, second: Path) -> bool:
    if first.suffix.casefold() != ".doc" or second.suffix.casefold() != ".doc":
        return False
    try:
        first_text, _ = extract_doc(first)
        second_text, _ = extract_doc(second)
        return normalize_text(first_text) == normalize_text(second_text)
    except Exception:
        return False


def duplicate_destination(source: Path, existing: Path, result: Result,
                          planned_names: set[str]) -> Path | None:
    """Aplica nome baseado no conteúdo, preservando cópias de texto idêntico."""
    if not identical_doc_text(source, existing):
        return None
    for copy_number in range(1, 1000):
        name = build_filename(
            result.number, result.year, result.kind, result.person, result.sector,
            result.period, result.contract, source.suffix, copy_number,
        )
        candidate = source.with_name(name)
        if not candidate.exists() and candidate.name.casefold() not in planned_names:
            result.copy_number = copy_number
            result.warnings.append("Conteúdo igual ao destino existente; cópia preservada com sufixo numérico")
            return candidate
    return None


def run(folder: Path, dry_run: bool = True, limit: int | None = None, report: Path | None = None) -> list[Result]:
    if not folder.is_dir():
        raise NotADirectoryError(folder)
    files = sorted((p for p in folder.iterdir() if p.is_file() and not p.name.startswith("~$") and p.suffix.casefold() in {".pdf", ".doc"}), key=lambda p: p.name.casefold())
    if limit is not None:
        files = files[:limit]
    if not files:
        print("Nenhum PDF ou .doc legado encontrado.")
    results: list[Result] = []
    planned_names: set[str] = set()
    folder_type = fold(folder.name)
    if "exoner" in folder_type:
        default_report = "portarias_exoneracao_resultados.jsonl"
    elif "abono" in folder_type:
        default_report = "portarias_abono_resultados.jsonl"
    elif "afastamento" in folder_type:
        default_report = "portarias_afastamento_resultados.jsonl"
    elif "comiss" in folder_type:
        default_report = "portarias_comissao_resultados.jsonl"
    elif "ferias" in folder_type:
        default_report = "portarias_ferias_premio_resultados.jsonl"
    elif "fun" in folder_type and "gratificada" in folder_type:
        default_report = "portarias_funcao_gratificada_resultados.jsonl"
    elif "licen" in folder_type:
        default_report = "portarias_licenca_saude_resultados.jsonl"
    elif "relot" in folder_type:
        default_report = "portarias_relotacao_resultados.jsonl"
    elif "variad" in folder_type:
        default_report = "portarias_variadas_resultados.jsonl"
    else:
        default_report = "portarias_nomeacao_resultados.jsonl"
    log_path = (report or (ROOT / default_report)).resolve()
    log_path.parent.mkdir(parents=True, exist_ok=True)
    for source in files:
        result = analyze(source)
        if result.suggested:
            dest = available_destination(source, result.suggested)
            if dest is None:
                existing = source.with_name(result.suggested)
                dest = duplicate_destination(source, existing, result, planned_names)
                if dest:
                    result.suggested = dest.name
            if dest is None or (dest.name.casefold() in planned_names and dest.name.casefold() != source.name.casefold()):
                result.status = "revisar"
                result.reason = "Destino já existe ou foi sugerido para outro arquivo; original preservado"
                result.suggested = None
            else:
                planned_names.add(dest.name.casefold())
                if not dry_run and dest != source:
                    try:
                        source.rename(dest)  # No sobrescrita no Windows se o destino existir.
                        result.status = "renomeado"
                    except OSError as exc:
                        result.status = "revisar"
                        result.reason = f"Falha ao renomear; original mantido: {exc}"
        results.append(result)
        print(json.dumps(asdict(result), ensure_ascii=False))
    with log_path.open("a", encoding="utf-8") as log:
        for result in results:
            log.write(json.dumps(asdict(result), ensure_ascii=False) + "\n")
    return results


def main() -> int:
    parser = argparse.ArgumentParser(description="Identifica portarias antigas de nomeação ou exoneração em PDF ou .doc legado.")
    parser.add_argument("pasta", type=Path, help="Pasta que contém PDFs ou arquivos .doc")
    parser.add_argument("--renomear", action="store_true", help="Executa a renomeação (padrão: simulação)")
    parser.add_argument("--limite", type=int, help="Limita a quantidade de PDFs processados")
    parser.add_argument("--relatorio", type=Path, help="Caminho do relatório JSONL")
    args = parser.parse_args()
    results = run(args.pasta, dry_run=not args.renomear, limit=args.limite, report=args.relatorio)
    print(f"Arquivos analisados: {len(results)} | revisão manual: {sum(r.status == 'revisar' for r in results)} | modo: {'renomeação' if args.renomear else 'simulação'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
