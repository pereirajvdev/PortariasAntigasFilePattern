"""Identifica portarias de nomeação pelo conteúdo do PDF e sugere nomes seguros."""

from __future__ import annotations

import argparse
import json
import os
import re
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
    """Extrai texto ANSI do fluxo WordDocument sem converter o .doc e sem OCR."""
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
    result.confidence = (15 if result.number else 0) + (15 if result.year == "2009" else 0) + \
                        (15 if result.person else 0) + (15 if result.position else 0) + \
                        (15 if result.sector else 0) + (15 if result.kind else 0) + min(10, cues * 2)
    if result.reason:
        pass
    elif result.year != "2009":
        result.reason = "Ano 2009 não confirmado no conteúdo"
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
    files = sorted((p for p in folder.iterdir() if p.is_file() and p.suffix.casefold() in {".pdf", ".doc"}), key=lambda p: p.name.casefold())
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
