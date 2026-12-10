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
    from .naming import build_filename, extract_sector, fold, format_name_sector_observation, normalize_person, parse_standard_filename
except ImportError:
    from naming import build_filename, extract_sector, fold, format_name_sector_observation, normalize_person, parse_standard_filename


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
    people: list[str] = field(default_factory=list)
    position: str | None = None
    description: str | None = None
    agency: str | None = None
    sector: str | None = None
    kind: str | None = None
    period: str | None = None
    contract: bool = False
    copy_number: int | None = None
    confidence: int = 0
    confidence_label: str = "Baixa"
    status: str = "revisar"
    suggested: str | None = None
    reason: str = ""
    warnings: list[str] = field(default_factory=list)
    evidence: list[dict] = field(default_factory=list)
    related_acts: list[str] = field(default_factory=list)
    divergences: list[str] = field(default_factory=list)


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
        for page_number, page in enumerate(pdf, start=1):
            direct = page.get_text("text").strip()
            word_count = len(re.findall(r"[A-Za-zÀ-ÿ]{3,}", direct))
            damaged = direct.count("\ufffd") + direct.count("\x00")
            if len(direct) >= 80 and word_count >= 6 and damaged <= max(2, len(direct) // 100):
                chunks.append(f"\f[PAGE {page_number}]\n{direct}")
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
                chunks.append(f"\f[PAGE {page_number}]\n{proc.stdout}")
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
    _, document_year = extract_number_year(text)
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
            if document_year:
                return date(int(document_year), months.index(signature[2]) + 1, day).isoformat()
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


def operative_text(text: str) -> str:
    resolve = re.search(r"\bresolve\b\s*:?", text, re.I)
    body = text[resolve.end():] if resolve else text
    closing = re.search(r"\b(?:dado e passado|assinado|lavrado)\b", body, re.I)
    return body[:closing.start()] if closing else body


def classify_act(text: str) -> tuple[str | None, re.Match | None]:
    folded = fold(text)
    rules = (
        (r"\b(?:comissao|comissoes)\b", "Comissão"),
        (r"\b(?:tornar|torna)\s+sem\s+efeito\b", "Tornar sem Efeito"),
        (r"\bretific(?:a|ar|acao)\w*\b", "Retificação"),
        (r"\brevog(?:a|ar|acao)\w*\b", "Revogação"),
        (r"\bsubstitu(?:i|ir|icao|indo)\w*\b", "Substituição"),
        (r"\brelot(?:a|ar|acao)\w*\b", "Relotação"),
        (r"\bexoner(?:a|ar|acao)\w*\b", "Exoneração"),
        (r"\bdemit(?:e|ir|ido|ida|iu|issao)\w*\b", "Demissão"),
        (r"\baposent(?:a|ar|adoria|ado|ada)\w*\b", "Aposentadoria"),
        (r"\bferias\s*[- ]\s*premio\b", "Férias-Prêmio"),
        (r"\blicenca\b.{0,50}\b(?:gestacao|gravidez)\b", "Licença Gestação"),
        (r"\blicenca\b.{0,50}\badocao\b", "Licença Adoção"),
        (r"\blicenca\b.{0,80}\b(?:atividade|ativ)\s+politica\b", "Licença para Atividade Política"),
        (r"\blicenca\b.{0,80}\bacidente\s+de\s+trabalho\b", "Licença por Acidente de Trabalho"),
        (r"\blicenca\b.{0,80}\b(?:doenca\s+na\s+familia|familia)\b", "Licença Doença Família"),
        (r"\blicenca\b.{0,60}\bsem\s+remuneracao\b", "Licença sem Remuneração"),
        (r"\blicenca\b", "Licença Saúde"),
        (r"\bdesign(?:a|ar|ado|ada|acao)\w*\b", "Designação"),
        (r"\bnome(?:a|ar|acao|ado|ada)\w*\b", "Nomeação"),
        (r"\bdeclara(?:r|cao)\w*\b.{0,60}\bvag[oa]\b", "Declaração de Vacância"),
        (r"\bpensao\b", "Pensão"),
        (r"\babono\s+(?:de\s+)?permanencia\b", "Abono de Permanência"),
        (r"\bfuncao\s+gratificada\b", "Função Gratificada"),
        (r"\bdisponibiliz\w*\b", "Disponibilização"),
        (r"\breintegr\w*\b", "Reintegração"),
        (r"\breadapt\w*\b", "Readaptação"),
        (r"\breenquadr\w*\b", "Reenquadramento"),
        (r"\bapostil\w*\b", "Apostilamento"),
        (r"\baverb\w*\b", "Averbação"),
        (r"\bprorrog\w*\b", "Prorrogação"),
        (r"\badvertencia\b", "Advertência"),
        (r"\brepreensao\b", "Repreensão"),
        (r"\bsuspensao\s+convertida\s+em\s+multa\b", "Suspensão Convertida em Multa"),
        (r"\bsuspensao\s+e\s+ressarcimento\b", "Suspensão e Ressarcimento"),
        (r"\bsuspensao\s+dos\s+efeitos\b", "Suspensão dos Efeitos"),
        (r"\bsuspensao\b", "Suspensão"),
    )
    for pattern, kind in rules:
        match = re.search(pattern, folded, re.I)
        if not match:
            continue
        context = folded[match.start():match.start() + 180]
        if kind == "Aposentadoria":
            if "compulsoria" in context:
                kind = "Aposentadoria Compulsória"
            elif "invalidez" in context:
                kind = "Aposentadoria por Invalidez"
            elif "idade" in context:
                kind = "Aposentadoria por Idade"
        elif kind == "Férias-Prêmio":
            context = folded[max(0, match.start() - 80):match.start() + 120]
            if "convers" in context:
                kind = "Conversão de Férias-Prêmio"
            elif "interromp" in context:
                kind = "Interrupção de Férias-Prêmio"
            elif "descanso" in context:
                kind = "Descanso de Férias-Prêmio"
        return kind, match
    return None, None


def extract_people_from_operative(text: str) -> list[tuple[str, re.Match]]:
    token = r"[A-ZÀ-ÖØ-Þ][A-ZÀ-ÖØ-Þa-zà-ÿ'’.-]*"
    particle = r"(?:de|da|do|das|dos|e|d['’])"
    name = rf"{token}(?:\s+(?:{particle}\s+)?{token}){{1,8}}"
    pattern = re.compile(
        rf"\b(?:sr\.?|sra\.?|senhor|senhora)\s+({name})"
        rf"(?=\s*(?:,|;|\.|\r|\n)|\s+(?:matr[ií]cula|ocupante|lotad[oa]|servidor|no\s+cargo))",
        re.I,
    )
    found: list[tuple[str, re.Match]] = []
    seen: set[str] = set()
    for match in pattern.finditer(text):
        value = re.sub(r"\s+", " ", match.group(1)).strip(" ,;.")
        key = fold(value)
        if key not in seen and len(value.split()) >= 2:
            seen.add(key)
            found.append((value, match))
    servant_pattern = re.compile(
        rf"\bservidor(?:a)?\s+({name})(?=\s*,\s*(?:matr[ií]cula|ocupante\s+do\s+cargo)|\s+matr[ií]cula)",
        re.I,
    )
    for match in servant_pattern.finditer(text):
        value = re.sub(r"\s+", " ", match.group(1)).strip(" ,;.")
        if fold(value).startswith(("ocupante ", "lotado ", "lotada ", "do cargo ", "no cargo ")):
            continue
        key = fold(value)
        if key not in seen and len(value.split()) >= 2:
            seen.add(key)
            found.append((value, match))
    if re.search(r"\bcandidato(?:s)?\s+abaixo\b", fold(text)):
        row_pattern = re.compile(
            rf"^\s*\d{{1,3}}\s*[^\w\r\n]{{0,3}}\s*({name})\s*[-–—]\s*\d{{1,3}}\s*[ºª°]?",
            re.I | re.M,
        )
        for match in row_pattern.finditer(text.replace("\r", "\n")):
            value = re.sub(r"\s+", " ", match.group(1)).strip(" ,;.")
            key = fold(value)
            if key not in seen and len(value.split()) >= 2:
                seen.add(key)
                found.append((value, match))
    return found


def extract_position_from_operative(text: str) -> tuple[str | None, re.Match | None]:
    text = text.replace("\r", "\n")
    pattern = re.compile(
        r"\b(?:ocupante\s+do\s+cargo(?:\s+de)?|cargo(?:\s+comissionado)?(?:\s+de)?|"
        r"no\s+cargo(?:\s+comissionado)?(?:\s+de)?|para\s+exercer\s+o\s+cargo(?:\s+de)?|"
        r"fun[cç][aã]o(?:\s+gratificada)?(?:\s+de)?)\s+([^,.;\n]+?)"
        r"(?=\s+(?:a|o)\s+(?:sr\.?|sra\.?|senhor|senhora)\b|,|;|\.|\n)",
        re.I,
    )
    match = pattern.search(text)
    if not match:
        return None, None
    return clean_position(re.sub(r"\s+", " ", match.group(1)).strip(" -,:.")), match


def text_evidence(text: str, label: str, value: str | None, method: str,
                  match: re.Match | None = None) -> dict | None:
    if not value:
        return None
    start = match.start() if match else -1
    end = match.end() if match else -1
    if start < 0:
        index = text.casefold().find(value.casefold())
        if index >= 0:
            start, end = index, index + len(value)
    if start < 0 and label in {"Tipo do ato", "Descrição do ato"}:
        resolve = re.search(r"\bresolve\b", text, re.I)
        start = resolve.start() if resolve else 0
        end = min(len(text), start + 180)
    if start < 0 and label == "Data":
        closing = list(re.finditer(r"\b(?:dado e passado|assinado|lavrado)\b", text, re.I))
        if closing:
            start = closing[-1].start()
            end = min(len(text), start + 220)
    if start < 0:
        return {"campo": label, "valor": value, "trecho": None, "pagina": None, "metodo": method}
    page = text[:start].count("\f") + 1 if "\f" in text else None
    excerpt = re.sub(r"\s+", " ", text[max(0, start - 70):min(len(text), end + 90)]).strip()
    return {"campo": label, "valor": value, "trecho": excerpt, "pagina": page, "metodo": method}


def classify_period(text: str) -> str | None:
    folded = fold(text)
    match = re.search(r"\bpor\s+(?:um\s+)?periodo\s+de\s+([^,.;]{1,90})", folded, re.I)
    if not match:
        return None
    return re.sub(r"\s+", " ", match.group(1)).strip()


def extract_related_acts(text: str, main_number: str | None, main_year: str | None) -> list[str]:
    acts = []
    for match in re.finditer(r"\bportaria\s*(?:n[º°.]?\s*)?(\d{1,5})\s*[-/_ ]\s*(20\d{2})", text, re.I):
        item = f"{int(match.group(1))}-{match.group(2)}"
        if item != f"{main_number}-{main_year}" and item not in acts:
            acts.append(item)
    return acts


def build_content_suggestion(result: Result, extension: str) -> str | None:
    if not result.number or not result.year or not result.kind:
        return None
    details = result.person or result.description
    if not details:
        return None
    parts = [f"Portaria nº {int(result.number):03d}-{result.year}", result.kind,
             format_name_sector_observation(details, result.sector, result.position)]
    if result.period:
        parts.append(normalize_person(result.period))
    safe = re.sub(r'[<>:"/\\|?*]', "", " - ".join(parts)).rstrip(" .")
    return safe + (extension if extension.startswith(".") else f".{extension}")


def clean_filename_person(value: str | None) -> str | None:
    if not value:
        return None
    candidate = re.sub(r"\([^)]*\)", " ", value)
    candidate = candidate.split("_")[0]
    candidate = candidate.split(" - ", 1)[0]
    candidate = re.sub(r"\s+", " ", candidate).strip(" _-.")
    return candidate if len(candidate.split()) >= 2 else None


def names_equivalent(first: str, second: str) -> bool:
    particles = {"de", "da", "do", "das", "dos", "e", "d"}
    a = re.findall(r"[a-z]+", fold(first))
    b = re.findall(r"[a-z]+", fold(second))
    i = j = 0
    while i < len(a) and j < len(b):
        left, right = a[i], b[j]
        if left == right or (len(left) <= 2 and left not in particles and right.startswith(left)) or \
                (len(right) <= 2 and right not in particles and left.startswith(right)):
            i += 1
            j += 1
        elif left in particles:
            i += 1
        elif right in particles:
            j += 1
        else:
            return False
    return all(token in particles for token in a[i:]) and all(token in particles for token in b[j:])


def kinds_equivalent(first: str, second: str) -> bool:
    a, b = fold(first), fold(second)
    vacation = lambda value: "ferias" in value and "premio" in value
    if vacation(a) and vacation(b) and ("descanso" in a or "descanso" in b):
        return True
    return a == b


def analyze_document_text(text: str, source: str, method: str) -> Result:
    result = Result(source=source, method=method)
    clean_text = re.sub(r"[\x00\x03\x04\u00ad]", " ", text)
    result.number, result.year = extract_number_year(clean_text)
    result.signed_date = extract_date(clean_text)
    result.period = classify_period(clean_text)
    operative = operative_text(clean_text)
    result.kind, kind_match = classify_act(operative or clean_text)
    people = extract_people_from_operative(operative)
    result.people = [format_person(name) for name, _ in people]
    if len(result.people) == 1:
        result.person = result.people[0]
    elif len(result.people) > 1:
        result.description = f"{len(result.people)} pessoas envolvidas"
    if result.kind in {"Comissão", "Tornar sem Efeito", "Retificação", "Revogação", "Declaração de Vacância", "Substituição"}:
        result.person = None
        result.description = None
    result.position, position_match = extract_position_from_operative(operative)
    result.agency = extract_agency(clean_text)
    result.sector = extract_sector(operative) or extract_sector(clean_text)
    result.related_acts = extract_related_acts(clean_text, result.number, result.year)

    if not result.person and not result.description:
        description_allowed = result.kind in {
            "Comissão", "Tornar sem Efeito", "Retificação", "Revogação",
            "Declaração de Vacância", "Substituição", "Averbação", "Apostilamento",
        } or bool(re.search(r"\b\d+\s+(?:servidores?|pessoas|membros|cargos?)\b", fold(operative)))
        ementa = re.search(r"\bementa\s*[:\-]\s*([^\r\n]{8,180})", clean_text, re.I)
        if ementa and description_allowed:
            result.description = re.sub(r"\s+", " ", ementa.group(1)).strip(" .;:-")
        elif description_allowed and result.kind and operative:
            article = re.search(r"\bart\.?\s*1[º°o]?\s*[-:]?\s*(.{15,180})", operative, re.I)
            clause = article.group(1) if article else re.sub(r"\s+", " ", operative).strip()
            result.description = re.sub(r"\s+", " ", clause).strip(" .;:-")[:140] or None

    header = re.search(r"\bportaria\s*(?:n[. ]?[º°ªo.]?\s*)?(\d{1,5})\s*[/_-]\s*(20\d{2})\b", clean_text, re.I)
    if header:
        result.evidence.append(text_evidence(text, "Número e ano", f"{int(header.group(1))}-{header.group(2)}", method, header))
    for label, value, match in (
        ("Tipo do ato", result.kind, None),
        ("Pessoa", result.person, None),
        ("Cargo/função", result.position, None),
        ("Setor/órgão", result.sector, None),
        ("Período", result.period, None),
        ("Data", result.signed_date, None),
        ("Descrição do ato", result.description, None),
    ):
        item = text_evidence(text, label, value, method, match)
        if item:
            result.evidence.append(item)
    for act in result.related_acts:
        item = text_evidence(text, "Ato relacionado", act, method)
        if item:
            result.evidence.append(item)

    if not result.number or not result.year:
        result.reason = "Número ou ano não identificado com segurança no conteúdo"
    elif not result.kind:
        result.reason = "Natureza do ato não identificada no conteúdo"
    elif not (result.person or result.description):
        result.reason = "Pessoa destinatária ou descrição do objeto não identificada"
    elif "Tesseract OCR" in method and len(normalize_text(clean_text)) < 180:
        result.reason = "Texto OCR curto; confirme número, pessoas e finalidade do ato"

    result.suggested = build_content_suggestion(result, Path(source).suffix or ".pdf")

    result.confidence = 100 if result.suggested else 30
    if result.reason:
        result.confidence_label = "Baixa"
        result.status = "não identificado" if not result.kind else "revisar"
    elif "fluxo Word" in method or "Tesseract OCR" in method:
        result.confidence = 65
        result.confidence_label = "Média"
        result.status = "revisar"
        result.reason = "Extração alternativa ou OCR requer conferência das evidências"
    else:
        result.confidence_label = "Alta"
        result.status = "aprovado"
    return result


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


def analyze_from_filename(path: Path) -> Result:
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
    return Result(source=path.name, method="nome original (referência)",
                  status="não identificado", reason="Nenhum padrão de referência reconhecido no nome")


def analyze(path: Path) -> Result:
    try:
        if path.suffix.casefold() == ".doc":
            text, method = extract_doc(path)
        else:
            text, method = extract_pdf(path)
    except Exception as exc:
        reference = analyze_from_filename(path)
        reference.status = "revisar" if reference.suggested else "não identificado"
        reference.confidence = min(reference.confidence, 35)
        reference.confidence_label = "Baixa"
        reference.reason = f"Falha ao extrair o conteúdo; proposta baseada no nome original: {exc}"
        reference.warnings.append("O nome original não foi tratado como evidência do conteúdo")
        reference.evidence.append({"campo": "Referência", "valor": path.name, "trecho": path.name,
                                   "pagina": None, "metodo": "nome original (somente referência)"})
        return reference

    result = analyze_document_text(text, path.name, method)
    reference = analyze_from_filename(path)
    filename_fallback = False
    for field_name, label in (
        ("number", "Número"), ("year", "Ano"), ("kind", "Tipo do ato"),
        ("person", "Pessoa"), ("position", "Cargo/função"),
        ("sector", "Setor/órgão"), ("period", "Período"),
    ):
        if not getattr(result, field_name) and getattr(reference, field_name):
            value = getattr(reference, field_name)
            setattr(result, field_name, value)
            result.evidence.append({"campo": label, "valor": value, "trecho": path.name,
                                   "pagina": None, "metodo": "nome original (somente referência)"})
            filename_fallback = True
    if not result.person and not result.description and reference.person and reference.kind in {"Comissão", "Tornar sem Efeito", "Retificação", "Revogação"}:
        result.description = reference.person
        result.evidence.append({"campo": "Descrição do ato", "valor": reference.person,
                                "trecho": path.name, "pagina": None,
                                "metodo": "nome original (somente referência)"})
        filename_fallback = True
    if filename_fallback:
        result.reason = result.reason or "Um ou mais campos foram complementados pelo nome original; requer conferência"
        result.status = "revisar"
        result.confidence = min(result.confidence, 35)
        result.confidence_label = "Baixa"
        result.suggested = build_content_suggestion(result, path.suffix or ".pdf")
    source_header = re.match(
        r"\s*portaria\s+n[º°o.]?\s*(\d{1,5})\s*[-_/ ]\s*(20\d{2})(?!\d)",
        path.stem, re.I,
    )
    filename_number = reference.number or (str(int(source_header.group(1))) if source_header else None)
    filename_year = reference.year or (source_header.group(2) if source_header else None)
    if filename_number or filename_year:
        result.evidence.append({"campo": "Número/ano no nome original",
                                "valor": f"{filename_number or '?'}-{filename_year or '?'}",
                                "trecho": path.name, "pagina": None,
                                "metodo": "nome original (somente referência)"})
        if filename_number and result.number and result.number != filename_number:
            result.divergences.append(f"Número no conteúdo ({result.number}) difere do nome original ({filename_number})")
        if filename_year and result.year and result.year != filename_year:
            result.divergences.append(f"Ano no conteúdo ({result.year}) difere do nome original ({filename_year})")
        if not result.number or not result.year:
            result.number = result.number or filename_number
            result.year = result.year or filename_year
            result.reason = result.reason or "Número ou ano complementado pelo nome original; requer conferência"
            result.status = "revisar"
            result.confidence = min(result.confidence, 60)
            result.confidence_label = "Média"
    if result.divergences:
        result.status = "revisar"
        result.reason = "; ".join(result.divergences)
        result.confidence = min(result.confidence, 60)
        result.confidence_label = "Média"
        result.warnings.extend(result.divergences)
    content_has_kind_evidence = any(
        item.get("campo") == "Tipo do ato" and "nome original" not in item.get("metodo", "")
        for item in result.evidence
    )
    if reference.kind and result.kind and content_has_kind_evidence and not kinds_equivalent(reference.kind, result.kind):
        divergence = f"Tipo sugerido pelo nome ({reference.kind}) difere do conteúdo ({result.kind})"
        result.divergences.append(divergence)
        result.warnings.append(divergence)
        result.status = "revisar"
        result.reason = "; ".join(result.divergences)
        result.confidence = min(result.confidence, 60)
        result.confidence_label = "Média"
    filename_person = clean_filename_person(reference.person)
    if filename_person and result.kind and fold(result.kind) == "nomeacao" and re.match(
        r"\s*(?:\d+|prof(?:essor)?|pni\b|pnii\b|ajud\b|dentistas?\b)", fold(filename_person), re.I
    ):
        filename_person = None
    content_has_person_evidence = any(
        item.get("campo") == "Pessoa" and "nome original" not in item.get("metodo", "")
        for item in result.evidence
    )
    if filename_person and result.person and content_has_person_evidence and not names_equivalent(filename_person, result.person):
        divergence = f"Pessoa no nome original ({filename_person}) difere da identificada no conteúdo ({result.person})"
        result.divergences.append(divergence)
        result.warnings.append(divergence)
        result.status = "revisar"
        result.reason = "; ".join(result.divergences)
        result.confidence = min(result.confidence, 60)
        result.confidence_label = "Média"
    if not result.suggested and reference.suggested:
        result.suggested = reference.suggested
        result.status = "revisar"
        result.confidence = min(result.confidence, 35)
        result.confidence_label = "Baixa"
        result.reason = result.reason or "Sugestão complementar baseada no nome original; conteúdo insuficiente"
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
            if dest is None or (dest.name.casefold() in planned_names and dest.name.casefold() != source.name.casefold()):
                result.status = "revisar"
                result.reason = "Colisão: destino já existe ou foi sugerido para outro arquivo; original preservado"
                result.confidence_label = "Baixa"
                result.confidence = min(result.confidence, 35)
            else:
                planned_names.add(dest.name.casefold())
                if not dry_run and result.status == "aprovado" and dest != source:
                    try:
                        source.rename(dest)  # No sobrescrita no Windows se o destino existir.
                        result.status = "renomeado"
                    except OSError as exc:
                        result.status = "revisar"
                        result.reason = f"Falha ao renomear; original mantido: {exc}"
                elif not dry_run and result.status != "aprovado":
                    result.warnings.append("Renomeação ignorada porque o documento exige revisão")
        results.append(result)
        print(json.dumps(asdict(result), ensure_ascii=False))
    with log_path.open("w", encoding="utf-8") as log:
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
    print(f"Arquivos analisados: {len(results)} | aprovados: {sum(r.status == 'aprovado' for r in results)} | revisão: {sum(r.status in {'revisar', 'não identificado'} for r in results)} | modo: {'renomeação' if args.renomear else 'simulação'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
