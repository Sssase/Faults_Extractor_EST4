#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
EST4 Extrator Corporativo v5.1

Automação portátil para uso em pasta sincronizada do OneDrive.

Estrutura esperada (relativa ao próprio script/EXE):

    00 - Extração/
    ├── EST4_Extrator.py
    ├── Executar EST4.bat
    ├── Projeto/
    │   ├── EBT_2.14.0.2_2.zip
    │   └── projetos futuros...
    ├── HTML/
    │   └── relatórios exportados do 4-CU
    └── Saida/

Características:
- Não usa caminhos fixos como C:\\Users\\...
- Seleciona automaticamente o projeto EST4 de maior versão em Projeto\\
- Usa o ProjectZip.xml como fonte de verdade para Serial Number/ID
- Não usa SQLite compartilhado
- Compara o projeto atual com a versão anterior, se existir
- Permite: todos os painéis, um painel, um andar, painel + andar
- Gera SOMENTE dois arquivos por execução:
    * Falhas_EST4_[filtro]_[data_hora].xlsx
    * resumo_EST4_[filtro]_[data_hora].txt
- O XLSX é gerado diretamente em OOXML usando apenas a biblioteca padrão do Python
- Preparado para futuramente ser empacotado em .exe (PyInstaller)

Uso interativo (recomendado):
    dê dois cliques em Executar EST4.bat

Uso por linha de comando:
    python EST4_Extrator.py --todos
    python EST4_Extrator.py --painel P3
    python EST4_Extrator.py --andar 22
    python EST4_Extrator.py --painel P2 --andar 22

Opcionalmente, force um projeto específico:
    python EST4_Extrator.py --todos --projeto "Projeto\\EBT_2.14.0.2_2.zip"
"""

from __future__ import annotations

import argparse
import html
import os
import re
import socket
import sys
import zipfile
from collections import Counter
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

SCRIPT_VERSION = "5.1"


def app_base() -> Path:
    # Compatível com execução em .py e com um futuro .exe criado via PyInstaller.
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE = app_base()
DIR_PROJETOS = BASE / "Projeto"
DIR_HTML = BASE / "HTML"
DIR_SAIDA = BASE / "Saida"


def ensure_dirs() -> None:
    DIR_PROJETOS.mkdir(parents=True, exist_ok=True)
    DIR_HTML.mkdir(parents=True, exist_ok=True)
    DIR_SAIDA.mkdir(parents=True, exist_ok=True)


def clean_text(value: str | None) -> str:
    if value is None:
        return ""
    value = str(value).replace("\u200b", "").replace("\xa0", " ")
    return re.sub(r"\s+", " ", value).strip()


def norm(value: str | None) -> str:
    return clean_text(value).upper()


def xml_text(parent: ET.Element | None, name: str) -> str:
    if parent is None:
        return ""
    child = parent.find(name)
    return clean_text(child.text if child is not None else "")


def normalize_accents(value: str) -> str:
    return (
        value.replace("Á", "A").replace("À", "A").replace("Ã", "A").replace("Â", "A")
        .replace("É", "E").replace("Ê", "E")
        .replace("Í", "I")
        .replace("Ó", "O").replace("Ô", "O").replace("Õ", "O")
        .replace("Ú", "U").replace("Ç", "C")
    )


def normalize_floor_filter(value: str) -> str:
    s = normalize_accents(clean_text(value).upper())
    s = re.sub(r"\s+", "", s)

    if s.isdigit():
        return f"{int(s)}PAV"

    m = re.fullmatch(r"0*(\d+)(PAV|SS)", s)
    if m:
        return f"{int(m.group(1))}{m.group(2)}"

    if s in {"T", "TERREO", "PAVTERREO", "PAVIMENTOTERREO"}:
        return "TERREO"
    if s in {"COB", "COBERTURA"}:
        return "COB"

    raise ValueError(
        f"Andar inválido: {value!r}. Exemplos: 22, 22PAV, 5SS, TERREO ou COB."
    )


def derive_panel(path: str, location: str) -> str:
    m = re.search(r"(?:^|\\)N0?([1-9]\d*)(?:\\|$)", path, re.I)
    if m:
        return f"P{int(m.group(1))}"
    m = re.search(r"\bP(\d+)\b", location, re.I)
    return f"P{int(m.group(1))}" if m else ""


def derive_logical_type(label: str, location: str) -> str:
    m = re.match(r"^NVL?\d+\s+([^\s]+)", clean_text(label), re.I)
    if m:
        return m.group(1).upper()
    m = re.search(r"\bP\d+[_\s]+L\d+[_\s]+([^\s_]+)", clean_text(location), re.I)
    return m.group(1).upper() if m else ""


def derive_floor(label: str, location: str) -> str:
    for text in (label, location):
        t = normalize_accents(clean_text(text).upper())
        m = re.search(r"\b(\d+PAV|\d+SS|COB|TERREO)\b", t, re.I)
        if m:
            try:
                return normalize_floor_filter(m.group(1))
            except ValueError:
                return m.group(1).upper()
    return ""


def derive_display_loop(location: str) -> str:
    m = re.search(r"\bP\d+[_\s]+L(\d+)\b", clean_text(location), re.I)
    return f"L{m.group(1)}" if m else ""


def version_key(version: str) -> tuple[int, ...]:
    nums = [int(x) for x in re.findall(r"\d+", version or "")]
    return tuple(nums) if nums else (-1,)


def find_project_xml(zf: zipfile.ZipFile) -> str:
    candidates = [n for n in zf.namelist() if Path(n).name.lower() == "projectzip.xml"]
    if not candidates:
        raise ValueError("ProjectZip.xml não encontrado no ZIP.")
    return candidates[0]


def read_project_metadata(zip_path: Path) -> dict:
    try:
        with zipfile.ZipFile(zip_path, "r") as zf:
            xml_name = find_project_xml(zf)
            with zf.open(xml_name) as f:
                # O bloco <Project> fica no começo do arquivo. iterparse evita montar
                # todo o DeviceList só para descobrir a versão.
                for event, elem in ET.iterparse(f, events=("end",)):
                    if elem.tag == "Project":
                        return {
                            "project_name": xml_text(elem, "ProjectName"),
                            "version": xml_text(elem, "Version"),
                            "project_identifier": xml_text(elem, "ProjectIdentifier"),
                            "database": xml_text(elem, "DataBase"),
                            "revision": xml_text(elem, "RevisionNumber"),
                            "date_created": xml_text(elem, "DateCreated"),
                            "last_modified": xml_text(elem, "LastModifiedDate"),
                            "last_modified_by": xml_text(elem, "LastModifiedBy"),
                            "application_version": xml_text(elem, "ApplicationVersion"),
                            "source_file": zip_path.name,
                            "path": zip_path,
                        }
    except (OSError, zipfile.BadZipFile) as exc:
        raise RuntimeError(
            f"Não foi possível abrir {zip_path.name}. Se estiver no OneDrive, "
            "confirme que o arquivo está baixado/sincronizado neste computador."
        ) from exc
    raise ValueError(f"Metadados do projeto não encontrados em {zip_path.name}.")


def read_project_zip(zip_path: Path) -> tuple[dict, list[dict]]:
    try:
        with zipfile.ZipFile(zip_path, "r") as zf:
            xml_name = find_project_xml(zf)
            with zf.open(xml_name) as f:
                root = ET.parse(f).getroot()
    except (OSError, zipfile.BadZipFile) as exc:
        raise RuntimeError(
            f"Não foi possível abrir {zip_path.name}. Se estiver no OneDrive, "
            "confirme que o arquivo está disponível neste dispositivo."
        ) from exc

    project = root.find("Project")
    metadata = {
        "project_name": xml_text(project, "ProjectName"),
        "version": xml_text(project, "Version"),
        "project_identifier": xml_text(project, "ProjectIdentifier"),
        "database": xml_text(project, "DataBase"),
        "revision": xml_text(project, "RevisionNumber"),
        "date_created": xml_text(project, "DateCreated"),
        "last_modified": xml_text(project, "LastModifiedDate"),
        "last_modified_by": xml_text(project, "LastModifiedBy"),
        "application_version": xml_text(project, "ApplicationVersion"),
        "source_file": zip_path.name,
        "path": zip_path,
    }

    device_list = root.find("DeviceList")
    if device_list is None:
        raise ValueError("DeviceList não encontrado no projeto EST4.")

    devices: list[dict] = []
    for device in device_list.findall("Device"):
        payload = next(iter(device), None)
        if payload is None:
            continue
        fire = payload.find("FireObject")
        serial = xml_text(payload, "SerialNumber")
        label = xml_text(fire, "LabelPrimaryLanguage")
        location = xml_text(fire, "LocationTextPrimaryLanguage")
        project_path = xml_text(fire, "PathPrimaryLanguage")

        row = {
            "Serial Number": serial,
            "Painel": derive_panel(project_path, location),
            "Laço exibido": derive_display_loop(location),
            "LoopId físico": xml_text(payload, "LoopId"),
            "ShortAddress": xml_text(payload, "ShortAddress"),
            "Endereço objeto": xml_text(fire, "Address"),
            "Label projeto": label,
            "TAG/Localização": location,
            "Caminho projeto": project_path,
            "Tipo lógico": derive_logical_type(label, location),
            "Pavimento": derive_floor(label, location),
            "ModelId": xml_text(payload, "ModelId"),
            "SkuId": xml_text(payload, "SkuId"),
            "DeviceTypeID": xml_text(fire, "DeviceTypeID"),
            "FireObjectID": xml_text(fire, "FireObjectID"),
            "ParentFireObjectID": xml_text(fire, "ParentFireObjectID"),
            "Criado em": xml_text(fire, "CreatedDate"),
            "Alterado em": xml_text(fire, "LastModifiedDate"),
            "Alterado por": xml_text(fire, "LastModifiedBy"),
            "Classe XML": payload.tag,
        }
        # Ignora objetos de sistema sem serial de dispositivo de campo.
        if serial:
            devices.append(row)

    metadata["field_device_count"] = len(devices)
    return metadata, devices


def select_projects(forced_project: str | None = None):
    if forced_project:
        p = Path(forced_project)
        if not p.is_absolute():
            p = BASE / p
        if not p.exists():
            raise FileNotFoundError(f"Projeto informado não encontrado: {p}")
        current_meta = read_project_metadata(p)

        # Procura apenas versões menores para usar como referência anterior.
        previous = None
        for candidate in scan_project_versions():
            if version_key(candidate["version"]) < version_key(current_meta["version"]):
                previous = candidate
        return current_meta, previous

    versions = scan_project_versions()
    if not versions:
        raise FileNotFoundError(
            f"Nenhum .zip de projeto EST4 encontrado em:\n{DIR_PROJETOS}\n\n"
            "Coloque o projeto atual dentro da pasta Projeto."
        )
    current = versions[-1]
    previous = versions[-2] if len(versions) >= 2 else None
    return current, previous


def scan_project_versions() -> list[dict]:
    files = sorted(DIR_PROJETOS.glob("*.zip"))
    by_version: dict[tuple[int, ...], dict] = {}
    errors = []
    for p in files:
        try:
            meta = read_project_metadata(p)
            key = version_key(meta["version"])
            # Se houver duas cópias da mesma versão, fica a mais recentemente modificada.
            prev = by_version.get(key)
            if prev is None or p.stat().st_mtime > Path(prev["path"]).stat().st_mtime:
                by_version[key] = meta
        except Exception as exc:
            errors.append(f"{p.name}: {exc}")

    if not by_version and errors:
        raise RuntimeError("Nenhum projeto válido pôde ser lido:\n" + "\n".join(errors))
    return [by_version[k] for k in sorted(by_version)]


def project_delta_counts(previous_devices: list[dict], current_devices: list[dict]) -> dict:
    prev = {d["Serial Number"]: d for d in previous_devices if d["Serial Number"]}
    curr = {d["Serial Number"]: d for d in current_devices if d["Serial Number"]}
    pset, cset = set(prev), set(curr)

    compare_fields = [
        "Painel", "Laço exibido", "LoopId físico", "ShortAddress", "Endereço objeto",
        "Label projeto", "TAG/Localização", "Caminho projeto", "Tipo lógico", "Pavimento",
        "ModelId", "SkuId", "DeviceTypeID",
    ]
    altered = 0
    for serial in pset & cset:
        if any(clean_text(prev[serial].get(f, "")) != clean_text(curr[serial].get(f, "")) for f in compare_fields):
            altered += 1

    return {
        "novos": len(cset - pset),
        "removidos": len(pset - cset),
        "alterados": altered,
    }


class EST4HTMLParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows: list[list[tuple[str, str]]] = []
        self.current_row: list[tuple[str, str]] | None = None
        self.current_td_class = ""
        self.current_td_text: list[str] | None = None
        self.in_h1 = False
        self.h1_text: list[str] = []

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        attrs_d = dict(attrs)
        if tag == "tr":
            self.current_row = []
        elif tag == "td" and self.current_row is not None:
            self.current_td_class = attrs_d.get("class", "") or ""
            self.current_td_text = []
        elif tag == "h1":
            self.in_h1 = True
        elif tag == "br":
            if self.current_td_text is not None:
                self.current_td_text.append(" ")
            if self.in_h1:
                self.h1_text.append(" ")

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag == "td" and self.current_row is not None and self.current_td_text is not None:
            self.current_row.append((self.current_td_class, clean_text("".join(self.current_td_text))))
            self.current_td_class = ""
            self.current_td_text = None
        elif tag == "tr" and self.current_row is not None:
            self.rows.append(self.current_row)
            self.current_row = None
        elif tag == "h1":
            self.in_h1 = False

    def handle_data(self, data):
        if self.current_td_text is not None:
            self.current_td_text.append(data)
        if self.in_h1:
            self.h1_text.append(data)


def parse_4cu_path(path_field: str):
    s = clean_text(path_field)
    m = re.match(r"^\[([^\]]+)\](.+)$", s)
    if not m:
        return "", ""
    return clean_text(m.group(1)), clean_text(m.group(2))


def fault_flags(state: str):
    s = norm(state)
    is_fault = any(k in s for k in ("PROBLEMA", "FALHA", "ALERTA"))
    is_disabled = "DESATIV" in s
    return is_fault, is_disabled


def detect_panel_from_html(path: Path, raw: str) -> str:
    m = re.search(r"\bP([1-9]\d*)\b", path.stem, re.I)
    if m:
        return f"P{int(m.group(1))}"

    raw_clean = raw.replace("\u200b", "")
    # Ex.: Preparado por: [EBT\N03\P3 ...]
    m = re.search(r"Preparado\s+por:.*?\\N0?([1-9]\d*)\\", raw_clean, re.I | re.S)
    if m:
        return f"P{int(m.group(1))}"
    return path.stem


def parse_html(path: Path) -> list[dict]:
    try:
        raw = path.read_text(encoding="utf-8", errors="ignore")
    except OSError as exc:
        raise RuntimeError(
            f"Não foi possível ler {path.name}. Se estiver no OneDrive, "
            "confirme que está disponível neste dispositivo."
        ) from exc

    parser = EST4HTMLParser()
    parser.feed(raw)

    panel = detect_panel_from_html(path, raw)
    report_date = ""
    h1_text = clean_text("".join(parser.h1_text))
    m = re.search(r"(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}:\d{2})", h1_text)
    if m:
        report_date = m.group(1)

    blocks: list[list[list[tuple[str, str]]]] = []
    current: list[list[tuple[str, str]]] = []
    for row in parser.rows:
        is_divider = any("t5divider" in cls.split() for cls, _ in row)
        if is_divider:
            if current:
                blocks.append(current)
                current = []
        else:
            current.append(row)
    if current:
        blocks.append(current)

    records = []
    for block in blocks:
        name = path_field = state = ""
        attrs = []
        for tr in block:
            for cls, text in tr:
                classes = cls.split()
                if "t5r1c1" in classes and not name:
                    name = text
                elif "t5r2c1" in classes and not path_field:
                    path_field = text
                elif "t5r3c3" in classes and not state:
                    state = text

            # O relatório usa a penúltima e última células para atributos adicionais.
            if len(tr) >= 3:
                label = clean_text(tr[-2][1])
                value = clean_text(tr[-1][1])
                if label and value and label != "Estados de ativo":
                    attrs.append(f"{label}: {value}")

        if name or path_field or state:
            is_fault, is_disabled = fault_flags(state)
            records.append({
                "Painel relatório": panel,
                "Data relatório": report_date,
                "Nome/TAG 4-CU": name,
                "Caminho 4-CU": path_field,
                "Estado": state,
                "É falha": is_fault,
                "Está desativado": is_disabled,
                "Atributos": "; ".join(attrs),
                "Arquivo origem": path.name,
            })
    return records


def enrich_faults(records: list[dict], devices: list[dict]) -> None:
    by_key = {(norm(d["Caminho projeto"]), norm(d["Label projeto"])): d for d in devices}

    by_location: dict[str, dict] = {}
    duplicates: set[str] = set()
    for d in devices:
        k = norm(d["TAG/Localização"])
        if not k:
            continue
        if k in by_location:
            duplicates.add(k)
        else:
            by_location[k] = d
    for k in duplicates:
        by_location.pop(k, None)

    for r in records:
        project_path, label = parse_4cu_path(r["Caminho 4-CU"])
        device = by_key.get((norm(project_path), norm(label))) if project_path and label else None
        if device is None:
            device = by_location.get(norm(r["Nome/TAG 4-CU"]))

        if device:
            r.update({
                "Categoria": "Dispositivo",
                "Serial Number": device["Serial Number"],
                "Painel projeto": device["Painel"],
                "Endereço objeto": device["Endereço objeto"],
                "Tipo lógico": device["Tipo lógico"],
                "Pavimento": device["Pavimento"],
                "Label projeto": device["Label projeto"],
                "TAG/Localização projeto": device["TAG/Localização"],
            })
        else:
            r.update({
                "Categoria": "Painel/Sistema",
                "Serial Number": "",
                "Painel projeto": "",
                "Endereço objeto": "",
                "Tipo lógico": "PAINEL/SISTEMA",
                "Pavimento": "",
                "Label projeto": "",
                "TAG/Localização projeto": "",
            })


def record_floor(record: dict) -> str:
    floor = clean_text(record.get("Pavimento", ""))
    if floor:
        try:
            return normalize_floor_filter(floor)
        except ValueError:
            pass

    for text in (
        record.get("Nome/TAG 4-CU", ""),
        record.get("Caminho 4-CU", ""),
        record.get("Label projeto", ""),
        record.get("TAG/Localização projeto", ""),
    ):
        d = derive_floor(text, text)
        if d:
            return d
    return ""


def apply_filters(faults: list[dict], panel: str | None, floors: list[str]) -> list[dict]:
    result = []
    panel_norm = norm(panel) if panel else ""
    floor_set = {normalize_floor_filter(f) for f in floors} if floors else set()

    for r in faults:
        if panel_norm:
            rp = norm(r.get("Painel relatório") or r.get("Painel projeto"))
            if rp != panel_norm:
                continue
        if floor_set:
            rf = record_floor(r)
            if rf not in floor_set:
                continue
        result.append(r)
    return result


def html_files() -> list[Path]:
    return sorted(
        [p for p in DIR_HTML.iterdir() if p.is_file() and p.suffix.lower() in {".html", ".htm"}],
        key=lambda p: p.name.lower(),
    )


def parse_all_html(files: list[Path]) -> list[dict]:
    records: list[dict] = []
    for p in files:
        records.extend(parse_html(p))
    return records


def panel_sort_key(value: str):
    m = re.fullmatch(r"P(\d+)", value.upper())
    return (0, int(m.group(1))) if m else (1, value)


def normalize_panel(value: str) -> str:
    s = clean_text(value).upper()
    if s.isdigit():
        return f"P{int(s)}"
    m = re.fullmatch(r"P0*(\d+)", s)
    if m:
        return f"P{int(m.group(1))}"
    raise ValueError(f"Painel inválido: {value!r}. Use P1, P2, P3... ou apenas 1, 2, 3...")


def choose_panel(records: list[dict]) -> str:
    panels = sorted({r["Painel relatório"] for r in records if r["Painel relatório"]}, key=panel_sort_key)
    print("\nPainéis encontrados nos HTMLs:")
    for i, p in enumerate(panels, 1):
        print(f"  {i} - {p}")

    while True:
        value = input("\nEscolha o painel pelo número ou digite P1/P2/etc.: ").strip()
        if value.isdigit() and 1 <= int(value) <= len(panels):
            return panels[int(value) - 1]
        try:
            p = normalize_panel(value)
            if p in panels:
                return p
            print(f"O painel {p} não possui HTML na pasta atual.")
        except ValueError as exc:
            print(exc)


def choose_floor() -> str:
    while True:
        value = input("Digite o andar (ex.: 22, 22PAV, 5SS, TERREO, COB): ").strip()
        try:
            return normalize_floor_filter(value)
        except ValueError as exc:
            print(exc)


def interactive_filters(all_records: list[dict]) -> tuple[str | None, list[str], bool]:
    while True:
        print("\n" + "=" * 60)
        print("        EST4 - EXTRAÇÃO DE FALHAS")
        print("=" * 60)
        print("1 - Todos os painéis")
        print("2 - Somente um painel")
        print("3 - Somente um andar")
        print("4 - Painel + andar")
        print("5 - Sair")
        choice = input("\nOpção: ").strip()

        if choice == "1":
            return None, [], False
        if choice == "2":
            return choose_panel(all_records), [], False
        if choice == "3":
            return None, [choose_floor()], False
        if choice == "4":
            return choose_panel(all_records), [choose_floor()], False
        if choice == "5":
            return None, [], True
        print("Opção inválida.")


def parse_iso_datetime(value: str) -> datetime | None:
    if not value:
        return None
    try:
        # Python entende offsets -03:00 no fromisoformat.
        return datetime.fromisoformat(value)
    except ValueError:
        return None


def parse_report_datetime(value: str) -> datetime | None:
    if not value:
        return None
    try:
        return datetime.strptime(value, "%d/%m/%Y %H:%M:%S")
    except ValueError:
        return None


def safe_filename_part(value: str) -> str:
    s = normalize_accents(clean_text(value).upper())
    s = re.sub(r"[^A-Z0-9_-]+", "_", s)
    return s.strip("_")


def filter_suffix(panel: str | None, floors: list[str]) -> str:
    parts = []
    if panel:
        parts.append(safe_filename_part(panel))
    parts.extend(safe_filename_part(normalize_floor_filter(f)) for f in floors)
    return "_".join(parts) if parts else "GERAL"


# ----------------------------- XLSX OOXML ---------------------------------

def sanitize_xml_text(value: str | None) -> str:
    """Remove caracteres que XML 1.0 / Excel não aceitam em células."""
    if value is None:
        return ""
    text = str(value)
    cleaned = "".join(
        ch for ch in text
        if ch in "\t\n\r"
        or 0x20 <= ord(ch) <= 0xD7FF
        or 0xE000 <= ord(ch) <= 0xFFFD
        or 0x10000 <= ord(ch) <= 0x10FFFF
    )
    # Limite de texto de uma célula do Excel.
    return cleaned[:32767]


def xlsx_text_cell(ref: str, text: str, style: int) -> str:
    value = sanitize_xml_text(text)
    escaped = xml_escape(value)
    # xml:space preserva espaços relevantes em textos.
    return f'<c r="{ref}" t="inlineStr" s="{style}"><is><t xml:space="preserve">{escaped}</t></is></c>'


def fault_style(state: str) -> int:
    s = norm(state)
    if "ALERTA DE MANUTEN" in s:
        return 13
    if "FALHA DE ATERRAMENTO" in s:
        return 15
    if "PROBLEMA LOCAL" in s and "DESATIV" in s:
        return 16
    if "PROBLEMA LOCAL" in s:
        return 14
    if "PROBLEMA COMUM" in s:
        return 12
    if "FALHA" in s or "PROBLEMA" in s or "ALERTA" in s:
        return 12
    return 16


def build_styles_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="9">
    <font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><color rgb="FFFFFFFF"/><sz val="16"/><name val="Calibri"/></font>
    <font><color rgb="FF626A73"/><sz val="10"/><name val="Calibri"/></font>
    <font><b/><color rgb="FF39414A"/><sz val="10"/><name val="Calibri"/></font>
    <font><b/><color rgb="FF20242A"/><sz val="10"/><name val="Calibri"/></font>
    <font><color rgb="FF2D333A"/><sz val="10"/><name val="Calibri"/></font>
    <font><color rgb="FF78818A"/><sz val="9"/><name val="Calibri"/></font>
    <font><b/><color rgb="FFB42318"/><sz val="9"/><name val="Calibri"/></font>
    <font><b/><color rgb="FF8A5A00"/><sz val="9"/><name val="Calibri"/></font>
  </fonts>
  <fills count="11">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF20242A"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF4F5F7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE9EDF2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFAFBFC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFDECEC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF4D6"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF0E6"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFCE8F0"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEEF0F3"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left/><right/><top/><bottom style="thin"><color rgb="FFE3E7EB"/></bottom><diagonal/></border>
    <border><left/><right/><top/><bottom style="thin"><color rgb="FFC9D0D8"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="19">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="6" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>'''


def build_sheet_xml(rows: list[dict], subtitle: str, generated_text: str) -> str:
    total_rows = 4 + len(rows)
    end_filter = max(4, total_rows)
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>']
    parts.append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    parts.append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
    parts.append('<sheetFormatPr defaultRowHeight="15"/>')
    parts.append('<cols>')
    for idx, width in enumerate([38, 17, 12, 48, 24, 18], 1):
        parts.append(f'<col min="{idx}" max="{idx}" width="{width}" customWidth="1"/>')
    parts.append('</cols>')
    parts.append('<sheetData>')

    # Título
    parts.append('<row r="1" ht="26" customHeight="1">')
    parts.append(xlsx_text_cell("A1", "EST4  •  FALHAS ATUAIS", 1))
    parts.append('</row>')
    parts.append('<row r="2" ht="20" customHeight="1">')
    parts.append(xlsx_text_cell("A2", subtitle, 2))
    parts.append('</row>')
    parts.append('<row r="3" ht="8" customHeight="1"></row>')

    headers = ["TAG", "ID", "ENDEREÇO", "CAMINHO", "FALHA", "DISPOSITIVO"]
    parts.append('<row r="4" ht="22" customHeight="1">')
    for col, text in zip("ABCDEF", headers):
        parts.append(xlsx_text_cell(f"{col}4", text, 3))
    parts.append('</row>')

    for i, r in enumerate(rows, start=5):
        zebra = (i % 2 == 0)
        body_style = 5 if zebra else 4
        tag_style = 7 if zebra else 6
        path_style = 9 if zebra else 8
        center_style = 11 if zebra else 10
        device_style = 16 if r.get("Categoria") == "Painel/Sistema" else 17

        tag = clean_text(r.get("Nome/TAG 4-CU", ""))
        serial = clean_text(r.get("Serial Number", ""))
        address = clean_text(r.get("Endereço objeto", ""))
        path_4cu = clean_text(r.get("Caminho 4-CU", ""))
        state = clean_text(r.get("Estado", ""))
        device = clean_text(r.get("Tipo lógico", "")) or "PAINEL/SISTEMA"

        parts.append(f'<row r="{i}" ht="21" customHeight="1">')
        parts.append(xlsx_text_cell(f"A{i}", tag, tag_style))
        parts.append(xlsx_text_cell(f"B{i}", serial, body_style))
        parts.append(xlsx_text_cell(f"C{i}", address, center_style))
        parts.append(xlsx_text_cell(f"D{i}", path_4cu, path_style))
        parts.append(xlsx_text_cell(f"E{i}", state, fault_style(state)))
        parts.append(xlsx_text_cell(f"F{i}", device, device_style))
        parts.append('</row>')

    # Rodapé visual depois da lista.
    footer_row = total_rows + 2
    parts.append(f'<row r="{footer_row}" ht="16" customHeight="1">')
    parts.append(xlsx_text_cell(f"A{footer_row}", generated_text, 18))
    parts.append('</row>')
    parts.append('</sheetData>')

    # IMPORTANTE: a ordem dos elementos segue o schema CT_Worksheet.
    # autoFilter vem ANTES de mergeCells. Excel rejeita/repara a planilha
    # quando esses elementos aparecem fora da sequência prevista pelo OOXML.
    parts.append(f'<autoFilter ref="A4:F{end_filter}"/>')
    parts.append('<mergeCells count="3"><mergeCell ref="A1:F1"/><mergeCell ref="A2:F2"/>')
    parts.append(f'<mergeCell ref="A{footer_row}:F{footer_row}"/></mergeCells>')
    parts.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
    parts.append('</worksheet>')
    return "".join(parts)


def write_xlsx(path: Path, rows: list[dict], subtitle: str, generated_text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    now = datetime.now().astimezone()

    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''

    root_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''

    workbook_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="12000"/></bookViews>
  <sheets><sheet name="Falhas Atuais" sheetId="1" r:id="rId1"/></sheets>
</workbook>'''

    workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''

    created = now.isoformat(timespec="seconds")
    core_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>EST4 Extrator v{SCRIPT_VERSION}</dc:creator>
  <cp:lastModifiedBy>EST4 Extrator v{SCRIPT_VERSION}</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{xml_escape(created)}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{xml_escape(created)}</dcterms:modified>
</cp:coreProperties>'''

    app_xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>EST4 Extrator</Application>
</Properties>'''

    sheet_xml = build_sheet_xml(rows, subtitle, generated_text)

    try:
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
            zf.writestr("_rels/.rels", root_rels.encode("utf-8"))
            zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
            zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels.encode("utf-8"))
            zf.writestr("xl/styles.xml", build_styles_xml().encode("utf-8"))
            zf.writestr("xl/worksheets/sheet1.xml", sheet_xml.encode("utf-8"))
            zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
            zf.writestr("docProps/app.xml", app_xml.encode("utf-8"))
    except OSError as exc:
        raise RuntimeError(
            f"Não foi possível criar a planilha em {path}. Verifique se a pasta Saida "
            "está sincronizada e se não existe outro programa bloqueando o arquivo."
        ) from exc


def write_summary(
    path: Path,
    current_meta: dict,
    previous_meta: dict | None,
    delta: dict | None,
    htmls: list[Path],
    records: list[dict],
    all_faults: list[dict],
    filtered_faults: list[dict],
    panel: str | None,
    floors: list[str],
    excel_path: Path,
    warnings: list[str],
) -> None:
    lines = []
    lines.append("EST4 - RESUMO DA EXTRAÇÃO")
    lines.append("=" * 60)
    lines.append(f"Extrator: versão {SCRIPT_VERSION}")
    lines.append(f"Gerado em: {datetime.now().astimezone().strftime('%d/%m/%Y %H:%M:%S')}")
    lines.append(f"Computador: {socket.gethostname()}")
    lines.append("")
    lines.append("PROJETO EST4")
    lines.append(f"Projeto: {current_meta.get('project_name', '')}")
    lines.append(f"Versão atual: {current_meta.get('version', '')}")
    lines.append(f"Arquivo atual: {current_meta.get('source_file', '')}")
    lines.append(f"Última modificação: {current_meta.get('last_modified', '')}")
    lines.append(f"Dispositivos de campo: {current_meta.get('field_device_count', '')}")

    if previous_meta:
        lines.append(f"Versão anterior: {previous_meta.get('version', '')}")
        lines.append(f"Arquivo anterior: {previous_meta.get('source_file', '')}")
        if delta:
            lines.append(
                f"Alterações desde a versão anterior: +{delta['novos']} novos | "
                f"-{delta['removidos']} removidos | ~{delta['alterados']} alterados"
            )
    else:
        lines.append("Versão anterior: não encontrada na pasta Projeto")

    lines.append("")
    lines.append("RELATÓRIOS 4-CU")
    lines.append(f"HTMLs processados: {len(htmls)}")
    for p in htmls:
        lines.append(f"  - {p.name}")
    lines.append(f"Registros lidos: {len(records)}")
    lines.append(f"Falhas encontradas antes do filtro: {len(all_faults)}")

    filter_desc = []
    if panel:
        filter_desc.append(f"Painel {panel}")
    if floors:
        filter_desc.append("Andar(es) " + ", ".join(normalize_floor_filter(f) for f in floors))
    lines.append("Filtro aplicado: " + (" + ".join(filter_desc) if filter_desc else "GERAL"))
    lines.append(f"Falhas na planilha final: {len(filtered_faults)}")

    with_serial = sum(1 for r in filtered_faults if r.get("Serial Number"))
    panel_system = sum(1 for r in filtered_faults if r.get("Categoria") == "Painel/Sistema")
    lines.append(f"Falhas de dispositivos com Serial Number: {with_serial}")
    lines.append(f"Falhas de painel/sistema: {panel_system}")

    lines.append("")
    lines.append("POR PAINEL")
    c_panel = Counter(r.get("Painel relatório", "") for r in filtered_faults)
    if c_panel:
        for k in sorted(c_panel, key=panel_sort_key):
            lines.append(f"  {k}: {c_panel[k]}")
    else:
        lines.append("  Nenhuma falha para o filtro informado.")

    lines.append("")
    lines.append("POR TIPO DE FALHA")
    c_state = Counter(clean_text(r.get("Estado", "")) for r in filtered_faults)
    if c_state:
        for k, v in c_state.most_common():
            lines.append(f"  {k}: {v}")
    else:
        lines.append("  Nenhuma falha para o filtro informado.")

    if warnings:
        lines.append("")
        lines.append("ATENÇÕES")
        for w in warnings:
            lines.append(f"  - {w}")

    lines.append("")
    lines.append("SAÍDA")
    lines.append(f"Planilha: {excel_path.name}")
    lines.append(f"Pasta: {excel_path.parent}")

    try:
        path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    except OSError as exc:
        raise RuntimeError(f"Não foi possível criar o resumo em {path}.") from exc


def build_warnings(current_meta: dict, records: list[dict]) -> list[str]:
    warnings = []
    project_created = parse_iso_datetime(current_meta.get("date_created", ""))
    if project_created:
        # Remove timezone para comparar com a data local do HTML, que não traz offset.
        project_created_naive = project_created.replace(tzinfo=None)
        older_reports = []
        for r in records:
            rd = parse_report_datetime(r.get("Data relatório", ""))
            if rd and rd < project_created_naive:
                older_reports.append((r.get("Arquivo origem", ""), r.get("Data relatório", "")))
        if older_reports:
            unique = []
            seen = set()
            for item in older_reports:
                if item not in seen:
                    unique.append(item)
                    seen.add(item)
            preview = ", ".join(f"{n} ({d})" for n, d in unique[:5])
            extra = f" e mais {len(unique)-5}" if len(unique) > 5 else ""
            warnings.append(
                "Há relatório(s) HTML anterior(es) à criação do projeto atual: " + preview + extra + ". "
                "Para histórico, mantenha as versões antigas do projeto na pasta Projeto."
            )
    return warnings


def main() -> int:
    ensure_dirs()

    parser = argparse.ArgumentParser(description="EST4 Extrator Corporativo")
    parser.add_argument("--todos", action="store_true", help="Processa todos os painéis sem abrir o menu")
    parser.add_argument("--painel", help="Filtra por painel, ex.: P2")
    parser.add_argument("--andar", action="append", default=[], help="Filtra por andar, ex.: 22 ou 5SS. Pode repetir.")
    parser.add_argument("--projeto", help="Força um ZIP específico; por padrão usa a maior versão em Projeto\\")
    args = parser.parse_args()

    print("\n" + "=" * 60)
    print(f"EST4 Extrator Corporativo v{SCRIPT_VERSION}")
    print("=" * 60)
    print(f"Base: {BASE}")

    try:
        current_meta_stub, previous_meta_stub = select_projects(args.projeto)
        print(f"\nProjeto selecionado automaticamente: {current_meta_stub['source_file']}")
        print(f"Versão EST4: {current_meta_stub['version']}")

        htmls = html_files()
        if not htmls:
            raise FileNotFoundError(
                f"Nenhum HTML encontrado em:\n{DIR_HTML}\n\n"
                "Exporte as falhas do 4-CU e coloque os arquivos nessa pasta."
            )

        print(f"HTMLs encontrados: {len(htmls)}")
        records = parse_all_html(htmls)

        panel = normalize_panel(args.painel) if args.painel else None
        floors = [normalize_floor_filter(x) for x in args.andar]

        if not args.todos and not panel and not floors:
            panel, floors, exit_requested = interactive_filters(records)
            if exit_requested:
                print("\nOperação cancelada.")
                return 0

        print("\nLendo dispositivos do projeto atual...")
        current_meta, current_devices = read_project_zip(Path(current_meta_stub["path"]))
        print(f"Dispositivos de campo: {len(current_devices)}")

        previous_meta = None
        delta = None
        if previous_meta_stub:
            try:
                print(f"Comparando com projeto anterior {previous_meta_stub['version']}...")
                previous_meta, previous_devices = read_project_zip(Path(previous_meta_stub["path"]))
                delta = project_delta_counts(previous_devices, current_devices)
            except Exception as exc:
                print(f"ATENÇÃO: não foi possível comparar com o projeto anterior: {exc}")
                previous_meta = previous_meta_stub

        enrich_faults(records, current_devices)
        all_faults = [r for r in records if r.get("É falha")]
        filtered = apply_filters(all_faults, panel, floors)

        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        suffix = filter_suffix(panel, floors)
        excel_path = DIR_SAIDA / f"Falhas_EST4_{suffix}_{timestamp}.xlsx"
        summary_path = DIR_SAIDA / f"resumo_EST4_{suffix}_{timestamp}.txt"

        filter_text = []
        if panel:
            filter_text.append(panel)
        if floors:
            filter_text.extend(normalize_floor_filter(f) for f in floors)
        filter_label = " + ".join(filter_text) if filter_text else "GERAL"

        subtitle = (
            f"{len(filtered)} eventos ativos  •  Projeto {current_meta.get('version', '')}  •  Filtro: {filter_label}"
        )
        generated_text = (
            f"Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}  •  "
            f"Fonte: EST4 / 4-CU  •  {socket.gethostname()}"
        )

        print("Gerando planilha formatada...")
        write_xlsx(excel_path, filtered, subtitle, generated_text)

        warnings = build_warnings(current_meta, records)
        write_summary(
            summary_path, current_meta, previous_meta, delta, htmls,
            records, all_faults, filtered, panel, floors, excel_path, warnings,
        )

        with_serial = sum(1 for r in filtered if r.get("Serial Number"))
        panel_system = sum(1 for r in filtered if r.get("Categoria") == "Painel/Sistema")

        print("\n" + "-" * 60)
        print("CONCLUÍDO")
        print("-" * 60)
        print(f"Filtro: {filter_label}")
        print(f"Falhas na planilha: {len(filtered)}")
        print(f"Com Serial Number: {with_serial}")
        print(f"Painel/Sistema: {panel_system}")
        if delta:
            print(
                f"Projeto vs anterior: +{delta['novos']} novos | "
                f"-{delta['removidos']} removidos | ~{delta['alterados']} alterados"
            )
        print(f"\n[OK] Excel:  {excel_path}")
        print(f"[OK] Resumo: {summary_path}")
        if warnings:
            print("\nATENÇÃO:")
            for w in warnings:
                print(f"- {w}")
        return 0

    except KeyboardInterrupt:
        print("\nOperação cancelada pelo usuário.")
        return 1
    except Exception as exc:
        print("\nERRO:")
        print(exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
