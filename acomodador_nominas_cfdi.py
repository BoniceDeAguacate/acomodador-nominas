#!/usr/bin/env python3
"""
Acomodador de CFDI de nomina (XML/PDF) para Windows.

Suposiciones principales sobre CFDI:
1) Se prioriza obtener nombre del empleado desde cfdi:Receptor@Nombre (o nombre),
   porque en CFDI de nomina el empleado es el receptor.
2) La fecha del comprobante se toma de Comprobante@Fecha (o fecha).
3) Para relacionar XML con PDF se intenta usar UUID del timbre fiscal digital;
   si no se puede, se usa coincidencia por nombre base de archivo (stem).
4) En casos no estandar donde no exista nombre en receptor, se hace una
   busqueda de respaldo en atributos comunes de nodos que contengan "receptor"
   o "nomina" en su etiqueta.
"""

from __future__ import annotations

import logging
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Optional
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import xml.etree.ElementTree as ET


BASE_DESTINO_DEFAULT = Path(
    r"C:\Users\angel\Desktop\Nominas ejemplo"
)

MESES_ES = {
    1: "ENERO",
    2: "FEBRERO",
    3: "MARZO",
    4: "ABRIL",
    5: "MAYO",
    6: "JUNIO",
    7: "JULIO",
    8: "AGOSTO",
    9: "SEPTIEMBRE",
    10: "OCTUBRE",
    11: "NOVIEMBRE",
    12: "DICIEMBRE",
}

INVALID_WINDOWS_CHARS_RE = re.compile(r"[\\/:*?\"<>|]")
MULTISPACE_RE = re.compile(r"\s+")
UUID_RE = re.compile(
    r"\b[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}\b"
)


@dataclass
class CFDIXmlInfo:
    xml_path: Path
    employee_name: str
    date_obj: datetime
    uuid: Optional[str]

    @property
    def month_folder(self) -> str:
        return MESES_ES[self.date_obj.month]

    @property
    def date_folder(self) -> str:
        return self.date_obj.strftime("%d-%m-%Y")


@dataclass
class ProcessSummary:
    xml_processed: int = 0
    pdf_found: int = 0
    pdf_copied: int = 0
    errors: int = 0
    unmatched_xml: int = 0
    matched_by_uuid_content: int = 0
    matched_by_uuid_filename: int = 0
    matched_by_stem: int = 0
    matched_by_fuzzy: int = 0
    unmatched_details: list[str] = field(default_factory=list)
    log_path: Optional[Path] = None


def setup_logger(log_dir: Path) -> tuple[logging.Logger, Path]:
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / f"acomodador_nominas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"

    logger = logging.getLogger("acomodador_nominas")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formatter = logging.Formatter(
        fmt="%(asctime)s [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
    )

    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setLevel(logging.INFO)
    fh.setFormatter(formatter)
    logger.addHandler(fh)

    return logger, log_path


def clean_employee_name(raw_name: str) -> str:
    upper_name = raw_name.upper()
    no_invalid = INVALID_WINDOWS_CHARS_RE.sub("", upper_name)
    normalized_space = MULTISPACE_RE.sub(" ", no_invalid)
    cleaned = normalized_space.strip()
    return cleaned or "EMPLEADO_SIN_NOMBRE"


def parse_cfdi_datetime(date_str: str) -> datetime:
    value = date_str.strip()
    if value.endswith("Z"):
        value = value[:-1] + "+00:00"
    try:
        return datetime.fromisoformat(value)
    except ValueError:
        # Respaldo para formatos sin zona horaria estandar o con milisegundos.
        if "T" not in value:
            return datetime.strptime(value, "%Y-%m-%d")

        date_part, time_part = value.split("T", 1)
        time_clean = re.split(r"[+-]", time_part)[0].split(".")[0]
        if len(time_clean) == 5:
            time_clean = f"{time_clean}:00"
        return datetime.strptime(f"{date_part}T{time_clean}", "%Y-%m-%dT%H:%M:%S")


def get_local_name(tag: str) -> str:
    return tag.split("}")[-1].lower() if "}" in tag else tag.lower()


def parse_cfdi_xml(xml_path: Path, logger: logging.Logger) -> CFDIXmlInfo:
    tree = ET.parse(xml_path)
    root = tree.getroot()

    fecha_raw = root.attrib.get("Fecha") or root.attrib.get("fecha")
    if not fecha_raw:
        raise ValueError("No se encontro atributo Fecha en Comprobante")
    date_obj = parse_cfdi_datetime(fecha_raw)

    employee_name = ""
    uuid = None

    receptor_elem = None
    for elem in root.iter():
        if get_local_name(elem.tag) == "receptor":
            receptor_elem = elem
            break

    if receptor_elem is not None:
        employee_name = (
            receptor_elem.attrib.get("Nombre")
            or receptor_elem.attrib.get("nombre")
            or ""
        )

    # Respaldo robusto: buscar en atributos de nodos relacionados con receptor/nomina.
    if not employee_name:
        candidate_keys = ("nombre", "name", "nombrecompleto", "razonsocial")
        for elem in root.iter():
            local_tag = get_local_name(elem.tag)
            if "receptor" in local_tag or "nomina" in local_tag:
                for k, v in elem.attrib.items():
                    if k.lower() in candidate_keys and v.strip():
                        employee_name = v
                        break
            if employee_name:
                break

    if not employee_name:
        raise ValueError("No fue posible identificar el nombre del empleado/receptor")

    for elem in root.iter():
        if get_local_name(elem.tag) == "timbrefiscaldigital":
            uuid = elem.attrib.get("UUID") or elem.attrib.get("uuid")
            break

    return CFDIXmlInfo(
        xml_path=xml_path,
        employee_name=clean_employee_name(employee_name),
        date_obj=date_obj,
        uuid=uuid.strip().upper() if uuid else None,
    )


def unique_destination_path(target: Path) -> Path:
    if not target.exists():
        return target

    base = target.stem
    suffix = target.suffix
    parent = target.parent

    idx = 1
    while True:
        candidate = parent / f"{base}_{idx}{suffix}"
        if not candidate.exists():
            return candidate
        idx += 1


def copy_with_increment_if_needed(src: Path, dst_dir: Path) -> Path:
    dst_dir.mkdir(parents=True, exist_ok=True)
    destination = unique_destination_path(dst_dir / src.name)
    shutil.copy2(src, destination)
    return destination


def is_probably_pdf(file_path: Path) -> bool:
    if file_path.suffix.lower() == ".pdf":
        return True
    try:
        with file_path.open("rb") as fh:
            signature = fh.read(5)
        return signature == b"%PDF-"
    except OSError:
        return False


def extract_uuids_from_pdf_binary(pdf_path: Path) -> set[str]:
    # Evita OCR: solo busca patrones UUID en texto embebido del PDF.
    try:
        raw = pdf_path.read_bytes()
    except OSError:
        return set()

    text = raw.decode("latin-1", errors="ignore")
    found = {match.upper() for match in UUID_RE.findall(text)}
    return found


def build_pdf_uuid_index(pdf_files: list[Path]) -> dict[str, list[Path]]:
    uuid_index: dict[str, list[Path]] = {}
    for pdf in pdf_files:
        for uuid in extract_uuids_from_pdf_binary(pdf):
            uuid_index.setdefault(uuid, []).append(pdf)
    return uuid_index


def normalize_for_match(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


def build_pdf_index(
    pdf_files: list[Path],
) -> tuple[dict[str, list[Path]], dict[Path, list[Path]]]:
    # Indice por stem y por carpeta para hacer matching flexible.
    by_stem: dict[str, list[Path]] = {}
    by_parent: dict[Path, list[Path]] = {}

    for pdf in pdf_files:
        by_stem.setdefault(pdf.stem.lower(), []).append(pdf)
        by_parent.setdefault(pdf.parent, []).append(pdf)

    return by_stem, by_parent


def find_matching_pdf(
    xml_info: CFDIXmlInfo,
    pdf_files: list[Path],
    pdf_by_stem: dict[str, list[Path]],
    pdf_by_uuid_content: dict[str, list[Path]],
    used_pdfs: set[Path],
) -> tuple[Optional[Path], str]:
    available_pdfs = [p for p in pdf_files if p not in used_pdfs]
    if not available_pdfs:
        return None, "not_found"

    if xml_info.uuid:
        uuid_candidates = pdf_by_uuid_content.get(xml_info.uuid.upper(), [])
        for pdf in uuid_candidates:
            if pdf not in used_pdfs:
                return pdf, "uuid_content"

    if xml_info.uuid:
        upper_uuid = xml_info.uuid.upper()
        for pdf in available_pdfs:
            if upper_uuid in pdf.name.upper():
                return pdf, "uuid_filename"

    stem_candidates = pdf_by_stem.get(xml_info.xml_path.stem.lower(), [])
    for pdf in stem_candidates:
        if pdf not in used_pdfs:
            return pdf, "stem_exact"

    xml_norm = normalize_for_match(xml_info.xml_path.stem)
    if xml_norm:
        fuzzy_global = [
            pdf
            for pdf in available_pdfs
            if xml_norm in normalize_for_match(pdf.stem)
            or normalize_for_match(pdf.stem) in xml_norm
        ]
        if len(fuzzy_global) == 1:
            return fuzzy_global[0], "fuzzy"

    return None, "not_found"
def process_two_zips(
    xml_zip_path: Path,
    pdf_zip_path: Path,
    base_destination: Path,
    logger: logging.Logger,
    diagnostic_mode: bool = False,
) -> ProcessSummary:
    summary = ProcessSummary()

    if not xml_zip_path.exists() or xml_zip_path.suffix.lower() != ".zip":
        raise ValueError("Debes seleccionar un ZIP valido para XML")

    if not pdf_zip_path.exists() or pdf_zip_path.suffix.lower() != ".zip":
        raise ValueError("Debes seleccionar un ZIP valido para PDF")

    base_destination.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="cfdi_nominas_") as tmpdir:
        tmp_path = Path(tmpdir)
        xml_extract_dir = tmp_path / "xml"
        pdf_extract_dir = tmp_path / "pdf"
        xml_extract_dir.mkdir(parents=True, exist_ok=True)
        pdf_extract_dir.mkdir(parents=True, exist_ok=True)

        with zipfile.ZipFile(xml_zip_path, "r") as zf:
            zf.extractall(xml_extract_dir)
            logger.info("ZIP XML extraido en: %s", xml_extract_dir)

        with zipfile.ZipFile(pdf_zip_path, "r") as zf:
            zf.extractall(pdf_extract_dir)
            logger.info("ZIP PDF extraido en: %s", pdf_extract_dir)

        xml_files = [p for p in xml_extract_dir.rglob("*") if p.is_file() and p.suffix.lower() == ".xml"]
        pdf_files = [p for p in pdf_extract_dir.rglob("*") if p.is_file() and is_probably_pdf(p)]

        summary.pdf_found = len(pdf_files)
        pdf_by_stem, _ = build_pdf_index(pdf_files)
        pdf_by_uuid_content = build_pdf_uuid_index(pdf_files)
        used_pdfs: set[Path] = set()

        logger.info(
            "Archivos detectados en ZIPs -> XML: %s, PDF: %s",
            len(xml_files),
            len(pdf_files),
        )

        for xml_file in xml_files:
            try:
                xml_info = parse_cfdi_xml(xml_file, logger)

                target_dir = (
                    base_destination
                    / xml_info.month_folder
                    / xml_info.employee_name
                    / xml_info.date_folder
                )

                copied_xml = copy_with_increment_if_needed(xml_file, target_dir)
                logger.info("XML copiado: %s -> %s", xml_file, copied_xml)

                matching_pdf = find_matching_pdf(
                    xml_info,
                    pdf_files,
                    pdf_by_stem,
                    pdf_by_uuid_content,
                    used_pdfs,
                )
                matched_pdf, match_rule = matching_pdf

                if matched_pdf:
                    copied_pdf = copy_with_increment_if_needed(matched_pdf, target_dir)
                    summary.pdf_copied += 1
                    used_pdfs.add(matched_pdf)

                    if match_rule == "uuid_content":
                        summary.matched_by_uuid_content += 1
                    elif match_rule == "uuid_filename":
                        summary.matched_by_uuid_filename += 1
                    elif match_rule == "stem_exact":
                        summary.matched_by_stem += 1
                    elif match_rule == "fuzzy":
                        summary.matched_by_fuzzy += 1

                    if diagnostic_mode:
                        logger.info(
                            "PDF copiado (%s): %s -> %s",
                            match_rule,
                            matched_pdf,
                            copied_pdf,
                        )
                    else:
                        logger.info("PDF copiado: %s -> %s", matched_pdf, copied_pdf)
                else:
                    summary.unmatched_xml += 1
                    detail = (
                        f"XML sin PDF -> archivo={xml_file.name}, uuid={xml_info.uuid or 'SIN_UUID'}, "
                        f"empleado={xml_info.employee_name}, fecha={xml_info.date_folder}"
                    )
                    if diagnostic_mode:
                        summary.unmatched_details.append(detail)
                        logger.info("%s", detail)
                    logger.info("No se encontro PDF para XML: %s", xml_file.name)

                summary.xml_processed += 1

            except Exception as exc:
                summary.errors += 1
                logger.exception("Error procesando XML %s: %s", xml_file, exc)

    return summary


class NominasApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Acomodador CFDI Nomina (ZIP)")
        self.root.geometry("840x470")

        self.xml_zip_var = tk.StringVar()
        self.pdf_zip_var = tk.StringVar()
        self.dest_var = tk.StringVar(value=str(BASE_DESTINO_DEFAULT))
        self.diagnostic_var = tk.BooleanVar(value=False)

        self._build_ui()

    def _build_ui(self) -> None:
        frm = ttk.Frame(self.root, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text="ZIP de XML:").grid(row=0, column=0, sticky="w")
        xml_zip_entry = ttk.Entry(frm, textvariable=self.xml_zip_var, width=86)
        xml_zip_entry.grid(row=1, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frm, text="Seleccionar ZIP XML", command=self.select_xml_zip).grid(row=1, column=1)

        ttk.Label(frm, text="ZIP de PDF:").grid(row=2, column=0, sticky="w", pady=(12, 0))
        pdf_zip_entry = ttk.Entry(frm, textvariable=self.pdf_zip_var, width=86)
        pdf_zip_entry.grid(row=3, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frm, text="Seleccionar ZIP PDF", command=self.select_pdf_zip).grid(row=3, column=1)

        ttk.Label(frm, text="Ruta base destino:").grid(row=4, column=0, sticky="w", pady=(12, 0))
        dest_entry = ttk.Entry(frm, textvariable=self.dest_var, width=86)
        dest_entry.grid(row=5, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frm, text="Seleccionar carpeta", command=self.select_destination).grid(row=5, column=1)

        ttk.Button(frm, text="Procesar ZIPs", command=self.run_process).grid(row=6, column=0, sticky="w", pady=(14, 8))
        ttk.Checkbutton(
            frm,
            text="Modo diagnostico (detalle de asociaciones en resumen y log)",
            variable=self.diagnostic_var,
        ).grid(row=6, column=1, sticky="w", padx=(8, 0))

        ttk.Label(frm, text="Resumen:").grid(row=7, column=0, sticky="w")
        self.summary_text = tk.Text(frm, height=12, width=100, state="disabled")
        self.summary_text.grid(row=8, column=0, columnspan=2, sticky="nsew")

        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(8, weight=1)

    def select_xml_zip(self) -> None:
        selected = filedialog.askopenfilename(
            title="Selecciona ZIP de XML",
            filetypes=[("ZIP files", "*.zip"), ("Todos", "*.*")],
        )
        if selected:
            self.xml_zip_var.set(selected)

    def select_pdf_zip(self) -> None:
        selected = filedialog.askopenfilename(
            title="Selecciona ZIP de PDF",
            filetypes=[("ZIP files", "*.zip"), ("Todos", "*.*")],
        )
        if selected:
            self.pdf_zip_var.set(selected)

    def select_destination(self) -> None:
        selected = filedialog.askdirectory(title="Selecciona carpeta destino base")
        if selected:
            self.dest_var.set(selected)

    def _set_summary(self, text: str) -> None:
        self.summary_text.config(state="normal")
        self.summary_text.delete("1.0", tk.END)
        self.summary_text.insert(tk.END, text)
        self.summary_text.config(state="disabled")

    def run_process(self) -> None:
        xml_zip_path = Path(self.xml_zip_var.get().strip())
        pdf_zip_path = Path(self.pdf_zip_var.get().strip())
        base_dest = Path(self.dest_var.get().strip())
        diagnostic_mode = self.diagnostic_var.get()

        if not self.xml_zip_var.get().strip():
            messagebox.showerror("Error", "Selecciona el ZIP de XML.")
            return

        if not self.pdf_zip_var.get().strip():
            messagebox.showerror("Error", "Selecciona el ZIP de PDF.")
            return

        if xml_zip_path.suffix.lower() != ".zip":
            messagebox.showerror("Error", "El ZIP de XML no es valido.")
            return

        if pdf_zip_path.suffix.lower() != ".zip":
            messagebox.showerror("Error", "El ZIP de PDF no es valido.")
            return

        log_dir = Path.cwd() / "logs"
        logger, log_path = setup_logger(log_dir)

        try:
            summary = process_two_zips(
                xml_zip_path,
                pdf_zip_path,
                base_dest,
                logger,
                diagnostic_mode=diagnostic_mode,
            )
            summary.log_path = log_path

            summary_text = (
                "Proceso finalizado\n"
                f"XML procesados: {summary.xml_processed}\n"
                f"PDF encontrados en ZIP PDF: {summary.pdf_found}\n"
                f"PDF copiados: {summary.pdf_copied}\n"
                f"XML sin PDF asociado: {summary.unmatched_xml}\n"
                f"Errores: {summary.errors}\n"
                f"Log: {summary.log_path}\n"
            )

            if diagnostic_mode:
                diagnostic_text = (
                    "\n--- DIAGNOSTICO DE ASOCIACION PDF ---\n"
                    f"Asociados por UUID en contenido PDF: {summary.matched_by_uuid_content}\n"
                    f"Asociados por UUID en nombre PDF: {summary.matched_by_uuid_filename}\n"
                    f"Asociados por nombre exacto (stem): {summary.matched_by_stem}\n"
                    f"Asociados por regla fuzzy: {summary.matched_by_fuzzy}\n"
                )

                if summary.unmatched_details:
                    diagnostic_text += "\nXML sin PDF (primeros 25):\n"
                    for item in summary.unmatched_details[:25]:
                        diagnostic_text += f"- {item}\n"

                summary_text += diagnostic_text
            self._set_summary(summary_text)

            if summary.errors == 0:
                messagebox.showinfo("Exito", "Proceso completado sin errores.")
            else:
                messagebox.showwarning(
                    "Completado con errores",
                    "El proceso termino con errores. Revisa el log para detalle.",
                )

        except Exception as exc:
            logger.exception("Fallo general del proceso: %s", exc)
            self._set_summary(f"Error fatal: {exc}\nLog: {log_path}\n")
            messagebox.showerror(
                "Error",
                "Ocurrio un error durante el proceso. Revisa el log para mas informacion.",
            )


def main() -> None:
    root = tk.Tk()
    app = NominasApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
