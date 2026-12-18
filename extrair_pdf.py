from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from datetime import datetime

import fitz
import pdfplumber
import pytesseract
from PIL import Image


def normalize_text(text: str) -> str:
    """Remove excess whitespace without changing the original extracted values."""
    text = text.replace("\x00", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def get_ocr_status() -> dict:
    """Tell missing Tesseract apart from a missing Portuguese language pack."""
    try:
        languages = set(pytesseract.get_languages(config=""))
    except pytesseract.TesseractNotFoundError:
        return {
            "available": False,
            "language": None,
            "error": "Tesseract não encontrado no PATH",
            "warning": None,
        }
    except Exception as exc:
        return {
            "available": False,
            "language": None,
            "error": f"Falha ao consultar o Tesseract: {exc}",
            "warning": None,
        }

    if "por" in languages and "eng" in languages:
        language = "por+eng"
        warning = None
    elif "por" in languages:
        language = "por"
        warning = None
    elif "eng" in languages:
        language = "eng"
        warning = "Idioma por não está instalado no Tesseract; o OCR usará eng"
    else:
        return {
            "available": True,
            "language": None,
            "error": "Tesseract não tem os idiomas por nem eng",
            "warning": None,
        }

    return {
        "available": True,
        "language": language,
        "error": None,
        "warning": warning,
    }


def extract_page_with_ocr(page: fitz.Page, language: str, dpi: int = 300) -> str:
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    return pytesseract.image_to_string(image, lang=language, config="--psm 6")


def extract_words(page: fitz.Page) -> list[dict]:
    """Word boxes are the input for the next stage. pdfplumber tables are not."""
    words = []
    for x0, y0, x1, y1, text, block_no, line_no, word_no in page.get_text("words"):
        words.append({
            "text": text,
            "x0": round(x0, 2),
            "y0": round(y0, 2),
            "x1": round(x1, 2),
            "y1": round(y1, 2),
            "block": block_no,
            "line": line_no,
            "word": word_no,
        })
    return words


def extract_pdf(pdf_path: Path, output_dir: Path, min_text_chars: int = 80) -> dict:
    output_dir.mkdir(parents=True, exist_ok=True)

    document = fitz.open(pdf_path)
    try:
        page_results = []
        all_text = []
        ocr_status = get_ocr_status()

        for index, page in enumerate(document, start=1):
            native_text = normalize_text(page.get_text("text"))
            needs_ocr = len(native_text) < min_text_chars
            error = None

            if needs_ocr:
                if not ocr_status["available"] or not ocr_status["language"]:
                    extracted_text = ""
                    method = "ocr_unavailable"
                    error = ocr_status["error"]
                else:
                    try:
                        extracted_text = normalize_text(
                            extract_page_with_ocr(page, ocr_status["language"])
                        )
                        method = "ocr"
                    except Exception as exc:
                        extracted_text = ""
                        method = "ocr_unavailable"
                        error = str(exc)
                words = []
            else:
                extracted_text = native_text
                method = "native_text"
                words = extract_words(page)

            page_results.append({
                "page": index,
                "method": method,
                "native_characters": len(native_text),
                "extracted_characters": len(extracted_text),
                "error": error,
                "text": extracted_text,
                "words": words,
            })
            header = f"========== PÁGINA {index} | MÉTODO: {method} =========="
            if error:
                header += f"\nOCR indisponível: {error}"
            all_text.append(f"{header}\n{extracted_text}")

        full_text = "\n\n".join(all_text)
        (output_dir / "texto_extraido.txt").write_text(full_text, encoding="utf-8")

        # Diagnostic only. This PDF positions prices as text, so extract_tables
        # is expected to miss them. The next stage reads "words" above.
        tables_report = []
        with pdfplumber.open(pdf_path) as pdf:
            for page_number, page in enumerate(pdf.pages, start=1):
                try:
                    tables = page.extract_tables() or []
                except Exception as exc:
                    tables = []
                    tables_report.append({
                        "page": page_number,
                        "table_index": None,
                        "error": str(exc),
                    })
                for table_index, table in enumerate(tables, start=1):
                    tables_report.append({
                        "page": page_number,
                        "table_index": table_index,
                        "rows": table,
                    })

        report = {
            "file": pdf_path.name,
            "pages": len(document),
            "processed_at": datetime.now().isoformat(timespec="seconds"),
            "ocr": ocr_status,
            "page_results": page_results,
            "table_candidates": tables_report,
        }
        (output_dir / "relatorio_leitura.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return report
    finally:
        document.close()


def main():
    parser = argparse.ArgumentParser(
        description="Primeira etapa: leitura de PDF, detecção de páginas digitalizadas e OCR."
    )
    parser.add_argument("pdf", help="Caminho do PDF de entrada")
    parser.add_argument("--output", default="outputs", help="Pasta de saída")
    parser.add_argument("--min-text-chars", type=int, default=80)
    args = parser.parse_args()

    pdf_path = Path(args.pdf)
    if not pdf_path.exists():
        raise SystemExit(f"Arquivo não encontrado: {pdf_path}")

    report = extract_pdf(pdf_path, Path(args.output), args.min_text_chars)
    ocr = report["ocr"]

    print("\nPROCESSAMENTO CONCLUÍDO")
    print(f"Arquivo: {report['file']}")
    print(f"Páginas: {report['pages']}")
    if ocr["available"] and ocr["language"]:
        print(f"Idioma OCR: {ocr['language']}")
        if ocr["warning"]:
            print(ocr["warning"])
    else:
        print(f"OCR indisponível: {ocr['error']}")
    print("\nResumo por página:")
    for item in report["page_results"]:
        line = (
            f"  Página {item['page']}: {item['method']} | "
            f"{item['extracted_characters']} caracteres | "
            f"{len(item['words'])} palavras"
        )
        if item["error"]:
            line += f" | {item['error']}"
        print(line)
    print("\nArquivos gerados:")
    print(f"  {Path(args.output) / 'texto_extraido.txt'}")
    print(f"  {Path(args.output) / 'relatorio_leitura.json'}")


if __name__ == "__main__":
    main()
