from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

CODE_RE = re.compile(r"^[A-Z]{2,4}-\d{2,3}$")
PRICE_RE = re.compile(r"^\d{1,3}(?:\.\d{3})+(?:,\d{2})?$|^\d{1,3},\d{2}$")
GRADE_LABELS = ("Grade 1", "Grade 2", "Grade 3", "Grade 4", "Couro")

PRICE_COLUMNS = [
    "produto",
    "variacao",
    "preco",
    "codigo",
    "status",
    "medidas",
    "pagina",
    "observacao",
]
EXCEPTION_COLUMNS = [
    "codigo",
    "produto",
    "variacao",
    "tipo",
    "preco_publicado",
    "outro_preco",
    "detalhe",
    "pagina",
]


def load_report(path: Path) -> tuple[dict, dict]:
    report = json.loads(path.read_text(encoding="utf-8"))
    pages = {item["page"]: item for item in report["page_results"]}
    return report, pages


def cluster_lines(words: list[dict], tolerance: float = 3.0) -> list[list[dict]]:
    """Group words that sit on the same visual line."""
    ordered = sorted(words, key=lambda word: (word["y0"], word["x0"]))
    lines: list[list[dict]] = []
    for word in ordered:
        if not lines or word["y0"] - lines[-1][0]["y0"] > tolerance:
            lines.append([word])
        else:
            lines[-1].append(word)
    for line in lines:
        line.sort(key=lambda word: word["x0"])
    return lines


def join_text(words: list[dict]) -> str:
    return " ".join(word["text"] for word in words).strip()


def br_to_float(token: str) -> float:
    cleaned = token.strip().rstrip(".")
    cleaned = cleaned.replace("R$", "").replace(" ", "")
    cleaned = cleaned.replace(".", "").replace(",", ".")
    return round(float(cleaned), 2)


def format_brl(value: float) -> str:
    formatted = f"{value:,.2f}"
    return formatted.replace(",", "X").replace(".", ",").replace("X", ".")


def price_tokens(words: list[dict]) -> list[tuple[float, float]]:
    found = []
    for word in words:
        token = word["text"].rstrip(".")
        if PRICE_RE.fullmatch(token):
            found.append((word["x0"], br_to_float(token)))
    return found


def require_words(page: dict, number: int) -> list[dict]:
    if page.get("method") != "native_text" or not page.get("words"):
        raise SystemExit(
            f"Página {number} sem palavras com coordenada "
            f"(método: {page.get('method')}). Rode extrair_pdf.py de novo."
        )
    return page["words"]


def header_anchors(line: list[dict]) -> list[tuple[float, str]]:
    anchors: list[tuple[float, str]] = []
    index = 0
    while index < len(line):
        word = line[index]
        if (
            word["text"] == "Grade"
            and index + 1 < len(line)
            and line[index + 1]["text"].isdigit()
        ):
            anchors.append((word["x0"], f"Grade {line[index + 1]['text']}"))
            index += 2
            continue
        names = {
            "Código": "codigo",
            "Produto": "produto",
            "Configuração": "configuracao",
            "Medidas": "medidas",
            "Couro": "Couro",
        }
        if word["text"] in names:
            anchors.append((word["x0"], names[word["text"]]))
        index += 1
    return anchors


def assign_columns(words: list[dict], anchors: list[tuple[float, str]]) -> dict[str, list[dict]]:
    """Put each word in the column whose left edge is nearest to its x0.

    Labels and prices in this PDF start at the left of the column, so x0
    matches the header better than the center of the word.
    """
    anchors = sorted(anchors, key=lambda item: item[0])
    edges = []
    for index, (x_pos, name) in enumerate(anchors):
        left = float("-inf") if index == 0 else (anchors[index - 1][0] + x_pos) / 2
        right = float("inf") if index == len(anchors) - 1 else (x_pos + anchors[index + 1][0]) / 2
        edges.append((left, right, name))

    buckets = {name: [] for _, name in anchors}
    for word in words:
        for left, right, name in edges:
            if left <= word["x0"] < right:
                buckets[name].append(word)
                break
    return buckets


def interpret_grade_cell(text: str) -> tuple[str, float | None] | None:
    compact = " ".join(text.split())
    if not compact:
        return None
    if compact in {"—", "–", "-"}:
        return "indisponivel", None
    if "sob consulta" in compact.lower():
        return "sob_consulta", None
    token = compact.rstrip(".")
    if PRICE_RE.fullmatch(token):
        return "vigente", br_to_float(token)
    return None


def mark_price_outliers(sku_rows: list[dict]) -> None:
    """Flag a grade whose price is far below both neighboring grades."""
    numeric = [row for row in sku_rows if isinstance(row["preco"], float)]
    for index, row in enumerate(numeric):
        neighbors = []
        if index > 0:
            neighbors.append(numeric[index - 1]["preco"])
        if index < len(numeric) - 1:
            neighbors.append(numeric[index + 1]["preco"])
        if neighbors and row["preco"] < 0.5 * min(neighbors):
            row["status"] = "revisar"
            row["observacao"] = (
                "Preço muito abaixo das grades vizinhas do mesmo código. "
                "Conferir antes de publicar."
            )


def parse_grade_pages(pages: dict) -> list[dict]:
    rows: list[dict] = []
    produto = ""
    for number in (2, 3):
        words = require_words(pages[number], number)
        lines = cluster_lines(words)
        header_index = next(
            (index for index, line in enumerate(lines) if any(word["text"] == "Código" for word in line)),
            None,
        )
        if header_index is None:
            raise SystemExit(f"Página {number} sem cabeçalho de grade.")
        anchors = header_anchors(lines[header_index])

        for line in lines[header_index + 1:]:
            code = next((word["text"] for word in line if CODE_RE.fullmatch(word["text"])), None)
            if code is None:
                continue
            columns = assign_columns(line, anchors)
            nome = join_text(columns.get("produto", []))
            if nome:
                produto = nome
            configuracao = join_text(columns.get("configuracao", []))
            medidas = join_text(columns.get("medidas", []))
            sku_rows = []
            for label in GRADE_LABELS:
                interpreted = interpret_grade_cell(join_text(columns.get(label, [])))
                if interpreted is None:
                    continue
                status, price = interpreted
                observacao = ""
                if status == "indisponivel":
                    observacao = "Grade sem preço nesta tabela."
                elif status == "sob_consulta":
                    observacao = "Preço sob consulta."
                sku_rows.append({
                    "produto": produto,
                    "variacao": f"{configuracao} · {label}" if configuracao else label,
                    "preco": price,
                    "codigo": code,
                    "status": status,
                    "medidas": medidas,
                    "pagina": number,
                    "observacao": observacao,
                    "outro_preco": None,
                })
            mark_price_outliers(sku_rows)
            rows.extend(sku_rows)
    return rows


def parse_code_line(words: list[dict]) -> tuple[str, str]:
    code = ""
    rest = []
    for word in words:
        if not code and CODE_RE.fullmatch(word["text"]):
            code = word["text"]
            continue
        if word["text"] in {"·", "•"}:
            continue
        rest.append(word["text"])
    return code, " ".join(rest).strip()


def variation_label(words: list[dict], first_price_x: float) -> tuple[str, bool]:
    label_words = []
    promo = False
    for word in words:
        if word["x0"] >= first_price_x:
            break
        if word["text"] in {".", "R$"}:
            continue
        if "*" in word["text"]:
            promo = True
        cleaned = word["text"].replace("*", "").strip()
        if cleaned:
            label_words.append(cleaned)
    return " ".join(label_words).strip(" ,"), promo


def parse_catalog_column(lines: list[list[dict]], page_number: int) -> list[dict]:
    rows: list[dict] = []
    produto = ""
    codigo = ""
    medidas = ""
    for line in lines:
        text = join_text(line)
        if not text or text.startswith("*") or text.startswith("•"):
            continue
        prices = price_tokens(line)
        has_consulta = "sob consulta" in text.lower()
        code = next((word["text"] for word in line if CODE_RE.fullmatch(word["text"])), None)

        if code and not prices and not has_consulta:
            codigo, medidas = parse_code_line(line)
            continue

        if prices or has_consulta:
            if prices:
                first_price_x = min(x_pos for x_pos, _ in prices)
                variacao, promo = variation_label(line, first_price_x)
                ordered = [value for _, value in sorted(prices)]
                preco = ordered[-1]
                outro = ordered[0] if len(ordered) > 1 else None
                status = "promocao" if promo or outro is not None else "vigente"
                observacao = ""
                if outro is not None:
                    observacao = (
                        f"Dois preços impressos: R$ {format_brl(outro)} e "
                        f"R$ {format_brl(preco)}."
                    )
            else:
                fake_x = max(word["x0"] for word in line) + 1
                variacao, promo = variation_label(line, fake_x)
                # "sob" and "consulta" sit at the end of the line, after the label.
                variacao = variacao.replace("sob consulta", "").replace("sob", "").strip(" ,")
                preco = None
                outro = None
                status = "sob_consulta"
                observacao = "Preço sob consulta."
            rows.append({
                "produto": produto,
                "variacao": variacao,
                "preco": preco,
                "codigo": codigo,
                "status": status,
                "medidas": medidas,
                "pagina": page_number,
                "observacao": observacao,
                "outro_preco": outro,
            })
            continue

        if codigo:
            produto = text
            codigo = ""
            medidas = ""
        elif not produto:
            produto = text
    return rows


def parse_catalog_page(pages: dict) -> list[dict]:
    words = require_words(pages[4], 4)
    body = [word for word in words if 100 <= word["y0"] < 490]
    left = [word for word in body if word["x0"] < 300]
    right = [word for word in body if word["x0"] >= 300]
    rows = parse_catalog_column(cluster_lines(left), 4)
    rows.extend(parse_catalog_column(cluster_lines(right), 4))
    return rows


def correction_text(pages: dict) -> str:
    words = require_words(pages[4], 4)
    selected = [word for word in words if 490 <= word["y0"] < 780]
    return "\n".join(join_text(line) for line in cluster_lines(selected))


def apply_corrections(rows: list[dict], text: str) -> None:
    couro = re.search(
        r"\(([A-Z]{2,4}-\d{2,3})\), couro: R\$\s*(\d{1,3}(?:\.\d{3})*,\d{2})",
        text,
        flags=re.IGNORECASE,
    )
    if couro:
        code = couro.group(1)
        corrected = br_to_float(couro.group(2))
        for row in rows:
            if row["codigo"] == code and row["variacao"].lower().endswith("couro"):
                printed = row["preco"]
                row["outro_preco"] = printed
                row["preco"] = corrected
                row["status"] = "corrigido"
                row["observacao"] = (
                    f"Impresso R$ {format_brl(printed)}. "
                    f"A correção da edição manda R$ {format_brl(corrected)}."
                )

    discontinued = re.search(
        r"em (.+?) \(([A-Z]{2,4}-\d{2,3})\) sai de linha em (\d{2}/\d{2}/\d{4})",
        text,
    )
    if discontinued:
        material, code, limit = discontinued.groups()
        for row in rows:
            if row["codigo"] == code and material.lower() in row["variacao"].lower():
                row["status"] = "fora_de_linha"
                row["observacao"] = (
                    f"Sai de linha em {limit}. Pedidos aceitos até essa data."
                )

    promo_end = re.search(
        r"em (.+?) \(([A-Z]{2,4}-\d{2,3})\): depois de (\d{2}/\d{2}/\d{4}), "
        r"volta a valer R\$\s*(\d{1,3}(?:\.\d{3})*,\d{2})",
        text,
    )
    if promo_end:
        material, code, limit, back = promo_end.groups()
        back_price = br_to_float(back)
        for row in rows:
            if row["codigo"] == code and row["variacao"].lower().startswith(material.lower()):
                row["status"] = "promocao"
                row["outro_preco"] = back_price
                row["observacao"] = (
                    f"Promoção até {limit}: vale R$ {format_brl(row['preco'])}. "
                    f"Depois volta a valer R$ {format_brl(back_price)}."
                )


def _clean_ocr_line(line: str) -> str:
    """Strip common OCR noise characters at line edges."""
    line = re.sub(r"^[|\s:;,.'\/`´]+|[|\s:;,.'\/`´]+$", "", line)
    return re.sub(r"\s+", " ", line).strip()


def parse_ocr_page_5(pages: dict) -> list[dict]:
    """Parse page 5 (OCR text) containing a grade table and an acabamento/preço table."""
    page = pages.get(5)
    if not page or not page.get("text"):
        return []

    rows: list[dict] = []
    mode = None  # "grade" or "finish"
    last_item: dict | None = None

    for raw_line in page["text"].splitlines():
        line = _clean_ocr_line(raw_line)
        if not line:
            continue

        lower = line.lower()
        if "grade 1" in lower and "couro" in lower:
            mode = "grade"
            last_item = None
            continue
        if "acabamento" in lower and ("preço" in lower or "preco" in lower):
            mode = "finish"
            last_item = None
            continue
        if "página 5" in lower or "pagina 5" in lower or "documento fict" in lower:
            break

        if mode == "grade":
            # Example: JUC-01 Poltrona Juçara 80 x 85 x 90 5.290,00 5.640,00 6.180,00 — 7.350,00
            m = re.match(
                r"^([A-Z]{2,4}-\d{2,3})\s+(.+?)\s+(\d+\s*x\s*\d+\s*x\s*\d+)\s+(.+)$",
                line,
                flags=re.IGNORECASE,
            )
            if not m:
                continue
            code, produto, medidas, rest = m.groups()
            tokens = rest.split()
            sku_rows = []
            for label, token in zip(GRADE_LABELS, tokens):
                interpreted = interpret_grade_cell(token)
                if interpreted is None:
                    continue
                status, price = interpreted
                observacao = (
                    "Grade sem preço nesta tabela."
                    if status == "indisponivel"
                    else "Preço sob consulta."
                    if status == "sob_consulta"
                    else "Extraído via OCR (página 5)."
                )
                sku_rows.append({
                    "produto": produto.strip(),
                    "variacao": label,
                    "preco": price,
                    "codigo": code.upper(),
                    "status": status,
                    "medidas": re.sub(r"\s+", " ", medidas.strip()),
                    "pagina": 5,
                    "observacao": observacao,
                    "outro_preco": None,
                })
            mark_price_outliers(sku_rows)
            rows.extend(sku_rows)

        elif mode == "finish":
            # Example: CAL-01 Mesa de centro Calcario 100 x 60 x 35 Freijó 3.780,00
            m = re.match(
                r"^([A-Z]{2,4}-\d{2,3})\s+(.+?)\s+(\d+\s*x\s*\d+\s*x\s*\d+)\s+(.+?)\s+(\d{1,3}(?:\.\d{3})*,\d{2})$",
                line,
                flags=re.IGNORECASE,
            )
            if m:
                code, produto, medidas, acabamento, price_str = m.groups()
                last_item = {
                    "codigo": code.upper(),
                    "produto": produto.strip(),
                    "medidas": re.sub(r"\s+", " ", medidas.strip()),
                }
                rows.append({
                    "produto": last_item["produto"],
                    "variacao": acabamento.strip(),
                    "preco": br_to_float(price_str),
                    "codigo": last_item["codigo"],
                    "status": "vigente",
                    "medidas": last_item["medidas"],
                    "pagina": 5,
                    "observacao": "Extraído via OCR (página 5).",
                    "outro_preco": None,
                })
            elif last_item:
                # Continuation line: Travertino 4.250,00
                m2 = re.match(
                    r"^(.+?)\s+(\d{1,3}(?:\.\d{3})*,\d{2})$",
                    line,
                )
                if m2:
                    acabamento, price_str = m2.groups()
                    rows.append({
                        "produto": last_item["produto"],
                        "variacao": acabamento.strip(),
                        "preco": br_to_float(price_str),
                        "codigo": last_item["codigo"],
                        "status": "vigente",
                        "medidas": last_item["medidas"],
                        "pagina": 5,
                        "observacao": "Extraído via OCR (página 5).",
                        "outro_preco": None,
                    })

    return rows


def table_metadata(pages: dict, report: dict) -> list[tuple[str, str]]:
    text = pages.get(1, {}).get("text", "")
    supplier = text.splitlines()[0].strip() if text else ""
    number = _search(r"TABELA DE PREÇOS Nº\s+(\d+)", text)
    vigency = _search(r"Vigência a partir de (\d{2}/\d{2}/\d{4})", text)
    replaces = _search(r"Substitui a tabela nº\s+(\d+)", text)
    ipi = _search(r"IPI de (\d+%)", text)
    page5 = pages.get(5, {})
    if page5.get("method") == "ocr" and page5.get("text"):
        launches = "Página 5 lida por OCR e incluída na planilha."
    else:
        reason = page5.get("error") or "sem texto"
        launches = f"Página 5 não entrou na planilha ({reason})."

    return [
        ("arquivo", report.get("file", "")),
        ("fornecedor", supplier),
        ("tabela", number),
        ("vigencia", vigency),
        ("substitui", replaces),
        ("precos", "Em R$, por unidade, sem IPI."),
        ("ipi", f"{ipi} destacado na nota." if ipi else ""),
        ("tecido_do_cliente", "Usar a Grade 1 e somar 8%."),
        ("pagina_5", launches),
    ]


def _search(pattern: str, text: str) -> str:
    found = re.search(pattern, text)
    return found.group(1) if found else ""


def exception_rows(rows: list[dict]) -> list[dict]:
    exported = []
    for row in rows:
        if row["status"] == "vigente":
            continue
        exported.append({
            "codigo": row["codigo"],
            "produto": row["produto"],
            "variacao": row["variacao"],
            "tipo": row["status"],
            "preco_publicado": row["preco"],
            "outro_preco": row["outro_preco"],
            "detalhe": row["observacao"],
            "pagina": row["pagina"],
        })
    return exported


def write_sheet(ws, columns: list[str], records: list[dict]) -> None:
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E79")
    for col, name in enumerate(columns, start=1):
        cell = ws.cell(1, col, name)
        cell.font = header_font
        cell.fill = header_fill
    for row_index, record in enumerate(records, start=2):
        for col, name in enumerate(columns, start=1):
            value = record[name]
            cell = ws.cell(row_index, col, value)
            if name in {"preco", "preco_publicado", "outro_preco"} and isinstance(value, float):
                cell.number_format = "#,##0.00"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col, name in enumerate(columns, start=1):
        width = max(len(name), *(len(str(record[name] or "")) for record in records)) if records else len(name)
        ws.column_dimensions[get_column_letter(col)].width = min(width + 2, 72)


def write_workbook(path: Path, rows: list[dict], metadata: list[tuple[str, str]]) -> None:
    workbook = Workbook()
    prices = workbook.active
    prices.title = "precos"
    write_sheet(prices, PRICE_COLUMNS, rows)

    exceptions = workbook.create_sheet("excecoes")
    write_sheet(exceptions, EXCEPTION_COLUMNS, exception_rows(rows))

    table = workbook.create_sheet("tabela")
    write_sheet(table, ["campo", "valor"], [{"campo": key, "valor": value} for key, value in metadata])

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def build_rows(report: dict, pages: dict) -> list[dict]:
    rows = parse_grade_pages(pages)
    rows.extend(parse_catalog_page(pages))
    rows.extend(parse_ocr_page_5(pages))
    apply_corrections(rows, correction_text(pages))
    return rows


def main():
    parser = argparse.ArgumentParser(
        description="Lê relatorio_leitura.json e gera a planilha de preços."
    )
    parser.add_argument(
        "--relatorio",
        default="outputs/relatorio_leitura.json",
        help="JSON gerado por extrair_pdf.py",
    )
    parser.add_argument(
        "--saida",
        default="outputs/tabela_precos.xlsx",
        help="Planilha de saída",
    )
    args = parser.parse_args()

    report_path = Path(args.relatorio)
    if not report_path.exists():
        raise SystemExit(f"Relatório não encontrado: {report_path}")

    report, pages = load_report(report_path)
    rows = build_rows(report, pages)
    metadata = table_metadata(pages, report)
    output = Path(args.saida)
    write_workbook(output, rows, metadata)

    by_status: dict[str, int] = {}
    for row in rows:
        by_status[row["status"]] = by_status.get(row["status"], 0) + 1

    print(f"Linhas: {len(rows)}")
    for status, count in sorted(by_status.items()):
        print(f"  {status}: {count}")
    print(f"Exceções: {len(exception_rows(rows))}")
    print(f"Planilha: {output}")


if __name__ == "__main__":
    main()