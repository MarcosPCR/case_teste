from __future__ import annotations
import subprocess
import sys
from pathlib import Path

PDF_PADRAO = "Case_IA_Tabela_de_Precos_Exemplo.pdf"


def main() -> None:
    base = Path(__file__).resolve().parent
    pdf = Path(sys.argv[1] if len(sys.argv) > 1 else PDF_PADRAO).resolve()
    if not pdf.exists():
        raise SystemExit(f"PDF não encontrado: {pdf}")

    etapas = (
        ("extrair_pdf.py", [str(pdf)]),
        ("montar_planilha.py", []),
    )
    for script, args in etapas:
        print(f"\n>>> {script}")
        resultado = subprocess.run([sys.executable, str(base / script), *args], cwd=base)
        if resultado.returncode != 0:
            raise SystemExit(f"{script} falhou (código {resultado.returncode}).")

    print("\nPronto: outputs/tabela_precos.xlsx")


if __name__ == "__main__":
    main()