"""Actualiza el indice, exporta el informe a PDF y genera vistas previas."""

from __future__ import annotations

import sys
import time
from pathlib import Path

import win32com.client as win32

BASE = Path(__file__).resolve().parent
DOCX = BASE / "TEMA7_INFORME_UAIN1288.docx"
PDF = BASE / "TEMA7_INFORME_UAIN1288.pdf"
PREVIEW = BASE / "preview"

WD_FORMAT_PDF = 17
WD_STATISTIC_PAGES = 2


def exportar():
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    documento = None
    try:
        documento = word.Documents.Open(str(DOCX), ReadOnly=False, AddToRecentFiles=False)
        for nombre, tamano, negrita, espacio in (
                (("TOC 1", "TDC 1", "Indice 1"), 10.5, True, 3.5),
                (("TOC 2", "TDC 2", "Indice 2"), 9.8, False, 1.0)):
            for n in nombre:
                try:
                    estilo = documento.Styles(n)
                    estilo.Font.Size = tamano
                    estilo.Font.Bold = negrita
                    estilo.ParagraphFormat.SpaceBefore = 0
                    estilo.ParagraphFormat.SpaceAfter = espacio
                    estilo.ParagraphFormat.LineSpacingRule = 0
                    break
                except Exception:
                    continue
        try:
            for _ in range(2):
                if documento.TablesOfContents.Count > 0:
                    documento.TablesOfContents(1).Update()
                documento.Fields.Update()
                documento.Repaginate()
            for seccion in documento.Sections:
                for pie in seccion.Footers:
                    pie.Range.Fields.Update()
        except Exception as error:
            print("Aviso al actualizar campos:", error)
        paginas = documento.ComputeStatistics(WD_STATISTIC_PAGES)
        documento.Save()
        documento.SaveAs2(str(PDF), FileFormat=WD_FORMAT_PDF)
        print(f"PDF generado: {PDF}")
        print(f"Paginas: {paginas}")
        return paginas
    finally:
        if documento is not None:
            documento.Close(SaveChanges=0)
        word.Quit()
        time.sleep(1)


def vistas_previas():
    try:
        import pymupdf
    except ImportError:
        import fitz as pymupdf
    PREVIEW.mkdir(parents=True, exist_ok=True)
    for archivo in PREVIEW.glob("p*.png"):
        archivo.unlink()
    documento = pymupdf.open(PDF)
    for indice, pagina in enumerate(documento, start=1):
        pix = pagina.get_pixmap(dpi=110)
        pix.save(PREVIEW / f"p{indice:02d}.png")
    total = documento.page_count
    documento.close()
    print(f"Vistas previas: {total} paginas en {PREVIEW}")


def main():
    exportar()
    vistas_previas()
    return 0


if __name__ == "__main__":
    sys.exit(main())
