"""Insert a real pivot table (TCD) into a workbook with LibreOffice (UNO API).

openpyxl cannot create pivot tables, so the workbook is opened in a headless
LibreOffice, a DataPilot (= pivot table) is built on the `Données` sheet and
the file is saved back as .xlsx. openpyxl preserves it in later steps, and
Excel refreshes it on opening.

Usage: python add_pivot.py input.xlsx output.xlsx
Requires LibreOffice and its Python bindings (`import uno`).
"""
import os
import subprocess
import sys
import tempfile
import time

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.sheet.DataPilotFieldOrientation import COLUMN, DATA, PAGE, ROW
from com.sun.star.sheet.GeneralFunction import SUM
from com.sun.star.table import CellAddress, CellRangeAddress

PORT = 2099


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def connect():
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(120):
        try:
            return resolver.resolve(f"uno:socket,host=127.0.0.1,port={PORT};urp;StarOffice.ComponentContext")
        except Exception:
            time.sleep(0.5)
    raise RuntimeError("LibreOffice did not start")


def main(src, dst):
    profile = tempfile.mkdtemp(prefix="lo_pivot_")
    office = subprocess.Popen(
        ["soffice", "--headless", "--invisible", "--norestore",
         f"-env:UserInstallation=file://{profile}",
         f"--accept=socket,host=127.0.0.1,port={PORT};urp;"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        ctx = connect()
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        doc = desktop.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(src)), "_blank", 0,
                                           (prop("Hidden", True),))
        sheets = doc.Sheets
        data = sheets.getByName("Données")
        cursor = data.createCursor()
        cursor.gotoEndOfUsedArea(False)
        end = cursor.RangeAddress

        sheets.insertNewByName("TCD", sheets.Count)
        tcd_index = sheets.Count - 1
        tcd = sheets.getByIndex(tcd_index)
        tcd.getCellByPosition(0, 0).setString("Tableau croisé dynamique : CA et profit par région et par année")
        tcd.getCellByPosition(0, 1).setString(
            "Filtres disponibles en haut : Catégorie et Segment. Clic droit > Actualiser après modification des données.")

        desc = data.getDataPilotTables().createDataPilotDescriptor()
        source = CellRangeAddress()
        source.Sheet, source.StartColumn, source.StartRow = data.RangeAddress.Sheet, 0, 0
        source.EndColumn, source.EndRow = end.EndColumn, end.EndRow
        desc.setSourceRange(source)

        fields = desc.getDataPilotFields()
        by_name = {fields.getByIndex(i).Name: fields.getByIndex(i) for i in range(fields.Count)}
        by_name["Région"].Orientation = ROW
        by_name["Année"].Orientation = COLUMN
        by_name["Catégorie"].Orientation = PAGE
        by_name["Segment"].Orientation = PAGE
        for measure in ("CA", "Profit"):
            by_name[measure].Orientation = DATA
            by_name[measure].Function = SUM

        dest = CellAddress()
        dest.Sheet, dest.Column, dest.Row = tcd_index, 0, 3
        tcd.getDataPilotTables().insertNewByName("TCD_Ventes", dest, desc)

        doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(dst)),
                       (prop("FilterName", "Calc MS Excel 2007 XML"),))
        doc.close(True)
        try:
            desktop.terminate()
        except Exception:
            pass
    finally:
        try:
            office.wait(timeout=30)
        except subprocess.TimeoutExpired:
            office.kill()


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
