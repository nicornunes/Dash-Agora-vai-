# -*- coding: utf-8 -*-
"""Marca fullCalcOnLoad no workbook.xml sem tocar nos valores em cache.

Sem isso, o LibreOffice abre arquivos .xlsx sem recalcular (é o padrão dele),
e a coluna Situação, que depende de TODAY(), ficaria congelada na data em que
a planilha foi gerada.

Uso: python3 scripts/forcar_recalculo.py Controle-de-Contas.xlsx
"""
import re
import shutil
import sys
import zipfile

src = sys.argv[1]
tmp = src + ".tmp"
with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        dados = zin.read(item.filename)
        if item.filename == "xl/workbook.xml":
            xml = dados.decode("utf-8")
            if "<calcPr" in xml:
                xml = re.sub(r"<calcPr[^>]*/>",
                             '<calcPr calcId="191029" fullCalcOnLoad="1"/>', xml)
            else:
                xml = xml.replace("</workbook>",
                                  '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
            dados = xml.encode("utf-8")
        zout.writestr(item, dados)
shutil.move(tmp, src)
print("fullCalcOnLoad aplicado em", src)
