"""Helper for bench.py. Runs under the Python that has LibreOffice's uno module."""
import pathlib
import subprocess
import sys
import time

import uno
from com.sun.star.beans import PropertyValue

book, folder = sys.argv[1:]
rows = [[float(v) for v in line.split(",")] for line in open(f"{folder}/in.csv")]
office = subprocess.Popen(["soffice", "--headless", "--norestore", "--accept=pipe,name=cellstorm;urp;", f"-env:UserInstallation=file://{folder}/profile"])
context = uno.getComponentContext()
resolver = context.ServiceManager.createInstance("com.sun.star.bridge.UnoUrlResolver")
for _ in range(120):
    try:
        remote = resolver.resolve("uno:pipe,name=cellstorm;urp;StarOffice.ComponentContext")
        break
    except Exception:
        time.sleep(0.5)
desktop = remote.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", remote)
hidden = PropertyValue()
hidden.Name, hidden.Value = "Hidden", True
doc = desktop.loadComponentFromURL(pathlib.Path(book).as_uri(), "_blank", 0, (hidden,))
doc.enableAutomaticCalculation(False)
sheet = doc.Sheets.getByName("Inputs")
top, bottom = sheet.getCellRangeByName("B1:B8"), sheet.getCellRangeByName("B10:B13")
results = doc.Sheets.getByName("Summary").getCellRangeByName("B1:B6")


def one(values):
    top.setDataArray(tuple((v,) for v in values[:8]))
    bottom.setDataArray(tuple((v,) for v in values[8:]))
    doc.calculate()
    return [line[0] for line in results.getDataArray()]


for values in rows[:20]:
    one(values)
start = time.perf_counter()
out = [one(values) for values in rows]
each = (time.perf_counter() - start) / len(rows)
with open(f"{folder}/out.csv", "w") as f:
    f.write("\n".join([repr(each)] + [",".join(map(str, line)) for line in out]))
doc.close(True)
try:
    desktop.terminate()
except Exception:
    pass
office.wait(30)
