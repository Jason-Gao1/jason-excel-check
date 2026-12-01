"""Generate a synthetic workbook; refuse to overwrite an existing file."""
from pathlib import Path
import sys
from openpyxl import Workbook
path = Path(sys.argv[1] if len(sys.argv) > 1 else "inventory.xlsx")
wb = Workbook()
ws = wb.active
ws.title = "Inventory"
ws.append(["商品编码", "库位", "数量"])
for row in [("0007","A",1),("0007","B",2),("0008","A",3),("0008","A",4),(None,"B",5),("0009","A",6)]:
    ws.append(row)
with path.open("xb") as output:
    wb.save(output)
