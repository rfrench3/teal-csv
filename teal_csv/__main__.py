import sys

from teal_csv import gui
from teal_csv._version import version

print(f"Teal CSV version {version}")
gui.CsvMergerApp(version).mainloop()
sys.exit(0)
