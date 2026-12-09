"""Gera index.html (a dashboard) embutindo os dados limpos de data/porsche_sales_clean.json."""
from pathlib import Path
data = Path("data/porsche_sales_clean.json").read_text(encoding="utf-8")
html = Path("dashboard_template.html").read_text(encoding="utf-8").replace("__DATA__", data)
Path("index.html").write_text(html, encoding="utf-8")
print("index.html gerado")
