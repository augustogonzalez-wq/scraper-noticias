import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
import time

print("=" * 50)
print("  SCRAPER DE NOTICIAS - TECNOLOGIA")
print("=" * 50)

FUENTES = [
    {
        "nombre": "Hacker News",
        "url": "https://news.ycombinator.com/",
        "selector_items": "tr.athing",
        "tipo": "hn"
    },
    {
        "nombre": "TechCrunch RSS",
        "url": "https://techcrunch.com/feed/",
        "tipo": "rss"
    },
    {
        "nombre": "BBC Technology RSS",
        "url": "http://feeds.bbci.co.uk/news/technology/rss.xml",
        "tipo": "rss"
    }
]

headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
}

noticias = []

def scrape_rss(fuente):
    print(f"\n[+] Scrapeando {fuente['nombre']}...")
    try:
        r = requests.get(fuente["url"], headers=headers, timeout=10)
        soup = BeautifulSoup(r.content, "xml")
        items = soup.find_all("item")[:20]
        for item in items:
            titulo = item.find("title")
            link = item.find("link")
            desc = item.find("description")
            pub_date = item.find("pubDate")
            noticias.append({
                "fuente": fuente["nombre"],
                "titulo": titulo.text.strip() if titulo else "Sin título",
                "link": link.text.strip() if link else "Sin link",
                "descripcion": BeautifulSoup(desc.text, "html.parser").get_text()[:200].strip() if desc else "",
                "fecha": pub_date.text.strip() if pub_date else datetime.now().strftime("%Y-%m-%d %H:%M")
            })
        print(f"    -> {len(items)} noticias encontradas")
    except Exception as e:
        print(f"    -> Error: {e}")

def scrape_hn(fuente):
    print(f"\n[+] Scrapeando {fuente['nombre']}...")
    try:
        r = requests.get(fuente["url"], headers=headers, timeout=10)
        soup = BeautifulSoup(r.text, "html.parser")
        items = soup.select("tr.athing")[:20]
        for item in items:
            titulo_tag = item.select_one(".titleline a")
            if not titulo_tag:
                continue
            titulo = titulo_tag.text.strip()
            link = titulo_tag.get("href", "")
            if link.startswith("item?"):
                link = "https://news.ycombinator.com/" + link
            subtext = item.find_next_sibling("tr")
            puntos = ""
            if subtext:
                score = subtext.select_one(".score")
                puntos = score.text if score else ""
            noticias.append({
                "fuente": fuente["nombre"],
                "titulo": titulo,
                "link": link,
                "descripcion": puntos,
                "fecha": datetime.now().strftime("%Y-%m-%d %H:%M")
            })
        print(f"    -> {len(items)} noticias encontradas")
    except Exception as e:
        print(f"    -> Error: {e}")

for fuente in FUENTES:
    if fuente["tipo"] == "rss":
        scrape_rss(fuente)
    elif fuente["tipo"] == "hn":
        scrape_hn(fuente)
    time.sleep(1)

print(f"\n[+] Total de noticias: {len(noticias)}")
print("[+] Generando Excel...")

wb = Workbook()
ws = wb.active
ws.title = "Noticias Tech"

COLOR_HEADER = "1a1a2e"
COLOR_FUENTE = {
    "Hacker News": "FF6600",
    "TechCrunch RSS": "0D9F5F",
    "BBC Technology RSS": "BB1919"
}

headers_cols = ["#", "Fuente", "Título", "Descripción / Puntos", "Link", "Fecha"]
ws.append(headers_cols)

for col, header in enumerate(headers_cols, 1):
    cell = ws.cell(row=1, column=col)
    cell.font = Font(bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", fgColor=COLOR_HEADER)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws.row_dimensions[1].height = 30

for i, noticia in enumerate(noticias, 1):
    row = [
        i,
        noticia["fuente"],
        noticia["titulo"],
        noticia["descripcion"],
        noticia["link"],
        noticia["fecha"]
    ]
    ws.append(row)
    fila = i + 1
    color = COLOR_FUENTE.get(noticia["fuente"], "444444")
    ws.cell(fila, 2).font = Font(bold=True, color=color)
    ws.cell(fila, 3).alignment = Alignment(wrap_text=True)
    ws.cell(fila, 5).font = Font(color="0563C1", underline="single")
    ws.cell(fila, 5).alignment = Alignment(wrap_text=True)
    if i % 2 == 0:
        for col in range(1, 7):
            ws.cell(fila, col).fill = PatternFill("solid", fgColor="F5F5F5")
    ws.row_dimensions[fila].height = 40

ws.column_dimensions["A"].width = 5
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 55
ws.column_dimensions["D"].width = 35
ws.column_dimensions["E"].width = 45
ws.column_dimensions["F"].width = 22

ws.freeze_panes = "A2"
ws.auto_filter.ref = ws.dimensions

fecha_archivo = datetime.now().strftime("%Y%m%d_%H%M")
nombre = f"noticias_tech_{fecha_archivo}.xlsx"
wb.save(nombre)

print(f"\n{'=' * 50}")
print(f"  LISTO! Archivo guardado: {nombre}")
print(f"  Total noticias: {len(noticias)}")
print(f"{'=' * 50}\n")