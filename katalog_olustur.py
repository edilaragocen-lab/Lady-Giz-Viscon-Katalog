#!/usr/bin/env python3
"""Excel ve ürün fotoğraflarından Lady Giz A4 HTML kataloğu üretir."""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any
from urllib.parse import quote

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError as exc:  # pragma: no cover
    raise SystemExit("Eksik paket: pip install openpyxl") from exc

try:
    from PIL import Image, ImageOps
except ImportError as exc:  # pragma: no cover
    raise SystemExit("Eksik paket: pip install Pillow") from exc


BASE_DIR = Path(__file__).resolve().parent
DATA_START = "/* KATALOG_VERISI_BASLANGIC */"
DATA_END = "/* KATALOG_VERISI_BITIS */"
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".avif"}
VISCOSE_TITLE = "Lady Giz Viscose Collection 2026 / Viskon Koleksiyonu"
SATIN_TITLE = "Lady Giz Satin Collection 2026 / Saten Koleksiyonu"
VISCOSE_BADGE = "100% Premium Natural Viscose · Wholesale Exclusive"
VISCOSE_DESCRIPTION = (
    "Yüksek kaliteli doğal viskon iplikten üretilen koleksiyonumuz; nefes alabilen ipeksi "
    "dokusu, terletmeyen doğal yapısı ve vücuda oturmayan akıcı dökümüyle ekstra konfor sunar. "
    "Yıkama sonrası formunu ve yumuşaklığını koruyan yüksek kaliteli kumaş yapısıyla mağazanız "
    "için yüksek tekrar satış potansiyeline sahip premium ev giyimi serisi."
)
VISCOSE_SPECS = [
    {"label": "Kumaş Türü", "value": "%100 Doğal & Nefes Alabilir Viskon"},
    {"label": "Doku / Hissiyat", "value": "İpeksi Yumuşaklık, Akıcı ve Dökümlü Siluet"},
    {"label": "Dayanıklılık", "value": "Çekme ve Renk Solmasına Karşı Dayanıklı Özel Terbiye"},
    {"label": "Kullanım", "value": "Dört Mevsim Rahatlık & Gece Giyimi"},
]
EXCEL_HEADERS = [
    "Model Kodu",
    "Ürün Adı",
    "Renk",
    "Kumaş",
    "Fiyat ($)",
    "Beden",
    "Asorti Bilgisi",
    "Açıklama",
]

# Küçük sayı daha yüksek kapak önceliğidir. Hiçbiri yoksa doğal sıradaki ilk fotoğraf seçilir.
COVER_PATTERNS = [
    re.compile(r"(?:^|[-_ ])foto[-_ ]?10(?:\D|$)", re.I),
    re.compile(r"(?:^|[-_ ])poza[-_ ]?0?1(?:\D|$)", re.I),
    re.compile(r"(?:^|[-_ ])foto[-_ ]?0?7(?:\D|$)", re.I),
]

RUNTIME_SCRIPT = r'''<script>
const products=/* KATALOG_VERISI_BASLANGIC */[]/* KATALOG_VERISI_BITIS */;
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const src=(p,n)=>p.urls?.[n]||`${p.imageBase}/${encodeURIComponent(n)}`;
const sizeGroup=s=>String(s??'').split(/\s*,\s*/).filter(Boolean).join('-');
const priceTable=p=>p.priceTiers.map(t=>`<div><dt>${esc(sizeGroup(t.sizes))}</dt><dd>${esc(t.price)}</dd></div>`).join('');
const featureTable=p=>(p.features||[]).map(t=>`<div><dt>${esc(t.label)}</dt><dd>${esc(t.value)}</dd></div>`).join('');
const badgeText=p=>p.badge||`${p.priceTiers.length>1?`${p.priceTiers.length} fiyat grubu`:p.priceTiers[0].price}`;
const logoLock=()=>`<div class="logoLock"><img src="logo.png" alt="Lady Giz" loading="lazy" decoding="async"></div>`;
const watermark=()=>`<div class="pageMark" aria-hidden="true"><img src="logo.png" alt="" loading="lazy" decoding="async"></div>`;
function extraPrintPages(p){const rest=p.images.slice(6),chunks=[];for(let i=0;i<rest.length;i+=4)chunks.push(rest.slice(i,i+4));return chunks.map((chunk,page)=>`<section class="page printOnly">${watermark()}<div class="productTop">${logoLock()}<span class="counter">${esc(p.code)} · Detaylar ${page+1} / ${chunks.length}</span></div><div class="printPhotoGrid">${chunk.map((name,j)=>`<figure class="printPhoto"><img src="${src(p,name)}" alt="${esc(p.code)} baskı görünümü ${page*4+j+7}" loading="lazy" decoding="async"></figure>`).join('')}</div><span class="folio">LADY GIZ · ${esc(p.code)}</span></section>`).join('')}
function render(data=products){
 const total=data.reduce((n,p)=>n+p.images.length,0);document.querySelector('#status').textContent=`${data.length} model · ${total} fotoğraf`;
 const pages=data.map((p,i)=>`<section class="page product" id="${esc(p.code)}">${watermark()}<div class="productTop">${logoLock()}<span class="counter">${esc(p.collectionTitle)} · ${String(i+1).padStart(2,'0')} / ${String(data.length).padStart(2,'0')}</span></div><div class="productGrid"><div class="hero"><img id="hero-${esc(p.code)}" src="${src(p,p.cover)}" alt="${esc(p.code)} ana görsel" loading="${i<2?'eager':'lazy'}" decoding="async"${i<2?' fetchpriority="high"':''}><span class="badge">${esc(badgeText(p))}</span></div><aside class="info"><p class="eyebrow">${esc(p.collectionTitle)}</p><h2>${esc(p.name)}</h2><p class="code">${esc(p.code)}</p><p class="desc">${esc(p.description)}</p><dl class="specs"><div><dt>Renk</dt><dd>${esc(p.color)}</dd></div><div><dt>Kumaş</dt><dd>${esc(p.fabric)}</dd></div>${featureTable(p)}</dl><p class="sizesLabel">Beden grubu / fiyat</p><dl class="specs priceTable">${priceTable(p)}</dl><div class="pack"><strong>${esc(p.assortment)}</strong><span>Model bazında toptan fiyat grupları</span></div></aside></div><div class="gallery">${p.images.map((n,j)=>`<button class="thumb" onclick="pick(this,'${esc(p.code)}')" aria-label="Görünüm ${j+1}"><img src="${src(p,n)}" alt="${esc(p.code)} görünüm ${j+1}" loading="lazy" decoding="async"></button>`).join('')}</div><span class="folio">LADY GIZ · ${i+1}</span></section>${extraPrintPages(p)}`).join('');
 document.querySelector('#catalog').innerHTML=pages;
}
function pick(btn,code){const hero=document.querySelector(`#hero-${code}`),im=btn.querySelector('img');hero.style.opacity='.25';setTimeout(()=>{hero.src=im.src;hero.alt=im.alt;hero.style.opacity='1'},100)}
document.querySelector('#picker')?.addEventListener('change',e=>{const groups=new Map();[...e.target.files].filter(f=>f.type.startsWith('image/')).forEach(f=>{const parts=f.webkitRelativePath.split('/'),code=parts.at(-2);if(!groups.has(code))groups.set(code,[]);groups.get(code).push(f)});const data=products.map(p=>{const files=groups.get(p.code);if(!files)return p;files.sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));const urls={};files.forEach(f=>urls[f.name]=URL.createObjectURL(f));const cover=files.find(f=>/foto[-_ ]?10|poza[-_ ]?0?1|foto[-_ ]?0?7/i.test(f.name))||files[0];return{...p,images:files.map(f=>f.name),cover:cover.name,urls}});render(data)});
render();
</script>'''


def normalized(value: Any) -> str:
    """Başlık ve model karşılaştırmaları için aksansız, boşluksuz anahtar üretir."""
    text = unicodedata.normalize("NFKD", str(value or "").strip().casefold())
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "", text)


HEADER_ALIASES = {
    normalized("Model Kodu"): "code",
    normalized("Ürün Adı"): "name",
    normalized("Renk"): "color",
    normalized("Kumaş"): "fabric",
    normalized("Kategori"): "category",
    normalized("Koleksiyon"): "category",
    normalized("Fiyat (GEL)"): "price",
    normalized("Fiyat ($)"): "price",
    normalized("Fiyat (USD)"): "price",
    normalized("Fiyat"): "price",
    normalized("Beden"): "sizes",
    normalized("Bedenler"): "sizes",
    normalized("Asorti Bilgisi"): "assortment",
    normalized("Açıklama"): "description",
}


def natural_key(path: Path) -> list[Any]:
    return [int(part) if part.isdigit() else part.casefold() for part in re.split(r"(\d+)", path.name)]


def clean_cell(value: Any, default: str = "") -> str:
    if value is None:
        return default
    text = str(value).strip()
    return default if text.lower() == "nan" else text


def detect_currency(header: Any) -> str:
    text = str(header or "").upper()
    if "$" in text or "USD" in text:
        return "$"
    if "€" in text or "EUR" in text:
        return "€"
    return "GEL"


def format_price(value: Any, currency: str = "$") -> str:
    """Sayısal fiyatları para birimini bozmadan katalog biçimine getirir."""
    if value is None or str(value).strip() == "":
        return "Fiyat için iletişime geçin"
    original = str(value).strip()
    detected = "$" if "$" in original or "USD" in original.upper() else currency
    raw = original.upper().replace("GEL", "").replace("USD", "").replace("$", "").replace("€", "").strip()
    raw = raw.replace(" ", "")
    if "," in raw and "." in raw:
        raw = raw.replace(".", "").replace(",", ".")
    elif "," in raw:
        raw = raw.replace(",", ".")
    try:
        number = Decimal(raw)
    except InvalidOperation:
        return clean_cell(value)
    formatted = f"{number:.2f}"
    return f"{formatted} {detected}"


def parse_sizes(value: Any) -> list[dict[str, Any]]:
    """'S:2, M:1' veya 'S-M-L-XL-2XL' biçimlerini HTML'e uygun listeye çevirir."""
    text = clean_cell(value, "S, M, L, XL, 2XL")
    pieces = [p.strip() for p in re.split(r"[,;/|]+|\s+-\s+", text) if p.strip()]
    if len(pieces) == 1:
        pieces = re.findall(r"(?:\d?XL|[SML])(?:\s*[:x×]\s*\d+)?", text, flags=re.I) or pieces
    result: list[dict[str, Any]] = []
    for piece in pieces:
        match = re.match(r"^(.+?)(?:\s*[:x×]\s*(\d+))?$", piece)
        if not match:
            continue
        label = match.group(1).strip().upper()
        quantity = int(match.group(2) or 1)
        if label and not any(item["name"] == label for item in result):
            result.append({"name": label, "quantity": quantity})
    return result or [{"name": "STD", "quantity": 1}]


def find_cover(images: list[Path]) -> Path:
    for pattern in COVER_PATTERNS:
        match = next((image for image in images if pattern.search(image.stem)), None)
        if match:
            return match
    return images[0]


def optimize_product_images(
    source_root: Path, optimized_root: Path, max_width: int = 1000, quality: int = 80,
) -> tuple[int, int, list[str]]:
    """Ürün görsellerini özgün dosyalara dokunmadan, önbelleklenmiş WebP kopyalarına dönüştürür."""
    optimized_root.mkdir(parents=True, exist_ok=True)
    converted = 0
    cached = 0
    warnings: list[str] = []

    for source_folder in sorted((p for p in source_root.iterdir() if p.is_dir()), key=natural_key):
        target_folder = optimized_root / source_folder.name
        target_folder.mkdir(parents=True, exist_ok=True)
        sources = sorted(
            (p for p in source_folder.iterdir() if p.is_file() and p.suffix.casefold() in IMAGE_EXTENSIONS),
            key=natural_key,
        )
        for source in sources:
            # Özgün uzantıyı adda tutmak, aynı kök adlı PNG/JPEG dosyalarının çakışmasını önler.
            target = target_folder / f"{source.name}.webp"
            if target.is_file() and target.stat().st_mtime_ns >= source.stat().st_mtime_ns:
                cached += 1
                continue

            temporary = target.with_suffix(".webp.tmp")
            try:
                with Image.open(source) as opened:
                    image = ImageOps.exif_transpose(opened)
                    if image.width > max_width:
                        height = max(1, round(image.height * max_width / image.width))
                        image = image.resize((max_width, height), Image.Resampling.LANCZOS)
                    if image.mode not in {"RGB", "RGBA"}:
                        image = image.convert("RGBA" if "transparency" in image.info else "RGB")
                    image.save(temporary, format="WEBP", quality=quality, method=6)
                temporary.replace(target)
                converted += 1
            except (OSError, ValueError) as exc:
                temporary.unlink(missing_ok=True)
                warnings.append(f"{source.relative_to(source_root)}: optimize edilemedi ({exc})")

    return converted, cached, warnings


def group_products_by_model(excel_path: Path) -> list[dict[str, Any]]:
    """Excel'i salt okunur açar; satırları Model Kodu bazında, sıralarını koruyarak gruplar."""
    workbook = load_workbook(excel_path, data_only=True, read_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        try:
            raw_headers = next(rows)
        except StopIteration as exc:
            raise ValueError("Excel dosyası boş.") from exc
        data_rows = list(rows)
    finally:
        workbook.close()

    column_map: dict[int, str] = {}
    # Lady Giz kataloğu dolar bazlıdır. Eski Excel şablonlarındaki başlık metni
    # değişse bile sayısal fiyatlar katalogda tutarlı biçimde USD gösterilir.
    currency = "$"
    for index, header in enumerate(raw_headers):
        header_key = normalized(header)
        field = HEADER_ALIASES.get(header_key)
        if field is None and header_key.startswith("fiyat"):
            field = "price"
        if field:
            column_map[index] = field
    if "code" not in column_map.values():
        raise ValueError("Excel'de 'Model Kodu' sütunu bulunamadı.")

    grouped: dict[str, dict[str, Any]] = {}
    for row_number, row in enumerate(data_rows, start=2):
        record = {field: row[index] if index < len(row) else None for index, field in column_map.items()}
        code = clean_cell(record.get("code"))
        if not code:
            continue
        key = normalized(code)
        if not re.fullmatch(r"[\w.-]+", code, flags=re.UNICODE):
            raise ValueError(f"Excel satır {row_number}: geçersiz Model Kodu '{code}'.")
        product = grouped.setdefault(
            key,
            {"code": code, "name": None, "color": None, "fabric": None, "category": None,
             "assortment": None, "description": None, "price_tiers": []},
        )
        for field in ("name", "color", "fabric", "category", "assortment", "description"):
            if not clean_cell(product.get(field)) and clean_cell(record.get(field)):
                product[field] = record[field]

        sizes = clean_cell(record.get("sizes"), "Tüm bedenler")
        tier = {"sizes": sizes, "price": format_price(record.get("price"), currency)}
        tier_key = (normalized(tier["sizes"]), tier["price"])
        existing = {(normalized(t["sizes"]), t["price"]) for t in product["price_tiers"]}
        if tier_key not in existing:
            product["price_tiers"].append(tier)
    products = list(grouped.values())
    if not products:
        raise ValueError("Excel'de işlenebilir ürün satırı yok.")
    return products


# Eski entegrasyonlarda kullanılan ad korunur.
read_excel = group_products_by_model


def product_collection(product: dict[str, Any]) -> str:
    """S/SP önekli modelleri saten, kalan modelleri viskon olarak sınıflandırır."""
    code = clean_cell(product.get("code")).upper()
    return "saten" if code.startswith("S") else "viskon"


def filter_products(rows: list[dict[str, Any]], collection: str) -> list[dict[str, Any]]:
    if collection == "tum":
        return rows
    filtered = [row for row in rows if product_collection(row) == collection]
    if not filtered:
        raise ValueError(f"'{collection}' koleksiyonu için eşleşen ürün bulunamadı.")
    return filtered


def scan_products(
    rows: list[dict[str, Any]], product_dir: Path, output_dir: Path,
    known_model_codes: set[str] | None = None,
) -> tuple[list[dict[str, Any]], list[str]]:
    folders = {normalized(p.name): p for p in product_dir.iterdir() if p.is_dir()}
    products: list[dict[str, Any]] = []
    warnings: list[str] = []

    for row in rows:
        code = row["code"]
        folder = folders.get(normalized(code))
        if folder is None:
            warnings.append(f"{code}: ürün klasörü bulunamadı, atlandı.")
            continue
        images = sorted(
            (p for p in folder.iterdir() if p.is_file() and p.suffix.casefold() in IMAGE_EXTENSIONS),
            key=natural_key,
        )
        if not images:
            warnings.append(f"{code}: desteklenen görsel bulunamadı, atlandı.")
            continue

        price_tiers = row["price_tiers"] or [{"sizes": "Tüm bedenler", "price": "Fiyat için iletişime geçin"}]
        assortment = clean_cell(row.get("assortment"), "Asorti bilgisi için iletişime geçin")
        collection = product_collection(row)
        image_base = Path(re.sub(r"^[A-Za-z]:", "", str(folder))) if folder.is_absolute() else folder
        try:
            image_base = folder.relative_to(output_dir)
        except ValueError:
            warnings.append(f"{code}: görsel klasörü çıktı klasörü dışında; tarayıcı yolu mutlak olabilir.")
            image_base = folder

        products.append(
            {
                "code": code,
                "name": clean_cell(row.get("name"), "Ürün"),
                "color": clean_cell(row.get("color"), "Belirtilmedi"),
                "fabric": clean_cell(row.get("fabric"), "Belirtilmedi"),
                "collection": collection,
                "collectionTitle": VISCOSE_TITLE if collection == "viskon" else SATIN_TITLE,
                "badge": VISCOSE_BADGE if collection == "viskon" else "",
                "features": VISCOSE_SPECS if collection == "viskon" else [],
                "priceTiers": price_tiers,
                "assortment": assortment,
                "description": VISCOSE_DESCRIPTION if collection == "viskon" else clean_cell(
                    row.get("description"), "Ürün detayları için satış ekibimizle iletişime geçin."
                ),
                "images": [p.name for p in images],
                "cover": find_cover(images).name,
                "imageBase": quote(image_base.as_posix(), safe="/"),
            }
        )

    known_codes = known_model_codes or {normalized(r["code"]) for r in rows}
    extra_folders = sorted(p.name for key, p in folders.items() if key not in known_codes)
    if extra_folders:
        warnings.append("Excel'de olmayan klasörler: " + ", ".join(extra_folders))
    if not products:
        raise ValueError("Excel ile eşleşen ve görsel içeren hiçbir ürün bulunamadı.")
    return products, warnings


def inject_data(template: str, products: list[dict[str, Any]], collection: str) -> str:
    # HTML/CSS iskeletini koruyup yalnızca dinamik katalog betiğini günceller.
    page_title = VISCOSE_TITLE if collection == "viskon" else SATIN_TITLE
    template, title_count = re.subn(
        r"<title>.*?</title>", f"<title>{page_title}</title>", template, count=1, flags=re.S | re.I
    )
    if title_count != 1:
        raise ValueError("HTML şablonunda <title> alanı bulunamadı.")
    template, count = re.subn(
        r"<script>.*?</script>", lambda _match: RUNTIME_SCRIPT, template, count=1, flags=re.S
    )
    if count != 1:
        raise ValueError("HTML şablonunda değiştirilebilir bir <script> bölümü bulunamadı.")
    start = template.find(DATA_START)
    end = template.find(DATA_END)
    payload = json.dumps(products, ensure_ascii=False, separators=(",", ":"))
    payload = payload.replace("<", "\\u003c").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    return template[: start + len(DATA_START)] + payload + template[end:]


def create_example_excel(path: Path) -> None:
    if path.exists():
        raise FileExistsError(f"Mevcut Excel'in üzerine yazılmadı: {path}")
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Ürünler"
    sheet.append(EXCEL_HEADERS)
    examples = [
        ["SPJD428", "Saten Şort Takım", "Şampanya", "Premium saten", 129.90, "S, M, L, XL, 2XL", "5 adet · her bedenden 1", "İpeksi dokulu, askılı üst ve şorttan oluşan takım."],
        ["SPJD429", "Dantelli Saten Takım", "Pudra", "Saten ve dantel", 139.90, "S:1, M:1, L:1, XL:1, 2XL:1", "Standart asorti · 5 adet", "Rahat kalıp ve zarif dantel detaylı gece giyim takımı."],
        ["SPJD430", "Saten Şort Takım", "Siyah", "Premium saten", 129.90, "S, M, L, XL, 2XL", "Standart asorti · 5 adet", "Akıcı siluetli, konfor odaklı iki parçalı takım."],
        ["SPJD431", "Saten Ev Giyim Takımı", "Ekru", "İpeksi saten", 134.90, "S, M, L, XL, 2XL", "Standart asorti · 5 adet", "Yumuşak dokulu ve hafif parlak saten takım."],
    ]
    for row in examples:
        sheet.append(row)
    fill = PatternFill("solid", fgColor="1B1A18")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="E8D0A7")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
    widths = [16, 25, 16, 22, 15, 28, 28, 58]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--excel", type=Path, default=BASE_DIR / "urun_listesi.xlsx")
    parser.add_argument("--urunler", type=Path, default=BASE_DIR / "ürünler")
    parser.add_argument(
        "--optimize-dir", type=Path,
        help="WebP önbellek klasörü (varsayılan: ürünler klasörünün yanında ürünler_optimize)",
    )
    parser.add_argument("--template", type=Path, default=BASE_DIR / "index.html")
    parser.add_argument("--output", type=Path, help="Tek koleksiyon üretiminde özel çıktı yolu")
    parser.add_argument(
        "--koleksiyon", choices=("ikisi", "viskon", "saten"), default="ikisi",
        help="Üretilecek katalog (varsayılan: ikisi)",
    )
    parser.add_argument("--ornek-excel", type=Path, metavar="DOSYA", help="Örnek Excel oluşturup çık")
    return parser


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="backslashreplace")
    args = build_parser().parse_args()
    if args.ornek_excel:
        create_example_excel(args.ornek_excel.resolve())
        print(f"Ornek Excel olusturuldu: {args.ornek_excel.resolve()}")
        return 0

    excel_path, product_dir = args.excel.resolve(), args.urunler.resolve()
    optimized_dir = (
        args.optimize_dir or product_dir.parent / f"{product_dir.name}_optimize"
    ).resolve()
    default_outputs = {"viskon": "viskon_katalog.html", "saten": "saten_katalog.html"}
    template_path = args.template.resolve()
    if args.koleksiyon == "ikisi" and args.output:
        raise ValueError("--output yalnızca tek bir --koleksiyon seçildiğinde kullanılabilir.")
    if not excel_path.is_file():
        raise FileNotFoundError(f"Excel bulunamadı: {excel_path}")
    if not product_dir.is_dir():
        raise NotADirectoryError(f"Ürün klasörü bulunamadı: {product_dir}")
    if optimized_dir == product_dir:
        raise ValueError("Optimize klasörü özgün ürün klasörüyle aynı olamaz.")
    if not template_path.is_file():
        raise FileNotFoundError(f"HTML şablonu bulunamadı: {template_path}")

    converted, cached, optimization_warnings = optimize_product_images(product_dir, optimized_dir)
    print(f"Gorseller optimize edildi: {converted} yeni, {cached} onbellekten ({optimized_dir})")
    for warning in optimization_warnings:
        print(f"UYARI [gorsel]: {warning}", file=sys.stderr)

    all_rows = read_excel(excel_path)
    known_model_codes = {normalized(row["code"]) for row in all_rows}
    template = template_path.read_text(encoding="utf-8-sig")
    collections = ("saten", "viskon") if args.koleksiyon == "ikisi" else (args.koleksiyon,)
    for collection in collections:
        output_path = (args.output or BASE_DIR / default_outputs[collection]).resolve()
        if output_path == excel_path:
            raise ValueError("HTML çıktı yolu Excel dosyasıyla aynı olamaz.")
        rows = filter_products(all_rows, collection)
        products, warnings = scan_products(rows, optimized_dir, output_path.parent, known_model_codes)
        html = inject_data(template, products, collection)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        temporary = output_path.with_suffix(output_path.suffix + ".tmp")
        temporary.write_text(html, encoding="utf-8", newline="\n")
        temporary.replace(output_path)

        print(f"Katalog olusturuldu: {output_path} ({len(products)} urun)")
        for warning in warnings:
            print(f"UYARI [{collection}]: {warning}", file=sys.stderr)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (FileNotFoundError, FileExistsError, NotADirectoryError, ValueError) as exc:
        print(f"HATA: {exc}", file=sys.stderr)
        raise SystemExit(1)
