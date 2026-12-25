import base64

client_id = "9b896c28-1c9a-4cb4-9faf-be6dbbefa407"
secret = "fc9f067f-d817-408e-9fb1-64d15c5a1508"

# Формируем строку и кодируем в Base64
credentials_string = f"{client_id}:{secret}"
encoded_credentials = base64.b64encode(credentials_string.encode()).decode()

print("Ваш GIGACHAT_CREDENTIALS:")
print(encoded_credentials)

def file_doc(folder):
    for file in os.listdir(folder):
        if 'проект' in file.lower():
            return os.path.join(folder,file)

import os, re, json, shutil, subprocess, tempfile
from pathlib import Path

# ---------- DOCX (абзацы + таблицы в исходном порядке) ----------
def _docx_text(path: Path) -> str:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn

    doc = Document(str(path))
    out = []
    for child in doc.element.body.iterchildren():
        if child.tag == qn('w:p'):
            out.append(Paragraph(child, doc).text)
        elif child.tag == qn('w:tbl'):
            for row in Table(child, doc).rows:
                out.append(" | ".join(c.text.strip().replace("\n", " ") for c in row.cells))
    return "\n".join(out)

# ---------- RTF ----------
def _rtf_text(path: Path) -> str:
    from striprtf.striprtf import rtf_to_text
    raw = path.read_bytes().decode("latin-1", errors="ignore")
    return rtf_to_text(raw, encoding="cp1251", errors="ignore")

# ---------- DOC (бинарный) -> конвертация в DOCX ----------
def _find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice",
              "/usr/bin/soffice", "/usr/local/bin/soffice"):
        if Path(p).exists():
            return p
    return None

def _convert_to_docx(path: Path) -> Path:
    outdir = Path(tempfile.mkdtemp(prefix="conv_"))
    soffice = _find_soffice()
    if soffice:
        subprocess.run([soffice, "--headless", "--norestore", "--convert-to", "docx",
                        "--outdir", str(outdir), str(path.resolve())],
                       check=True, capture_output=True, timeout=180)
        conv = outdir / (path.stem + ".docx")
        if conv.exists():
            return conv
    if os.name == "nt":                      # запасной вариант: MS Word
        try:
            import win32com.client as win32
            word = win32.Dispatch("Word.Application"); word.Visible = False
            d = word.Documents.Open(str(path.resolve()))
            conv = outdir / (path.stem + ".docx")
            d.SaveAs2(str(conv), FileFormat=16); d.Close(False); word.Quit()
            if conv.exists():
                return conv
        except Exception:
            pass
    raise RuntimeError(f"Не удалось прочитать {path.name}. Установите LibreOffice и добавьте soffice в PATH.")

def _clean(t: str) -> str:
    t = t.replace("\xa0", " ").replace("\t", " ")
    t = re.sub(r"[ ]{2,}", " ", t)
    t = re.sub(r"\n{3,}", "\n\n", t)
    return "\n".join(l.strip() for l in t.split("\n") if l.strip())

def extract_text(file_path) -> str:
    """Определяет реальный формат по сигнатуре (1С часто отдаёт .doc, внутри которого RTF/HTML)."""
    path = Path(file_path)
    head = path.read_bytes()[:8].lower()
    ext = path.suffix.lower()

    if head.startswith(b"{\\rtf") or ext == ".rtf":
        text = _rtf_text(path)
    elif head.startswith(b"pk\x03\x04") or ext == ".docx":
        text = _docx_text(path)
    elif head.startswith(b"\xd0\xcf\x11\xe0") or ext == ".doc":
        text = _docx_text(_convert_to_docx(path))
    elif head.startswith((b"<html", b"<!doc")):
        text = re.sub(r"<[^>]+>", " ", path.read_text(encoding="utf-8", errors="ignore"))
    else:
        text = path.read_text(encoding="utf-8", errors="ignore")
    return _clean(text)

KEYS = ("срок поставки", "сроки поставки", "срок доставки", "срок, место",
        "место поставки", "место доставки", "адрес поставки", "адрес доставки",
        "поставку товара по адресу", "поставка товара по адресу", "доставляет товар",
        "поставка товара осуществляется", "порядок, сроки и условия поставки")

def build_context(text: str, max_chars: int = 14000, window: int = 3) -> str:
    lines = text.split("\n")
    hits = [i for i, l in enumerate(lines) if any(k in l.lower() for k in KEYS)]
    if not hits:
        return text[:max_chars]
    idx = set()
    for i in hits:
        idx.update(range(max(0, i - window), min(len(lines), i + window + 1)))
    frag = "\n".join(lines[i] for i in sorted(idx))
    return frag[:max_chars]

from gigachat import GigaChat
from gigachat.models import Chat, Messages, MessagesRole

AUTH_KEY = encoded_credentials
SCOPE    = "GIGACHAT_API_PERS"     # или GIGACHAT_API_CORP / GIGACHAT_API_B2B
MODEL    = "GigaChat-2"        # при недоступности модели поставьте None (модель по умолчанию)
giga = GigaChat(credentials=AUTH_KEY, scope=SCOPE, model=MODEL,
                verify_ssl_certs=False,   # либо ca_bundle_file="russian_trusted_root_ca.pem"
                timeout=120)

SYSTEM_PROMPT = """Ты — специалист по анализу государственных контрактов по 44-ФЗ.
Извлеки из текста контракта ровно два параметра:
1) "delivery_term" — срок поставки (доставки) товара: точная формулировка контракта
   (конкретная дата, период или срок в днях с даты заключения контракта).
2) "delivery_place" — место поставки (доставки) товара: полный адрес из контракта.
   Если адресов несколько — перечисли все через "; ".

Правила:
- НЕ путай срок поставки со сроком действия контракта, сроком приёмки, сроком оплаты и гарантийным сроком.
- НЕ путай адрес доставки с юридическим/почтовым адресом Заказчика или Поставщика и с банковскими реквизитами.
- Если в пункте указаны и период, и крайняя дата — верни оба.
- Формулируй близко к тексту, без пояснений.
- В тексте возможны разрывы слов лишними пробелами (ошибки выгрузки) — учитывай это.
- Если данных нет — null.
Ответь ТОЛЬКО валидным JSON: {"delivery_term": "...", "delivery_place": "..."} без markdown."""

def _parse_json(s: str) -> dict:
    s = re.sub(r"```(?:json)?|```", "", s).strip()
    m = re.search(r"\{.*\}", s, flags=re.S)
    if m:
        try:
            return json.loads(m.group(0))
        except json.JSONDecodeError:
            pass
    return {}

def ask_gigachat(context: str, attempts: int = 2) -> dict:
    payload = Chat(
        messages=[Messages(role=MessagesRole.SYSTEM, content=SYSTEM_PROMPT),
                  Messages(role=MessagesRole.USER, content=f'ТЕКСТ КОНТРАКТА:\n"""\n{context}\n"""')],
        temperature=0.01, max_tokens=600,
    )
    for a in range(attempts):
        try:
            resp = giga.chat(payload)
            data = _parse_json(resp.choices[0].message.content)
            if data:
                return data
        except Exception as e:
            if a == attempts - 1:
                raise
    return {}

def extract_delivery(file_path, verbose=False):
    text = extract_text(file_path)
    ctx  = build_context(text)
    if verbose:
        print(ctx[:1500], "\n...\n")
    data = ask_gigachat(ctx)
    return (data.get("delivery_term") or "Не найдено",
            data.get("delivery_place") or "Не найдено")