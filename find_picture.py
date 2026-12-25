from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from PIL import Image


def extract_docx_image_as_jpg(
    docx_path: str | Path,
    output_name: str | None = None,
    quality: int = 95,
) -> Path | None:
    """
    Извлекает единственную картинку из .docx, конвертирует в JPG
    и сохраняет в той же папке, где лежит сам .docx.

    :return: путь к сохранённому JPG или None, если изображений в файле нет
    """
    docx_path = Path(docx_path)
    if not docx_path.exists():
        raise FileNotFoundError(f"Файл не найден: {docx_path.resolve()}")

    with zipfile.ZipFile(docx_path) as archive:
        media = [n for n in archive.namelist()
                 if n.startswith("word/media/") and not n.endswith("/")]

        # НЕТ ИЗОБРАЖЕНИЙ -> возвращаем None
        if not media:
            print(f"⚠ В файле нет изображений: {docx_path.name}")
            return None

        def natural_key(name: str):
            return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", name)]

        media.sort(key=natural_key)
        if len(media) > 1:
            print(f"⚠ В документе {len(media)} изображений — беру первое: {media[0]}")

        data = archive.read(media[0])

    # конвертация в JPG (прозрачный фон -> белый)
    with Image.open(io.BytesIO(data)) as im:
        im.load()
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            rgba = im.convert("RGBA")
            bg = Image.new("RGB", rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.getchannel("A"))
            rgb = bg
        else:
            rgb = im.convert("RGB")

    # сохраняем в ту же папку, где лежит docx
    name = Path(output_name).stem if output_name else docx_path.stem
    target = docx_path.parent / f"{name}.jpg"
    stem, i = target.stem, 1
    while target.exists():
        target = docx_path.parent / f"{stem}_{i}.jpg"
        i += 1

    rgb.save(target, "JPEG", quality=quality, subsampling=0)
    return target