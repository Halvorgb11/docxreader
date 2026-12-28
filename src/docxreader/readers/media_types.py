"""Filtypene som sendes rett til Claude (PDF og bilder), med MIME-type.

Egen modul uten avhengigheter, så menyen og e-postleseren kan vite hvilke
filtyper det gjelder uten å importere pypdf og Pillow (se media.py).
"""

MIME_TYPES = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".tif": "image/tiff",  # gjøres om til PNG
    ".tiff": "image/tiff",
    ".bmp": "image/bmp",
}
