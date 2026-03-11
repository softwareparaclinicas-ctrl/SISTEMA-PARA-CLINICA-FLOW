# footer_stamp.py
# Bloco de assinatura/carimbo para PDFs (ReportLab)
# Versão sem o texto “[ CARIMBO / ASSINATURA ]” e com opção de mostrar o nome acima da linha.

import os
from typing import Optional, List, Union
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.lib import colors


def _resolve_fs_path(path: Optional[str]):
    if not path:
        return None
    if os.path.isabs(path) and os.path.exists(path):
        return path
    base = os.path.abspath(os.path.dirname(__file__))
    cand = os.path.join(base, path)
    return cand if os.path.exists(cand) else None


def draw_footer_stamp_block_right(
    c,
    cargo: str,
    assinatura_path: Optional[str] = None,
    *,
    nome: Optional[str] = None,
    registro: Optional[str] = None,
    margin_right: float = 2 * cm,
    margin_bottom: float = 2 * cm,
):
    """Desenha o bloco de assinatura/carimbo no rodapé direito.

    - NÃO imprime “[ CARIMBO / ASSINATURA ]”
    - Linha + (nome opcional acima) + (imagem opcional) + cargo/registro abaixo
    """
    page_w, page_h = A4

    block_w = 9.0 * cm
    x0 = page_w - margin_right - block_w
    cx = x0 + block_w / 2

    # Base do rodapé (mantém afastado do limite inferior)
    y_base = 1.0 * cm

    # Nome (acima da linha) — opcional
    nome = (nome or "").strip()
    if nome:
        c.setFont("Helvetica-Bold", 11)
        c.setFillColor(colors.black)
        c.drawCentredString(cx, y_base + 1.55 * cm, nome)

    # Linha de assinatura
    c.setStrokeColor(colors.black)
    c.setLineWidth(1)
    c.line(x0, y_base + 1.25 * cm, x0 + block_w, y_base + 1.25 * cm)

    # Imagem do carimbo/assinatura (opcional)
    sig = _resolve_fs_path(assinatura_path)
    if sig:
        try:
            img = ImageReader(sig)
            stamp_w = 6.0 * cm
            stamp_h = 2.0 * cm
            c.drawImage(
                img,
                cx - stamp_w / 2,
                y_base + 1.33 * cm,
                width=stamp_w,
                height=stamp_h,
                preserveAspectRatio=True,
                mask="auto",
            )
        except Exception:
            pass

    # Cargo e registro (abaixo da linha)
    cargo = (cargo or "").strip()
    registro = (registro or "").strip()

    if cargo or registro:
        c.setFont("Helvetica-Bold", 12)
        c.setFillColor(colors.black)
        c.drawCentredString(cx, y_base + 0.35 * cm, cargo)

        if registro:
            c.setFont("Helvetica", 10)
            c.drawCentredString(cx, y_base + 0.05 * cm, registro)