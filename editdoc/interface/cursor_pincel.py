"""O cursor do mouse do Pincel de formatacao: um pincel desenhado na hora (sem arquivo de imagem).

O ponto ativo e' a ponta das cerdas, embaixo e a esquerda. Criado sob demanda e guardado: o
QPixmap so' existe depois do QApplication.
"""

from __future__ import annotations

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QCursor, QPainter, QPainterPath, QPen, QPixmap

_TAMANHO = 32
_guardado: QCursor | None = None


def _desenhar() -> QPixmap:
    figura = QPixmap(_TAMANHO, _TAMANHO)
    figura.fill(Qt.GlobalColor.transparent)
    p = QPainter(figura)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    # Cabo: uma haste inclinada, do alto a direita ate' a virola.
    p.setPen(QPen(QColor("#5A3A1A"), 3.2, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    p.drawLine(QPointF(28, 3), QPointF(14, 17))
    # Virola metalica.
    p.setPen(QPen(QColor("#9AA3AD"), 5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.FlatCap))
    p.drawLine(QPointF(14.5, 16.5), QPointF(10.5, 20.5))
    # Cerdas: uma gota amarela terminando na ponta.
    cerdas = QPainterPath(QPointF(10, 20))
    cerdas.cubicTo(QPointF(6, 21), QPointF(4, 26), QPointF(2, 30))
    cerdas.cubicTo(QPointF(7, 30), QPointF(13, 27), QPointF(13, 22))
    cerdas.closeSubpath()
    p.setPen(QPen(QColor("#3A3A3A"), 1))
    p.setBrush(QColor("#F5C518"))
    p.drawPath(cerdas)
    p.end()
    return figura


def cursor_pincel() -> QCursor:
    """O cursor do pincel; o ponto ativo fica na ponta das cerdas."""
    global _guardado
    if _guardado is None:
        _guardado = QCursor(_desenhar(), 2, _TAMANHO - 2)
    return _guardado
