# -*- coding: utf-8 -*-
"""生成可爱风格应用图标 app.ico（暖棕气泡 + 眯眼笑脸 + 腮红）。

只依赖 PySide6，不依赖 PIL。用高分辨率绘制后缩到 256x256 保存，边缘更平滑。
"""
from PySide6.QtCore import Qt, QPointF, QRectF
from PySide6.QtGui import QImage, QPainter, QPen, QColor, QBrush, QPainterPath, QRadialGradient
from PySide6.QtWidgets import QApplication

S = 1024  # 高分辨率画布，最后缩放
app = QApplication([])

img = QImage(S, S, QImage.Format_ARGB32)
img.fill(Qt.transparent)
p = QPainter(img)
p.setRenderHint(QPainter.Antialiasing)
p.setRenderHint(QPainter.SmoothPixmapTransform)

# 背景圆形：奶黄色渐变
grad = QRadialGradient(QPointF(S * 0.38, S * 0.32), S * 0.62)
grad.setColorAt(0.0, QColor("#FFFDF0"))
grad.setColorAt(0.65, QColor("#FFF3C4"))
grad.setColorAt(1.0, QColor("#F2DE96"))
p.setPen(Qt.NoPen)
p.setBrush(QBrush(grad))
p.drawEllipse(QRectF(S * 0.04, S * 0.04, S * 0.92, S * 0.92))

# 气泡主体：暖金黄圆角方形（比正圆更"萌"）
body = QPainterPath()
body.addRoundedRect(QRectF(S * 0.19, S * 0.22, S * 0.62, S * 0.50), S * 0.20, S * 0.20)
p.setBrush(QColor("#C9A44C"))
p.drawPath(body)

# 气泡小尾巴（朝左下）
tail = QPainterPath()
tail.moveTo(S * 0.33, S * 0.66)
tail.lineTo(S * 0.27, S * 0.82)
tail.lineTo(S * 0.49, S * 0.69)
tail.closeSubpath()
p.setBrush(QColor("#C9A44C"))
p.drawPath(tail)

# 气泡高光（左上柔光）
hl = QRadialGradient(QPointF(S * 0.34, S * 0.33), S * 0.30)
hl.setColorAt(0.0, QColor(255, 255, 255, 95))
hl.setColorAt(1.0, QColor(255, 255, 255, 0))
p.setBrush(QBrush(hl))
p.drawPath(body)

# 眯眼笑脸（两条下弯弧线 = 开心闭眼）
p.setPen(QPen(QColor("#FFFBEA"), S * 0.026, Qt.SolidLine, Qt.RoundCap))
p.setBrush(Qt.NoBrush)
for cx in (S * 0.39, S * 0.61):
    arc = QPainterPath()
    arc.moveTo(cx - S * 0.06, S * 0.455)
    arc.quadTo(cx, S * 0.52, cx + S * 0.06, S * 0.455)
    p.drawPath(arc)

# 小嘴巴（上扬弧）
mouth = QPainterPath()
mouth.moveTo(S * 0.455, S * 0.535)
mouth.quadTo(S * 0.50, S * 0.60, S * 0.545, S * 0.535)
p.drawPath(mouth)

# 腮红（淡粉暖色）
p.setPen(Qt.NoPen)
for cx in (S * 0.30, S * 0.70):
    blush = QRadialGradient(QPointF(cx, S * 0.545), S * 0.075)
    blush.setColorAt(0.0, QColor(230, 160, 120, 175))
    blush.setColorAt(1.0, QColor(230, 160, 120, 0))
    p.setBrush(QBrush(blush))
    p.drawEllipse(QRectF(cx - S * 0.075, S * 0.47, S * 0.15, S * 0.15))

# 顶部两颗小星光点缀
p.setBrush(QColor("#E3C66E"))
for sx, sy, r in ((0.78, 0.20, 0.022), (0.84, 0.28, 0.014), (0.20, 0.18, 0.016)):
    p.drawEllipse(QRectF(S * (sx - r), S * (sy - r), S * r * 2, S * r * 2))

p.end()

# 缩到 256 并保存 ICO
small = img.scaled(256, 256, Qt.KeepAspectRatio, Qt.SmoothTransformation)
out = small.save("app.ico", "ICO")
print("icon saved:", out, small.width(), small.height())
