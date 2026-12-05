"""Zahid Pdf Reader - launcher. Shows a splash screen instantly, then loads the heavy parts."""
import os, sys


def res(rel):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def make_splash():
    from PySide6.QtCore import Qt, QRectF
    from PySide6.QtGui import QPixmap, QPainter, QColor, QLinearGradient, QFont, QBrush
    from PySide6.QtWidgets import QSplashScreen
    pm = QPixmap(480, 270)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    g = QLinearGradient(0, 0, 480, 270)
    g.setColorAt(0, QColor("#4338ca")); g.setColorAt(0.55, QColor("#7c3aed")); g.setColorAt(1, QColor("#db2777"))
    p.setBrush(QBrush(g)); p.setPen(Qt.NoPen)
    p.drawRoundedRect(QRectF(0, 0, 480, 270), 22, 22)
    logo = QPixmap(res("assets/icon.png")).scaled(104, 104, Qt.KeepAspectRatio, Qt.SmoothTransformation)
    p.drawPixmap(188, 36, logo)
    p.setPen(QColor("white"))
    f = QFont("Segoe UI", 20); f.setBold(True); p.setFont(f)
    p.drawText(QRectF(0, 150, 480, 40), Qt.AlignCenter, "Zahid Pdf Reader")
    f2 = QFont("Segoe UI", 10); p.setFont(f2); p.setPen(QColor(255, 255, 255, 215))
    p.drawText(QRectF(0, 195, 480, 30), Qt.AlignCenter, "Loading… please wait")
    p.end()
    return QSplashScreen(pm)


def main():
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication
    QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)
    splash = make_splash()
    splash.show()
    app.processEvents()
    import app_main                      # heavy imports (PDF engine, icons, tools) happen here
    win = app_main.run(app, splash)      # noqa: F841  (keep a reference)
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
