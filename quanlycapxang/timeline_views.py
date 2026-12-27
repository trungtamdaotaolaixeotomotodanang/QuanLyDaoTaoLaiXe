"""Các kiểu sơ đồ DÒNG THỜI GIAN cho tab QUÁ TRÌNH CẤP XĂNG - mỗi kiểu là 1
QWidget tự vẽ (QPainter) từ danh sách lần cấp phiếu/đổ tại cây của 1 xe
trong 1 khóa. Lần cấp/đổ cùng ngày được cộng gộp thành 1 mốc.

STYLES = [(tên, mô tả, lớp widget)] - tab hiện cả 5 để người dùng chọn."""
from datetime import date, timedelta

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QFontMetrics, QPainter, QPainterPath, QPen, QPolygonF
from PySide6.QtWidgets import QSizePolicy, QWidget

CAP = QColor("#1a73e8")
DO = QColor("#188038")
DM = QColor("#b3261e")
GRID = QColor("#dadce0")
TEXT = QColor("#202124")
MUTED = QColor("#5f6368")


def _lit(v):
    return f"{v:,.0f}".replace(",", ".") if abs(v) >= 1000 else f"{v:g}"


def _dm(d):
    return d.strftime("%d/%m")


def _by_day(events, loai):
    """Cộng gộp số lít theo ngày -> [(date, lít, số lần)] tăng dần (bỏ lần
    không rõ ngày / ngày ghi sai)."""
    out = {}
    for e in events:
        if e["loai"] != loai or not e["ngay"] or e.get("ngay_sai"):
            continue
        lit, n = out.get(e["ngay"], (0.0, 0))
        out[e["ngay"]] = (lit + (e["lit"] or 0), n + 1)
    return [(d, lit, n) for d, (lit, n) in sorted(out.items())]


def _levels(items, n_levels):
    """Xếp nhãn tránh chồng nhau: items = [(x_trái, x_phải)] đã sắp theo x
    -> mức (0..n_levels-1) cho từng nhãn, mức thấp nhất còn trống."""
    ends = [-1e9] * n_levels
    out = []
    for left, right in items:
        lv = next((i for i in range(n_levels) if ends[i] < left), None)
        if lv is None:
            lv = min(range(n_levels), key=lambda i: ends[i])
        ends[lv] = right + 4
        out.append(lv)
    return out


def _txt(p, xc, y, text, font, color):
    """Chữ canh giữa tại xc, nền trắng (che đường kẻ phía sau cho dễ đọc)."""
    fm = QFontMetrics(font)
    w = fm.horizontalAdvance(text) + 4
    rect = QRectF(xc - w / 2, y, w, fm.height())
    p.fillRect(rect, QColor(255, 255, 255, 220))
    p.setFont(font)
    p.setPen(color)
    p.drawText(rect, Qt.AlignCenter, text)


class _Base(QWidget):
    HEIGHT = 260

    def __init__(self, events, tong, tu, den, parent=None):
        super().__init__(parent)
        self.cap = _by_day(events, "cap")
        self.do = _by_day(events, "do")
        self.tong = tong
        self.bo_qua = sum(1 for e in events if not e["ngay"] or e.get("ngay_sai"))
        days = [d for d, _l, _n in self.cap + self.do] + [d for d in (tu, den) if d]
        today = date.today()
        self.tu, self.den, self.today = tu, den, today
        if days:
            self.d0, self.d1 = min(days), max(days)
        else:
            self.d0 = self.d1 = today
        if self.d1 <= self.d0:
            self.d1 = self.d0 + timedelta(days=1)
        self.setMinimumHeight(self.min_height())
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        f = QFont(self.font())
        f.setPointSizeF(max(7.5, f.pointSizeF() - 0.5))
        self.small = f
        bold = QFont(f)
        bold.setBold(True)
        self.bold = bold

    def min_height(self):
        return self.HEIGHT

    def sizeHint(self):
        s = super().sizeHint()
        s.setHeight(self.min_height())
        return s

    # trục x theo ngày
    PAD_L, PAD_R = 40, 40

    def x(self, d):
        span = (self.d1 - self.d0).days
        return self.PAD_L + (d - self.d0).days / span * (self.width() - self.PAD_L - self.PAD_R)

    def month_ticks(self):
        d = date(self.d0.year, self.d0.month, 1)
        while d <= self.d1:
            if d >= self.d0:
                yield d
            d = date(d.year + (d.month == 12), d.month % 12 + 1, 1)

    def draw_axis(self, p, y, ticks_down=True):
        p.setPen(QPen(MUTED, 1.5))
        p.drawLine(QPointF(self.PAD_L, y), QPointF(self.width() - self.PAD_R, y))
        p.setFont(self.small)
        for d in self.month_ticks():
            xx = self.x(d)
            p.setPen(QPen(GRID, 1, Qt.DashLine))
            p.drawLine(QPointF(xx, 8), QPointF(xx, self.height() - 8))
            p.setPen(MUTED)
            p.drawText(QRectF(xx + 3, y + (2 if ticks_down else -16), 60, 14), Qt.AlignLeft, f"T{d.month}/{d.year % 100}")

    def draw_course_marks(self, p, y):
        """Mốc bắt đầu / kết thúc khóa và hôm nay trên trục."""
        p.setFont(self.small)
        for d, ten, mau in ((self.tu, "Bắt đầu", MUTED), (self.den, "Kết thúc", MUTED), (self.today, "Hôm nay", DM)):
            if d and self.d0 <= d <= self.d1:
                xx = self.x(d)
                p.setPen(QPen(mau, 1.5))
                p.drawLine(QPointF(xx, y - 6), QPointF(xx, y + 6))
                p.drawText(QRectF(xx - 40, y + 14, 80, 14), Qt.AlignHCenter, f"{ten} {_dm(d)}")

    def draw_empty(self, p):
        p.setPen(MUTED)
        p.drawText(self.rect(), Qt.AlignCenter, "Chưa có lần cấp phiếu / đổ xăng nào có ngày.")

    def paintEvent(self, _e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.fillRect(self.rect(), Qt.white)
        if not self.cap and not self.do:
            self.draw_empty(p)
        else:
            self.draw(p)
        if self.bo_qua:
            p.setPen(DM)
            p.setFont(self.small)
            p.drawText(QRectF(4, self.height() - 18, self.width() - 16, 16), Qt.AlignRight,
                       f"{self.bo_qua} lần không rõ ngày - không vẽ")
        p.end()


# ---------------------------------------------------------------- kiểu 1
class TrucNgang(_Base):
    """Trục ngang: cấp phía trên (xanh dương), đổ phía dưới (xanh lá); vòng
    tròn to nhỏ theo số lít."""
    HEIGHT = 300

    def draw(self, p):
        mid = self.height() / 2
        self.draw_axis(p, mid)
        self.draw_course_marks(p, mid)
        biggest = max([l for _d, l, _n in self.cap + self.do] or [1])
        fm = QFontMetrics(self.small)
        for items, mau, sign in ((self.cap, CAP, -1), (self.do, DO, 1)):
            boxes = [(self.x(d) - 28, self.x(d) + 28) for d, _l, _n in items]
            lvls = _levels(boxes, 3)
            for (d, lit, n), lv in zip(items, lvls):
                xx = self.x(d)
                r = 4 + 9 * (lit / biggest) ** 0.5
                y = mid + sign * (34 + lv * 34)
                p.setPen(QPen(mau, 1))
                p.drawLine(QPointF(xx, mid), QPointF(xx, y))
                p.setBrush(mau)
                p.drawEllipse(QPointF(xx, y), r, r)
                ty = y + sign * (r + 2) - (fm.height() * 2 if sign < 0 else 0)
                _txt(p, xx, ty, f"{_lit(lit)} L", self.bold, mau)
                _txt(p, xx, ty + fm.height(), _dm(d), self.small, MUTED)
        p.setFont(self.bold)
        p.setPen(CAP)
        p.drawText(QRectF(4, 4, 200, 16), Qt.AlignLeft, "▲ Cấp phiếu")
        p.setPen(DO)
        p.drawText(QRectF(4, self.height() - 20, 200, 16), Qt.AlignLeft, "▼ Đổ tại cây xăng")


# ---------------------------------------------------------------- kiểu 2
class NhatKyDoc(_Base):
    """Dòng thời gian dọc kiểu nhật ký: mỗi ngày 1 mốc ở giữa, cấp bên
    trái, đổ bên phải, kèm lũy kế."""
    ROW = 38

    def _days(self):
        cap = {d: (l, n) for d, l, n in self.cap}
        do = {d: (l, n) for d, l, n in self.do}
        return sorted(set(cap) | set(do)), cap, do

    def min_height(self):
        days = sorted({d for d, _l, _n in self.cap + self.do})
        return max(80, 30 + self.ROW * len(days) + 10)

    def draw(self, p):
        days, cap, do = self._days()
        cx = self.width() / 2
        p.setFont(self.bold)
        p.setPen(CAP)
        p.drawText(QRectF(0, 4, cx - 50, 18), Qt.AlignRight, "Cấp phiếu")
        p.setPen(DO)
        p.drawText(QRectF(cx + 50, 4, cx - 50, 18), Qt.AlignLeft, "Đổ tại cây xăng")
        top = 30
        p.setPen(QPen(GRID, 3))
        p.drawLine(QPointF(cx, top), QPointF(cx, top + self.ROW * len(days)))
        luy_cap = luy_do = 0.0
        for i, d in enumerate(days):
            y = top + i * self.ROW + self.ROW / 2
            p.setPen(Qt.NoPen)
            p.setBrush(QColor("#f1f3f4"))
            p.drawRoundedRect(QRectF(cx - 40, y - 10, 80, 20), 10, 10)
            p.setPen(TEXT)
            p.setFont(self.small)
            p.drawText(QRectF(cx - 40, y - 10, 80, 20), Qt.AlignCenter, d.strftime("%d/%m/%Y"))
            for side, data, mau in ((-1, cap, CAP), (1, do, DO)):
                if d not in data:
                    continue
                lit, n = data[d]
                if side < 0:
                    luy_cap += lit
                    luy = luy_cap
                else:
                    luy_do += lit
                    luy = luy_do
                w = min(260, cx - 70)
                rect = QRectF(cx - 50 - w, y - 15, w, 30) if side < 0 else QRectF(cx + 50, y - 15, w, 30)
                p.setPen(QPen(mau, 1))
                p.setBrush(QColor(mau.red(), mau.green(), mau.blue(), 28))
                p.drawRoundedRect(rect, 6, 6)
                p.drawLine(QPointF(cx + side * 40, y), QPointF(cx + side * 50, y))
                p.setFont(self.bold)
                p.setPen(mau)
                lan = f" ({n} lần)" if n > 1 else ""
                p.drawText(rect.adjusted(8, 0, -8, 0), Qt.AlignVCenter | (Qt.AlignRight if side < 0 else Qt.AlignLeft),
                           f"{'Cấp' if side < 0 else 'Đổ'} {_lit(lit)} lít{lan}")
                p.setFont(self.small)
                p.setPen(MUTED)
                p.drawText(rect.adjusted(8, 0, -8, 0), Qt.AlignVCenter | (Qt.AlignLeft if side < 0 else Qt.AlignRight),
                           f"lũy kế {_lit(luy)}")


# ---------------------------------------------------------------- kiểu 3
class LuyKe(_Base):
    """Đường lũy kế dạng bậc thang: cấp vs đổ theo thời gian, đường đỏ đứt
    là định mức - thấy ngay đổ đã gần chạm định mức chưa. Nhãn từng lần:
    cấp ở dải trên, đổ ở dải dưới trục (nối bằng đường mảnh)."""
    HEIGHT = 360
    PAD_L = 60

    def draw(self, p):
        top, bottom = 48, self.height() - 84
        tong_cap = sum(l for _d, l, _n in self.cap)
        tong_do = sum(l for _d, l, _n in self.do)
        vmax = max(tong_cap, tong_do, self.tong or 0, 1) * 1.1

        def y(v):
            return bottom - v / vmax * (bottom - top)

        self.draw_axis(p, bottom)
        p.setFont(self.small)
        for k in range(5):
            v = vmax * k / 4
            p.setPen(QPen(GRID, 1))
            p.drawLine(QPointF(self.PAD_L, y(v)), QPointF(self.width() - self.PAD_R, y(v)))
            p.setPen(MUTED)
            p.drawText(QRectF(0, y(v) - 7, self.PAD_L - 6, 14), Qt.AlignRight, _lit(round(v)))
        if self.tong:
            p.setPen(QPen(DM, 1.5, Qt.DashLine))
            p.drawLine(QPointF(self.PAD_L, y(self.tong)), QPointF(self.width() - self.PAD_R, y(self.tong)))
            p.setPen(DM)
            p.drawText(QRectF(self.PAD_L + 4, y(self.tong) - 16, 200, 14), Qt.AlignLeft,
                       f"Định mức {_lit(self.tong)} lít")
        for items, mau, ten, above in ((self.cap, CAP, "Cấp", True), (self.do, DO, "Đổ", False)):
            if not items:
                continue
            path = QPainterPath(QPointF(self.x(self.d0), y(0)))
            luy = 0.0
            pts = []
            for d, lit, _n in items:
                path.lineTo(QPointF(self.x(d), y(luy)))
                luy += lit
                path.lineTo(QPointF(self.x(d), y(luy)))
                pts.append((d, lit, luy))
            path.lineTo(QPointF(self.width() - self.PAD_R, y(luy)))
            p.setPen(QPen(mau, 2.5))
            p.setBrush(Qt.NoBrush)
            p.drawPath(path)
            lvls = _levels([(self.x(d) - 30, self.x(d) + 30) for d, _l, _v in pts], 2 if above else 3)
            for (d, lit, v), lv in zip(pts, lvls):
                xx = self.x(d)
                ly = (4 + lv * 20) if above else (bottom + 20 + lv * 20)
                p.setPen(QPen(QColor(mau.red(), mau.green(), mau.blue(), 70), 1, Qt.DotLine))
                p.drawLine(QPointF(xx, y(v)), QPointF(xx, ly + (16 if above else 0)))
                p.setBrush(mau)
                p.setPen(Qt.white)
                p.drawEllipse(QPointF(xx, y(v)), 4, 4)
                _txt(p, xx, ly, f"{_dm(d)} +{_lit(lit)}", self.small, mau)
            p.setFont(self.bold)
            p.setPen(mau)
            p.drawText(QRectF(self.width() - self.PAD_R - 160, y(luy) + (-18 if ten == "Cấp" else 4), 156, 14),
                       Qt.AlignRight, f"{ten}: {_lit(luy)} lít")


# ---------------------------------------------------------------- kiểu 4
class CotTheoNgay(_Base):
    """Cột theo ngày: cột lên = cấp, cột xuống = đổ, cao theo số lít."""
    HEIGHT = 320

    def draw(self, p):
        mid = self.height() / 2
        half = mid - 72
        biggest = max([l for _d, l, _n in self.cap + self.do] or [1])
        self.draw_axis(p, mid)
        for items, mau, sign in ((self.cap, CAP, -1), (self.do, DO, 1)):
            lvls = _levels([(self.x(d) - 26, self.x(d) + 26) for d, _l, _n in items], 2)
            for (d, lit, _n), lv in zip(items, lvls):
                xx = self.x(d)
                h = max(3, lit / biggest * half)
                rect = QRectF(xx - 5, mid - h, 10, h) if sign < 0 else QRectF(xx - 5, mid, 10, h)
                p.setPen(Qt.NoPen)
                p.setBrush(mau)
                p.drawRoundedRect(rect, 2, 2)
                ty = (mid - h - 28 - lv * 26) if sign < 0 else (mid + h + 2 + lv * 26)
                if lv:
                    p.setPen(QPen(GRID, 1))
                    p.drawLine(QPointF(xx, mid + sign * h), QPointF(xx, ty + (26 if sign < 0 else 0)))
                _txt(p, xx, ty, _lit(lit), self.bold, mau)
                _txt(p, xx, ty + 12, _dm(d), self.small, MUTED)
        p.setFont(self.bold)
        p.setPen(CAP)
        p.drawText(QRectF(4, 4, 200, 16), Qt.AlignLeft, "▲ Cấp phiếu (lít)")
        p.setPen(DO)
        p.drawText(QRectF(4, self.height() - 20, 200, 16), Qt.AlignLeft, "▼ Đổ tại cây xăng (lít)")


# ---------------------------------------------------------------- kiểu 5
class LanVaTienDo(_Base):
    """2 làn (Cấp / Đổ) trên nền thời gian khóa học + 2 thanh tiến độ so với
    định mức ở dưới."""
    HEIGHT = 280
    PAD_L = 110

    def draw(self, p):
        w = self.width()
        # nền thời gian khóa học
        y_khoa = 22
        if self.tu and self.den:
            p.setPen(Qt.NoPen)
            p.setBrush(QColor("#f1f3f4"))
            x0, x1 = self.x(max(self.tu, self.d0)), self.x(min(self.den, self.d1))
            p.drawRoundedRect(QRectF(x0, y_khoa - 8, max(2, x1 - x0), 16), 8, 8)
            p.setPen(MUTED)
            p.setFont(self.small)
            p.drawText(QRectF(x0, y_khoa - 8, max(2, x1 - x0), 16), Qt.AlignCenter,
                       f"Khóa học {_dm(self.tu)} → {_dm(self.den)}")
        p.setFont(self.bold)
        p.setPen(MUTED)
        p.drawText(QRectF(4, y_khoa - 8, self.PAD_L - 8, 16), Qt.AlignLeft, "Thời gian")
        lanes = ((self.cap, CAP, "Cấp phiếu", 70, "diamond"), (self.do, DO, "Đổ tại cây", 145, "circle"))
        for items, mau, ten, y, shape in lanes:
            p.setPen(QPen(QColor(mau.red(), mau.green(), mau.blue(), 90), 6, Qt.SolidLine, Qt.RoundCap))
            p.drawLine(QPointF(self.PAD_L, y), QPointF(w - self.PAD_R, y))
            p.setFont(self.bold)
            p.setPen(mau)
            p.drawText(QRectF(4, y - 8, self.PAD_L - 8, 16), Qt.AlignLeft, ten)
            lvls = _levels([(self.x(d) - 26, self.x(d) + 26) for d, _l, _n in items], 2)
            for (d, lit, _n), lv in zip(items, lvls):
                xx = self.x(d)
                p.setPen(QPen(Qt.white, 1.5))
                p.setBrush(mau)
                if shape == "diamond":
                    p.drawPolygon(QPolygonF([QPointF(xx, y - 8), QPointF(xx + 8, y), QPointF(xx, y + 8), QPointF(xx - 8, y)]))
                else:
                    p.drawEllipse(QPointF(xx, y), 7, 7)
                ty = y - 34 if lv == 0 else y + 10
                _txt(p, xx, ty, f"{_lit(lit)} L", self.bold, mau)
                _txt(p, xx, ty + 12, _dm(d), self.small, MUTED)
        # trục tháng + hôm nay
        self.draw_axis(p, 186)
        if self.d0 <= self.today <= self.d1:
            p.setPen(QPen(DM, 1.5, Qt.DashLine))
            p.drawLine(QPointF(self.x(self.today), 10), QPointF(self.x(self.today), 186))
        # thanh tiến độ
        tong_cap = sum(l for _d, l, _n in self.cap)
        tong_do = sum(l for _d, l, _n in self.do)
        for i, (ten, v, mau) in enumerate((("Đã cấp", tong_cap, CAP), ("Đã đổ", tong_do, DO))):
            y = 214 + i * 26
            bar = QRectF(self.PAD_L, y, w - self.PAD_L - self.PAD_R - 150, 14)
            p.setPen(Qt.NoPen)
            p.setBrush(QColor("#f1f3f4"))
            p.drawRoundedRect(bar, 7, 7)
            if self.tong:
                frac = v / self.tong
                p.setBrush(DM if frac > 1 else mau)
                p.drawRoundedRect(QRectF(bar.left(), y, bar.width() * min(1, frac), 14), 7, 7)
                txt = f"{_lit(v)} / {_lit(self.tong)} lít ({frac * 100:.0f}%)"
            else:
                txt = f"{_lit(v)} lít (chưa có định mức)"
            p.setFont(self.bold)
            p.setPen(mau)
            p.drawText(QRectF(4, y - 1, self.PAD_L - 8, 16), Qt.AlignLeft, ten)
            p.setPen(TEXT)
            p.setFont(self.small)
            p.drawText(QRectF(bar.right() + 8, y - 1, 150, 16), Qt.AlignLeft, txt)


STYLES = [
    ("Kiểu 1 - Trục ngang", "Cấp phía trên, đổ phía dưới; chấm to nhỏ theo số lít.", TrucNgang),
    ("Kiểu 2 - Nhật ký dọc", "Mỗi ngày 1 mốc; cấp bên trái, đổ bên phải, kèm lũy kế.", NhatKyDoc),
    ("Kiểu 3 - Đường lũy kế", "Tổng cấp và tổng đổ tăng dần theo thời gian, so với định mức (đường đỏ).", LuyKe),
    ("Kiểu 4 - Cột theo ngày", "Cột lên = cấp, cột xuống = đổ; cao theo số lít.", CotTheoNgay),
    ("Kiểu 5 - Làn thời gian + tiến độ", "2 làn cấp / đổ trên nền thời gian khóa học, thanh tiến độ so với định mức.", LanVaTienDo),
]
