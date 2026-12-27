"""Sơ đồ DÒNG THỜI GIAN cho tab QUÁ TRÌNH CẤP XĂNG: QWidget tự vẽ (QPainter)
từ danh sách lần cấp phiếu/đổ tại cây của 1 xe trong 1 khóa - cấp và đổ
trên CÙNG 1 trục (cấp phía trên, đổ phía dưới). Lần cấp/đổ cùng ngày cộng
gộp thành 1 mốc; rê chuột vào mốc để xem chi tiết từng phiếu/hóa đơn.
(Người dùng đã chọn kiểu "trục ngang" trong 5 kiểu thử nghiệm.)"""
from datetime import date, timedelta

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter, QPen
from PySide6.QtWidgets import QSizePolicy, QToolTip, QWidget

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
        self.events = events
        self._hits = []  # (tâm, bán kính, tooltip) của từng mốc - để rê chuột
        self.setMouseTracking(True)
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

    def tooltip_of(self, loai, d):
        ten = "Cấp phiếu" if loai == "cap" else "Đổ tại cây xăng"
        evs = [e for e in self.events if e["loai"] == loai and e["ngay"] == d and not e.get("ngay_sai")]
        lines = [f"<b>{ten} {d:%d/%m/%Y}: {_lit(sum(e['lit'] or 0 for e in evs))} lít</b>"]
        for e in evs:
            parts = [f"{_lit(e['lit'] or 0)} lít"]
            if e["so"]:
                parts.append(("phiếu " if loai == "cap" else "HĐ ") + e["so"])
            for k in ("xe", "gv", "mat_hang"):
                if e.get(k):
                    parts.append(e[k])
            if e.get("tien"):
                parts.append(f"{e['tien']:,.0f} đ".replace(",", "."))
            lines.append("- " + ", ".join(parts) + (f"<br><i>{e['ghi_chu']}</i>" if e.get("ghi_chu") else ""))
        return "<br>".join(lines)

    def mouseMoveEvent(self, ev):
        pos = ev.position().toPoint() if hasattr(ev, "position") else ev.pos()
        for c, r, tip in self._hits:
            if (c.x() - pos.x()) ** 2 + (c.y() - pos.y()) ** 2 <= (r + 4) ** 2:
                QToolTip.showText(ev.globalPosition().toPoint(), tip, self)
                return
        QToolTip.hideText()

    def draw_empty(self, p):
        p.setPen(MUTED)
        p.drawText(self.rect(), Qt.AlignCenter, "Chưa có lần cấp phiếu / đổ xăng nào có ngày.")

    def paintEvent(self, _e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.fillRect(self.rect(), Qt.white)
        self._hits = []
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
    tròn to nhỏ theo số lít. Vẽ theo lớp (đường nối -> chấm -> nhãn) để nhãn
    không bị đường của mốc khác đè lên."""
    HEIGHT = 340
    STEP = 40  # khoảng cách giữa các tầng nhãn

    def draw(self, p):
        mid = self.height() / 2
        self.draw_axis(p, mid)
        self.draw_course_marks(p, mid)
        biggest = max([l for _d, l, _n in self.cap + self.do] or [1])
        fm = QFontMetrics(self.small)
        marks = []  # (x, y, r, màu, sign, loai, ngày, lít)
        for items, mau, sign, loai in ((self.cap, CAP, -1, "cap"), (self.do, DO, 1, "do")):
            lvls = _levels([(self.x(d) - 28, self.x(d) + 28) for d, _l, _n in items], 3)
            for (d, lit, _n), lv in zip(items, lvls):
                r = 4 + 9 * (lit / biggest) ** 0.5
                marks.append((self.x(d), mid + sign * (30 + lv * self.STEP), r, mau, sign, loai, d, lit))
        for xx, y, _r, mau, *_ in marks:
            p.setPen(QPen(mau, 1))
            p.drawLine(QPointF(xx, mid), QPointF(xx, y))
        for xx, y, r, mau, _s, loai, d, _l in marks:
            p.setPen(QPen(Qt.white, 1.5))
            p.setBrush(mau)
            p.drawEllipse(QPointF(xx, y), r, r)
            self._hits.append((QPointF(xx, y), r, self.tooltip_of(loai, d)))
        for xx, y, r, mau, sign, _loai, d, lit in marks:
            ty = y + sign * (r + 2) - (fm.height() * 2 if sign < 0 else 0)
            _txt(p, xx, ty, f"{_lit(lit)} L", self.bold, mau)
            _txt(p, xx, ty + fm.height(), _dm(d), self.small, MUTED)
        p.setFont(self.bold)
        p.setPen(CAP)
        p.drawText(QRectF(4, 4, 200, 16), Qt.AlignLeft, "▲ Cấp phiếu")
        p.setPen(DO)
        p.drawText(QRectF(4, self.height() - 20, 200, 16), Qt.AlignLeft, "▼ Đổ tại cây xăng")
