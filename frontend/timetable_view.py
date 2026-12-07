"""시간표 그리드: 화면용 HTML/CSS 와 PNG/PDF 내보내기. 칸 단위는 반 교시(1A, 1B, ...)입니다."""
import io

from backend_adapter import DAYS, slot_clock, slot_name

COLORS = ["#C9D6FF", "#FFD6C9", "#C9F0E1", "#FFE9B3", "#E5D4FF", "#FFD1E3",
          "#CDEBFA", "#E2F0C4", "#F5DCC4", "#D4D9E8"]
MIN_SLOTS = 18          # 최소 9교시(1A~9B)까지 표시
ROW_PX = 30


def color_map(timetable):
    return {c["code"]: COLORS[i % len(COLORS)] for i, c in enumerate(timetable)}


def slot_count(timetable):
    last = max((s for c in timetable for m in c["meetings"] for s in m["slots"]), default=0)
    return max(MIN_SLOTS, last + 1 + (last + 1) % 2)


def blocks(timetable):
    """연속된 반 교시를 하나의 블록으로 합칩니다. -> (course, day, 시작 slot, 길이)"""
    out = []
    for c in timetable:
        for m in c["meetings"]:
            slots = sorted(m["slots"])
            start = prev = slots[0]
            for s in slots[1:] + [None]:
                if s is not None and s == prev + 1:
                    prev = s
                    continue
                out.append((c, m["day"], start, prev - start + 1))
                if s is not None:
                    start = prev = s
    return out


def block_lines(c, start, span):
    """블록 안에 넣을 정보: 강의명, 실제 시간, 강의실, 학점 (블록 높이에 맞춰 줄 수 조절)"""
    lines = [f"{slot_clock(start)}~{slot_clock(start + span)}", c["room"], f'{c["credits"]}학점']
    return [line for line in lines if line][:max(0, span - 1)]


def to_html(timetable):
    n = slot_count(timetable)
    colors = color_map(timetable)
    cells = ['<div class="tt-corner"></div>']
    cells += [f'<div class="tt-head" style="grid-column:{i + 2}">{d}</div>' for i, d in enumerate(DAYS)]
    for s in range(n):
        row = s + 2
        line = "tt-a" if s % 2 == 0 else "tt-b"
        clock = f'<span>{slot_clock(s)}</span>' if s % 2 == 0 else ""
        cells.append(f'<div class="tt-time {line}" style="grid-row:{row}">{slot_name(s)}{clock}</div>')
        for i in range(len(DAYS)):
            cells.append(f'<div class="tt-cell {line}" style="grid-row:{row};grid-column:{i + 2}"></div>')
    for c, day, start, span in blocks(timetable):
        if day >= len(DAYS):
            continue
        info = "".join(f'<div class="tt-info">{line}</div>' for line in block_lines(c, start, span))
        cells.append(
            f'<div class="tt-block" style="grid-row:{start + 2}/span {span};grid-column:{day + 2};'
            f'background:{colors[c["code"]]}"><div class="tt-name">{c["name"]}</div>{info}</div>')
    css = f"""
    <style>
    .tt-grid{{display:grid;grid-template-columns:76px repeat(5,1fr);
      grid-template-rows:40px repeat({n},{ROW_PX}px);border:1px solid #E5E9F2;border-radius:14px;
      overflow:hidden;background:#fff}}
    .tt-corner,.tt-head{{grid-row:1;background:#F7F8FC;border-bottom:1px solid #E5E9F2}}
    .tt-head{{display:flex;align-items:center;justify-content:center;font-weight:700;color:#374151}}
    .tt-time{{grid-column:1;display:flex;align-items:center;justify-content:center;gap:5px;
      font-size:11px;color:#9CA3AF;background:#FAFBFD}}
    .tt-time span{{font-size:10px;font-weight:400;color:#9CA3AF}}
    .tt-time.tt-a{{color:#6B7280;font-weight:600}}
    .tt-a{{border-top:1px solid #E5E9F2}}
    .tt-b{{border-top:1px dashed #F0F2F7}}
    .tt-cell{{border-left:1px solid #F0F2F7}}
    .tt-block{{margin:2px 3px;border-radius:8px;padding:5px 8px;z-index:1;overflow:hidden}}
    .tt-name{{font-weight:700;font-size:12.5px;color:#1F2937;line-height:1.25;word-break:keep-all}}
    .tt-info{{font-size:11px;color:#4B5563;line-height:1.35;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}}
    </style>"""
    return css + '<div class="tt-grid">' + "".join(cells) + "</div>"


# ---------------- 내보내기 (PNG / PDF) ----------------
def _korean_font():
    from matplotlib import font_manager
    names = {f.name for f in font_manager.fontManager.ttflist}
    for name in ["Malgun Gothic", "AppleGothic", "Apple SD Gothic Neo", "NanumGothic",
                 "Noto Sans CJK KR", "Noto Sans KR"]:
        if name in names:
            return name
    return None


def _figure(timetable, title):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch

    font = _korean_font()
    if font:
        plt.rcParams["font.family"] = font
    plt.rcParams["axes.unicode_minus"] = False

    n = slot_count(timetable)
    unit = 0.5                      # 반 교시 1칸의 높이
    top = 0.6
    fig, ax = plt.subplots(figsize=(8.27, 11.0))   # A4 세로
    ax.set_xlim(0, 5.6)
    ax.set_ylim(top + n * unit, 0)
    ax.axis("off")
    ax.set_title(title, fontsize=16, fontweight="bold", pad=12)

    for i, d in enumerate(DAYS):
        ax.text(0.6 + i + 0.5, 0.3, d, ha="center", va="center", fontsize=12, fontweight="bold")
    for s in range(0, n, 2):
        y = top + s * unit
        ax.axhline(y, color="#E5E9F2", lw=0.8)
        ax.text(0.3, y + unit, f"{s // 2 + 1}\n{slot_clock(s)}", ha="center", va="center", fontsize=8, color="#6B7280")
    ax.axhline(top + n * unit, color="#E5E9F2", lw=0.8)
    for i in range(6):
        ax.axvline(0.6 + i, color="#E5E9F2", lw=0.8)

    colors = color_map(timetable)
    for c, day, start, span in blocks(timetable):
        if day >= len(DAYS):
            continue
        x = 0.6 + day + 0.04
        y = top + start * unit + 0.03
        ax.add_patch(FancyBboxPatch((x, y), 0.92, span * unit - 0.06,
                                    boxstyle="round,pad=0,rounding_size=0.06",
                                    fc=colors[c["code"]], ec="none", zorder=3))
        ax.text(x + 0.07, y + 0.1, c["name"], fontsize=8.5, fontweight="bold", va="top", zorder=4)
        for k, line in enumerate(block_lines(c, start, span)):
            ax.text(x + 0.07, y + 0.4 + k * 0.27, line, fontsize=7, color="#4B5563", va="top", zorder=4)
    fig.tight_layout()
    return fig


def export(timetable, fmt="png", title="시간표"):
    """fmt: 'png' 또는 'pdf'. 파일 내용(bytes)을 반환합니다."""
    import matplotlib.pyplot as plt
    fig = _figure(timetable, title)
    buf = io.BytesIO()
    fig.savefig(buf, format=fmt, dpi=200 if fmt == "png" else None)
    plt.close(fig)
    return buf.getvalue()
