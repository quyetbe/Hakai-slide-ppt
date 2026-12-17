# Hakai-slide-ppt (V3.1)

Agent skill và engine Python OOXML tạo bài thuyết trình **PowerPoint thuần (`.pptx`, không dùng HTML)** chuẩn Morph mượt, đa phong cách theo chủ đề, tích hợp sẵn chế độ tạp chí **Miên Editorial (`P21`)** tự động kích hoạt theo ngữ cảnh và cổng kiểm định tự động `audit_all()` trước khi xuất file.

## Tính năng chính

- **100% Native PowerPoint OOXML:** Tạo `.pptx` trực tiếp bằng `python-pptx` + `lxml` + `Pillow`, tương thích đầy đủ hiệu ứng trong Microsoft PowerPoint (`Office 16+`).
- **22 Preset màu sắc (`P1`–`P21` + `editorial-dark`):** Bao phủ từ KLTN/ĐATN học thuật (`corporate-blue`, `academic-teal`, `eco-botanical-green`, `crimson-marketing`, `medical-clean-blue`), lịch sử/văn hóa/di sản (`heritage-parchment`, `guochao-jade`, `patriotic-crimson`, `imperial-bronze`, `celadon-ink-scroll`), du lịch/ẩm thực/sự kiện (`editorial-travel`, `ocean-azure`, `mekong-emerald-glass`, `culinary-broth-burgundy`, `pho-bilingual-crimson`, `phu-quoc-sand-coral`, `gala-burgundy-gold`, `retro-popart`) đến **Miên Editorial (`mien-editorial`)**.
- **Tự động định tuyến Miên Editorial 3 mức (`resolve_editorial_mode`):**
  - **`full`**: Tự bật cho *Profile / CV / Portfolio, Sản phẩm / Brand / F&B, Tiểu sử 1 nhân vật* (hoặc khi người dùng yêu cầu rõ). Mở khóa ảnh pop-out 3D nhô khỏi khung tròn (`M34`), chữ 3 lớp Hollow-over-Solid (`L8`), chữ uốn cong `textArchUp`, `fade-pill`, sao & mảng halftone, nền giấy kẻ ô / cobalt tỏa tia, lưới chữ thập không khung (`L26`), cột mở (`L27`).
  - **`hybrid`**: Cho *Du lịch, Văn hóa, Lễ hội, Sự kiện, Bài tập lớn hiện đại* — lấy bìa/chuyển chương ấn tượng và bố cục mở giảm đóng hộp, giữ nội dung sạch dễ đọc.
  - **`off`**: Tự tắt cho *Khóa luận tốt nghiệp (`KLTN`), báo cáo tài chính/hội đồng/pháp lý* và các bài *lịch sử sử thi/cách mạng* (giữ chuẩn V3 nghiêm túc).
- **4 Nhịp chuyển động (`pacing`):** `snappy`, `pop`, `standard`, `cinematic`.
- **22 Hiệu ứng chuyển slide & >30 Choreography Morph (`M1`–`M34`, `B1`–`B5`, `K1`–`K7`, `A1`–`A3`):** Hỗ trợ pairing qua tên `!!<id>`, hiệu ứng vào `SlideAnimator` tách biệt hoàn toàn khỏi đối tượng Morph để không nhấp nháy.
- **Cổng kiểm định tự động `audit_all()` & Export QA:**
  - Chặn chữ `< 12.0 pt`, tràn khung text theo font TTF thật trên Windows, đè chữ anh em, chữ đè vạch chia, số oldstyle của `Playfair Display`, góc ảnh vuông đè khung bo góc, và thiếu slide **Kết bài / Tổng kết (`E1`–`E12`)** trước **Xin cảm ơn (`T1`–`T10`)**.
  - Cảnh báo lỗi thứ tự OOXML `<a:noFill/>` trước `<a:ln>` (gây mất viền chữ rỗng trong PowerPoint) và `Dancing Script` viết hoa toàn bộ.
  - Xuất PNG `1920×1080` qua PowerPoint COM và ghép sheet kiểm tra `2×2` (`960×540`/slide).

## Cấu trúc thư mục

```text
Hakai-slide-ppt/
├── SKILL.md                      # Hướng dẫn thực thi 6 bước, quy tắc bất biến & định tuyến Step 1B
├── README.md                     # Tài liệu tổng quan repository
├── .gitignore
├── references/
│   ├── style-presets.md          # 22 bảng màu #HEX, font tiếng Việt & luật tương phản nền
│   └── morph-and-layouts.md      # Pacing, 22 transitions, M1–M34, L01–L27, E1–E12, T1–T10
└── scripts/
    └── pptx_morph_kit.py         # Engine OOXML/Pillow V3.1, MorphDeck, SlideAnimator & audit_all()
```

## Cài đặt & Yêu cầu

- **Python 3.10+** (khuyến nghị 3.12 trên Windows nếu dùng xuất ảnh PowerPoint COM).
- Thư viện cốt lõi: `python-pptx`, `Pillow`, `lxml`.
- Tùy chọn: `numpy` (tăng tốc tạo gradient/backdrop), `pywin32` + Microsoft PowerPoint desktop (cho `export_slides_png()`).
- **Cài làm skill cho Agent:** đặt thư mục `Hakai-slide-ppt` vào `~/.gemini/config/skills/Hakai-slide-ppt` (hoặc thư mục skill tương ứng).

## Ví dụ sử dụng nhanh

```python
import sys
from pathlib import Path

sys.path.insert(0, str(Path.home() / ".gemini/config/skills/Hakai-slide-ppt/scripts"))
import pptx_morph_kit as mk

topic = "Profile Nguyễn Mạnh Quyết - Thực tập sinh Lập trình Phần mềm"
mode = mk.resolve_editorial_mode(topic)  # -> "full"

deck = mk.MorphDeck("mien-editorial", pacing="pop", editorial_mode=mode)
slide = deck.add_slide(bg_hex="#051021")

deck.add_hollow_sandwich(
    slide, 0.40, 1.14, 12.53, 2.15, "MẠNH QUYẾT",
    font_name="Anton", font_size=110.0, bold=False,
    top_hex="#FFFFFF", bot_hex="#7DD3FC",
    outline_hex="#FFFFFF", outline_width_pt=1.8,
)

report = mk.audit_all(deck.prs, check_diversity=False, check_narrative=False)
assert report["ok"], report["errors"]
deck.save("output.pptx")
```

## Kiểm tra nhanh engine

```powershell
python -m py_compile scripts/pptx_morph_kit.py
```

---

**Tác giả:** Mạnh Quyết · [github.com/quyetbe/Hakai-slide-ppt](https://github.com/quyetbe/Hakai-slide-ppt)
