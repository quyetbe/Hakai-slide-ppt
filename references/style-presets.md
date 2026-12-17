# Style Presets, Color Systems & Vietnamese Typography (P1–P21 · 22 Presets)

All 22 presets below (`P1`–`P21` plus `editorial-dark`) were distilled from **85 studio PowerPoint reference videos** (including the 47-video V3 scene-by-scene dissection: 30 brand-new unique decks + 17 variants) and calibrated for **100% cohesive tonal harmony** and **verified Vietnamese-ready fonts already installed on this machine**.

## Installed Vietnamese-Ready Font Pool (Verified Local)
- **Modern Geometric Sans**: `Montserrat` (Regular, SemiBold, Bold, ExtraBold, Black), `Be Vietnam Pro` (Regular, Medium, SemiBold, Bold, ExtraBold), `Plus Jakarta Sans` (Regular, SemiBold, Bold, ExtraBold)
- **Tall Monumental Condensed**: `Barlow Condensed` (SemiBold, Bold, ExtraBold), `Oswald` (Medium, Bold), `Anton` (Regular — *single weight, ALWAYS pass `bold=False`; on giant Vietnamese titles with blocky stacked diacritics like `Ạ/Ế`, use `width_pt=1.5–1.6` hollow strokes or swap to `Montserrat` Black / `Oswald`*)
- **Calligraphic Editorial Accent**: `Dancing Script` (SemiBold, Bold — *strictly short **mixed-case** accents via `add_script_accent()`; NEVER use in `ALL CAPS` or on eyebrow pills*)
- **Classical Editorial Serif**: `Lora` (Regular, Bold — **primary serif default with uniform full-height lining numerals `0–9`**); `Playfair Display` (Regular, Bold, Black — *only for purely alphabetical titles with ZERO digits*)
- **Fallback Safe System**: `Segoe UI`, `Bahnschrift`, `Georgia`, `Cambria`

---

## Preset Catalog (Full-Bleed Tonal Cohesion + Uniform Calm Cards)

> **Projector-Ready Typography Floor (Mandatory Across All Presets)**:
> - **Hard Minimum**: `>= 12.0 pt` on EVERY text run (`check_font_floor(prs, 12.0)`).
> - **Recommended Scale**: Cover Display `72–92 pt` · Section Divider `46–54 pt` · Slide H1 `28–32 pt` (strictly 1 line!) · Card Title `16–18 pt` · Body Copy `14.0–15.0 pt` · Captions/Pills `12.0–12.5 pt`.
> - **Uniform Calm Card Law**: Keep all sibling cards on a slide visually uniform (no random dark/inverted cards). Reserve focal accent color (e.g., Vermilion/Crimson Red) strictly for **active semantic focus** (such as the active year pill & growing red progress bar on an interactive Morph timeline).

### P1 — `corporate-blue` (Modern Corporate, Tech, Engineering, Logistics, Economics/Accounting KLTN)
*Inspired by `@flashslide.com`, `@bikipslide` (`Download (13)`–`(15)`, `(56)`–`(58)`), `@tiktokhungngo` (`(39)`, `1797365795000`), `@trametappt` ĐH Cần Thơ (`1797365795246`), `@hotrolamslidepptcanva` (Accounting/Finance/Engineering KLTN).*
- **Canvas BG**: Cool ice-white `#F4F7FC` / `#FFFFFF` on content slides; Deep cinematic navy `#071A2E` → `#0E3B59` (or aerial sky `#3A8FE6`) on Cover, TOC, and Mirrored Closing.
- **Primary**: Vibrant Royal/Cobalt Blue `#165DFB` (or Institutional Navy `#0D3B73` for formal university thesis).
- **Secondary / Surface**: Soft Ice Blue `#E3EEFF`, White Cards `#FFFFFF`, Translucent Dark Ocean Glass `#0F3D91` @ 55–68% alpha (border `#FFFFFF` @ 35%).
- **Focal Accent (Max 10%)**: Sky Cyan `#29B6F6` + 1 strategic pop only for active states/outliers (Academic Gold `#F5B700` bottom ribbon wave, or Alert Red `#E53935` strictly on Pros/Cons `✕`).
- **Text**: Primary Title `#1452D8` / `#0D3B73` · Body `#1E293B` / `#334155` · On Solid/Dark `#FFFFFF`.
- **Fonts**: Display `Montserrat` (ExtraBold/Black, ALL CAPS, tight tracking) · Body `Be Vietnam Pro` (Regular/SemiBold).
- **Signature Motifs**: Persistent top-left royal-blue section pill (`1. TỔNG QUAN`), locked left navy vertical context strip (`L21`), 4-quadrant radial SWOT wheel (`L23`), Pros ✓ vs. Cons ✕ assessment (`L22`), Camera Aperture shutter intro (`M13`), native Table + Clustered Bar Chart combo, full-width bottom takeaway strip on data slides.

### P2 — `academic-teal` (University Thesis — UEH/Business Strategy, Healthcare/ESG, Management)
*Inspired by `@bikipslide` (`Download (16)`, `(17)`, `(59)`, `(60)` UEH) & `@minhthu_102003` (`(37)`).*
- **Canvas BG**: Crisp Pure White `#FFFFFF` to ultra-soft Mint Wash `#F2FBF8` → `#E4F5F1`.
- **Primary**: Deep Petrol Teal `#006666` / `#007872`.
- **Secondary / Surface**: Vibrant Emerald Teal `#0EA97D`, Mint Card Tint `#E6F7F3`, Soft Dusty Teal `#8BB5C2`.
- **Focal Accent**: Academic Amber Gold `#F5B700` / `#F59E0B` (chapter ribbons, cover title, active indicators) + Corporate Blue `#1D70D4` for secondary chart series.
- **Text**: Deep Forest Teal `#005A54` · Body `#1F2937` · On Teal `#FFFFFF` / Gold `#FCD34D`.
- **Fonts**: Display `Montserrat` (ExtraBold) or `Plus Jakarta Sans` (ExtraBold) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Curved petrol-teal header ribbon, 3D folded paper ribbons, levitating pedestal cards with detached soft oval drop shadows, orbital semicircular hexagonal TOC, 2-beat split-zone reveals.

### P3 — `heritage-parchment` (Vietnamese/World History, Dynasties, Literature, Museums)
*Inspired by `@flashslide.com` (`Download (2)`, `(4)`, `(9)`, `(11)`, `(25)`, `(26)`) & `@bikipslide` (`(18)`, `(19)`, `(23)`, `(27)`, `(31)`).*
- **Canvas BG**: Aged Rice-Paper Parchment `#F5EFE2` → `#E8D8B8` (radial warm glow); dramatically punctuated by Smoky Obsidian/Umber `#1C1410` → `#2E1E16` on Chapter Dividers (`PHẦN I–IV`) for visual reset.
- **Primary**: Imperial Vermilion / Terracotta `#A81917` / `#B84A1E` (or Burnished Umber `#6E3F1D` for Steampunk/Industrial variant).
- **Secondary / Surface**: Antique Cream Scroll `#FAF4E8` (border `#C68B2C` 1pt), Warm Sandstone `#D7BA8B`, Dark Umber Card `#2B1C14` @ 85%.
- **Focal Accent**: Burnished Imperial Gold `#C68B2C` → `#E6A82E` → `#F4C96B`.
- **Text**: Deep Sepia Ink `#231810` · Crimson Accent Heading `#9E2A22` · On Dark `#FAF5EB` / Gold `#F2C96B`.
- **Fonts**: Display `Lora` (Bold — uniform lining numerals) OR tall monumental `Oswald` / `Barlow Condensed` (Bold) · Eyebrow/Quote `Lora` (Italic/Bold) · Body `Be Vietnam Pro` / `Lora`.
- **Signature Motifs**: Low-opacity Đông Sơn bronze drum watermark (10–18%), sepia-gold unified color grading on all architectural/statue cutouts, soft-feathered ink-wash photo edges, red square chop seals, billowing cream/gold cloud wipes (`M5`) and split wooden temple doors (`M6`).

### P4 — `guochao-jade` (East Asian Cultural Report, Ink-Wash Aesthetics, Education)
*Inspired by `@bikipslide` (`Download (12)`).*
- **Canvas BG**: Sky-to-Ivory vertical wash `#D8EEFA` → `#F8FAFC` → `#FFFDF5`, grounded at bottom by layered teal-jade mountain silhouettes.
- **Primary**: Jade Teal `#27827B` / `#339087`.
- **Secondary / Surface**: Pale Celadon `#C8E0DA`, Pure Ivory `#FFFDF7`, Translucent Jade Card `#27827B` @ 90%.
- **Focal Accent**: Vermilion Plaque Red `#D94625` + Imperial Gold `#E6B44C` (scroll rollers, double-line frames).
- **Text**: Deep Jade `#16524D` · Body `#243433` · On Jade/Vermilion `#FFFFFF` / Gold `#F7D77E`.
- **Fonts**: Display `Lora` (Bold) or `Montserrat` (Bold) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Top-center hanging vermilion section plaque suspended from golden scroll rod, scalloped teal content frames, circular masked landmark medallions overlapping banner left edges, red palace double-door dividers.

### P5 — `patriotic-crimson` (Revolutionary History, Political Philosophy, Law, National Tribute)
*Inspired by `@flashslide.com` (`Download (1)`, `(6)`, `(8)`, `(34)`) & `@bikipslide` (`(22)`, `(24)`). Proven on `Cach_Mang_Thang_8_1945_Morph.pptx`.*
- **Canvas BG (Full-Bleed Across ALL Slides)**: Deep Velvet Crimson radial/gold-beam gradient `#A60D14` → `#6B070C` → `#4A0404` anchored across ALL slides with a continuous slowly rotating low-opacity Đông Sơn bronze drum (`!!bg_drum`) + parallax red silk wave (`!!silk_wave`) + 3D metallic gold star emblem (`!!star_emblem`). Do NOT drop to pale cream/white slides mid-deck — maintain full-bleed crimson majesty throughout!
- **Primary**: Flag Crimson Red `#C4121A` / `#B30E16`.
- **Secondary / Surface**: Dark Ruby Glass `#5C050D` @ 76–84% (with 3-stop metallic gold gradient stroke `#FFF0A8 → #D49B27 → #8C5E10`) for uniform content cards, paired with crisp museum-white archival frames (`#FFFFFF`) around historical B&W/sepia documentary photos.
- **Focal Accent**: Luminous 3D Metallic Gold `#F5C542` → `#FFE58F` + Bright Highlight Gold `#FFD86B` for key dates/figures and active timeline milestones.
- **Text**: On Crimson / Ruby Glass `#FFFFFF` + Gold `#FFD86B` · On Archival White Caption Strip `#1F2937` + Crimson `#9E0F15`.
- **Fonts**: Display `Oswald` / `Lora` (Bold) · Body `Be Vietnam Pro` (Medium/SemiBold).
- **Signature Motifs**: Full-bleed velvet crimson backdrop on every slide, rotating Đông Sơn bronze drum watermark, continuous silk wave parallax, 3D metallic gold star/emblem wipes (`M5`/`M7`), interactive gold/red milestone timeline.

### P6 — `tactical-emerald` (Public Security, Military, Border Guard, Governance, Agriculture)
*Inspired by `@flashslide.com` (`Download (3)`, `(7)`) & `@bikipslide` (`(20)`).*
- **Canvas BG**: Deep Pine/Uniform Emerald radial `#196A50` center → `#0E4B38` edges (subtle grid/contour watermark), paired dynamically with locked right-side Solid Crimson `#C8161D` split panels or warm parchment `#F5F1E8` analytical breaks.
- **Primary**: Uniform Emerald `#0F634D` + Official Crimson `#C8161D`.
- **Secondary / Surface**: Dark Tactical Forest Glass `#083326` @ 75% (1pt gold/white border), Crisp White HUD Cards `#FFFFFF`.
- **Focal Accent**: Insignia Gold `#F2C230` (penalties, milestones, crests, stars).
- **Strict 3-Color Semantic Coding**: White = Facts/Steps · Crimson = Warnings/Prohibitions/Alerts · Gold = Legal Penalties/Anniversary Milestones.
- **Fonts**: Display `Barlow Condensed` (ExtraBold) or `Montserrat` (Black) · Body `Be Vietnam Pro` (Medium).
- **Signature Motifs**: Snipped-corner chamfered octagonal cards & photo frames, locked persistent split-color sidebar that slides off-canvas to open full width (`M10`), concentric star zoom intro (`M7`), ascending 3-tier diagonal staircase cards (`L10`).

### P7 — `editorial-travel` (Travel, Nature, Architecture, Four Seasons, Cultural Magazine)
*Inspired by `@flashslide.com` (`Download (5)`, `(10)`, `(29)`, `(33)`), `@tuyetkypowerpoint` (`(32)`), `@congvanai205` (`(35)`), `@bikipslide` (`(30)`).*
- **3 Mood Sub-Modes** (pick 1 for the deck, or smoothly Morph across seasons!):
  1. **Airy Sky & Mist (Daylight Editorial)**: Canvas `#F4F5FA` / `#E8ECF5` or `#D8EEF8` + Primary French Blue `#1B3B96` / Ocean `#0F5FA8` + Accent Rose `#C63B4D` / Amber `#E8A817`.
  2. **Dark Gallery Documentary (Night/Heritage City)**: Canvas Deep Charcoal `#111111` → `#1B1917` + Primary Imperial Gold `#E0B45A` + Accent Vermilion `#A62621` + Stacked Paper White `#F7F5F0`.
  3. **Seasonal Narrative Morph (4-Chapter Color Shift)**: Hanji Paper `#F5F1E6` with Morphing bottom hill waves shifting per chapter: Spring Rose `#E89BAE` → Summer Meadow `#69AA4B` → Autumn Terracotta `#D95B2B` → Winter Frost `#7B92B2`, bookended by Twilight Indigo `#27417A`.
- **Fonts**: High-contrast editorial pairing — Display `Lora` (Bold) or `Montserrat` (Black) paired with `Lora` (Italic) cursive-feel eyebrows · Body `Plus Jakarta Sans` / `Be Vietnam Pro`.
- **Signature Motifs**: Sandwiched depth cover (`L01` behind landmark/jetliner/hat/mountain), soft mist top-half photo melt (`L2`), arched/circular/airplane-window photo portals, upright 0° spotlight carousel (`M28`), tabletop scaling dish/gallery carousel (`M9`).

### P8 — `retro-popart` (Cuisine, Street Culture, Creative Youth, Lifestyle Storytelling)
*Inspired by `@bikipslide` (`Download (21)`). Proven on `Am_Thuc_Viet_Nam_Morph.pptx`.*
- **Canvas BG**: Continuous warm radial sunburst / amber-terracotta culinary canvas `#EE8A31` / `#F7C679` / `#FFF5E4` with subtle vintage grain (locked across slides for seamless Morph!).
- **Primary**: Roasted Terracotta Red `#B53D1B`.
- **Secondary / Surface**: Retro Cream Parchment `#FAF0D7` (crisp espresso/terracotta border `#4A1F0D`), Vintage Stripe Ribbons (`#B9241C` / `#F5E2C8`).
- **Focal Accent**: Highlighter Sun Yellow `#FFE169` + Espresso Brown `#4A1F0D`.
- **Fonts**: Display `Anton` / `Oswald` / `Lora` (Bold) · Body `Be Vietnam Pro` (Bold/Regular).
- **Signature Motifs**: 5-layer depth cutout cityscape/tabletop, orbital rotating top-down dish PNG cutouts (`M9`), tilted retro ribbon headers, floating detached garnish/prop cutouts crossing card seams.

### P9 — `ocean-azure` (Coastal & Island Travel, Aviation, Resort Storytelling)
*Inspired by `@flashslide.com` travel showcases. Proven on `Du_Lich_Nha_Trang_Morph.pptx`.*
- **Canvas BG (Full-Bleed Across ALL Slides)**: Radiant Tropical Sky-to-Ocean Azure gradient (`#2997E8` → `#1166B8` → `#083A73`) preserved across ALL slides (never dropping to plain white!), layered with drifting feathered white cloud PNGs (`!!cloud_l`, `!!cloud_r`) and a floating glossy 3D oval airplane window (`transparent PNG`, zero gray cabin frame seam!).
- **Primary**: Deep Ocean Cobalt `#0C57A6`.
- **Secondary / Surface**: Frosted Cloud-White Glass Cards `#F7FBFF` @ 90–94% (crisp `#FFFFFF` border + ambient azure shadow) so dark navy text stays razor-sharp against the full-bleed blue ocean sky.
- **Focal Accent**: Tropical Turquoise `#00B4D8` + Sunset Coral/Gold `#FFB703` for active badges and itinerary highlights.
- **Text**: On Ocean Sky `#FFFFFF` (with subtle drop shadow) · Inside Frosted Cloud Cards Deep Marine `#0F2942` + Cobalt `#0C57A6`.
- **Fonts**: Display `Montserrat` (ExtraBold/Black) · Eyebrow/Body `Be Vietnam Pro` (Regular/SemiBold).
- **Signature Motifs**: Full-bleed sky-ocean background across every slide, floating 3D glossy oval airplane window opening & closing, drifting parallax cloud wipes (`M5`), upright coastal spotlight carousel (`M28`), scale-swap landmark gallery (`M9`).

### P10 — `imperial-bronze` (Vietnamese Dynasties, National Heroes, Epic History)
*Inspired by `@flashslide.com` (`Download (4)` — Vua Quang Trung). Proven on `Le_Loi_Khoi_Nghia_Lam_Son_Morph.pptx`.*
- **Canvas BG (Full-Bleed Across ALL Slides)**: Full-bleed Antique Bronze-Gold Imperial Scroll (`#C29F63` → `#A88246`) paired with Smoky Obsidian-Bronze Dark Acts (`#1D130D` → `#2E1E15`) on Covers and Chapter Dividers, textured with a slowly rotating Đông Sơn bronze drum watermark (`!!bg_drum`) and seamless `cos^2`-feathered golden mist (`mist_gold.png`).
- **Primary**: Imperial Vermilion Red `#A61C1C` (strictly for active timeline year/track, vertical card accent stripes, and section badges).
- **Secondary / Surface**: Uniform Warm Ivory Scroll Cards `#FBF4E4` @ 96% (soft gold border `#C89328`) + archival cream photo frames.
- **Focal Accent**: Burnished Imperial Gold `#C89328` → `#F3CA68`.
- **Text**: Deep Espresso Ink `#23160E` · Crimson Accent `#A61C1C` · On Dark Acts `#FAF3E4` / Gold `#F3CA68`.
- **Fonts**: Display `Lora` (Bold) · Body `Be Vietnam Pro` (Regular/SemiBold).
- **Signature Motifs**: Real-photo GrabCut bronze statue cutout layered over giant title (`L1`), rotating Đông Sơn drum, multi-slide active-red campaign timeline (`L19`), seamless golden cloud curtain wipes (`M5`), mirrored heroic closing.

### P11 — `eco-botanical-green` (Environment Thesis, Solar/Renewable Energy, Agriculture, ESG)
*Inspired by `1797365795192` (Khối ngành Môi trường), `1797368294350` (Quỹ tín dụng/Nông nghiệp), `Download (54)` (Điện Mặt Trời).*
- **Canvas BG**: Crisp Pure White `#FFFFFF` / Ultra-Soft Leaf Mist `#F7FBF7`, anchored by a sweeping botanical green wave footer (`#2E7D32 → #7CB342`).
- **Primary**: Deep Botanical Leaf Green `#2E7D32` / `#1B5E20`.
- **Secondary / Surface**: Pure White Cards `#FFFFFF`, Soft Mint-Leaf Tint `#E8F5E9`, Solar Sky Blue accents on outdoor renewable photos.
- **Focal Accent**: Vibrant Leaf Lime `#7CB342` + Solar Amber `#F59E0B` (energy/ROI metrics, sun rays).
- **Text**: Forest Green `#1B5E20` · Body `#1F2937` · On Green `#FFFFFF`.
- **Fonts**: Display `Montserrat` (ExtraBold) · Body `Be Vietnam Pro` (Regular/SemiBold).
- **Signature Motifs**: Oversized botanical leaf occlusion wipe (`M5`), circular radial hub-ring (`L23`), 3-column leaf-capped cards, solar-panel cost/yield comparison charts.

### P12 — `crimson-marketing` (Marketing KLTN, Brand Strategy, Business Pitch, Red-White Corporate)
*Inspired by `1797368294198` (KLTN Marketing — Digital/Fanpage Analysis), `1797368294054` (KLTN Sư phạm).*
- **Canvas BG**: Crisp Warm White `#FFF9F9` / `#FFFFFF` framed by sharp diagonal crimson geometric header ribbons.
- **Primary**: Corporate Crimson `#B71C1C` / `#A31515`.
- **Secondary / Surface**: Pure White Cards `#FFFFFF` (thin `#F0D5D5` border), Soft Blush Tint `#FCE8E8`.
- **Focal Accent**: Vivid Red `#E53935` + Warm Amber `#F59E0B` for social/survey KPI bars.
- **Text**: Deep Crimson `#A31515` · Body `#1F2937` · On Crimson `#FFFFFF`.
- **Fonts**: Display `Montserrat` (ExtraBold) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Social media / marketing KPI metric tiles, horizontal percentage survey bar charts, 3-column *Ưu điểm – Nhược điểm – Nguyên nhân* matrix (`L22`), clean STP targeting cards.

### P13 — `gala-burgundy-gold` (Year-End Gala, Vinh danh Cuối năm, Awards Ceremony, Festival)
*Inspired by `Download (46)` (Slide Vinh danh Cuối năm).*
- **Canvas BG (Full-Bleed Across ALL Slides)**: Rich Burgundy-Ruby Bokeh Canvas (`make_bokeh_backdrop()` `#9E162B → #3B040D` with soft defocused golden light orbs `#FFE082`).
- **Primary**: Gala Ruby `#B71C2E` / `#7A0B1B`.
- **Secondary / Surface**: Translucent Velvet Ruby Glass `#5C0916` @ 80% with metallic gold gradient border (`gold_gradient_border=True`).
- **Focal Accent**: Luminous Champagne Gold `#F5C542` → `#FFE88A`.
- **Text**: On Burgundy `#FFF9F0` + Gold `#FFE07D`.
- **Fonts**: Display `Lora` (Bold — full-height level year numerals!) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Champagne-toast hero opener, orbiting 3D golden medal/trophy emblem (`M14`), golden apricot-blossom (`Hoa mai vàng`) foreground occlusion wipe (`M5`), spotlight honoree portrait frames.

### P14 — `mekong-emerald-glass` (Eco-Tourism, River Delta, Nature & Forest Documentary)
*Inspired by `1797368293446` (Du lịch Vĩnh Long – Bến Tre – Trà Vinh), `snaptik.vn_7634854038646836501` (Bến Tre), `1797368293318` (Tây Bắc), `Download (48)` (Kỳ quan Thiên nhiên).*
- **Canvas BG (Full-Bleed Across ALL Slides)**: Rich blurred full-bleed tropical forest / river landscape photo tinted with dark emerald glass (`#0F3122` @ 55–68%) so bright nature photography and crisp white typography pop with cinematic depth.
- **Primary**: Rainforest Emerald `#1E6B47`.
- **Secondary / Surface**: Frosted Dark Emerald Glass `#123827` @ 78% + Crisp Rounded Photo Strips.
- **Focal Accent**: Fresh Leaf Lime `#8BC34A` + Warm Sun Gold `#FFD166`.
- **Text**: Crisp White `#FFFFFF` (soft drop shadow) + Mint-Cream `#F1F8F4`.
- **Fonts**: Display `Montserrat` (Black) · Body `Be Vietnam Pro`.
- **Signature Motifs**: 4-strip **Vertical Accordion Photo Showcase (`M11 / L20`)**, photo-filled giant destination title / map silhouette (`BẾN TRE`), translucent concentric compass/radar rings, regional highlight map + area/population overlay.

### P15 — `culinary-broth-burgundy` (Signature Cuisine, Bilingual VN-EN Food Storytelling)
*Inspired by `snaptik.vn_7715367680773000455` (Phở — The Taste of Vietnam), `1797368293859` (Ẩm thực truyền thống).*
- **Canvas BG**: Dramatic editorial dual-plane split pairing **Warm Rice-Noodle Cream `#FBF5E9`** with **Deep Savory Burgundy `#6B0F1A`** vertical/bottom structural bands.
- **Primary**: Savory Burgundy `#6B0F1A`.
- **Secondary / Surface**: Crisp Cream/White `#FFFFFF` / `#FBF5E9` + Warm Parchment `#F4E8D2`.
- **Focal Accent**: Fresh Herb Lime `#6BAE3B` (floating herb/lime leaves in corners) + Spiced Cinnamon `#C97A2B`.
- **Text**: Deep Burgundy `#6B0F1A` · Espresso Body `#2B1914` · On Burgundy `#FBF5E9`.
- **Fonts**: Display `Oswald` (Bold, ALL CAPS bilingual headers) · Body `Be Vietnam Pro`.
- **Signature Motifs**: **Rolling Overhead Hero Bowl (`M14`)** persisting across 5–7 slides, Vietnam silhouette map with location pin (`L25`), floating fresh herb parallax cutouts, bilingual Vietnamese–English headers.

### P16 — `medical-clean-blue` (Healthcare, Medical Education, Science, Public Health Awareness)
*Inspired by `Download (45)` (Phòng chống Thuốc lá điện tử / Sức khỏe).*
- **Canvas BG**: Clean Clinical Ice-White `#F4F9FD` / `#FFFFFF` with soft radial sky highlights.
- **Primary**: Medical Cobalt `#1366D6`.
- **Secondary / Surface**: Pure White Cards `#FFFFFF` (subtle `#D2E5F7` border), Pale Clinical Blue `#E3F0FC`.
- **Focal Accent**: Clinical Cyan `#00ACC1` + **Alert Vermilion `#E53935`** strictly for health warnings / danger signs / anatomical damage callouts.
- **Text**: Medical Navy `#0F4C9E` · Slate Body `#1E293B` · Alert `#E53935`.
- **Fonts**: Display `Montserrat` (ExtraBold) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Floating 3D glass medical plus (`+`) & anatomical cutouts (lungs/brain) with directional callout arrows, clean 2×3 warning-sign icon cards, real-world clinical statistics strip.

### P17 — `pho-bilingual-crimson` *(V3 — Signature Cuisine, Bilingual VN-EN Culinary Editorial)*
*Inspired by `snaptik.vn_7715367680773000455.mp4` (`#47`, Phở — The Taste of Vietnam).*
- **Canvas BG**: Continuous Warm Broth Cream `#FBEBD9` across 9/10 slides paired with a single morphing Deep Oxblood Burgundy block (`#5C0403`, `add_morph_block_panel()` `B4`), inverting cleanly to Full Lacquer Crimson `#8B0E0A` on Origin/Map slides.
- **Primary**: Deep Oxblood Burgundy `#5C0403` / `#3E0202`.
- **Secondary / Surface**: Warm Ivory `#FFF8F0`, Toasted Broth Tint `#F4DEC4`.
- **Focal Accent**: Saffron Amber `#D88A32` (badge pills) + Fresh Herb/Lime Green `#568F3C` (orbiting garnish PNGs).
- **Text**: Deep Oxblood `#5C0403` · Espresso Body `#2B1512` · On Crimson `#FBEBD9`.
- **Fonts**: Display `Lora` (Bold — uniform lining numerals) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Single-shape morphing burgundy block (`B4`), orbiting perimeter garnish PNGs (`M18`, `add_orbiting_props()`), hero bowl shrinking `100%→25%` onto Vietnam map pin (`M30`), bottom 5-tile photo strip overlapped by centered overhead bowl cutout.

### P18 — `phu-quoc-sand-coral` *(V3 — Coastal Sand, Tropical Island & Resort Travelogue)*
*Inspired by `1797368293655_...mp4` (`#11`, Du lịch Đảo Ngọc Phú Quốc).*
- **Canvas BG**: Cohesive Light Beach Sand `#E6DFD6` / `#EFEAE2` across interior slides, bookended by vibrant Turquoise Aerial Ocean `#0E7EA6` Cover & Closing bridged through parting straw-hat curtains (`M19`).
- **Primary**: Tropical Sea Teal `#168AB2` / `#0B5B78`.
- **Secondary / Surface**: Warm Linen Card `#F7F4EF`, Soft Sand Tint `#EFEAE2`.
- **Focal Accent**: Woven Straw Gold `#C9985A` + Coral-Red Starfish `#E04E39`.
- **Text**: Warm Espresso Brown `#4B4138` · Body `#362E28` · On Ocean `#FFFFFF`.
- **Fonts**: Display `Montserrat` (ExtraBold) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Symmetric prop-curtain reveal (`M19`), native `Drape` fabric transition (`T1`), 3-strip monochrome panorama expanding to full color, curved sand horizon masking bottom coastal photos.

### P19 — `solar-daylight-eco` *(V3 — Clean-Tech, Renewable Energy, ESG & Daylight Sustainability)*
*Inspired by `Download (54).mp4` (`#36`, Năng lượng mặt trời).*
- **Canvas BG (100% Single-World Daylight)**: Crisp Sunlit Cloud-White `#F2F4F1` blending subtly into soft sky-blue `#9CC4E4` at top, framed on EVERY slide by persistent 4-corner blurred green leaf PNGs (`M17`, `add_corner_depth_frame()`).
- **Primary**: Deep Eco Green `#2E7D32` / `#1B5E20`.
- **Secondary / Surface**: Pure White `#FFFFFF`, Pale Sage Tint `#E4EFE4`.
- **Focal Accent**: Solar Amber-Gold `#F59E0B` + Photovoltaic Panel Cobalt `#2B7CB3`.
- **Text**: Forest Green `#1B5E20` · Body `#1F2937` · On Dark `#FFFFFF`.
- **Fonts**: Display `Montserrat` (ExtraBold) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Persistent 4-corner blurred leaf depth frame (`M17`), text-behind-solar-roof sandwich (`L1`), conceptual cutout props (lightbulb-house, hand-pointer radial hub), step-down cost arrow KPIs.

### P20 — `celadon-ink-scroll` *(V3 — East-Asian Academic, Literature & Ink-Wash Scroll Report)*
*Inspired by `Download (55).mp4` (`#37`, VNU-ULIS Báo cáo Thực tập Ngôn ngữ Trung).*
- **Canvas BG**: Airy Misty Sky-to-Cream wash `#D5EAF6 → #F1F6F9 → #F4F7EF` grounded by layered celadon-jade mountain silhouettes, punctuated cleanly at major chapter boundaries by deep crimson wooden palace doors (`#7D1416`, `M6`/`M20`).
- **Primary**: Celadon Jade Teal `#379787` / `#23685D`.
- **Secondary / Surface**: Pure Misty Ivory `#FAFDFC`, Pale Sky Tint `#D5EAF6`.
- **Focal Accent**: Imperial Scroll Gold `#D4A03C` + Vermilion Plaque `#D84A1B`.
- **Text**: Deep Jade `#1E564E` · Body `#233634` · On Dark `#FFFFFF`.
- **Fonts**: Display `Lora` (Bold) · Body `Be Vietnam Pro`.
- **Signature Motifs**: Horizontal/vertical unrolling scroll with paired wooden rollers (`A1`), synchronized calligraphy brush-stroke reveal (`A1`), crimson palace door section dividers (`M20`), circular vignette medallions.

### P21 — `mien-editorial` *(V3.1 — Profile / CV / Portfolio, Products / Brand / F&B, Single-Subject Biography)*
*Distilled from `@miendesign_05` (29-post sweep) and validated on `Profile_Nguyen_Manh_Quyet_MienStyle_Morph.pptx`. Auto-activates in `full` mode for eligible domains via `mk.resolve_editorial_mode()` (never forced onto formal KLTN theses or epic-history decks).*
- **Canvas BG (Alternating Dual-Polarity, Bridged via `blinds` / Morph)**:
  - **Dark Polarity (Poster Cover, Projects, Roadmap, Closing)**: Deep Cobalt Navy radial gradient `#051021` / `#071A30` (`inner #0F3A72`) with faint sunburst rays + blueprint grid (`make_editorial_grid_bg(..., dark=True)`).
  - **Light Polarity (TOC, Profile/Goals, Tech Stack, Strengths, Conclusion)**: Crisp Graph-Paper Off-White `#F6F9FD` with ultra-faint `#0F5B9E` grid + sunburst rays + soft corner sky wash (`make_editorial_grid_bg(..., dark=False)`).
- **Primary**: Cobalt Blue `#1463C9` / Deep Cobalt `#0D3B73`.
- **Secondary / Surface**: Pure White `#FFFFFF` & Ice Tint `#E6F0FC` (on light); Dark Navy Card `#0D2F57` (on dark).
- **Focal Accent (Strict 3-Color Discipline)**: Electric Sky Cyan `#38BDF8` + Fresh Teal `#2DD4BF`.
- **Text**: Ink Navy `#071A30` · Body `#1E334D` · Muted `#4B6584` · On Dark `#FFFFFF` / `#F0F7FF`.
- **Fonts**: Poster Display `Anton` (`bold=False`) or `Montserrat` (Black) · Headings/Eyebrows `Montserrat` (Bold — NEVER `Dancing Script` on pills!) · Script Accent `Dancing Script` (mixed-case only) · Editorial Quotes/Arch `Lora` (Italic) · Body `Be Vietnam Pro`.
- **Signature Motifs**: 3D circle pop-out portrait (`make_popout_circle_avatar`, `M34`), 3-layer Hollow-over-Solid sandwich (`add_hollow_sandwich`, `L8` — `<a:ln>` at index 0 before `<a:noFill/>`, `line_spacing=1.2`), `textArchUp` curved subtitle (`adj=11800000`), fading stadium capsules (`add_fade_pill`), halftone bursts & 5-point halftone stars (`make_halftone_burst` / `make_halftone_star`), 4-point sparkles, vertical palette dots, offset-safe hollow section numerals (`add_editorial_header`), and de-boxed layouts (`add_crosshair_grid` `L26`, `add_open_columns` `L27`).
- **Palette Customization**: Keep the exact same dual-polarity graph-paper + radial-dark structure while swapping hues via `custom_palette` for brand/product/biography decks (e.g., Matcha Green, Burgundy F&B, Obsidian Gold biography).

---

## V3 Background Continuity Law (Distilled from 47 New Videos)

Never jump abruptly from a dark dramatic Cover to a harsh plain white interior slide:
1. **Single-World 100% (`25/47` videos, default for Storytelling/Culture/Travel/Gala/History/Eco/Medical)**: Keep one unbroken atmospheric background from Slide 1 → End. Create contrast with frosted glass cards, orbiting props, solid morphing brand blocks (`B4`), and bokeh depth (`M16`/`M17`).
2. **Bridged Dark ↔ Light Polarity (`18/47` videos, for Academic KLTN/BTL needing crisp tables or bold-cover decks)**: Whenever transitioning between a dark Cover/Closing/Divider and a light content canvas, **ALWAYS pass through a smooth bridge (`B1`–`B5`)**: 3-stage Inset Bezel `88%` (`add_bezel_bridge()`), 5-shade tonal curtain (`add_tonal_curtain_bridge()`), dual-tone split-circle iris (`add_split_circle_iris()`), architectural block-panel morph (`add_morph_block_panel()`), dynamic band inversion (`add_band_inversion_bg()`), curtain/cloud pair (`add_curtain_pair()`), or `Blinds` (`orientation="vert"`).
3. **Multi-Act / Multi-Biome (`4/47` videos, strictly for multi-region/chapter showcases)**: Anchor every palette shift with a consistent recurring geometric frame (e.g., cloud hub `#08`, white-bordered stepped diamond tunnel `M22`).

---

## Photo Tonal Harmonization Rules (No Clashing Raw Stock!)

Every real photograph added to a deck MUST be harmonized with the chosen preset:
1. **Light Canvases (`P1`, `P2`, `P4`, `P7-Light`)**: Apply a `CanvasColor → Transparent` linear gradient melt (`add_gradient_melt()`) across any edge adjacent to text, OR mount inside a crisp white-bordered rounded card / circular mask with soft neutral shadow (`alpha 12%`).
2. **Warm Parchment (`P3`)**: Apply subtle warm sepia/ochre tinting (`color_grade="warm_sepia"`, strength `0.25–0.45`) + soft-edge feathering so modern photos feel like archival museum illustrations.
3. **Dark Crimson / Emerald / Charcoal (`P5`, `P6`, `P7-Dark`)**: Tint background documentary photos into subtle dark duotone (`opacity 20–35%` over dark gradient) and frame hero foreground photos in crisp `1.5–2pt` gold/white chamfered or upright rounded frames (`0°`).
