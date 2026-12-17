---
name: Hakai-slide-ppt
description: >-
  Use when creating, redesigning, or upgrading PowerPoint (.pptx) presentations
  in Vietnamese or English — including academic theses (khóa luận tốt nghiệp,
  đồ án tốt nghiệp, báo cáo thực tập), corporate/marketing/medical/eco pitches,
  year-end galas & awards, history/dynasty/literature storytelling, travel
  showcases, bilingual cuisine, or TikTok-style Morph slide decks
  (Hakai-slide-ppt V3 standard). Produces native .pptx files only (never HTML/web
  slides), distilled from 85 studio videos (47 newly dissected scene-by-scene)
  with 22 tonal presets (P1-P21 + editorial-dark, incl. Miên editorial poster
  mode with 3-tier auto-routing), 4 pacing profiles, 22 Office 16 COM-verified
  transitions, 30+ Morph/bridge/diagram choreographies (M1-M34, B1-B5, K1-K7,
  A1-A3), 27 layouts (L01-L27), real-photo-first sourcing, full-bleed tonal
  worlds & smooth dark-to-light bridges, uniform calm cards, de-boxed editorial
  grids, zero-jump SmoothEnd entrances, interactive active-red Morph timelines,
  symmetric opening/closing motifs, projector-ready typography (>=12pt), and
  zero-flicker 60fps Morph.
---

# Hakai-slide-ppt V3 — Cinematic Native PowerPoint Morph Skill (Pure `.pptx`, No HTML)

Distilled from **85 studio Vietnamese PowerPoint showcase videos** (41 original + 47 newly dissected scene-by-scene = 30 brand-new unique decks + 17 variants, 403 timestamped scenes, 100 `★NEW-V3` entries across `@flashslide.com`, `@bikipslide`, `@hotrolamslidepptcanva`, `@tiktokhungngo`, `@bap.ppt`, `@trametappt`, `@tu_lam_canva`, `@hphuc290503`, `SslideDesign`, `@minhthu_102003`, `@tuyetkypowerpoint`, `@congvanai205`) and battle-tested across **10 full live decks**. Produces **100% native PowerPoint `.pptx` decks** with **22 Office 16 COM-verified transitions**, `!!` object pairing, smooth dark↔light background bridges (`B1–B5`), bokeh rack-focus & corner depth frames (`M16–M19`), `SlideAnimator` zero-jump `SmoothEnd` entrances, full-bleed cohesive color worlds, real-photo-first visuals, and zero-flicker/zero-jank 60 FPS playback.

## Hard Invariants (Non-Negotiable)

1. **Pure `.pptx` Only**: Deliver a native PowerPoint `.pptx` file built via `python-pptx` + [scripts/pptx_morph_kit.py](./scripts/pptx_morph_kit.py). Never output HTML/Reveal.js/Marp/web slides when this skill is active.
2. **Real-Photo-First Media Policy**:
   - **Tier 1 (Always first)**: Use real photos supplied by the user in the workspace, OR search & download verified high-resolution real photographs (e.g., Wikimedia Commons using a compliant descriptive `User-Agent`, standard `960px` thumbnail width, and ~2.5s request spacing to avoid HTTP 429; plus verified documentary/landmark/food photography — zero watermarks, clean aspect ratio). Use GrabCut/alpha cutouts on real statue/subject/dish photos whenever foreground depth layering or rolling props (`M14`/`M15`) are needed — **ALWAYS visually inspect every cutout zoomed-in on BOTH dark and contrasting light backdrops** to verify zero leftover neck/ear/shoulder background slivers before embedding!
   - **Tier 2 (Fallback only)**: Generate images via `image-generator` ONLY when real photographs cannot exist (ancient scenes, custom 3D studio props/emblems/medals/floating oval airplane window, or stylized full-bleed velvet/ocean backdrops).
   - **Seamless Overlays**: Feathered mist/cloud PNG overlays MUST use smooth `cos^2` alpha falloff (`make_feathered_mist()`) so zero rectangular seams appear.
   - **Never** leave empty gray placeholder rectangles or raw unblended boxy stock photos on a slide.
3. **Full-Bleed Tonal Cohesion, Smooth Polarity Bridges (`B1–B5`) & Calm Uniform Cards**:
   - Pick **1 Style Preset** (`22 presets` across `P1`–`P21` + `editorial-dark`) from [references/style-presets.md](./references/style-presets.md) and lock the entire deck to one unified visual world.
   - **Full-Bleed Atmospheric Continuity (`25/47` videos = Single-World 100%)**: For storytelling, history, revolution, gala/awards, culture, nature, eco, cuisine, and travel decks, preserve the rich full-bleed background atmosphere matching Slide 1 across ALL slides (e.g., Full Velvet Crimson for Revolutionary/Patriotic, Full Tropical Ocean-Sky Blue for Coastal Travel, Full Blurred Emerald Forest for Eco-Tourism, Full Burgundy Bokeh for Year-End Gala, Full Antique Bronze-Gold / Obsidian Scroll for Historical Dynasties, Warm Broth Cream + morphing burgundy block `B4` for Cuisine).
   - **Mandatory Smooth Bridge for Dark ↔ Light Shifts (`18/47` videos)**: Whenever an academic thesis, report, or bold-cover deck transitions from a dark Cover/Closing/Divider into a crisp light editorial canvas (`P1`, `P2`, `P11`, `P12`, `P16`, `P18`, `P20`), **NEVER jump abruptly** — ALWAYS bridge via **`B1` `add_bezel_bridge()`** (3-stage Dark → `88%` inset white card → `100%` light), **`B2` `add_tonal_curtain_bridge()`** (5-shade vertical curtain), **`B3` `add_split_circle_iris()`**, **`B4` `add_morph_block_panel()`**, **`B5` `add_band_inversion_bg()`**, **`M19` `add_curtain_pair()`**, or native **`blinds`** (`orientation="vert"`).
   - **Uniform Calm Card Hierarchy (NO Random Dark/Inverted Cards)**: Never randomly invert one card on a slide to a harsh dark/saturated block without semantic meaning. Keep all sibling cards uniform and calm; reserve focal accent color (e.g., royal red/crimson) strictly for **active semantic focus** — such as the **active year pill & growing red progress track** on an interactive multi-slide Morph timeline, or explicit semantic **Hạn chế / Cảnh báo (`✕`)** badges!
4. **Topic-Matched Pacing Profiles (`snappy` / `pop` / `standard` / `cinematic`) — Zero One-Size-Fits-All**:
   - Select the `pacing` profile matching the presentation's energy (via `mk.MorphDeck(preset, pacing=...)`) instead of forcing every topic into the same rhythm (calibrated from the 47-video CV2 timing distribution: median `0.67s`, 3 nearly equal tiers `17 / 16 / 14`):
     - **`snappy` (`0.52s` Morph · `0.90s` Hero · `0.42s` Cuts · `340ms` Anim · `60ms` stagger)** — Ultra-brisk cadence (`0.33–0.50s` measured) for **30–76 slide Accounting / Engineering KLTN**.
     - **`pop` (`0.76s` Morph · `1.15s` Hero · `0.60s` Cuts · `420ms` Anim · `75ms` stagger)** — Snappy, modern pop-beat energy (`@flashslide.com` style) for **Tech, Products, Startups, Pitching, Pop Culture**.
     - **`standard` (`0.98s` Morph · `1.35s` Hero · `0.72s` Cuts · `480ms` Anim · `95ms` stagger)** — Crisp, authoritative readability (`@bikipslide` style) for **University Theses (KLTN/BTL), Business Reports, Healthcare, Strategy**.
     - **`cinematic` (`1.12s` Morph · `1.50s` Hero/Doors · `0.85s` Cuts · `540ms` Anim · `110ms` stagger ≈ `~2.0–2.1s`)** — Maximum velvety elegance for **History, Heritage, Dynasties, Coastal/Nature Travel, Gala, Cuisine & Festival Storytelling** (or whenever the user explicitly asks for maximum smoothness).
   - Within EVERY deck, vary speeds organically (faster crisp cuts on visual showcases, slower stately transitions on Hero Covers, Closing Doors, and Chapter Dividers).
5. **Complete 5-Act Narrative Arc, Diverse Conclusion Rotation (`E1–E12`) & Symmetric Bookends (`T1–T10`)**:
   - **Mandatory Dedicated Conclusion (`Kết bài / Tổng kết`) Before `Xin cảm ơn`**: NEVER jump straight from the last body/detail slide into a `XIN CẢM ƠN` slide! Every full deck (`>= 8` slides) MUST follow the complete 5-stage arc: **Mở bài (Cover) → Mục lục (TOC) → Thân bài (Chapters/Details) → Kết bài / Tổng kết → Cảm ơn & Đóng cửa (`XIN CẢM ƠN` / Q&A / Contact)**. Enforced automatically as a blocking ERROR by `audit_narrative_arc()` inside `audit_all()`.
   - **Zero Cookie-Cutter Conclusions (Rotate Across `E1–E12`)**: NEVER reuse the same generic *"Lead box + 3 equal vertical cards + bottom takeaway bar"* conclusion template across decks! Select a topic-matched conclusion layout from the **12 studio-verified archetypes (`E1–E12`)** in [references/morph-and-layouts.md](./references/morph-and-layouts.md) (e.g., `E1` 4-Petal Hub, `E2` Asymmetric Split + Circle Photo, `E3` Vertical Chevron Milestones, `E4` Dual-Column Polarity, `E5` Staggered Staircase, `E6` Ascending Growth Pillars / Lollipop Wave, `E7` 4-Corner Photo Burst + Center Banner, `E8` 4-Strip Landscape Accordion, `E9` Twin Screen + Silhouette, `E10` Borderless Floating 01–03 Over Horizon, `E11` Heritage Panorama + Manifesto Scroll, `E12` Travel CTA + 0° Mosaic).
   - **Symmetric & Varied Closing Bookends (`T1–T10`, "Có mở thì phải có đóng")**: After the Conclusion slide, close with a mirrored, topic-matched finale from **`T1–T10`** (Depth-Sandwiched Cutout `T1`, Carved Palace Doors sealing shut `T2`, Aperture/Floral/Diamond Close `T3`, Portrait/Dish Split `T4`, 45° Diamond/Split-Tone `T5`, Academic Wave + SV/GVHD Credit Bar `T6`, Calligraphy Frame `T7`, Dynamic Vehicle/Emblem Sweep `T8`, Lantern/Halo Centerpiece `T9`, or 75% Blurred-Matte Postcard `T10`).
6. **Zero-Flicker, Zero-Jank Morph Engineering**:
   - Every persistent or moving object MUST carry a unique `!!<id>` name matching identically across Slide `N` and Slide `N+1` (`set_morph_name()`). Never reuse the same `!!<id>` twice on one slide.
   - **Never mix shape classes** across the same `!!<id>` (`Picture ↔ Picture`, `AutoShape ↔ AutoShape`).
   - **Strict Disjoint Rule (Zero Double-Jump)**: NEVER attach `SlideAnimator` (`<p:timing>`) entrance animations to any shape that already shares a `!!` Morph ID with the previous slide! Enforced automatically by `audit_morph_continuity()`.
   - **60fps Image Budget**: Optimize every embedded image (`max 1920px` full-bleed JPEG, `max 1200px` PNG cutouts, **`< 1.45 MB` each**) so PowerPoint Morph runs at silky 60 FPS.
7. **Projector-Ready Typography Floor (`>= 12.0 pt`), Lining Numerals & Safe Charts**:
   - **Strict Floor**: **ZERO text runs `< 12.0 pt`** anywhere in the deck (`check_font_floor(deck.prs, 12.0)`). Target `14.0–15.0 pt` body copy, `16.0–18.0 pt` card titles, `24–30 pt` slide H1, `12.0–12.5 pt` captions/pills.
   - **Single-Line Heading Auto-Fit (`max_lines=1`)**: Always pass `max_lines=1` to `deck.add_text()` on slide H1 headers, TOC titles, timeline labels, and single-line card titles so real-TTF metrics automatically prevent unintended 2-line wraps into divider bars or body text below (never dropping below `12.0 pt`).
   - **Uniform Lining Numerals (NO `Playfair Display` on Digits)**: Use **`Lora`** (full-height lining serif), `Montserrat`, or `Oswald` whenever display titles, covers, timelines, or KPIs contain digits (`2027`, `1912`, `06/02`, `91.67%`). `Playfair Display` uses uneven oldstyle figures and is flagged automatically as an ERROR by `audit_layout_geometry()`.
   - **Collision-Free Multi-Series Charts**: For any native PowerPoint chart comparing `>= 2` series with data labels enabled, ALWAYS use **`XL_CHART_TYPE.BAR_CLUSTERED` (horizontal bars)** + **`XL_LEGEND_POSITION.TOP`** (with `maximum_scale` giving `+20%` right headroom) instead of `COLUMN_CLUSTERED` + bottom legend so adjacent labels and category axes NEVER collide.
   - **Diacritic & Diagram Hygiene**: Keep giant Cover titles (`>= 48 pt`) containing stacked uppercase Vietnamese diacritics (`Ổ`, `Ể`, `Ẩ`, `Ấ`, `Ố`...) at `y >= 0.85"` so zero accent marks clip the top edge. Never draw multi-line ASCII box-drawing (`┌─┐│└─┘`) inside proportional fonts — use clean native shapes or horizontal arrow rows.
8. **Zero Cross-Deck Template & Asset Recycling ("Cấm tái sử dụng khuôn cảnh & bộ asset trang trí giữa 2 bài cùng chủ đề")**:
   - Even when two decks belong to the same broad domain (e.g., *Tử Cấm Thành* vs *Phổ Nghi*, or two history/travel/thesis decks in the same workspace), **NEVER copy or recycle** decorative assets (split doors, rotating dial wheels, seals/stamps, background plates, mist textures, or identical slide-by-slide skeleton ordering) from another deck's asset folder!
   - Every new presentation MUST establish its own **fresh, unmistakable visual identity**: a distinct preset/color mood, a distinct opening & closing choreography (rotate across `M6` Split Doors, `M13` Camera Aperture Iris, `M12` Geometric Diagonal Shards, `M3` Parallax Depth Zoom, Airplane Window, etc.), distinct chapter/layout sequencing, and freshly sourced/generated topic-specific assets.
9. **Complete-Cycle Accordion, Native Crop & Exact Rounded-Corner Photo Clipping (`M11 / L20` & All Framed Cards)**:
   - Whenever using a Vertical Accordion (`N` strips, e.g., 4 cards), ALWAYS build **all `N` sequential slides (`1 → 2 → ... → N`)** so every single strip expands cleanly — NEVER skip Card 2 or any strip!
   - ALWAYS pass the **same wide image file** + `expanded_width` to `deck.add_accordion_card()` across all `N` slides so PowerPoint Morph unfolds via native OOXML `<a:srcRect>` crop with ZERO cross-fade flash and ZERO image stretching.
   - **Zero Protruding Square Photo Corners ("Cắt viền bo góc")**: Whenever a photo sits inside a rounded card/frame or Accordion strip, **NEVER** place a sharp 90° `rect` picture or `rect` gradient scrim over a `ROUNDED_RECTANGLE` border! ALWAYS pass a matching physical `corner_radius_in` (e.g., `0.14"`–`0.16"`, using `set_rounded_corners()` → native OOXML `<a:prstGeom prst="roundRect">`) to the `<p:pic>`, the full-height rounded gradient scrim, and the frame so all 4 corners clip pixel-accurately along the exact same curve.
10. **Mandatory Automated Pre-Delivery Gate (`audit_all`) & High-Res `2×2` Visual QA**:
   - **ZERO blind delivery**: Every builder script MUST run the unified gate **`mk.audit_all(deck.prs)`** (combining `audit_morph_continuity` + `check_font_floor` + real-TTF `audit_layout_geometry` + `audit_motion_diversity`) and achieve **`errors == []`** (zero text overflows, zero text-to-text collisions, zero divider crossings, zero Playfair digits, zero sharp-corner overlaps, zero Morph/animation double-jumps, zero `< 12 pt` fonts) BEFORE exporting.
   - **High-Res Visual Verification (NO Tiny `4×4` Thumbnail Guessing!)**: After headless Microsoft PowerPoint (`Office 16`) COM `export_slides_png()`, build crisp **`2×2` verification sheets** (`mk.export_verification_sheets(pngs, preview_dir)` — `960×540` per slide, **4× sharper** than `4×4` sheets!) AND inspect EVERY sheet plus full `1920×1080` PNGs of all `flagged_slides`, chart slides, and dense multi-card slides via `read_file`. Fix every flaw and re-verify before replying to the user!
11. **Motion & Choreography Diversity Lock + Zero Text-Jumping ("Không lặp khuôn hiệu ứng & Cấm nhảy đoạn chữ")**:
   - **NEVER** build an entire deck with only `Morph byObject` + monolithic `SlideAnimator(left/right/top/bottom)` card blocks!
   - **Zero Text-Jumping & Zero Photo-Rearranging Law**:
     - ALWAYS use `morph_option="byObject"` on all content slides — **NEVER** use `morph_option="byWord"` or `"byChar"` on slides with multiple text blocks (causes chaotic flying/jumping letters & words; enforced as an ERROR by `audit_layout_geometry()`).
     - Reserve `zoom`, `grow_turn`, `arc_l/r`, and `spin` strictly for **photos, medallions, badges, icons, and non-text shapes** — keep ALL text blocks on silky zero-jump linear glides (`left`/`right`/`top`/`bottom` SmoothEnd), gentle `float_u`, or `fade` (enforced automatically inside `SlideAnimator.add()`!).
     - **NO Polaroid-Scatter → Bento Photo-Rearranging**: Keep photo galleries cleanly aligned upright (`0°`) from the start — do NOT scatter tilted photos on Slide N only to rearrange them into a grid on Slide N+1.
   - Every deck (`>= 8` slides) MUST combine:
     1. **At least 2–3 distinct slide transitions** chosen from the **22 Office 16 COM-verified zero-jump transitions** (`morph:byObject`, `drape`, `page_curl`, `curtains`, `blinds`, `circle`, `cube`, `box`, `rotate`, `gallery`, `reveal`, `zoom`, `split`, `push`, `cover`, `uncover`, `wipe`, `flythrough`, `doors`, `flip`, `switch`, `fade`).
     2. **Layered, varied `SlideAnimator` motions** (`zoom`/`grow_turn` on photos & icons, `wipe_r/u` on accent bars/rules, smooth `left`/`right`/`float_u`/`fade` on text, plus `anim.add_layered(...)`).
     3. **At least 2 signature studio Morph choreographies (`M1–M33`, `B1–B5`, `K1–K7`, `A2–A3`)** directly via `pptx_morph_kit.py` helpers — actively using both V2 depth helpers (`apply_parallax_depth`, `add_mega_canvas_bg`, `add_flythrough_prop`, `add_rotating_dial`, `add_rolling_prop`, `add_ken_burns_picture`, `add_zoom_lens_callout`, `add_diagonal_shards`, `add_accordion_card`) AND V3 signature helpers (`add_bokeh_wipe`, `add_corner_depth_frame`, `add_orbiting_props`, `add_curtain_pair`, `add_bezel_bridge`, `add_tonal_curtain_bridge`, `add_split_circle_iris`, `add_morph_block_panel`, `add_band_inversion_bg`, `add_diamond_tunnel`, `add_concentric_rings`, `add_segmented_ring_hub`, `add_sweeping_lens_split`, `add_spotlight_carousel`, `add_chevron_notch_hero`, `add_blurred_matte_close`, `add_gradient_fade_strip`, `add_swot_to_tows`, `add_semicircle_wave_timeline`, `add_sine_lollipop_timeline`, `add_s_curve_timeline`, `add_orbital_hex_toc`, `add_trend_line_draw`), rotated across projects so no two decks feel kinetically alike!
   - Enforced automatically by `audit_motion_diversity()` inside `audit_all()`.

---

## End-to-End Execution Pipeline

Execute these 6 steps in order for every presentation request:

### Step 1 — Select Style Preset & Full-Bleed World (22 Presets)
Match the user's topic to one preset in [references/style-presets.md](./references/style-presets.md):

| Topic Domain | Default Preset | Background Mode | Signature Motion & Layouts |
|---|---|---|---|
| Engineering / Accounting / Logistics / General KLTN | **P1 `corporate-blue`** | Clean Editorial Light + Deep Navy Cover/Close | Aperture (`M13`), Left Sidebar (`L21`), SWOT (`L23`), Pros/Cons (`L22`) |
| UEH / Management / Business Strategy Thesis | **P2 `academic-teal`** | Clean Mint-White + Petrol Teal Ribbon | Orbital Hex TOC, Chevron Flow (`L24`), Charts + Takeaway |
| Environment / Solar Energy / Agriculture / ESG Thesis | **P11 `eco-botanical-green`** | Crisp White + Botanical Green Wave Footer | Leaf Occlusion Wipe (`M5`), Hub-Ring (`L23`), ROI Charts |
| Marketing / Brand Strategy / Corporate Red-White KLTN | **P12 `crimson-marketing`** | Warm White + Diagonal Crimson Ribbon | KPI Tiles, Survey Bars, 3-Col Assessment Matrix (`L22`) |
| Healthcare / Medical Education / Science Awareness | **P16 `medical-clean-blue`** | Clinical Ice-White + Alert Red Semantics | 3D Medical/Anatomical Cutouts + Directional Callouts |
| Year-End Gala / Awards / Vinh danh Cuối năm | **P13 `gala-burgundy-gold`** | **Full-Bleed Burgundy Bokeh** (all slides) | Orbiting 3D Medal (`M14`), Golden Blossom Wipe (`M5`) |
| Imperial Heritage / Palaces / Architecture / Museums | **P3 `heritage-parchment`** or **P4 `guochao-jade`** | Calm Parchment + Smoky Dark Acts | Opening & Closing Split Doors (`M6`) + Dial (`M8`) |
| Revolutionary / Patriotic / National Day (2/9, CMT8) | **P5 `patriotic-crimson`** | **Full-Bleed Velvet Crimson** (all slides) + Ruby Glass | Rotating Đông Sơn Drum + Silk Wave + 3D Star |
| Vietnamese Dynasties / Historical Heroes / Literature | **P10 `imperial-bronze`** | **Full-Bleed Antique Bronze-Gold** + Smoky Dark Acts | GrabCut Statue (`L1`), Character Walk (`M15`), Red Timeline (`L19`) |
| Military / Police / Security / Civic Policy | **P6 `tactical-emerald`** | Full-Bleed Emerald + Locked Crimson Split Panel | Chamfer Frames + Concentric Star Zoom (`M7`) |
| Coastal / Island Travel / Aviation / Resort | **P9 `ocean-azure`** | **Full-Bleed Tropical Ocean-Sky Blue** (all slides) | Drifting Clouds + Floating 3D Oval Airplane Window |
| Eco-Tourism / River Delta / Nature & Forest | **P14 `mekong-emerald-glass`** | **Full-Bleed Blurred Forest/River Glass** (all slides) | Vertical Accordion Strips (`M11/L20`) + Photo-Cutout Title |
| Four Seasons / City Documentary / Geometric Showcase | **P7 `editorial-travel`** / `editorial-dark` | Full-Bleed Sky/Mist or Charcoal Gallery | Diagonal Shard Morph (`M12`), Scale-Swap (`M9`), Polaroids |
| Bilingual Signature Cuisine (Phở, Regional Dishes) | **P15 `culinary-broth-burgundy`** | Editorial Cream + Deep Savory Burgundy Split | Rolling Overhead Bowl (`M14`) + Map-Pin Origin (`L25`) |
| Street Food / Youth Pop Culture / Retro Storytelling | **P8 `retro-popart`** | Continuous Warm Sunburst / Retro Canvas | Orbital Top-Down Dish Carousel + Garnish Cutouts |
| Bilingual Phở / Editorial Culinary Showcase *(V3)* | **P17 `pho-bilingual-crimson`** | Warm Broth Cream `#FBEBD9` + Morphing `#5C0403` Block | Single-Block Morph (`B4`) + Orbiting Garnishes (`M18`) + Map Pin (`M30`) |
| Coastal Sand / Tropical Island Travelogue *(V3)* | **P18 `phu-quoc-sand-coral`** | Light Beach Sand `#E6DFD6` + Turquoise Ocean Bookends | Prop Curtain (`M19`) + `Drape` Transition + Curved Horizon |
| Clean-Tech / Solar Energy / ESG Daylight *(V3)* | **P19 `solar-daylight-eco`** | **100% Sunlit Cloud-White** `#F2F4F1` + Sky Wash | 4-Corner Blurred Leaf Frame (`M17`) + Roof Sandwich (`L1`) |
| East-Asian Ink-Wash Academic / Literature *(V3)* | **P20 `celadon-ink-scroll`** | Misty Sky-to-Cream + Crimson Palace Door Dividers | Scroll Rollers / Brush Reveal (`A1`) + Carved Doors (`M20`) |
| Profile / CV / Portfolio, Products / Brand / F&B, Single-Subject Biography *(V3.1)* | **P21 `mien-editorial`** | Alternating Deep Cobalt Navy ↔ Graph-Paper Light (bridged via `blinds`/Morph) | 3D Circle Pop-Out (`M34`), Hollow-over-Solid Sandwich (`L8`), Fade-Pills, Crosshair Grid (`L26`), Open Columns (`L27`) |

#### Step 1B — Miên Editorial Auto-Routing (`full` / `hybrid` / `off`)
Before choosing decorative motifs, resolve the Miên editorial tier automatically via `mk.resolve_editorial_mode(topic_or_prompt, override=...)` (or match the table below — **manual user override always wins**):

| Tier | Trigger Domains | Allowed Treatment |
|---|---|---|
| **`full`** | Profile / CV / Portfolio, Speaker intro, Products / Brand / F&B / Fashion, Pitch deck, Single-subject portrait biography (e.g., *Phổ Nghi*), or explicit user request (*"Miên Design / kiểu tạp chí / poster"*) | Full `P21 mien-editorial` (or theme-matched palette): 3D circle pop-out (`M34`), 3-layer hollow-over-solid sandwich (`L8`), halftone burst/star, fade-pills, sparkles, palette dots, mixed-case `Dancing Script`, alternating Dark ↔ Light polarity (bridged smoothly), de-boxed `L26`/`L27`. |
| **`hybrid`** | Travel, Culture, Cuisine, Festivals, Events/Gala, Modern BTL / course projects / demos (NOT KLTN) | Keep the domain's V3 preset (`P7–P9`, `P13–P15`, `P17–P18`, `P1` for BTL); borrow Miên **Cover / Section Divider** depth and **de-boxed layouts** (`L26` Crosshair Grid, `L27` Open Columns, hairline `fade-pill` dividers). **Omit** halftone stars, overlapping hollow titles, and `Dancing Script` on dense formula/code/chart interior slides. |
| **`off`** *(default baseline)* | **KLTN / Khóa luận tốt nghiệp**, Graduation thesis (`ĐATN`), Financial / Audit / Board / Legal reports, Scientific papers, dense UML/ERD/tables | Strict V3 calm, authoritative academic/corporate styling (`snappy` / `standard`). **Zero** hollow-over-photo titles, halftone stars, or calligraphic script. |

- **Epic History vs. Biography Priority Rule**: Revolutionary, campaign, or dynasty-scale topics (*Cách mạng Tháng 8, Khởi nghĩa Lam Sơn, Triều đại, Quốc khánh 2/9*) default to **`off`** (preserving full-bleed `P5 patriotic-crimson` or `P10 imperial-bronze` cinematic worlds). Only single-person portrait biographies or explicit user requests activate **`full`**.

### Step 2 — Storyboard Slide-by-Slide (Scale Cleanly to Any Length)
Plan the full slide deck (typically **14–22 slides** for storytelling/thematic showcases, **18–28+ slides** for 5-chapter university theses) using [references/morph-and-layouts.md](./references/morph-and-layouts.md):
- **Opening**: `L01` Depth-Sandwiched Hero Cover — or **2-Slide Mechanical Reveal** (`M6` Closed Doors → Open Doors, `M13` Camera Aperture Iris Zoom, Airplane Window Zoom, or `M5` Cloud/Leaf/Blossom Parting).
- **Agenda/TOC**: `L03` Uniform 2×2 Frosted Glass TOC, Pill Rail + Hero Cutout, or `M12` Quad Geometric Shards.
- **Historical / Multi-Year Milestones**: Whenever the topic spans multiple years/eras, ALWAYS build an **Interactive Multi-Slide Active-Red Morph Timeline (`L19`)** — each milestone gets its own slide where the red progress line grows, the active year node/pill highlights red + enlarges, and past/future years stay calm neutral.
- **Destination / Showcase Series**: For 4–5 destinations/products/landmarks, use **Vertical Accordion Pill Strips (`M11 / L20`)** or **Scale-Swap Gallery (`M9 / L14`)**.
- **Academic / KLTN Chapters**: Alternate **Locked Context Sidebar (`L21`)**, **Pros/Cons Matrix (`L22`)**, **Radial SWOT Wheel (`L23`)**, **Chevron Methodology Flow (`L24`)**, and **Native Chart/Table Dashboard (`L15`)** with zero consecutive repeats!
- **Axis-Switching Rule**: Never exceed **4 consecutive slides** on the same horizontal pan axis — pivot to Vertical Push (`850 ms`), Rotating Dial (`M8`), Accordion (`M11`), Rolling Prop (`M14`), or Foreground Wipe (`M5`).
- **Mandatory Diverse Conclusion (`E1–E12`) → Symmetric Closing (`T1–T10`)**: ALWAYS place 1 dedicated **Kết bài / Tổng kết / Thông điệp** slide right after the final body chapter using a **topic-matched layout rotated across `E1–E12`** (never copying 1 generic 3-column conclusion across decks!), and ONLY THEN transition into the mirrored `XIN CẢM ƠN` + mechanical close (`T1–T10`).

### Step 3 — Source & Process Real-Photo-First Assets
1. Gather real watermark-free photos first (workspace → Wikimedia Commons with compliant `User-Agent`, `960px` thumbnails, ~2.5s spacing).
2. Generate custom assets (`image-generator`) only when real photos cannot exist (3D icons/emblems/medals, floating airplane window frame, ancient scenes, atmospheric backdrops).
3. Process with [scripts/pptx_morph_kit.py](./scripts/pptx_morph_kit.py):
   - `optimize_image()` on all photos (`<= 1920px`, `< 1.45 MB`).
   - `make_masked_photo()` for circles, arches, hexagons, chamfers, soft edges, Polaroids.
   - `split_image_halves()` for Split-Door (`M6`) opening AND closing transitions.
   - `make_radial_glow()` & `make_feathered_mist()` for backlit halos and seamless `cos^2`-feathered mist/cloud PNGs (zero rectangular seams).
   - `make_aperture_iris()` for `M13` Camera Aperture / Keyhole reveals.
   - `make_bokeh_backdrop()` for full-bleed `P13 Gala Burgundy Gold` / festive bokeh backgrounds.

### Step 4 — Build `.pptx` with `scripts/pptx_morph_kit.py`
Import `pptx_morph_kit.py` directly from this skill's `scripts/` folder:
```python
import sys
from pathlib import Path
sys.path.insert(0, str(Path.home() / ".gemini/config/skills/Hakai-slide-ppt/scripts"))
import pptx_morph_kit as mk
```
- Invoke via `python path/to/build_deck.py`.
- Initialize `deck = mk.MorphDeck(preset, pacing="snappy" | "pop" | "standard" | "cinematic")` matching the topic's energy.
- Use verified Vietnamese-safe Windows fonts (`Montserrat`, `Be Vietnam Pro`, `Plus Jakarta Sans`, `Barlow Condensed`, `Oswald`, `Lora`, plus `Anton` and `Dancing Script` for `mien-editorial` display accents). Always pass `bold=False` on single-weight `Anton`; reserve `Dancing Script` strictly for **short mixed-case accents** (NEVER `ALL CAPS` or pills); reserve `Playfair Display` strictly for purely alphabetical titles with ZERO digits.
- Pass `max_lines=1` to `deck.add_text()` on all slide H1 headings, TOC card titles, timeline labels, and single-line card headings so real-TTF auto-fit guarantees zero accidental 2-line overlaps.
- Combine **real Studio Morph Choreographies** (V2 `M1–M15` + V3 `M16–M33`, `B1–B5`, `K1–K7`, `A2–A3`, including `make_blurred_prop()` for bokeh/matte-close assets and `adv_after_ms` on intermediate curtain bridge slides) with **varied Office 16 transitions** (`morph` with `byObject`, `drape`, `page_curl`, `curtains`, `blinds`, `circle`, `cube`, `box`, `rotate`, `gallery`, `reveal`, `zoom`, `split`, `push`, `flythrough`, `doors`, `cover`/`uncover`, `flip`, `switch`, `wipe`).
- Set explicit `!!` morph IDs on all persistent backgrounds, clouds/watermarks, headers, timeline tracks/dots, accordion cards, rolling dishes/props, dial wheels, shards, and gallery siblings (keep galleries upright `0°` — no Polaroid→Bento scattering).
- Use `mk.SlideAnimator(slide, default_duration_ms=deck.pacing["anim_ms"])` with **diverse layered motions** (`anim.add_layered(...)`, `zoom`, `split_h/v`, `wipe_r/l/u/d`, `float_u/d`, `grow_turn`, `arc_l/r`, `spin`, `pulse`, plus edge-matched `left/right/top/bottom`) on **non-morphing** shapes — never gliding every card with the exact same `left/right` fade!

### Step 5 — Run Unified Automated Zero-Error Gate (`audit_all`)
Inside every builder script right before saving & exporting:
```python
report = mk.audit_all(deck.prs, max_img_mb=1.45, min_pt=12.0)
print("AUDIT SUMMARY:", report["ok"], "| errors:", len(report["errors"]), "| warnings:", len(report["warnings"]), "| flagged:", report["flagged_slides"])
for e in report["errors"]:
    print("  ERR :", e)
for w in report["warnings"]:
    print("  WARN:", w)
assert report["ok"], f"Pre-delivery audit failed with {len(report['errors'])} errors!"
```
This single gate automatically blocks: Morph ID conflicts & double-jumps, `< 12.0 pt` runs, real-TTF text box overflows, sibling text-to-text collisions, headings crossing divider lines, canvas bleeds, `Playfair Display` uneven digits, sharp `rect` photos over `roundRect` frames, labeled `COLUMN_CLUSTERED` chart collisions, and missing **Kết bài / Tổng kết** slides before `Xin cảm ơn`!

### Step 6 — Office 16 COM Verification & High-Res `2×2` + Full-HD Visual QA
1. Open the saved `.pptx` headlessly via Microsoft PowerPoint COM (`win32com.client`) to verify zero XML repair warnings and confirm exact slide transitions & animation counts.
2. Export every slide to `1920×1080` PNG via `mk.export_slides_png(pptx_path, preview_dir)`, then stitch crisp **`2×2` high-res sheets** (`mk.export_verification_sheets(pngs, preview_dir)` — `960×540` per slide, **never** tiny `4×4` thumbnails that hide 1-line wraps!).
3. Visually inspect **every `2×2` sheet** AND full `1920×1080` PNGs of all `report["flagged_slides"]`, chart slides, and dense multi-card slides via `read_file`:
   - Zero text overlaps, zero border-grazing sub-cards, zero Vietnamese diacritic clipping, zero H1 wrapping over accent rules, zero orphan 1-word lines, zero visible mist/window edges, and crisp contrast everywhere.

---

## Common Mistakes & Red Flags (Fix Immediately)

| Failure Mode | Symptom in PowerPoint | Fix |
|---|---|---|
| Raw `slide.shapes` added without `!!` names | Morph fades out & flashes instead of gliding | Always call `set_morph_name(shape, "hero_card")` on paired objects |
| Entrance animation placed on a `!!` Morph object | Object glides in, blinks off, then flies in again | Keep `SlideAnimator` strictly disjoint from Morphing `!!` shapes |
| Mismatched timing (e.g., `snappy` on Gala or sluggish `cinematic` on 60-slide KLTN) | Feels either rushed/jerky or painfully slow during defense | Match `pacing` to topic: `snappy` (`0.52s`), `pop` (`0.76s`), `standard` (`0.98s`), `cinematic` (`1.12s`, `~2.0–2.1s`) |
| Abrupt dark Cover → plain white content slide flash | Jarring brightness jump, feels like two separate decks | Keep 1 full-bleed world (`25/47` videos) OR pass through a smooth `B1–B5` bridge (`add_bezel_bridge`, `add_tonal_curtain_bridge`, `add_morph_block_panel`, `blinds`) |
| Random dark/inverted card among light sibling cards | Distracting, looks arbitrary | Keep all sibling cards uniform; use accent red ONLY for active semantic focus (timeline year / warning) |
| Jumping straight from final body slide into `XIN CẢM ƠN` OR cloning 1 conclusion layout | Deck feels unfinished or every deck ends with the exact same 3-card skeleton | ALWAYS insert a dedicated **Kết bài / Tổng kết** slide rotated across **`E1–E12`** right before `XIN CẢM ƠN` (`T1–T10`), verified by `audit_narrative_arc()` inside `audit_all()` |
| Opening doors/aperture without matching closing | Deck ends abruptly without narrative closure | Mirror opening motif at the end AFTER the Kết bài slide ("Có mở thì phải có đóng") |
| Text `< 12.0 pt` or H1 wrapping onto underline bar | Unreadable from back row / broken heading | Enforce `check_font_floor(prs, 12.0)` and visually inspect rendered PNGs |
| Reusing another deck's doors/wheels/skeleton on a related topic | New deck looks like a reskinned copy of the previous deck | Enforce Hard Invariant #8: fresh visual identity, distinct opening/closing motif, zero asset recycling |
| Skipping a strip or swapping different JPEGs in `M11` Accordion | One card never opens, or Morph cross-fades/blinks instead of unfolding | Build all `N` sequential slides (`1→2→…→N`) and pass the same wide image + `expanded_width` to `add_accordion_card()` |
| Unchecked GrabCut portrait cutout / Cover diacritic near `y=0` | Background sliver beside neck/ear, or `Ổ/Ấ` clipped at top edge | Inspect cutout zoomed-in on contrast backdrop & keep giant Cover title at `y >= 0.85"` |
| Setting `rot_deg=45` directly on portrait/building photos for diamonds | Faces & buildings tilt sideways at `45°` | Always use `make_masked_photo(..., mask_type="diamond")` placed at `rot_deg=0` so subjects stay 100% upright |
| Sharp `rect` photo/scrim placed inside a `ROUNDED_RECTANGLE` border | 4 sharp 90° photo corners poke out past the rounded gold/dark frame | Pass exact matching physical `corner_radius_in` to `add_picture_cover()`, `add_gradient_melt()`, and `add_accordion_card()` so `<p:pic>` & scrim clip flush to the border |
| Using `Playfair Display` on titles/KPIs with years or numbers (`2027`, `06/02`) | Oldstyle figures shrink `0, 2` and drop `7, 9` below the baseline (uneven digits!) | Use `Lora` (full-height lining serif, now default on all serif presets) or `Montserrat` / `Oswald` — enforced automatically by `audit_layout_geometry()` |
| Multi-series `COLUMN_CLUSTERED` chart with data labels + bottom legend | Adjacent bar labels collide horizontally (`100%100%`) & legend overlaps axis labels | Switch to `XL_CHART_TYPE.BAR_CLUSTERED` (horizontal bars) + `XL_LEGEND_POSITION.TOP` + `maximum_scale` headroom (`+20%`) |
| Single-line card title or H1 wrapping onto body text / divider line | Line 2 crashes straight into paragraph or accent bar below | Pass `max_lines=1` to `deck.add_text()`, run `mk.audit_all(deck.prs)`, and inspect `2×2` high-res sheets (`960×540`/slide) + full-HD PNGs |
| ASCII box-drawing (`┌─┐│└─┘`) placed inside proportional fonts | Vertical pipes drift & misalign across machines | Replace with clean native shapes or simple horizontal arrow flow lines |
| Inspecting only tiny `4×4` contact sheets (`~460px`/slide) | Subtle 1-line text overlaps or border grazing go unnoticed until presentation | Always use `mk.export_verification_sheets()` (`2×2` at `960×540`/slide) + full `1920×1080` inspection of every dense/flagged slide |
| Using `morph:byWord` / `byChar` or `zoom`/`arc` on textboxes | Letters/words jump chaotically across the slide or text lines reflow/hop | Always use `morph_option="byObject"` on content slides; keep `zoom`/`grow_turn`/`arc` strictly on photos & graphic badges (enforced automatically by `SlideAnimator` + `audit_layout_geometry()`) |
| Monotone transitions/animations (`Morph byObject` + `Glide [2, 10]` on every slide) | Different decks feel kinetically identical despite new colors & photos | Mix `pacing` (`snappy`/`pop`/`standard`/`cinematic`), >= 2–3 clean transitions (`drape`, `page_curl`, `blinds`, `cube`, `box`, `circle`, `rotate`, `gallery`, `reveal`, `zoom`, `split`, `cover`, `uncover`, `wipe`, `flythrough`, `doors`, `flip`, `switch`), `SlideAnimator.add_layered()`, and V2/V3 helpers (`M1–M33`, `B1–B5`, `K1–K7`, `A2–A3`) — avoid Polaroid→Bento photo-rearranging |
| Delivering `.pptx` without `audit_all()` + PowerPoint COM PNG check | Hidden wrapping, overflow, corner, or XML bugs in live PowerPoint | Always pass `mk.audit_all(prs)` (`0 errors`) + Office 16 COM + `export_slides_png()` + visual `read_file` QA |
| Putting `<a:noFill/>` before `<a:ln>` or mismatching `line_spacing` on hollow text | PowerPoint silently hides hollow strokes, or the front outline floats ~15–30 px above the solid gradient fill | Always use `set_text_hollow()` (`<a:ln>` at index `0`, `<a:noFill/>` at index `1`) and `deck.add_hollow_sandwich()` (locks `font_size`, `bold`, `letter_spacing_pt`, and `line_spacing=1.2` with `max_lines=None`) |
| Passing small integers (e.g., `65000`) to `textArchUp` `adj` | Curved subtitle renders upside down | Use `set_text_warp(shape, "textArchUp", 11800000)` (`adj` is in 1/60,000ths of a degree; `10800000` = 180°) |
| Setting `Dancing Script` in ALL CAPS / `Anton` with `bold=True` / forcing Miên editorial onto KLTN | Unreadable pill text, fake-widened hollow mismatch, or overly decorative thesis slides | Keep `Dancing Script` strictly mixed-case (`add_script_accent()`), `Anton` with `bold=False` (or thinner stroke `1.5–1.6 pt` / `Montserrat Black` on heavy Vietnamese `Ạ/Ế` titles), and respect Step 1B `resolve_editorial_mode()` (`off` for KLTN) |

## Bundled References & Tools
- [references/style-presets.md](./references/style-presets.md) — **22 complete `#HEX` tonal palettes** (`P1`–`P21` incl. `mien-editorial` + `editorial-dark`), V3 Background Continuity Law, Vietnamese font pairings (incl. `Anton` & `Dancing Script` guardrails), projector font scale, and photo-grading rules.
- [references/morph-and-layouts.md](./references/morph-and-layouts.md) — **4 Pacing Profiles** (`snappy`, `pop`, `standard`, `cinematic`), **22 Office 16 COM-verified Transitions**, 15 `SlideAnimator` motion modes & layered stagger recipes, **30+ Morph/bridge/geometry/diagram choreographies (`M1`–`M34`, `B1`–`B5`, `K1`–`K7`, `A1`–`A3`)**, 8 layering formulas (`L1`–`L8`), 27 layouts (`L01`–`L27`, incl. de-boxed crosshair & open columns), and **12 Conclusion (`E1`–`E12`) + 10 Closing (`T1`–`T10`) archetypes** distilled from all 85 sample videos + Miên editorial study.
- [scripts/pptx_morph_kit.py](./scripts/pptx_morph_kit.py) — Reusable Python OOXML engine (V3.1) with 22 presets (`Lora` lining defaults + `P21 mien-editorial`), `resolve_editorial_mode()` 3-tier auto-router, 4 Pacing Profiles, 22 Office 16 COM-verified Transitions (incl. `adv_after_ms` bridge auto-advance), 15 `SlideAnimator` motion modes + `add_layered()`, full `M1–M34` / `B1–B5` / `K1–K7` / `A2–A3` helpers, Miên editorial helpers (`set_text_hollow`, `set_text_gradient`, `set_text_warp`, `add_hollow_text`, `add_hollow_sandwich`, `add_script_accent`, `add_fade_pill`, `add_sparkle`, `add_palette_dots`, `add_editorial_header`, `add_crosshair_grid`, `add_open_columns`, `make_popout_circle_avatar`, `make_halftone_burst`, `make_halftone_star`, `make_editorial_grid_bg`), `make_blurred_prop`, `set_shape_preset_geom`, `set_text_alpha`, `set_rounded_corners`, `add_text(..., max_lines=1)` real-TTF auto-fit, unified `audit_all()` (Morph + Font Floor + Real-TTF Layout/Overlap incl. hollow/warped/script overlay awareness & OOXML order guard + Motion Diversity), COM PNG exporter, and `export_verification_sheets()` (`2×2` high-res QA).
