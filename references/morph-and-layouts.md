# Morph Choreography, Text-Image Layering & 25+ Slide Layouts (V3)

Canvas geometry: **16:9 Widescreen (`13.333" × 7.5"`)**. Safe inner margin: `0.55"` left/right, `0.45"` top/bottom.

---

## Part 1 — 4 Topic-Matched Pacing Profiles, 22 Office 16 Transitions & 15 Motion Modes

> **Zero Cookie-Cutter Rule**: Match pacing, transitions, and animation vocabulary to the subject's energy instead of locking every presentation to one tempo and one glide preset!

### 1A. Four Pacing Profiles (`mk.MorphDeck(preset, pacing=...)`)

| Profile | Content Morph | Hero / Doors | Chapter Cut | `SlideAnimator` Dur | Stagger | Ideal Domains |
|---|---:|---:|---:|---:|---:|---|
| **`snappy`** *(V3)* | `520 ms` | `900 ms` | `420 ms` | `340 ms` | `60 ms` | Ultra-brisk 30–76 slide Accounting / Engineering KLTN (measured `0.33–0.50s` in 47-video set) |
| **`pop`** | `760 ms` | `1150 ms` | `600 ms` | `420 ms` | `75 ms` | Tech, Products (iPhone), Startups, Pitching, Street Food |
| **`standard`** | `980 ms` | `1350 ms` | `720 ms` | `480 ms` | `95 ms` | Academic Theses (KLTN/BTL), Business Reports, Healthcare |
| **`cinematic`** | `1120 ms` | `1500 ms` | `850 ms` | `540 ms` | `110 ms` | History, Heritage, Dynasties, Travel, Gala, Tết, Phở (`~2.0–2.1s`) |

### 1B. Twenty-Two Office 16 COM-Verified Slide Transitions (`deck.add_slide(..., transition=...)`)
All 22 support optional `adv_after_ms` (e.g., `400`) for auto-advancing curtain/wipe bridge slides.
- **`morph`** (`morph_option="byObject"`): Primary camera/object glide engine. **NEVER use `byWord` or `byChar` on multi-text slides** (causes chaotic jumping letters; enforced as an ERROR by `audit_layout_geometry()`).
- **`drape`** *(V3, `p15`)* (`trans_dir="l"|"r"`): Wavy vertical fabric pull-off — ideal for coastal travel, culture, gala (`#11` Phú Quốc).
- **`page_curl`** *(V3, `p15`)* (`trans_dir="l"|"r"`, `double=False|True`): Tactile paper-page peel — ideal for thesis data tables, history, literature (`#39` UEH).
- **`curtains`** *(V3, `p15`)*: Theatrical parting curtain for formal ceremonies & gala openers.
- **`blinds`** *(V3)* (`orientation="vert"|"horz"`): Crisp multi-column vertical strip slice — ideal for KLTN chapter breaks & dark closing reveals (`#16`, `#38`, `#39`, `#42`).
- **`circle`** *(V3)*: Radial center-out `<p:circle/>` expand wipe — ideal for TOC reveals (`#21`).
- **`cube` / `box`** *(V3, `p14:prism`)* (`trans_dir="l"|"r"|"u"|"d"`): 90° 3D convex `cube` wall turn (and concave `box` interior turn) — ideal for destination/product progression (`#08` Trà Vinh).
- **`rotate` / `gallery`** *(V3)* (`trans_dir="l"|"r"|"u"|"d"` for `rotate`; `"l"|"r"` for `gallery`): 3D perspective oblique tilt exit for timelines & `2×2` grids (`#39`, `#40`).
- **`reveal`** (`trans_dir="r"|"l"`, `thru_blk=False|True`): Silky modern editorial dissolve-glide — ideal for chapter resets and magazine decks.
- **`zoom`** (`trans_dir="in"|"out"`): Punchy scale-in/out cut for KPI spotlights & tech reveals.
- **`flythrough`** (`trans_dir="in"|"out"`): 3D tunnel zoom-through transition for futuristic/product acts.
- **`doors`** (`orientation="horz"|"vert"`): Native 3D parting doors for formal openings/closings.
- **`split`** (`orientation="horz"|"vert"`, `trans_dir="out"|"in"`): Center-parting curtain reveal for comparisons & frameworks.
- **`push`** (`push_dir="l"|"r"|"u"|"d"`): Clean axis-switch slide push.
- **`cover` / `uncover`** (`trans_dir="l"|"r"|"u"|"d"`): Card-deck slide-over / peel-off transitions.
- **`wipe`** (`trans_dir="r"|"l"|"u"|"d"`): Crisp directional cut across full-bleed photos.
- **`flip` / `switch`** (`trans_dir="l"|"r"`): 3D card-flip & dual-plane swap for Before/After or A-vs-B debates.
- **`fade`**: Calm neutral bridge when desired.

### 1C. Fifteen Verified `SlideAnimator` Motion Modes & Layered Choreography
- **Spatial Glides**: `left`, `right`, `top`, `bottom` (`SmoothEnd` + Fade)
- **Soft Editorial Float**: `float_u`, `float_d` (gentle `0.08` vertical drift + Fade)
- **Focal Scale & Split**: `zoom` (`68% → 100%` + Fade), `split_h` / `split_v` (center-out barn reveal), `grow_turn` (`62% → 100%` + `16° → 0°` settle)
- **4-Direction Structural Wipe**: `wipe_r`, `wipe_l`, `wipe_u`, `wipe_d` (for progress bars, timelines, dividers, charts, chevrons)
- **Curved Bezier Swoop**: `arc_l`, `arc_r` (`<p:animMotion>` curved arc + Fade + SmoothEnd)
- **Subtle Emphasis**: `spin` (`angle_deg` rotation on seals/drums/gears/badges), `pulse` (gentle `108%` breathing highlight on hero KPIs)
- **Layered Stagger Helper (`anim.add_layered(...)`)**: Animates `photo`, `accent`, `title`, `body`, and `badge` on **different motion primitives and timings** (`style="editorial" | "tech" | "dynamic"`) instead of sliding whole cards monolithically!
- **Zero-Conflict Contract**: NEVER attach `SlideAnimator` to any shape sharing a `!!` Morph ID with the previous slide (enforced by `audit_morph_continuity()`).

### Anti-Monotony & Zero-Flicker Rules
1. **Axis-Switching**: Never exceed **4 consecutive slides** panning horizontally. At chapter breaks or structural slides, switch to Vertical Push (`850 ms`), Scale-Swap (`M9`), Rotating Dial (`M8`), or Cloud/Door Wipe (`M5`/`M6`).
2. **Complete 5-Act Arc & Symmetric Bookends ("Đủ Kết bài trước Cảm ơn & Có mở thì phải có đóng")**: Every full presentation (`>= 8` slides) MUST include a dedicated **Kết bài / Tổng kết / Thông điệp cốt lõi** slide immediately before the Thank-You slide (never jumping straight from the final detail slide into `XIN CẢM ƠN` — enforced by `audit_narrative_arc()`). After the Kết bài slide, mirror Slide 1's opening motif on the final slides — e.g., Opening Split Palace Doors (`S01 → S02`) MUST have Closing Split Palace Doors (`S(N-1) → SN`), and Depth-Sandwiched Covers (`L01`) mirror back into `XIN CẢM ƠN` with the exact same `!!cover_bg` & foreground cutout.
3. **Zero Flicker / Zero Jank Contract**:
   - Every persistent/moving element uses `!!<unique_id>` (`set_morph_name()`), unique per slide, matching identically across Slide `N` and `N+1`.
   - Same OOXML shape class across matched `!!` IDs (Picture↔Picture, AutoShape↔AutoShape).
   - Every incoming hero card/photo is pre-staged off-canvas on Slide `N` (`stage_offscreen()`), and every outgoing card exits off-canvas on Slide `N+1`.
   - Optimize every embedded image (`<= 1920px` full-bleed JPEG, `<= 1200px` PNG cutout, **`< 1.45 MB`**) for silky 60 FPS laptop playback.

---

## Part 2 — 15 Pure-PPTX Morph Choreographies (M1–M15)

| Code | Name | Slide `N` Staging → Slide `N+1` Target | Key Parameter |
|---|---|---|---|
| **M1** | **Off-Canvas Tilted Swoop** | Call `mk.stage_tilted_swoop(shape, edge="bottom_right", rot_deg=16.0)` on Slide `N` → lands upright (`rot=0°`) on Slide `N+1`. | `dur = pacing["morph_ms"]` |
| **M2** | **Opposing V-Split Double Exit** | Call `mk.stage_v_split_exit(left_card, right_card, rot_deg=24.0)` on Slide `N+1` while 3 vertical columns rise from bottom. | `dur = pacing["morph_ms"]` |
| **M3** | **3-Plane Parallax + Ken Burns** | Call `mk.apply_parallax_depth(bg, title, fg)` across Morph slides (`108% / 114% / 126%`) and `deck.add_ken_burns_picture(..., zoom=1.0 → 1.32)` via native `<a:srcRect>` crop + `deck.add_zoom_lens_callout(...)` circular magnifier! | `dur = pacing["hero_ms"]` |
| **M4** | **Mega-Canvas Continuous Pan** | Call `deck.add_mega_canvas_bg(slide, img, pan_step=i, total_steps=5, canvas_w_in=20.0)` across a 4–6 slide act. | `dur = pacing["morph_ms"]` |
| **M5** | **Foreground Occlusion / Fly-Through Wipe** | Call `deck.add_flythrough_prop(slide, prop_png, phase="ready"|"sweep"|"exit", sweep_scale=4.8)` (or feathered Mist/Cloud/Leaf PNG) sweeping 400%+ across the screen! | `dur = pacing["morph_ms"]` |
| **M6** | **Symmetric Split-Door Open & Close** | **Opening**: `split_image_halves()` (`!!door_l`, `!!door_r`) parting `S01 → S02`; **Closing**: sealing shut `S(N-1) → SN`. Or native 3D `transition="doors"`. | `dur = pacing["hero_ms"]` |
| **M7** | **Z-Axis Portal / 3D Flythrough** | Center hollow ring / emblem scaling `4.5" → 32"` (`add_flythrough_prop`), OR native `transition="flythrough"` / `transition="zoom"`. | `dur = pacing["cut_ms"]` |
| **M8** | **Rotating Artifact / Off-Canvas Dial** | Call `deck.add_rotating_dial(slide, dial_png, step_idx=i, step_deg=38.0)` rotating smoothly across 4–6 slides. | `dur = pacing["morph_ms"]` |
| **M9** | **Scale-Swap Carousel / Spatial Zoom Tour** | Keep 3–6 persistent items (`!!item_1`..`!!item_6`). Active hero scales `1.7×–2.4×`; inactive items shrink to `0.45×`. | `dur = pacing["morph_ms"]` |
| **M10** | **Interactive Chrome & Progress Reflow** | Sidebar Rail, Locked Split Panel, Active Pill highlight & Progress bar growth (`wipe_r`) — keep photos cleanly aligned (`0°`, NO Polaroid→Bento photo-rearranging!). | `dur = pacing["morph_ms"]` |
| **M11** | **Vertical Accordion Pill Strip (Complete `1→N` Cycle + Native Crop)** | Keep `N` (4–5) tall rounded vertical photo cards (`!!acc_1`..`!!acc_N`) via `add_accordion_card(..., expanded_width=5.65)` using the **EXACT SAME wide photo blob** across **all `N` sequential slides** (NEVER skip Strip 2!). Collapsed strips apply native OOXML `<a:srcRect>` `crop_left`/`crop_right`, so PowerPoint Morph unfolds each active strip from `w=1.8"` → `w=5.65"` like a silky shutter with ZERO stretch & ZERO blink! *(Source: `1797368305280`, `snaptik_6501`)* | `dur = pacing["morph_ms"]` |
| **M12** | **Geometric Diagonal-Shard / Diamond Facet Morph** | Call `deck.add_diagonal_shards(slide, layout_mode="cover"|"toc"|"split"|"close")` to rotate & re-form 4 frosted angled shards continuously! *(Source: `snaptik_7895`)* | `dur = pacing["morph_ms"]` |
| **M13** | **Camera Aperture / Keyhole Iris Reveal** | Place a transparent-center dark aperture/keyhole PNG (`make_aperture_iris()`, `!!iris_mask`) at `100%` over the cover photo on Slide 1 → scale to `750%–1100%` + rotate `+45°` on Slide 2 so the lens iris opens straight into the full-bleed Cover! Mirror in reverse at close if desired. *(Source: `Download (56)`, `1797368293318`)* | `dur = pacing["hero_ms"]` |
| **M14** | **Rolling / Orbiting Hero Dish or Prop** | Call `deck.add_rolling_prop(slide, prop_png, slot="left"|"bottom"|"top_right"|"right"|"center")` rolling smoothly across 5–7 slides! *(Source: `snaptik_0455`, `Download (46)`, `Download (52)`)* | `dur = pacing["morph_ms"]` |
| **M15** | **Continuous Character Walk / Narrative Scroll** | Anchor a background-removed protagonist cutout (`!!protagonist`) in the foreground across consecutive literature/history slides while `add_mega_canvas_bg()` landscapes pan smoothly behind them! *(Source: `snaptik_4231`, `Download (47)`, `Download (53)`)* | `dur = pacing["morph_ms"]` |

### Part 2B — V3 Pure-PPTX Formulas & Helpers (Distilled from 47 New Videos)

| Code | Name | `pptx_morph_kit.py` Helper / Recipe | Source & Notes |
|---|---|---|---|
| **M16** | **Bokeh Foreground Rack-Focus Wipe** | `mk.make_blurred_prop(src, dst, blur_radius=18)` + `deck.add_bokeh_wipe(slide, png, phase="off_left"|"center"|"off_right")` | `#07, #09, #27` — real shallow-DOF lens pass-by |
| **M17** | **4-Corner Blurred Depth Frame** | `deck.add_corner_depth_frame(slide, pngs, step_idx=i)` on every slide (drifts `±0.28"`, rotates `±8°`) | `#36` Solar Energy — effortless 3D edge framing |
| **M18** | **Orbiting Perimeter Garnish Ecosystem** | `deck.add_orbiting_props(slide, prop_pngs, step_idx=i)` | `#47` Phở — lime/mint/chili/props cycling corners |
| **M19** | **Symmetric Thematic Curtain Pair** | `deck.add_curtain_pair(slide, left_png, right_png=None, phase="closed"|"frame"|"open")` (auto-mirrors if `right_png=None`) | `#06, #11, #28, #32, #34` — hats, blossoms, clouds, gavels |
| **M20** | **Carved Wood / Marble Pillar Shutters** | Reuse `add_curtain_pair()` or `split_image_halves()` framing recessed photo + dark vignette | `#13, #32, #35` — textured upgrade over flat M6 |
| **M21** | **Diagonal Light-Streak & Radial Flare** *(optional)* | Two thin `0.15"×14"` glow rects rotated `±35°` crossing corners, or `make_radial_glow()` pulsing `30%→220%` | `#29, #31` — epic history dividers |
| **M22** | **Stepped 45° Diamond Tunnel ↔ Row ↔ `2×2` ↔ `0°`** | `deck.add_diamond_tunnel(slide, img, mode="collapsed"|"tunnel"|"row"|"cluster_2x2"|"square_0deg")` | `#46` — scenic/abstract fills only (keep portraits `0°`!) |
| **M23** | **Concentric Multi-Ring Aperture Crop** | `deck.add_concentric_rings(slide, img, diameters=(5.4, 4.3, 3.2, 2.1), phase="collapsed"|"expanded")` | `#08, #43` — optical ripple lens |
| **M24** | **4-Quadrant Rotating Segmented Ring Hub** | `deck.add_segmented_ring_hub(slide, phase="open"|"closed"|"exit")` | `#12` Quốc khánh 2-9 — `blockArc` aperture hub |
| **M25** | **Sweeping Semi-Circular Lens + Echo Ghost Title** | `deck.add_sweeping_lens_split(slide, img, title=..., cx=10.35, diameter=8.8)` | `#12, #23` — ghost title uses `!!*_ghost` (`18%` alpha) |
| **M26** | **Smoky Keyhole / Hollow Artifact Fly-Through** | `make_aperture_iris()` or hollow-alpha PNG (`!!jade_ring`) scaled `600%–1200%` centered | `#06, #35` — camera flies through hollow portal |
| **M27** | **3D Perspective Star / Pedestal Disc** | `<a:scene3d>` + `<a:rot lat="55–60°">` + `<a:sp3d>` bevel returning to `0°` on Slide 2 | `#04, #26, #34` — native 3D turntable depth |
| **M28** | **Upright 0° Spotlight Carousel (Right-Edge Peek)** | `deck.add_spotlight_carousel(slide, imgs, active_idx=i, mode="dock"|"carousel")` | `#08, #44` — **replaces scattered Polaroid→Bento!** |
| **M29** | **Bell-Curve Accordion + Frosted-Light Spotlight** | `deck.add_accordion_card(..., expanded=True, frosted_light=True)` + stepped intro heights + gliding `!!title` | `#24, #46` — razor-sharp text over scenic slices |
| **M30** | **Hero-to-Map-Pin / Persistent Narrative Anchor** | Shrink same `!!bowl` (`100%→25%`) onto map or `!!anchor` (`100%→40%`) to upper-left corner | `#45, #47` — continuous cause-and-effect anchor |
| **M31** | **Silhouette-to-Portrait Reveal** *(optional, Gala)* | Black-recolored PNG (`<a:lum br="-100000"/>`) cross-morphing L→R→L to full-color portrait | `#28` Gala — honoree suspense reveal |
| **M32** | **Edge-Peek Pullout & Roaming Inspector Prop** | 4 cutouts tucked rotated `90°` at `x=-1.5"` → `0°` columns; or single `!!magnifier` / `!!drum` across 4–5 slides | `#27, #31, #34` |
| **M33** | **Blurred-Matte Photo Frame Zoom-Out Closing** | `mk.make_blurred_prop(src, bg_jpg, blur_radius=24, darken=0.35)` + `deck.add_blurred_matte_close(slide, src, bg_jpg, scale=0.75)` | `#44` Bến Tre — cinema postcard closing |
| **B1** | **3-Stage Dark → Bezel `88%` → Full Light Bridge** | `deck.add_bezel_bridge(slide, phase="hidden"|"inset"|"full")` | `#22` HaUI — eliminates harsh dark→light flash |
| **B2** | **5-Shade Tonal Vertical Curtain Bridge** | `deck.add_tonal_curtain_bridge(slide, phase="parked_right"|"peek_right"|"covered")` | `#20` VNUA — stepped tonal curtain into dark close |
| **B3** | **Dual-Tone Split-Circle Iris Wipe** | `deck.add_split_circle_iris(slide, phase="hidden"|"small"|"expanded")` | `#23` ĐH KT Huế — bridges into 2-tone split |
| **B4** | **Single-Shape Architectural Block-Panel Morph** | `deck.add_morph_block_panel(slide, slot="left_bar"|"bottom_half"|"full"|"top_stripe"|"mid_ribbon"|"left_card")` | `#15, #47` — one persistent block reshapes whole deck |
| **B5** | **Dynamic Band-Inversion Background** | `deck.add_band_inversion_bg(slide, img, slot="full"|"top"|"center"|"bottom")` | `#32` — flag/silk wave gliding across slides |
| **K1** | **Giant Image-Masked Chevron (`>`) + Notch Numeral** | `deck.add_chevron_notch_hero(slide, img, numeral="1")` | `#46` — full-height photo chevron + V-notch digit |
| **K2** | **3-Branch Tree Mindmap → `280%` Morph Zoom** | Shared `!!root`, `!!b1..3`, `!!leaf1..N` scaling active branch `220–280%` left, siblings off-canvas `±16"` | `#03` — interactive SOP camera tour |
| **K3** | **SWOT Hub → TOWS `2×2` Matrix Morph** | `deck.add_swot_to_tows(slide, mode="swot"|"tows")` | `#05` CTU — 4 badges glide into strategy grid |
| **K4** | **Creative Native Photo Masks** | `mk.set_shape_preset_geom(pic, prst)` (`curvedUpArrow`, `triangle`, `hexagon`, `snip2DiagRect`, `octagon`) | `#04, #18, #25, #26, #40` |
| **K6** | **4 New Timelines & Orbital Hex TOC** | `add_semicircle_wave_timeline()`, `add_sine_lollipop_timeline()`, `add_s_curve_timeline()`, `add_orbital_hex_toc()` | `#15, #38, #40, #42` |
| **A1** | **Calligraphy Brush & Scroll Roller Unfurl** *(optional)* | Sync `Wipe dir="r"` (`accel=0, decel=0`) + `p:animMotion` brush PNG; or `!!roller_L/R` Morph | `#37` ULIS — East-Asian cultural reports |
| **A2** | **Sequential Rising Trend-Line Draw-In** | `deck.add_trend_line_draw(slide, milestones, anim=anim)` (`wipe_u → zoom → fade → wipe_r`) | `#28` Gala — live-drawing milestone chart |
| **A3** | **Gradient-Faded Horizontal Strip** | `deck.add_gradient_fade_strip(slide, x, y, w, h, img, photo_side="right"|"left")` | `#29` Quang Trung — photo melts into text panel |
| **M34** | **3D Circle Pop-Out Portrait / Subject** *(V3.1)* | `mk.make_popout_circle_avatar(cutout_png, dst_popout, dst_ring)` + pair at identical `(x, y, w)` | `@miendesign_05` — head/top breaks cleanly above circular rim while lower half clips flush (4× supersampled) |

---

## Part 3 — 8 Text-Image Layering Formulas (L1–L8)

1. **L1 — Title Depth Sandwich**: Z-order bottom→top: `Full-Bleed BG` → `Giant Display Title (64–108pt)` → `Background-Removed PNG Subject Cutout overlapping 15–35% of letter bottoms` → `Optional floating mist/bird/ribbon/pill credit`.
2. **L2 — Gradient-Melt Photo Masking**: Overlay a 3-stop alpha gradient rectangle (`CanvasColor 100% → 55% → 0%`) over any photo edge facing copy, or apply PIL Soft Edges (`18–32px` feather) so zero harsh boxy borders appear.
3. **L3 — Glassmorphic & Gold-Trimmed Cards**: Dark/photo backgrounds use translucent tinted glass (`alpha 55–72%`) + thin `0.75–1pt` border (`#FFFFFF` @ 35% or 3-stop metallic gold gradient `#FFF0A8 → #D49B27 → #8C5E10`); light photo backgrounds use white/parchment glass (`alpha 78–88%`) + subtle ambient shadow.
4. **L4 — Breaking-Frame Hero Cutouts + Backlit Halo**: Full-height character/statue/prop PNGs intentionally break outside card borders and touch top/bottom slide edges, backed by a soft radial glow PNG (`make_radial_glow()`) and feathered lower gradient fade.
5. **L5 — Custom Editorial & Tactical Photo Masks**: Circle magnifying callout (`circle`), vertical architectural arch (`arch`), honeycomb hexagon (`hexagon`), snipped-corner tactical octagon (`chamfer`), ascending triangle (`triangle`), chevron (`chevron`), or feathered ink-wash (`soft_edge`).
6. **L6 — Subtle Canvas Watermarks (8%–18% alpha)**: Đông Sơn bronze drum rings, low-poly corner triangles, subtle contour grid, giant ghost numerals (`01–04`), or multi-layer corner wave ribbons prevent sterile flat backgrounds.
7. **L7 — Uniform Calm Cards + Semantic Active Focus**: Keep all sibling cards on a slide uniform in tone and glass opacity (NO arbitrary dark/inverted cards!). Reserve accent red/vermilion strictly for thin left accent bars, subtle top hairline caps, and **active semantic focus** (such as the active year pill & growing red progress line on an interactive Morph timeline).
8. **L8 — 3-Layer Hollow-over-Solid Editorial Sandwich (`add_hollow_sandwich`, V3.1)**: Z-order bottom→top: `Optional offset hollow echo` → `Solid linear-gradient display headline` → `Cutout / M34 pop-out subject` → `Exact duplicate hollow outline stroke` (`<a:ln>` at index `0` BEFORE `<a:noFill/>` at index `1`). Keep `font_name`, `font_size`, `bold` (`False` for `Anton`), `letter_spacing_pt`, and `line_spacing=1.2` strictly identical across solid and hollow layers (no `max_lines` auto-shrink) so strokes align `0.0 px` over the solid fill and trace cleanly across hair/top edge (never across eyes).

---

## Part 4 — 27 Non-Repeating Slide Layout Archetypes (L01–L27)

Never assign the same layout code to two consecutive slides:

| Code | Layout Name | Spatial Grid (`13.333" × 7.5"`) | Ideal For |
|---|---|---|---|
| **L01** | **Depth-Sandwiched Hero Cover / Mirrored Closing** | Full-bleed BG + Centered/Left 72–104pt Title + Overlapping Foreground Cutout PNG + Bottom Frosted Credit Pill | Slide 1 Cover & Final `XIN CẢM ƠN` |
| **L02** | **Cinematic Section Divider** | Polarity flip (Light↔Dark) OR Split-Door (`M6`) + Giant Translucent Numeral (`01–04`) + Bold Section Title + Subtle Eyebrow | Chapter/Part transitions |
| **L03** | **Hero TOC / Agenda (4 Variants)** | (a) 2×2 Frosted Glass Grid w/ Ghost Numbers; (b) Left 4–5 Pill Rows + Right Hero Cutout; (c) 4-Col Giant Gold Numerals over Horizon; (d) Top Semicircle + 5 Orbital Hexagons | Slide 2 Table of Contents |
| **L04** | **Eyebrow Pill + 2 Concept Cards + 4-Photo Strip** | Top-left pill + title (`y=0.45–1.4"`), 2 side-by-side summary cards (`y=1.6–3.9"`), 4 rounded photo cards along bottom (`y=4.2–6.9"`) | Overview / Definition + visual taxonomy |
| **L05** | **Uniform Glass Bento Grid (2×2 or 3+4)** | Balanced calm frosted/parchment cards with uniform border & subtle top/left accent stripe; subtle faded photo bleed along bottom | Causes, Pillars, Principles, Solutions |
| **L06** | **3-Column Uniform Giant KPI Stat Showcase** | 3 equal uniform vertical cards (`w=3.85"`) with huge `48–56pt` KPI figures, thin accent top cap, and crisp 14–15pt body text; gliding in `left / bottom / right` | Key statistics, survey findings, impact metrics |
| **L07** | **Map / Visual + Hero Stat Split** | Left 58% vector/real map or 2×2 micro-cards over faded photo; Right 38% single giant solid Primary Hero Stat Card (`17 TRIỆU`, `90%`) | National/Regional scale, Market size |
| **L08** | **Annotated Panorama + Magnifying Lens Callout** | Full-bleed or right-half gradient-melted photo + zoomed circular 1:1 crop (`d=2.4"`, crisp border + dot connector) + 4–6 floating callout pills | Symptoms, Anatomy, Landmarks, Field inspection |
| **L09** | **4-to-6-Step Horizontal Numbered Bar** | Horizontal row of compact step cards (`01–06`) with colored badge caps + unified synthesis box + faded panoramic strip below | Processes, Workflows, Causes list |
| **L10** | **Ascending Diagonal Staircase Tiers** | 3–4 numbered cards stepping up diagonally (`y=4.6" → 3.5" → 2.4"`) over a sweeping wave/mountain silhouette | Organizational tiers, Growth stages, Maturity model |
| **L11** | **Hub-and-Spoke / Off-Canvas Rotating Dial** | Central circular artifact/diamond (`x=4.8"`) with 4–6 radial cards OR Left half-wheel dial (`M8`, `x=-3.2"`) + 4–5 right stepped detail rows | Core framework, 4–6 pillars, Cycles |
| **L12** | **Polarity Comparison Split** | 2 symmetrical vertical columns (Light/Outlined vs Solid Primary, or Before vs After with central circular badge) + bottom takeaway strip | Comparisons, Pros/Cons, Theory A vs Theory B |
| **L13** | **Interactive Left-Rail Sub-Section Series** | Persistent left vertical nav column (`w=1.8"`, circles `1.1–1.5`) + active accent header banner + main right content stage (`w=10.4"`) | Multi-part thesis chapter (`1.1 → 1.5`) |
| **L14** | **Scale-Swap Gallery / Tabletop Carousel** | 1 hero frame/dish/subject (`w=5.2"`) paired with editorial copy + 2–5 miniature docked siblings along bottom edge (`w=1.4"` each) | Case studies, Artworks, Products, Cuisine, Seasons |
| **L15** | **Executive Data Dashboard** | Top 3–4 KPI ribbon cards (`y=1.3–2.4"`), middle native styled PPT Chart(s) + Table (`y=2.6–6.0"`), **Full-width Bottom Takeaway Banner (`y=6.25–6.95"`)** | Empirical thesis results, Financial/KPI analysis |
| **L16** | **Upright Editorial Collage / Spotlight Carousel** | Left 48% structured title + narrative cards; Right 48% clean upright (`0°`) `add_spotlight_carousel()` (`M28`) with `~7%` right-edge peek (do NOT scatter/rearrange tilted Polaroids!) | Historical events, Destinations, Fieldwork, Literature |
| **L17** | **Full-Height Breaking-Frame Character/Artifact Split** | Left or Right 38% tall PNG cutout extending near top/bottom margins over radial glow halo; opposite 58% stacked horizontal strips or quote plaque | Biographies, Profiles, Personas, Iconic objects |
| **L18** | **Alternating Zig-Zag Stadium-Pill Gallery** | 3–4 horizontal wide stadium pills alternating Left-Photo/Right-Text and Right-Photo/Left-Text with opposite-side Morph entry | Features, Benefits, Biodiversity, Cultural highlights |
| **L19** | **Interactive Multi-Slide Active-Red Morph Timeline** | Top horizontal timeline track (`!!tl_track_bg` + growing red `!!tl_track_red`), 4–5 Morphing year nodes (`!!tl_dot_1..N`, `!!tl_yr_1..N`) + active glowing red halo (`!!tl_active_halo`); below: left uniform detail card gliding from left + right framed real photo gliding from right + bottom takeaway bar | Historical milestones, Dynasties, Roadmaps, Project phases |
| **L20** | **Vertical Accordion Photo Showcase (Full `1→N` Cycle)** | `N` (4–5) tall rounded vertical photo strips side-by-side (`add_accordion_card(..., expanded_width=5.65)`) using the same wide photo + native OOXML crop across all `N` slides so **every single strip (`01 → 02 → ... → N`) expands in turn** (`M11`) | Travel destinations, Architecture landmarks, Product showcase, Seasons |
| **L21** | **Locked Vertical Context Sidebar + Modular Grid** | Left `24%` solid-theme vertical context panel (section title + giant icon, `!!ctx_bar`); Right `76%` 2×2 numbered cards, SWOT `S1/W1/SO/WO` grid, or KPI cards *(ĐH Cần Thơ KLTN style)* | Thesis defense (KLTN/ĐATN), Business strategy, Solutions |
| **L22** | **Executive Pros vs. Cons / 3-Col Assessment Matrix** | 2 or 3 equal uniform columns capped by semantic icon headers (**Ưu điểm ✓** green/blue · **Hạn chế ✕** red · **Nguyên nhân** amber) with clean structured bullet blocks | Thesis evaluation, Current-state analysis, Marketing/SWOT critique |
| **L23** | **4-Quadrant Radial SWOT / Hub-Ring Diagram** | Center 4-segment circular `S-W-O-T` or core-theme ring (`d=2.6"`) surrounded symmetrically by 4 clean corner cards (`w=4.3"` each) gliding from left/right | SWOT analysis, Research model, 4 strategic pillars |
| **L24** | **Research Methodology & Process Chevron Flow** | 3–5 connected horizontal pentagon/chevron arrows (`add_chevron_step()`) with step badges (`Bước 1–4` / `Mục tiêu 1–3`) paired with concise sub-cards below | Research methodology, Implementation roadmap, Conclusions |
| **L25** | **Bilingual Editorial Split + Map-Pin Origin** | High-contrast color band + cream editorial card + country/province silhouette map with pin marker + rolling overhead photo cutout (`M14`) & bilingual VN–EN headers | Cuisine origin, Regional geography, Cultural heritage, Tourism |
| **L26** | **Open 2×2 Crosshair Grid (`add_crosshair_grid`, V3.1)** | Thin horizontal & vertical `fade-pill` hairline axes crossing at a central 4-point sparkle; 4 open box-free quadrants with hollow numerals (`01–04`), eyebrow, title, copy & tag line | Strengths, 4 pillars, Features, Anti box-itis break |
| **L27** | **Open Hairline-Separated Columns (`add_open_columns`, V3.1)** | 3–4 airy borderless columns separated by vertical `fade-pill` hairlines, each anchored by a hollow numeral, optional mixed-case script label, thin accent rule, title & concise copy | Conclusions (`E10`), Project lists, Value props, Tech overview |

---

## Part 5 — 12 Conclusion (`E1–E12`) & 10 Closing (`T1–T10`) Archetypes (Distilled from All 85 Sample Videos)

Never clone a single conclusion template across decks. Rotate across **`E1–E12`** for the mandatory **Kết bài / Tổng kết** slide immediately preceding the mirrored Thank-You / Closing slide (**`T1–T10`**):

### 5A. Twelve Conclusion / Wrap-Up Layouts (`E1–E12`)

| Code | Conclusion Layout | Studio Source (85-Video Study) | Structural Recipe (Pure `.pptx`) | Ideal Domains |
|---|---|---|---|---|
| **E1** | **4-Petal Hub Summary** | `#01` NEU, `#04` HUNRE, `#17` Sư phạm, `#70` ULIS | Central 4-segment circular hub/medallion (`d=2.4–2.9"`) surrounded symmetrically by 4 compact corner takeaway cards (2 left, 2 right) + optional thin bottom motto | KLTN, Historical heroes (*Lê Lợi*), Strategy |
| **E2** | **Asymmetric Split + Circular Photo** | `#03` La Maison, `#54` NEU, `#56` ĐH Lâm Nghiệp | Left open airy 3-point summary (icon or thin left rules, minimal boxing); Right large circular real photo framed by twin offset crescent arcs | Profiles, Theses, Heritage sites |
| **E3** | **3 Vertical Chevron Milestones + Summary Bar** | `#05` CTU, `#18` BVU | Left stacked chevron/circle milestone pills (`01–03`) pointing into right clean bullet strips; bottom `KẾT LUẬN CHUNG` summary bar with icon | Profiles, Roadmaps, Strategy theses |
| **E4** | **Dual-Column Polarity Synthesis** | `#22` HaUI, `#19` Agribank, `#37` Kháng chiến chống Mỹ | Two bold contrasting vertical columns side-by-side (e.g., *Đế quyền 1908* vs *Công dân 1959*, or *Kết luận* vs *Hướng phát triển*) linked by central contrast badge + bottom reflection quote | Biographies (*Phổ Nghi*), Technical theses, History |
| **E5** | **Staggered Diagonal Staircase Bars** | `#52` ĐH Sư phạm Đà Nẵng | 4–6 clean horizontal strips stepping diagonally left-to-right down the canvas (staggered horizontal glide) — breaks monotonous grid symmetry | Academic research, Education, Policy |
| **E6** | **Ascending Keynote Pillars / Lollipop Wave** | `#71` HaUI, `#74/#76` UEH | Top 3–4 ascending impact pillars/arrows rising left→right (or sine-wave lollipops) with giant KPI figures; bottom 2 side-by-side vision/legacy cards | Tech (*iPhone*), Business growth, Management |
| **E7** | **4-Corner Photo Burst + Center Banner** | `#47/#85` Phở song ngữ | 4 topic photos positioned neatly at the 4 corners (Morphing out from body slides), ZERO heavy card grid; full-width accent banner (`KẾT LUẬN`) cutting dead-center horizontally + centered synthesis copy below | **Cuisine** (*Ẩm thực VN*), Culture, Festivals |
| **E8** | **4-Strip Landscape Accordion Conclusion** | `#46/#84` Group Morph Template | Single panoramic image sliced into 4 vertical strips (`Kết luận 1..4`) expanding sequentially via native `srcRect` crop + frosted-white readout box | Group showcases, Nature, Creative pitches |
| **E9** | **Twin Wooden Screens + Glowing Center Subject** | `#29/#61` Vua Quang Trung | Dark decorative side panels/screens framing backlit hero silhouette/emblem at center + 4 lesson plaques arranged 2 left, 2 right | Historical figures, Dynasties, Literature |
| **E10** | **Borderless Floating `01–03` + Centerpiece / Horizon** | `#64` Chuyện Bốn Mùa, `#80` Hội An | Rich atmospheric backdrop or centered festive mascot/emblem with ZERO boxy card borders — 3 airy typographic `01 · 02 · 03` clusters + thin gold divider rules + bottom poetic ribbon | **Festivals (*Tết*)**, Seasons, Literature |
| **E11** | **Heritage Panorama Split + Manifesto & Seal** | `#13` Di sản VN, `#26` Hà Nội, `#45` Văn hóa lúa | Left large rounded panoramic real photo (`~48%` width) + caption; Right editorial manifesto quote, 3 sleek hairline-separated legacy points & cultural chop seal | **Heritage (*Tử Cấm Thành*)**, Architecture, Cities |
| **E12** | **Travel CTA + Upright `0°` 3-Photo Mosaic** | `#50` Hàn Quốc, `#48` Nha Trang, `#82` Bến Tre | Left crisp `0°` 3-photo postcard mosaic (1 wide top + 2 side-by-side bottom); Right magazine-style invitation headline, 3 concise highlights & bright CTA pill | **Tourism (*Nha Trang*)**, Destinations, Lifestyle |

### 5B. Ten Thank-You & Final Bookend Archetypes (`T1–T10`)

| Code | Closing / Bookend Style | Studio Source | Signature Visual |
|---|---|---|---|
| **T1** | **Depth-Sandwiched Cutout Over Giant `XIN CẢM ƠN`** | `#07, #09, #11, #27, #28` Landmark 81, `#62, #66` Eiffel, `#69` | Subject/tower/dragon PNG overlaps 15–35% of display letters |
| **T2** | **Carved Palace / Temple Double Doors Seal Shut (`M6`)** | `#55` Hịch Tướng Sĩ, `#70` ULIS, `#75` Ai Cập | 2 half-door photos Morph flush shut dead-center |
| **T3** | **Aperture / 4-Arc Ring / Blossom / Diamond Tunnel Close** | `#12, #60, #78, #84` | Mirrors opening iris/blossom/diamond portal in reverse |
| **T4** | **Asymmetric Split: Copy One Side · Portrait/Dish Cutout Other** | `#29, #40, #43, #85` Phở | Clean negative space for `THANK YOU` + script *Cảm ơn* |
| **T5** | **45° Diamond Card or Modern Geometric Split-Tone** | `#21` HVNH, `#15, #16, #23` | Crisp rotated diamond or split navy/white corporate finish |
| **T6** | **Academic Wave Footer + `SV | MSSV | GVHD` Credit Bar** | `#01, #04, #51` NEU, `#71, #74, #76` | Built for lingering Q&A defense screen readability |
| **T7** | **Parchment Calligraphy + Feather Quill / Pressed Flowers** | `#42` Lê Quý Đôn, `#83` Tản Viên | Red ink script + curved presentation ribbon on warm paper |
| **T8** | **Dynamic Sweeping Vehicle / 3D Emblem Finale** | `#48` Airplane, `#65` Gavel & Star | Hero prop sweeps directly across `XIN CẢM ƠN` |
| **T9** | **Centered Glowing Lantern / Emblem Halo** | `#80` Hội An, `#39` Hai Bà Trưng | Warm central medallion/lantern anchors centered farewell |
| **T10** | **75% Blurred-Matte Postcard or Multi-Destination Hub** | `#08/#82` Vĩnh Long–Bến Tre, `#44, #50` | Emotional visual outro without mandatory "Xin cảm ơn" cliché |
