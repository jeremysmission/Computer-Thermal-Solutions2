"""Generate the Beast Workstation Thermal Exhaust Ducting Guide as .docx"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

# -- Styles --
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

# ============================================================
# TITLE PAGE
# ============================================================
doc.add_paragraph()
doc.add_paragraph()
title = doc.add_heading('Beast Workstation\nThermal Exhaust Ducting Guide', level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('ASUS ProArt PA602 (Evo XL) — Dual 3090 GTX Build\nExhaust Hood → 6″ Duct → Window Solution')
run.font.size = Pt(14)
run.font.color.rgb = RGBColor(80, 80, 80)

meta = doc.add_paragraph()
meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = meta.add_run('\nPrepared: 2026-03-27\nBy: Jeremy / Claude Code War Room\nRepo: github.com/jeremysmission/Computer-Thermal-Solutions')
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(120, 120, 120)

doc.add_page_break()

# ============================================================
# TABLE OF CONTENTS (manual)
# ============================================================
doc.add_heading('Table of Contents', level=1)
toc_items = [
    '1. System Overview & Hardware',
    '2. Critical Design Principles',
    '3. Reference Builds & Forum Sources',
    '4. 3D Printable Adapters & STL Files',
    '5. Recommended Products & Bill of Materials',
    '6. System Architecture & Layout',
    '7. Top Plenum Options (Custom Piece)',
    '8. Installation Instructions',
    '9. Design Tips from the Community',
    '10. All Links & References',
]
for item in toc_items:
    doc.add_paragraph(item, style='List Number')

doc.add_page_break()

# ============================================================
# 1. SYSTEM OVERVIEW
# ============================================================
doc.add_heading('1. System Overview & Hardware', level=1)

doc.add_heading('Beast Workstation Specs', level=2)
rows = [
    ('Case', 'ASUS ProArt PA602 (ProArt Evo XL) — oversized, future-proof'),
    ('GPUs', '2x NVIDIA 3090 GTX Founders Edition (24GB VRAM each, 48GB total)'),
    ('GPU 0', 'Standard lower slot (bottom intake proximity) — idle/compute'),
    ('GPU 1', 'Rear vertical mount — display output'),
    ('CPU/MB', 'ASUS ROG Strix Z670-E Hero (AI OC in BIOS for CPU only)'),
    ('RAM', '64GB (upgrading to 128GB)'),
    ('Storage', '2TB NVMe SSD (C: drive)'),
    ('Cooling', '9x Arctic P14 140mm PWM fans'),
    ('Thermal Mods', 'Custom thermal pad mods on both GPUs, GPUs physically separated'),
]
t = doc.add_table(rows=1, cols=2)
t.style = 'Medium Shading 1 Accent 1'
t.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr = t.rows[0].cells
hdr[0].text = 'Component'
hdr[1].text = 'Details'
for label, val in rows:
    row = t.add_row().cells
    row[0].text = label
    row[1].text = val

doc.add_heading('Fan Configuration', level=2)
fan_rows = [
    ('Bottom intake', '3x 140mm Arctic P14', 'Primary cool air source'),
    ('Side intake', '1x 140mm', 'Supplemental intake'),
    ('Top exhaust', '3x 140mm', 'Primary exhaust — TARGET FOR DUCTING'),
    ('Rear exhaust', '1x 140mm', 'Secondary exhaust — TARGET FOR DUCTING'),
]
t = doc.add_table(rows=1, cols=3)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Position'
hdr[1].text = 'Fans'
hdr[2].text = 'Role'
for pos, fans, role in fan_rows:
    row = t.add_row().cells
    row[0].text = pos
    row[1].text = fans
    row[2].text = role

doc.add_paragraph()
doc.add_paragraph('Airflow strategy: Positive pressure (intake faster than exhaust) for dust prevention. System runs ice cold under sustained full-load dual 3090 operation indefinitely.')

doc.add_page_break()

# ============================================================
# 2. CRITICAL DESIGN PRINCIPLES
# ============================================================
doc.add_heading('2. Critical Design Principles', level=1)

principles = [
    ('Case fans CANNOT push air through ducting',
     'Every successful build uses an inline duct fan downstream. Back-pressure from even short duct runs overwhelms 140mm case fans. The inline fan is MANDATORY.'),
    ('Make-up air is essential',
     'If you seal the room and only exhaust, you create negative pressure that fights the exhaust fan. Leave part of the window open, crack a door, or have a second duct for intake.'),
    ('Insulate your ducting',
     'Uninsulated duct in a warm room radiates heat back into the room, defeating the purpose. Use insulated flex duct.'),
    ('Your mesh panels leak',
     'The PA602 has mesh top and rear panels. Hot air escapes through any uncovered mesh. Your shroud/plenum must fully seal over the exhaust areas.'),
    ('6-inch duct is the right size',
     'At 400+ CFM from a T6, a 6" duct moves sufficient volume. Smaller ducts create more restriction and noise.'),
    ('Temperature-based fan control',
     'The AC Infinity T6 temp controller auto-triggers the fan only when exhaust air is hot. Set threshold ~10-15°F above ambient.'),
    ('Y-duct merge works',
     'A 6×6×6" Y-splitter lets you combine top and rear exhaust into one 6" run. Put the inline fan downstream of the Y, near the window.'),
]
for title, desc in principles:
    p = doc.add_paragraph()
    run = p.add_run(title + ': ')
    run.bold = True
    p.add_run(desc)

doc.add_page_break()

# ============================================================
# 3. REFERENCE BUILDS
# ============================================================
doc.add_heading('3. Reference Builds & Forum Sources', level=1)

builds = [
    ('j2i.net Blog — Full Documented Build (2024)',
     'Magnetic adapter on exhaust → 4" dryer hose → inline fan → window vent kit. Learned that 12V PC fan was NOT sufficient — upgraded to 4" inline duct fan.',
     'https://blog.j2i.net/2024/06/04/exhausting-the-computers-hot-air-from-my-home/'),
    ('Linus Tech Tips — Grow Tent Method',
     'Entire PC enclosed in grow tent. Insulated ducting routes all heat to window. Room "stayed chill while benchmarks were running." Good if you can\'t seal all mesh exhaust points.',
     'https://hackaday.com/2022/07/10/venting-your-pc-outside/'),
    ('[H]ard|Forum — Foam Board Manifold',
     'Foam board plenum on top of case → flexible duct → window. Exhaust air 94-100°F while gaming. GPU 65-74°C, CPU 60-70°C.',
     'https://hardforum.com/threads/my-pc-hot-air-exhaust-project-vent-hot-air-outside-the-room.1642510/'),
    ('The Geek Pub — Server Closet Ventilation',
     '12×6 to 6" return air box → 6" insulated flex → 6" duct fan → wall vent. Dropped from 110°F (thermal shutdowns) to stable 80-85°F. Fan placed 3-4 ft from return vent to reduce noise.',
     'https://www.thegeekpub.com/8373/venting-server-closet-right-way/'),
    ('Cavelab — Homelab Ventilation Project',
     '125mm insulated spiral ducts through basement wall. DS18B20 temp probes + Raspberry Pi + Home Assistant + InfluxDB + Grafana monitoring. Dropped from 23°C to 18°C in ~10 minutes.',
     'https://www.cavelab.dev/posts/homelab-ventilation-project/'),
    ('SPX Labs — AC Infinity Airframe T7',
     'AC Infinity Airframe T7-N (200 CFM) for intake, passive grille for exhaust. Before: 90-100°F. After: consistent 80°F, systems at 40-50°C.',
     'https://www.spxlabs.com/blog/2021/1/10/cooling-my-home-server-closet-with-the-ac-infinity-airframe-t7-1'),
    ('Tom\'s Hardware — Foam Board + Boot Collar',
     'Foam insulation base with rectangular collars over 2 fans → 5" duct. Rooms went from 95°F down to 75°F. Portable AC window hose kits work great as window adapters.',
     'https://forums.tomshardware.com/threads/any-good-ways-to-dump-waste-heat.3611990/'),
]

for title, desc, url in builds:
    doc.add_heading(title, level=2)
    doc.add_paragraph(desc)
    p = doc.add_paragraph()
    run = p.add_run('Link: ')
    run.bold = True
    p.add_run(url)

doc.add_heading('Additional Forum Threads', level=2)
forums = [
    ('Overclock.net — Venting PC heat outdoors', 'https://www.overclock.net/threads/venting-pc-heat-outdoors.1637446/'),
    ('Overclock.net — Exhausting PC heat to outside', 'https://www.overclock.net/threads/exhausting-pc-heat-to-outside.1491826/'),
    ('Overclock.net — PC Exhaust Mod', 'https://www.overclock.net/threads/pc-exhaust-mod.1497394/'),
    ('LTT Forums — Venting Outside', 'https://linustechtips.com/topic/139703-venting-outside/'),
    ('LTT Forums — Weird Idea to Vent Heat to Hallway', 'https://linustechtips.com/topic/1190249-weird-idea-to-vent-heat-from-pc-to-hallway/'),
    ('LTT Forums — Reducing Room Temp from Exhaust Heat', 'https://linustechtips.com/topic/1563878-need-suggestions-for-reducing-room-temp-from-exhaust-heat/'),
    ('LTT Forums — Replicated Grow Tent Build', 'https://linustechtips.com/topic/1443637-i-replicated-ltts-pc-in-a-grow-tent-video-but-in-a-much-smaller-config/'),
    ('AnandTech — Routing Hot Air Outside', 'https://forums.anandtech.com/threads/routing-hot-air-outside.2298686/'),
    ('Tom\'s Hardware — Directing PC Exhaust to Window', 'https://forums.tomshardware.com/threads/directing-pc-exhaust-to-my-room-window.3884158/'),
    ('Tom\'s Hardware — Custom Heat Exhaust', 'https://forums.tomshardware.com/threads/custom-heat-exhaust.1792628/'),
    ('Tom\'s Hardware — Exhaust Duct', 'https://forums.tomshardware.com/threads/exhaust-duct.3707711/'),
    ('Flight Sim Forums — Cooling Duct for Gaming PC', 'https://forums.flightsimulator.com/t/cooling-duct-for-gaming-pc/656391'),
    ('ServeTheHome — Server Closet Cooling', 'https://forums.servethehome.com/index.php?threads/server-closet-cooling-supermicro-fan-reversal-venting-room.13923/'),
    ('PCGamesN — 3D Printed Exhaust Pipe Mod', 'https://www.pcgamesn.com/gaming-pc-mod-cooling-exhaust-pipe'),
    ('Silent PC Review — Ducting PC Case', 'https://silentpcreview.com/forums/viewtopic.php?t=30971'),
]
for title, url in forums:
    doc.add_paragraph(f'{title}\n{url}', style='List Bullet')

doc.add_page_break()

# ============================================================
# 4. 3D PRINTABLE ADAPTERS
# ============================================================
doc.add_heading('4. 3D Printable Adapters & STL Files', level=1)

doc.add_heading('Single 140mm Fan → Duct Adapters', level=2)
stl_single = [
    ('140mm Fan to 6" HVAC Duct Adapter (Tatanka)', 'Printables', '6 inch', 'https://www.printables.com/model/538490-140mm-pc-fan-to-6-hvac-duct-adapter', 'BEST MATCH for rear exhaust'),
    ('140mm Fan to 4in Duct Adapter (Shameless Makes)', 'Printables / Thingiverse / MakerWorld', '4 inch', 'https://www.printables.com/model/946640-140mm-fan-to-4in-duct-adapter', 'Also on Thingiverse:5211224 and MakerWorld:517931'),
    ('140mm fan exhaust duct (smk_r)', 'Thingiverse', '100mm (~4")', 'https://www.thingiverse.com/thing:6089386', 'Works with 280mm radiators, M4 bolts'),
    ('140mm fan to 3" exhaust pipe bracket', 'Printables', '3 inch', 'https://www.printables.com/model/856716-3d-printer-exhaust-fan-bracket-140mm-fan-to-3-inch', ''),
    ('PC Fan Adapter Ducting 120mm/140mm (Zouz)', 'MakerWorld', '100mm or 76mm', 'https://makerworld.com/en/models/1427664-pc-fan-adapter-ducting-120mm-or-140mm', ''),
    ('140mm Fan to Round Duct (parametric)', 'Cults3D', '80-160mm configurable', 'https://cults3d.com/en/3d-model/tool/pc-fan-adapter-to-round-duct-140mm-to-80-160mm', 'Adjustable in CAD'),
    ('140mm fan to 6" flex duct adapter set', 'Thingiverse', '6 inch (flex)', 'https://www.thingiverse.com/thing:5449104', ''),
]
t = doc.add_table(rows=1, cols=4)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Model'
hdr[1].text = 'Platform'
hdr[2].text = 'Duct Size'
hdr[3].text = 'URL / Notes'
for name, platform, size, url, notes in stl_single:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = platform
    row[2].text = size
    row[3].text = f'{url}\n{notes}' if notes else url

doc.add_heading('Dual 140mm Fan → Duct Adapters', level=2)
stl_dual = [
    ('Dual 140mm Fan to 125mm (5") Hose Adapter STL', 'Etsy (STL file)', '5 inch', 'https://www.etsy.com/listing/1761216492/dual-140-mm-fan-to-125-mm-5-inch-hose'),
    ('Dual 140mm Fan to Duct Adapter 3"/4"/5"', 'Etsy (printed, ready to ship)', '3", 4", or 5"', 'https://www.etsy.com/listing/1686210988/dual-140mm-fan-to-duct-adapter-3-4-5'),
]
t = doc.add_table(rows=1, cols=4)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Model'
hdr[1].text = 'Platform'
hdr[2].text = 'Duct Size'
hdr[3].text = 'URL'
for name, platform, size, url in stl_dual:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = platform
    row[2].text = size
    row[3].text = url

doc.add_heading('Complete PC Exhaust Systems (3D Printed)', level=2)
stl_systems = [
    ('Gaming PC Heat Exhaust System (JayTeeDub)', 'Thingiverse', 'Full system: 3" duct, 4" fan, diamond vent cuts, STEP files included', 'https://www.thingiverse.com/thing:5027421'),
    ('PC Cooling Duct System (3DFreeman)', 'Thingiverse / MyMiniFactory', '100+ part comprehensive system, ~5°C CPU temp drop', 'https://www.thingiverse.com/thing:6604970'),
    ('3D Printed Exhaust Shaft', 'Thingiverse', 'Screws onto rear case grills, angled exit, internal recirculation blades', 'https://www.thingiverse.com/thing:5440286'),
    ('PrintAirPipe System', 'Hackaday.io', 'Modular 3D printable air duct system with adapters for various pipe sizes', 'https://hackaday.io/project/195522-printairpipe-3d-printable-air-duct-system'),
]
t = doc.add_table(rows=1, cols=4)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Model'
hdr[1].text = 'Platform'
hdr[2].text = 'Description'
hdr[3].text = 'URL'
for name, platform, desc, url in stl_systems:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = platform
    row[2].text = desc
    row[3].text = url

doc.add_heading('STL Search Aggregators', level=2)
agg = [
    ('STLFinder — 140mm fan duct', 'https://www.stlfinder.com/3dmodels/140mm-fan-duct/'),
    ('STLFinder — PC exhaust duct', 'https://www.stlfinder.com/3dmodels/pc-exhaust-duct/'),
    ('Yeggi — 140mm fan duct', 'https://www.yeggi.com/q/140mm+fan+duct/'),
    ('Yeggi — computer fan duct', 'https://www.yeggi.com/q/computer+fan+duct/'),
    ('Printables — 140mm fan tag', 'https://www.printables.com/search/models?q=tag:140mmfan'),
]
for name, url in agg:
    doc.add_paragraph(f'{name}: {url}', style='List Bullet')

doc.add_page_break()

# ============================================================
# 5. PRODUCTS & BOM
# ============================================================
doc.add_heading('5. Recommended Products & Bill of Materials', level=1)

doc.add_heading('Inline Duct Fans (6-inch)', level=2)
fans = [
    ('AC Infinity CLOUDLINE T6', '402 CFM', '32 dBA', '~$110', 'EC motor, temp/humidity controller, programmable, WiFi (Pro model). TOP PICK.', 'https://acinfinity.com/cloudline-t6-quiet-inline-fan-6-with-temperature-humidity-vpd-controller/'),
    ('AC Infinity CLOUDLINE S6', '402 CFM', '32 dBA', '~$80', 'EC motor, basic speed controller', 'https://www.amazon.com/dp/B074XBXFPD'),
    ('AC Infinity CLOUDLINE A6', '402 CFM', '32 dBA', '~$60', 'EC motor, budget option', 'https://www.amazon.com/dp/B09456J5CC'),
    ('VEVOR 6" Inline (EC)', '402 CFM', '—', '~$55', 'EC motor, temp/humidity controller', 'https://www.vevor.com/inline-duct-fan-c_11974/'),
    ('VEVOR 6" Inline (AC)', '400 CFM', '—', '~$40', 'AC motor, variable speed', 'https://www.vevor.com/inline-duct-fan-c_11974/'),
]
t = doc.add_table(rows=1, cols=5)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Product'
hdr[1].text = 'CFM / Noise'
hdr[2].text = 'Price'
hdr[3].text = 'Features'
hdr[4].text = 'URL'
for name, cfm, noise, price, feat, url in fans:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = f'{cfm} / {noise}'
    row[2].text = price
    row[3].text = feat
    row[4].text = url

doc.add_heading('Window Duct Kits', level=2)
windows = [
    ('AC Infinity Window Duct Kit (AC-WVK5)', '$38', '4" and 6" duct, 26-61" windows', 'https://acinfinity.com/window-duct-kit-adjustable-vent-port-for-inline-fans/', 'TOP PICK'),
    ('TURBRO Portable AC Window Vent Kit', '~$20', '6" exhaust hose, 11-61"', 'https://www.turbro.com/products/adjustable-length-portable-ac-vent-kit-for-exhuast-hose-of-6-inch', ''),
    ('Generic Window Slide Kit (6")', '~$12-15', '6" round connector', 'Amazon search: portable AC window kit 6 inch', ''),
    ('Gulrear Portable AC Window Kit', '~$25', '5.1"/5.9" universal, 26-47"', 'https://www.amazon.com/dp/B09V7Q6C44', ''),
]
t = doc.add_table(rows=1, cols=4)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Product'
hdr[1].text = 'Price'
hdr[2].text = 'Specs'
hdr[3].text = 'URL / Notes'
for name, price, specs, url, notes in windows:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = price
    row[2].text = specs
    row[3].text = f'{url}\n{notes}' if notes else url

doc.add_heading('Y-Duct Splitters (merge top + rear)', level=2)
ysplit = [
    ('AC Infinity 3-Way Duct Splitter 6×6×6"', '$15', 'Steel, raised lips', 'https://acinfinity.com/hvac-home-ventilation/ductwork/ducting-hardware/steel-3-way-duct-splitter-6-inch/'),
    ('AC Infinity 3-Way Splitter 6" to 4"', '$12', 'Steel, 6→4→4', 'https://acinfinity.com/hvac-home-ventilation/ductwork/ducting-hardware/steel-3-way-duct-splitter-6-inch-to-4-inch/'),
    ('Hydrofarm ACY666 6" Y Connector', '$12', 'Steel', 'https://www.amazon.com/dp/B008PJ4306'),
]
t = doc.add_table(rows=1, cols=4)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Product'
hdr[1].text = 'Price'
hdr[2].text = 'Material'
hdr[3].text = 'URL'
for name, price, mat, url in ysplit:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = price
    row[2].text = mat
    row[3].text = url

doc.add_heading('Ducting & Hardware', level=2)
ducting = [
    ('AC Infinity 6" Insulated Flex Duct', '~$20-30', 'Insulated, reduces condensation and heat radiation'),
    ('Master Flow 6" Splice Collar', '~$5', 'Connects flex duct to sheet metal fittings'),
    ('6" Hose Clamps (pack of 6)', '~$10', 'Secure all duct connections'),
    ('UL 181 Aluminum HVAC Tape', '~$8', 'Seal all joints — DO NOT use cloth duct tape'),
    ('Foam Weatherstripping Tape', '~$5', 'Seal shroud/plenum to case panels'),
]
t = doc.add_table(rows=1, cols=3)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Item'
hdr[1].text = 'Price'
hdr[2].text = 'Notes'
for name, price, notes in ducting:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = price
    row[2].text = notes

doc.add_heading('Pre-Made Fan Duct Shrouds (No 3D Printer Needed)', level=2)
shrouds = [
    ('Coolerguys Thermal Plastic Duct (92/120mm to 4")', 'Amazon', 'https://www.amazon.com/dp/B00W8AHHU6'),
    ('Coolerguys Fan Shroud End Caps (80/92/120mm)', 'Coolerguys.com', 'https://www.coolerguys.com/products/3-and-4-ducting-end-cap-fan-shroud-80mm-92mm-and-120mm-fans'),
    ('eBay 140mm VRM Cooling Duct / Exhaust Shroud', 'eBay', 'https://www.ebay.com/itm/303995970762'),
    ('Etsy 140mm VRM Cooling Duct Hood', 'Etsy', 'https://www.etsy.com/listing/1130294810/140mm-vrm-cooling-duct-140mm-fan-size'),
]
for name, platform, url in shrouds:
    doc.add_paragraph(f'{name} ({platform}): {url}', style='List Bullet')

doc.add_heading('Plenum / Duct Board Kits (for custom hood)', level=2)
plenum = [
    ('Master Flow Duct Board Plenum Kit (R-6) 24×24×24"', '~$20', 'Pre-scored fiberglass, fold and tape', 'https://www.homedepot.com/p/Master-Flow-24-in-x-24-in-x-24-in-Duct-Board-Plenum-Kit-R-6-0-4DPK24X24X24/100144526'),
    ('Master Flow Duct Board Sheet (48×120", R-6)', '~$30', 'Cut to any custom shape', 'Home Depot — Master Flow Duct Board'),
    ('Master Flow Return Air Box 20×20"', '~$25', 'Pre-made box with collar fitting', 'Home Depot — Master Flow Return Air Box'),
]
t = doc.add_table(rows=1, cols=4)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Product'
hdr[1].text = 'Price'
hdr[2].text = 'Description'
hdr[3].text = 'Source'
for name, price, desc, src in plenum:
    row = t.add_row().cells
    row[0].text = name
    row[1].text = price
    row[2].text = desc
    row[3].text = src

doc.add_heading('Complete Bill of Materials (Recommended)', level=2)
bom = [
    ('Inline duct fan', 'AC Infinity CLOUDLINE T6 (6", 402 CFM, temp controller)', '$110'),
    ('Window kit', 'AC Infinity Window Duct Kit AC-WVK5', '$38'),
    ('Y-splitter', 'AC Infinity 3-Way Duct Splitter 6×6×6"', '$15'),
    ('Insulated flex duct', '6" insulated flex (length as needed)', '$15-30'),
    ('Duct clamps', '6" hose clamps (4-6x)', '$10'),
    ('HVAC tape', 'UL 181 rated aluminum tape', '$8'),
    ('Top plenum', '3D print OR duct board (see Section 7)', '$5-25'),
    ('Rear adapter', '3D print Tatanka 140mm→6" STL', '$3-5'),
    ('Weatherstripping', 'Foam tape to seal shroud to case', '$5'),
]
t = doc.add_table(rows=1, cols=3)
t.style = 'Medium Shading 1 Accent 1'
hdr = t.rows[0].cells
hdr[0].text = 'Component'
hdr[1].text = 'Product'
hdr[2].text = 'Est. Price'
for comp, product, price in bom:
    row = t.add_row().cells
    row[0].text = comp
    row[1].text = product
    row[2].text = price
# Total row
row = t.add_row().cells
row[0].text = 'TOTAL'
row[1].text = ''
row[2].text = '~$220-260'
for cell in row:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.bold = True

doc.add_page_break()

# ============================================================
# 6. SYSTEM ARCHITECTURE
# ============================================================
doc.add_heading('6. System Architecture & Layout', level=1)

doc.add_paragraph('Airflow path from case to window:')
doc.add_paragraph()

arch = """
[3x 140mm TOP EXHAUST]
        │
        ▼
[Top Plenum / Shroud]
        │
    6" flex duct
        │
        ├──────────────────────────┐
        │                          │
        ▼                          │
[6×6×6" Y-SPLITTER] ◄─────────────┘
        │                    6" flex duct
        ▼                          │
[6" insulated flex duct]    [3D Print Adapter]
        │                          │
        ▼                          ▲
[CLOUDLINE T6 FAN]         [1x 140mm REAR EXHAUST]
   (402 CFM)
        │
        ▼
[AC Infinity Window Kit]
        │
        ▼
   [ OUTSIDE ]
"""
p = doc.add_paragraph()
run = p.add_run(arch)
run.font.name = 'Consolas'
run.font.size = Pt(9)

doc.add_paragraph()
p = doc.add_paragraph()
run = p.add_run('Key placement: ')
run.bold = True
p.add_run('Put the CLOUDLINE T6 fan 3-4 feet from the case (downstream of the Y-merge, near the window) to reduce noise at your desk.')

doc.add_page_break()

# ============================================================
# 7. TOP PLENUM OPTIONS
# ============================================================
doc.add_heading('7. Top Plenum Options (Custom Piece)', level=1)

doc.add_paragraph('No off-the-shelf "triple 140mm → 6 inch" adapter exists. Three approaches:')

doc.add_heading('Option A — 3D Print (Best Fit)', level=2)
doc.add_paragraph('Design a rectangular plenum ~420mm × 140mm that covers all 3 top fan positions, tapering to a single 6" round collar. Print in sections if bed is small.')
doc.add_paragraph('Alternative: Use 2x of the Etsy "Dual 140mm to duct" adapters + a second Y-splitter to merge all three fans.')
doc.add_paragraph('Material: PETG recommended for heat resistance (exhaust air can reach 50°C+). PLA may warp over time.')

doc.add_heading('Option B — Duct Board (Easiest, Home Depot Run)', level=2)
doc.add_paragraph('Master Flow Duct Board Plenum Kit ($15-25 at Home Depot). Cut a rectangular box that sits over the top panel, sealed with foam weatherstripping tape, with a 6" collar hole cut in the top. This is what the HardForum build used successfully.')
doc.add_paragraph('Steps:\n1. Measure the top exhaust area of the PA602\n2. Cut duct board to create a shallow box (2-3" tall)\n3. Cut a 6" hole in one end\n4. Insert a 6" starting collar (Master Flow, ~$3)\n5. Seal edges with aluminum HVAC tape\n6. Attach to case top with foam weatherstripping for air-tight seal')

doc.add_heading('Option C — Rigid Foam Insulation (Cheapest)', level=2)
doc.add_paragraph('Pink or blue XPS foam board from Home Depot (~$8 for a 2\'×8\' sheet). Same construction as Option B but cheaper and easier to cut (box cutter). Seal all joints with aluminum HVAC tape.')

doc.add_page_break()

# ============================================================
# 8. INSTALLATION INSTRUCTIONS
# ============================================================
doc.add_heading('8. Installation Instructions', level=1)

steps = [
    ('Step 1 — Measure & Plan',
     'Measure the top exhaust area of your PA602 (all 3 fan positions). Measure the distance from PC to window. Add 1-2 feet of slack for flex duct routing. Measure window opening width for the window kit.'),
    ('Step 2 — Build/Install Top Plenum',
     'Using your chosen method (3D print, duct board, or foam), create the top plenum that covers all 3 top exhaust fans and transitions to a single 6" round opening. Seal to the case top with foam weatherstripping tape. Ensure no air can escape around the edges.'),
    ('Step 3 — Install Rear Adapter',
     'Attach the 3D-printed 140mm→6" adapter (Tatanka model from Printables) to the rear exhaust fan. Secure with screws through the fan mounting holes or strong magnets.'),
    ('Step 4 — Run Flex Duct to Y-Splitter',
     'Connect 6" insulated flex duct from the top plenum to one branch of the 6×6×6" Y-splitter. Connect a second run of 6" flex from the rear adapter to the other branch. Secure all connections with hose clamps and seal with aluminum HVAC tape.'),
    ('Step 5 — Install Inline Fan',
     'Mount the AC Infinity CLOUDLINE T6 downstream of the Y-splitter, oriented so it pulls air from the PC toward the window. Place it 3-4 feet from the case to minimize noise at your desk. Connect with flex duct and hose clamps.'),
    ('Step 6 — Install Window Kit',
     'Slide the AC Infinity Window Kit (AC-WVK5) into your window frame. Adjust to fit. Connect the final run of 6" flex duct from the T6 fan to the window kit\'s 6" port. Seal with hose clamp.'),
    ('Step 7 — Configure Temperature Controller',
     'Place the T6\'s temperature probe at the Y-splitter output (where air is hottest). Set the trigger temperature to ~10-15°F above your room\'s ambient temperature. The fan will auto-engage only when the PC is producing significant heat.'),
    ('Step 8 — Ensure Make-Up Air',
     'Leave a gap in the window (the AC Infinity kit has a gap option) or crack a door. The exhaust system needs replacement air or negative pressure will fight the fan and reduce effectiveness.'),
    ('Step 9 — Test & Tune',
     'Run a GPU stress test (FurMark or similar on both GPUs). Monitor: GPU temps via nvidia-smi, exhaust air temp at the duct, room temperature. Adjust T6 fan speed and trigger temp as needed. Expected results: exhaust air 35-45°C, GPUs 65-75°C, room temp stable.'),
]
for title, desc in steps:
    doc.add_heading(title, level=2)
    doc.add_paragraph(desc)

doc.add_page_break()

# ============================================================
# 9. COMMUNITY TIPS
# ============================================================
doc.add_heading('9. Design Tips from the Community', level=1)

tips = [
    'Case fans alone CANNOT push air through ducting. The inline duct fan is mandatory.',
    'Make-up air: Don\'t fully seal the window. Negative pressure fights the exhaust fan.',
    'Insulate the duct: Bare duct radiates heat back into the room.',
    'Use aluminum HVAC tape, NOT cloth "duct tape" — cloth tape degrades with heat and doesn\'t seal well.',
    'The PA602 has mesh everywhere. Your shroud must fully seal, or hot air bypasses the duct.',
    'Place the inline fan 3-4 feet from the case to reduce noise at your desk.',
    'Winter bonus: You can reverse airflow to duct cold outside air IN as intake.',
    'Use a temperature probe to auto-control the inline fan — no need for manual switching.',
    'Consider adding a bug/rodent screen to the window vent output.',
    'If outside wind is strong, consider a backdraft damper to prevent reverse airflow.',
    'For monitoring: DS18B20 temp sensors + Raspberry Pi + Grafana is the pro setup (see Cavelab build).',
    'PETG filament is recommended for 3D-printed parts near exhaust — PLA may warp at sustained 50°C+.',
]
for tip in tips:
    doc.add_paragraph(tip, style='List Bullet')

doc.add_page_break()

# ============================================================
# 10. ALL LINKS
# ============================================================
doc.add_heading('10. All Links & References', level=1)

doc.add_heading('Build Guides & Blog Posts', level=2)
links_builds = [
    ('j2i.net — Exhausting Hot Air from Home', 'https://blog.j2i.net/2024/06/04/exhausting-the-computers-hot-air-from-my-home/'),
    ('Hackaday — Venting Your PC Outside (LTT grow tent)', 'https://hackaday.com/2022/07/10/venting-your-pc-outside/'),
    ('The Geek Pub — Venting a Server Closet', 'https://www.thegeekpub.com/8373/venting-server-closet-right-way/'),
    ('Cavelab — Homelab Ventilation Project', 'https://www.cavelab.dev/posts/homelab-ventilation-project/'),
    ('SPX Labs — AC Infinity Airframe T7', 'https://www.spxlabs.com/blog/2021/1/10/cooling-my-home-server-closet-with-the-ac-infinity-airframe-t7-1'),
    ('PCGamesN — Gaming PC Exhaust Pipe Mod', 'https://www.pcgamesn.com/gaming-pc-mod-cooling-exhaust-pipe'),
]
for name, url in links_builds:
    doc.add_paragraph(f'{name}\n{url}', style='List Bullet')

doc.add_heading('Forum Discussions', level=2)
for name, url in forums:
    doc.add_paragraph(f'{name}\n{url}', style='List Bullet')

doc.add_heading('3D Print STL Files', level=2)
all_stl = [
    ('Printables — 140mm to 6" HVAC Adapter (Tatanka)', 'https://www.printables.com/model/538490-140mm-pc-fan-to-6-hvac-duct-adapter'),
    ('Printables — 140mm to 4" Adapter', 'https://www.printables.com/model/946640-140mm-fan-to-4in-duct-adapter'),
    ('Printables — 140mm to 3" Bracket', 'https://www.printables.com/model/856716-3d-printer-exhaust-fan-bracket-140mm-fan-to-3-inch'),
    ('Thingiverse — Gaming PC Heat Exhaust System', 'https://www.thingiverse.com/thing:5027421'),
    ('Thingiverse — PC Cooling Duct System (100+ parts)', 'https://www.thingiverse.com/thing:6604970'),
    ('Thingiverse — 3D Printed Exhaust Shaft', 'https://www.thingiverse.com/thing:5440286'),
    ('Thingiverse — 140mm Fan Exhaust Duct', 'https://www.thingiverse.com/thing:6089386'),
    ('Thingiverse — 140mm to 6" Flex Duct Adapter', 'https://www.thingiverse.com/thing:5449104'),
    ('MakerWorld — PC Fan Adapter 120mm/140mm', 'https://makerworld.com/en/models/1427664-pc-fan-adapter-ducting-120mm-or-140mm'),
    ('MakerWorld — 140mm to 4" Adapter', 'https://makerworld.com/en/models/517931'),
    ('Cults3D — Parametric 140mm to Round Duct', 'https://cults3d.com/en/3d-model/tool/pc-fan-adapter-to-round-duct-140mm-to-80-160mm'),
    ('Etsy — Dual 140mm to 5" STL', 'https://www.etsy.com/listing/1761216492/dual-140-mm-fan-to-125-mm-5-inch-hose'),
    ('Etsy — Dual 140mm to 3/4/5" (printed)', 'https://www.etsy.com/listing/1686210988/dual-140mm-fan-to-duct-adapter-3-4-5'),
    ('Hackaday.io — PrintAirPipe System', 'https://hackaday.io/project/195522-printairpipe-3d-printable-air-duct-system'),
]
for name, url in all_stl:
    doc.add_paragraph(f'{name}\n{url}', style='List Bullet')

doc.add_heading('Products', level=2)
all_products = [
    ('AC Infinity CLOUDLINE T6 (6" inline fan)', 'https://acinfinity.com/cloudline-t6-quiet-inline-fan-6-with-temperature-humidity-vpd-controller/'),
    ('AC Infinity Window Duct Kit AC-WVK5', 'https://acinfinity.com/window-duct-kit-adjustable-vent-port-for-inline-fans/'),
    ('AC Infinity 6" Y Duct Splitter', 'https://acinfinity.com/hvac-home-ventilation/ductwork/ducting-hardware/steel-3-way-duct-splitter-6-inch/'),
    ('AC Infinity Duct Fan Systems (all)', 'https://acinfinity.com/duct-fan-systems/'),
    ('Coolerguys Ducting Products', 'https://www.coolerguys.com/collections/ducting'),
    ('ASUS ProArt PA602 Tech Specs', 'https://www.asus.com/us/motherboards-components/cases/proart/proart-pa602/techspec/'),
]
for name, url in all_products:
    doc.add_paragraph(f'{name}\n{url}', style='List Bullet')

doc.add_heading('STL Search Engines', level=2)
for name, url in agg:
    doc.add_paragraph(f'{name}: {url}', style='List Bullet')

# ============================================================
# SAVE
# ============================================================
doc.save('C:/Computer Thermal Solutions2/Beast_Thermal_Exhaust_Ducting_Guide.docx')
print("DOCX created successfully!")
