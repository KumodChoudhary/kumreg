# -*- coding: utf-8 -*-
"""
नई Excel शीट (.xlsx) से kumbh_map.py दोबारा बनाता है।

उपयोग:
    python3 build_pvk_mapping.py uploads/Delhi_PVK_Acharya_Suchi_Hindi.xlsx
    python3 build_pvk_mapping.py uploads/Delhi_PVK_Acharya_Suchi_Hindi.xlsx kumbh_map.py

शीट की अपेक्षित बनावट (पहली पंक्ति = शीर्षक, फिर पंक्तियाँ):
    A क्र.सं. | B आचार्य नाम | C प्र०वि० केन्द्र (PVK) | D जिला | E संभाग

संरचना बनती है:  KUMBH_MAPPING[संभाग][जिला][आचार्य] = प्र०वि० केन्द्र का नाम
पहली बार दिखी संभाग/जिला का क्रम शीट के क्रम से ही रखा जाता है।
शीर्षक-पंक्ति स्वतः पहचान ली जाती है (A कॉलम में अंक न हो तो शीर्षक माना जाता है)।
"""
import sys


def build(xlsx_path, out_path):
    from openpyxl import load_workbook

    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active
    mapping, seen = {}, set()

    def cell(row, idx):
        v = row[idx] if idx < len(row) else None
        return "" if v is None else str(v).strip()

    for row in ws.iter_rows(values_only=True):
        vals = [cell(row, i) for i in range(5)]
        if not any(vals):
            continue
        if vals[0] and not vals[0].isdigit():      # शीर्षक पंक्ति
            continue
        _, acharya, pvk, jila, sambhag = vals
        if not (acharya and sambhag and jila):
            print(f"  ⚠️ अधूरी पंक्ति छोड़ी गई: {vals}")
            continue
        key = (sambhag, jila, acharya)
        if key in seen:
            print(f"  ⚠️ दोहरा आचार्य (पिछली मान्यता रखी गई): {key}")
            continue
        seen.add(key)
        mapping.setdefault(sambhag, {}).setdefault(jila, {})[acharya] = pvk

    n = sum(len(v) for s in mapping.values() for v in s.values())
    print(f"पढ़ा गया: {len(mapping)} संभाग · "
          f"{sum(len(s) for s in mapping.values())} जिला · {n} आचार्य")
    if n != len(seen):
        print("  (नोट: आचार्य-गिनती में दोहराव मिला)")

    lines = ['# -*- coding: utf-8 -*-',
             '"""',
             'कुंभ पंजीकरण — संभाग → जिला → आचार्य → प्र०वि० केन्द्र (PVK) मैपिंग',
             '======================================================================',
             f'स्रोत: {xlsx_path} (build_pvk_mapping.py से बनाया गया)',
             'संरचना:  KUMBH_MAPPING[संभाग][जिला][आचार्य] = प्र०वि० केन्द्र का नाम',
             '◎ बदलाव हो तो सिर्फ़ यही फ़ाइल संपादित करें —',
             '  फॉर्म के ड्रॉपडाउन, ट्रैकर, Excel शीटें अपने-आप उठा लेंगे।',
             '"""', '',
             'KUMBH_MAPPING = {']
    for samb, jilas in mapping.items():
        lines.append(f'    "{samb}": {{')
        for jila, acharyas in jilas.items():
            lines.append(f'        "{jila}": {{')
            for ach, pvk in acharyas.items():
                lines.append(f'            "{ach}": "{pvk}",')
            lines.append('        },')
        lines.append('    },')
    lines.append('}')
    with open(out_path, 'w', encoding='utf-8') as fh:
        fh.write("\n".join(lines) + "\n")
    print(f"लिखा गया: {out_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    build(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else "kumbh_map.py")
