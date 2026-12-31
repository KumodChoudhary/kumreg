# -*- coding: utf-8 -*-
"""
कुंभ पंजीकरण फॉर्म - 2027 — स्टैंडअलोन विन्यास (यहीं से सब बदलें)
================================================================
◎ यह एक पूर्णतः स्वतंत्र प्रोजेक्ट है — अपनी साइट, अपना डेटाबेस,
  अपना एडमिन पासवर्ड (Render → Environment में ADMIN_PASSWORD रखें)।
◎ KUMBH_MAPPING (संभाग → जिला → आचार्य → प्र०वि० केन्द्र) kumbh_map.py में है —
  असली डेटा आने पर सिर्फ़ वही फ़ाइल बदलें (build_pvk_mapping.py से .xlsx से बनती है)।
"""

# ============ संगठन की जानकारी (हेडर में दिखती है) ============
ORG_NAME = "वनवासी रक्षा परिवार फॉउन्डेशन"
ORG_TAGLINE = "वन एवं नगरीय वंचित समाज के उत्थान को समर्पित"
ORG_SUB = "राष्ट्र-रक्षा-यज्ञ अनुष्ठान"

SITE_TITLE = "कुंभ पंजीकरण 2027"

# (इस ऐप में माह-फ़ील्ड नहीं — खाली रखें; कोड के लिए आवश्यक)
CURRENT_MONTH = ""
MONTHS = []

# ============ कुंभ पंजीकरण — सेटिंग्स ============
from kumbh_map import KUMBH_MAPPING   # संभाग → जिला → आचार्य → प्र०वि० केन्द्र (kumbh_map.py में)

KUMBH_PAD = ["प्रतिभागी", "अभिभावक", "समिति सदस्य", "आचार्य", "छात्र", "पूर्व छात्र"]

# प्रांत-स्तर: दिल्ली प्रांत (सूची-मैपिंग) / अन्य प्रांत (पूर्ण मैनुअल)
KUMBH_PRANT_DELHI = "दिल्ली प्रांत"
KUMBH_PRANT_ANYA = "अन्य प्रांत"
KUMBH_PRANTS = [KUMBH_PRANT_DELHI, KUMBH_PRANT_ANYA]

# अन्य प्रांत की सूची — पुराने प्रोजेक्ट (hindi-survey) की PROVINCES से,
# दिल्ली के तीनों प्रांत (उत्तरी/दक्षिणी/पूर्वी) हटाए गए — दिल्ली का अलग फॉर्म है
KUMBH_PRANT_LIST = [
    "उ. असम", "द. असम", "उ. बंग", "द. बंग", "मं. बंग",
    "पू. ओडिशा", "प. ओडिशा", "झारखण्ड", "द. बिहार", "छत्तीसगढ़",
    "ब्रज", "मालवा", "चित्तौड़", "जयपुर", "द. गुजरात",
    "उ. तमिलनाडु", "द. तमिलनाडु",
]

# दिल्ली प्रांत के दो स्वतंत्र प्रकार (टैब) — इन्हीं नामों से Excel डेटा भी बँटता है
KUMBH_MODE_PVK = "प्रतिभा विकास केंद्र"     # संभाग → जिला → आचार्य → प्र०वि० केन्द्र (स्वतः)
KUMBH_MODE_SAMITI = "समिति"                # केवल संभाग → जिला (आचार्य/केन्द्र लागू नहीं)
KUMBH_MODES = [KUMBH_MODE_PVK, KUMBH_MODE_SAMITI]
KUMBH_MODE_ANYA = KUMBH_PRANT_ANYA         # अन्य प्रांत पंजीकरण की mode-मान्यता

# आचार्य-वार सार्वजनिक PDF में मोबाइल नंबर छिपाएँ? (98••••••21)
# True = छिपा रहे (सुरक्षित) · False = पूरा नंबर दिखे
KUMBH_MASK_MOBILE = True


def _txt(fid, label, short, **kw):
    """टेक्स्ट-फ़ील्ड शॉर्टकट"""
    d = {"id": fid, "label": label, "short": short, "type": "text",
         "required": True}
    d.update(kw)
    return d


# ########################################################################
#                            आपका (एकमात्र) फॉर्म
# ########################################################################
SURVEYS = {
    "kumbh": {
        "title": "कुंभ पंजीकरण फॉर्म - 2027",
        "tab": "🙏 कुंभ पंजीकरण 2027",
        "icon": "🙏",
        "desc": "कुंभ 2027 में सम्मिलित होने वाले प्रतिभागियों का पंजीकरण। प्रत्येक प्रतिभागी के लिए अलग-अलग फॉर्म भरें।",
        "instruction": "दिल्ली प्रांत चुनें तो पहले प्रकार (प्रतिभा विकास केंद्र / समिति) चुनें, फिर संभाग-जिला-आचार्य सूची से चुनें — आचार्य चुनते ही प्र०वि० केन्द्र स्वतः भर जाएगा (समिति में केवल संभाग-जिला)। अन्य प्रांत में प्रांत सूची से चुनें, संभाग व जिला स्वयं लिखें (प्र०वि० केन्द्र लागू नहीं)। * वाले सभी खानों का भरना आवश्यक है।",
        "thank_you": "धन्यवाद! आपका पंजीकरण सफलतापूर्वक दर्ज हो गया। कुंभ 2027 में सादर आमंत्रण! 🙏",
        "month_field": False,
        "prov_dropdown": False,
        "custom_template": "kumbh.html",
        "public_download": True,
        "dashboard_row_limit": 200,
        "tracker_field": "sambhag",
        "tracker_expected": list(KUMBH_MAPPING.keys()),
        "tracker_label": "संभाग से पंजीकरण आए",
        "tracker_heading": "📌 कौन-से संभाग से पंजीकरण आए?",
        "stat_total_label": "कुल पंजीकरण",
        "sections": [
            {"title": "क. क्षेत्र चयन", "items": [
                {"grp": "क.1", "label": "प्रांत", "fields": [
                    {"id": "prant", "label": "प्रांत (दिल्ली प्रांत / अन्य प्रांत)",
                     "short": "प्रांत",
                     "type": "radio", "required": True, "options": KUMBH_PRANTS}]},
                {"grp": "क.2", "label": "पंजीकरण का प्रकार (केवल दिल्ली प्रांत)", "fields": [
                    {"id": "mode", "label": "पंजीकरण का प्रकार (प्रतिभा विकास केंद्र / समिति)",
                     "short": "प्रकार",
                     "type": "radio", "required": True, "options": KUMBH_MODES,
                     "show_if": "prant", "show_if_value": KUMBH_PRANT_DELHI}]},
                {"grp": "क.3", "label": "संभाग / जिला / आचार्य", "fields": [
                    {"id": "prant_other", "label": "प्रांत का नाम (लिखें)", "short": "प्रांत नाम",
                     "type": "text", "required": True,
                     "show_if": "prant", "show_if_value": KUMBH_PRANT_ANYA,
                     "placeholder": "अपने प्रांत का नाम लिखें"},
                    {"id": "sambhag", "label": "संभाग", "short": "संभाग",
                     "type": "select", "required": True},
                    {"id": "jila", "label": "जिला", "short": "जिला",
                     "type": "select", "required": True},
                    {"id": "acharya", "label": "आचार्य का नाम (चयन करें)", "short": "आचार्य",
                     "type": "select", "required": True,
                     "show_if": "mode", "show_if_value": KUMBH_MODE_PVK}]},
            ]},
            {"title": "ख. प्रतिभागी का विवरण", "items": [
                {"grp": "ख.1", "label": "प्रतिभागी विवरण", "fields": [
                    {"id": "kendra", "label": "प्र०वि० केन्द्र का नाम", "short": "केन्द्र",
                     "type": "text", "required": True,
                     "show_if": "mode", "show_if_value": KUMBH_MODE_PVK,
                     "placeholder": "जैसे — रामनगर प्रतिभा विकास केन्द्र"},
                    _txt("sthan", "स्थान", "स्थान",
                         placeholder="गाँव / नगर"),
                    _txt("name", "प्रतिभागी का नाम", "प्रतिभागी",
                         placeholder="पूरा नाम"),
                    _txt("mobile", "मोबाइल", "मोबाइल",
                         placeholder="10 अंकों का मोबाइल नंबर"),
                    {"id": "pad", "label": "पद", "short": "पद", "type": "select",
                     "required": True, "options": KUMBH_PAD}]},
            ]},
        ],
    },
}

# ============ एडमिन सेटिंग्स ============
ADMIN_PASSWORD = "admin123"  # असली पासवर्ड Render → Environment में रखें (यह सिर्फ़ फ़ॉलबैक है)
