# -*- coding: utf-8 -*-
"""
कुंभ पंजीकरण फॉर्म - 2027 — स्टैंडअलोन विन्यास (यहीं से सब बदलें)
================================================================
◎ यह एक पूर्णतः स्वतंत्र प्रोजेक्ट है — अपनी साइट, अपना डेटाबेस,
  अपना एडमिन पासवर्ड (Render → Environment में ADMIN_PASSWORD रखें)।
◎ KUMBH_MAPPING (संभाग → जिला → आचार्य) kumbh_map.py में है —
  असली डेटा आने पर सिर्फ़ वही फ़ाइल बदलें।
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
from kumbh_map import KUMBH_MAPPING   # संभाग → जिला → आचार्य (kumbh_map.py में)

KUMBH_PAD = ["प्रतिभागी", "अभिभावक", "समिति सदस्य", "आचार्य", "छात्र", "पूर्व छात्र"]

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
        "instruction": "पहले प्रान्त एवं संभाग चुनें, फिर जिला और आचार्य — सूची अपने-आप खुलेगी। * वाले सभी खानों का भरना आवश्यक है।",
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
            {"title": "क. क्षेत्र चयन (सूची से)", "items": [
                {"grp": "क.1", "label": "प्रांत", "fields": [
                    {"id": "prant", "label": "प्रांत (दिल्ली / अन्य)", "short": "प्रांत",
                     "type": "radio", "required": True, "options": ["दिल्ली", "अन्य"]},
                    {"id": "prant_other", "label": "अन्य प्रांत का नाम (लिखें)", "short": "अन्य प्रांत",
                     "type": "text", "required": True,
                     "show_if": "prant", "show_if_value": "अन्य",
                     "placeholder": "अपने प्रांत का नाम लिखें"}]},
                {"grp": "क.2", "label": "संभाग / जिला / आचार्य", "fields": [
                    {"id": "sambhag", "label": "संभाग (चयन करें)", "short": "संभाग",
                     "type": "select", "required": True},
                    {"id": "jila", "label": "जिला (चयन करें)", "short": "जिला",
                     "type": "select", "required": True},
                    {"id": "acharya", "label": "आचार्य का नाम (चयन करें)", "short": "आचार्य",
                     "type": "select", "required": True}]},
            ]},
            {"title": "ख. प्रतिभागी का विवरण", "items": [
                {"grp": "ख.1", "label": "प्रतिभागी विवरण", "fields": [
                    _txt("kendra", "प्र०वि० केन्द्र का नाम", "केन्द्र",
                         placeholder="जैसे — रामनगर प्रतिभा विकास केन्द्र"),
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
