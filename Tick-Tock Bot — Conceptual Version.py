# -*- coding: utf-8 -*-
"""
=====================================================================
 Tick-Tock Bot — Conceptual Version
 ربات تاک‌تاک — نسخهٔ مفهومی
 School & Academy Gamification | گیمیفیکیشن مدارس و آموزشگاهی
 An ATLAS FBG Accelerator Production
 اثری از شتابدهنده فرا بعد گستران اطلس ATLAS FBG
 email: alifarshbafkhalili@gmail.com
=====================================================================
 REQUIREMENTS / پیش‌نیازها:
     pip install pygame arabic-reshaper python-bidi openpyxl

 SUPPORTED LANGUAGES / زبان‌های پشتیبانی‌شده:
     fa (فارسی), en (English), zh (中文), ru (Русский), ar (العربية)
=====================================================================
"""

import pygame, random, json, os, math, sys

try:
    import arabic_reshaper
    from bidi.algorithm import get_display
    HAS_PERSIAN = True
except ImportError:
    HAS_PERSIAN = False
    print("⚠ pip install arabic-reshaper python-bidi")

try:
    from openpyxl import Workbook, load_workbook
    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False
    print("⚠ pip install openpyxl")


# ============================================================
# Language system / سیستم چندزبانه
# ============================================================
LANG = "fa"

LANG_NAMES = {
    "fa": "فارسی",
    "en": "English",
    "zh": "中文",
    "ru": "Русский",
    "ar": "العربية",
}

T = {
    "game_title": {
        "fa": "ربات تاک‌تاک", "en": "Tick-Tock Bot", "ru": "Тик-Так Бот",
        "zh": "滴答机器人", "ar": "روبوت تيك توك",
    },
    "game_subtitle": {
        "fa": "گیمیفیکیشن مدارس و آموزشگاهی",
        "en": "School & Academy Gamification",
        "ru": "Геймификация школ и академий",
        "zh": "学校与培训机构游戏化",
        "ar": "تطبيق الألعاب التعليمية للمدارس والمعاهد",
    },
    "credit": {
        "fa": "اثری از شتابدهنده فرا بعد گستران اطلس ATLAS FBG",
        "en": "An ATLAS FBG Accelerator Production",
        "ru": "Производство ускорителя ATLAS FBG",
        "zh": "ATLAS FBG 加速器出品",
        "ar": "إنتاج مسرع ATLAS FBG",
    },
    "choose_language": {
        "fa": "زبان خود را انتخاب کنید",
        "en": "Choose your language",
        "ru": "Выберите язык",
        "zh": "请选择语言",
        "ar": "اختر لغتك",
    },
    "click_to_start": {
        "fa": "کلیک کنید یا ESC برای ورود",
        "en": "Click or ESC to start",
        "ru": "Кликните или ESC для входа",
        "zh": "点击或按 ESC 进入",
        "ar": "انقر أو ESC للبدء",
    },
    "choose_subject": {
        "fa": "یک درس را انتخاب کنید:",
        "en": "Choose a subject:",
        "ru": "Выберите предмет:",
        "zh": "请选择科目：",
        "ar": "اختر مادة دراسية:",
    },
    "choose_speed": {
        "fa": "سطح سرعت را انتخاب کنید:",
        "en": "Choose speed level:",
        "ru": "Выберите скорость:",
        "zh": "选择速度等级：",
        "ar": "اختر مستوى السرعة:",
    },
    "subject_label": {
        "fa": "درس", "en": "Subject", "ru": "Предмет", "zh": "科目", "ar": "المادة",
    },
    "question_count": {
        "fa": "سؤال", "en": "questions", "ru": "вопросов", "zh": "题", "ar": "سؤال",
    },
    "page": {
        "fa": "صفحه", "en": "Page", "ru": "Страница", "zh": "页", "ar": "صفحة",
    },
    "of": {
        "fa": "از", "en": "of", "ru": "из", "zh": "共", "ar": "من",
    },
    "load_excel": {
        "fa": "بارگذاری اکسل (E)", "en": "Load Excel (E)", "ru": "Загрузить Excel (E)",
        "zh": "加载 Excel (E)", "ar": "تحميل Excel (E)",
    },
    "download_sample": {
        "fa": "دانلود نمونه (T)", "en": "Download Sample (T)", "ru": "Скачать шаблон (T)",
        "zh": "下载模板 (T)", "ar": "تنزيل نموذج (T)",
    },
    "reset_default": {
        "fa": "بازگشت به پیش‌فرض (R)", "en": "Reset Defaults (R)", "ru": "Сброс (R)",
        "zh": "恢复默认 (R)", "ar": "استعادة الافتراضي (R)",
    },
    "change_language": {
        "fa": "تغییر زبان (L)", "en": "Change Language (L)", "ru": "Сменить язык (L)",
        "zh": "更改语言 (L)", "ar": "تغيير اللغة (L)",
    },
    "score": {
        "fa": "امتیاز", "en": "Score", "ru": "Счёт", "zh": "分数", "ar": "النقاط",
    },
    "high_score": {
        "fa": "رکورد", "en": "High Score", "ru": "Рекорд", "zh": "最高分", "ar": "الرقم القياسي",
    },
    "stage": {
        "fa": "مرحله", "en": "Stage", "ru": "Этап", "zh": "阶段", "ar": "المرحلة",
    },
    "speed_label": {
        "fa": "سرعت", "en": "Speed", "ru": "Скорость", "zh": "速度", "ar": "السرعة",
    },
    "time": {
        "fa": "زمان", "en": "Time", "ru": "Время", "zh": "时间", "ar": "الوقت",
    },
    "seconds": {
        "fa": "ثانیه", "en": "sec", "ru": "сек", "zh": "秒", "ar": "ثانية",
    },
    "mult": {
        "fa": "ضریب", "en": "Multiplier", "ru": "Множитель", "zh": "倍率", "ar": "المضاعف",
    },
    "easy": {"fa": "آسان", "en": "Easy", "ru": "Легко", "zh": "简单", "ar": "سهل"},
    "medium": {"fa": "متوسط", "en": "Medium", "ru": "Средне", "zh": "中等", "ar": "متوسط"},
    "hard": {"fa": "دشوار", "en": "Hard", "ru": "Сложно", "zh": "困难", "ar": "صعب"},
    "speed_names": {
        "fa": ["آرام", "متوسط", "سریع"],
        "en": ["Slow", "Medium", "Fast"],
        "ru": ["Медленно", "Средне", "Быстро"],
        "zh": ["慢", "中", "快"],
        "ar": ["بطيء", "متوسط", "سريع"],
    },
    "speed_desc": {
        "fa": ["مناسب یادگیری", "تعادل چالش", "برای باتجربه‌ها"],
        "en": ["For learning", "Balanced challenge", "For experts"],
        "ru": ["Для обучения", "Сбалансированный вызов", "Для опытных"],
        "zh": ["适合学习", "平衡挑战", "适合高手"],
        "ar": ["للتعلم", "تحدٍ متوازن", "للخبراء"],
    },
    "pause_title": {
        "fa": "توقف بازی", "en": "Paused", "ru": "Пауза", "zh": "暂停", "ar": "إيقاف مؤقت",
    },
    "continue_btn": {
        "fa": "ادامه (Enter)", "en": "Continue (Enter)", "ru": "Продолжить (Enter)",
        "zh": "继续 (Enter)", "ar": "متابعة (Enter)",
    },
    "restart_btn": {
        "fa": "شروع مجدد (R)", "en": "Restart (R)", "ru": "Заново (R)",
        "zh": "重新开始 (R)", "ar": "إعادة (R)",
    },
    "menu_btn": {
        "fa": "بازگشت به منو (M)", "en": "Back to Menu (M)", "ru": "В меню (M)",
        "zh": "返回菜单 (M)", "ar": "القائمة (M)",
    },
    "gameover_title": {
        "fa": "پایان مأموریت", "en": "Mission Over", "ru": "Миссия завершена",
        "zh": "任务结束", "ar": "انتهت المهمة",
    },
    "edu_score": {
        "fa": "نمرهٔ آموزشی", "en": "Educational Score", "ru": "Учебный балл",
        "zh": "教育分", "ar": "الدرجة التعليمية",
    },
    "game_score": {
        "fa": "امتیاز بازی", "en": "Game Score", "ru": "Игровой счёт",
        "zh": "游戏分", "ar": "نقاط اللعبة",
    },
    "final_score": {
        "fa": "امتیاز نهایی", "en": "Final Score", "ru": "Итоговый балл",
        "zh": "最终得分", "ar": "الدرجة النهائية",
    },
    "of_100": {
        "fa": "از ۱۰۰", "en": "out of 100", "ru": "из 100", "zh": "满分 100", "ar": "من 100",
    },
    "of_1000": {
        "fa": "از ۱۰۰۰", "en": "out of 1000", "ru": "из 1000", "zh": "满分 1000", "ar": "من 1000",
    },
    "correct_answers": {
        "fa": "پاسخ‌های درست", "en": "Correct", "ru": "Верных", "zh": "正确", "ar": "الصحيحة",
    },
    "wrong_answers": {
        "fa": "اشتباه", "en": "Wrong", "ru": "Неверных", "zh": "错误", "ar": "الخاطئة",
    },
    "total_answers": {
        "fa": "کل", "en": "Total", "ru": "Всего", "zh": "总计", "ar": "المجموع",
    },
    "lives_left": {
        "fa": "جان باقی‌مانده", "en": "Lives Left", "ru": "Осталось жизней",
        "zh": "剩余生命", "ar": "الأرواح المتبقية",
    },
    "stars_used": {
        "fa": "ستارهٔ مصرف‌شده", "en": "Stars Used", "ru": "Использовано звёзд",
        "zh": "已用星星", "ar": "النجوم المستخدمة",
    },
    "stage_reached": {
        "fa": "مرحلهٔ رسیده", "en": "Stage Reached", "ru": "Достигнутый этап",
        "zh": "到达阶段", "ar": "المرحلة التي وصلت إليها",
    },
    "your_record": {
        "fa": "رکورد شما", "en": "Your Record", "ru": "Ваш рекорд",
        "zh": "你的纪录", "ar": "رقمك القياسي",
    },
    "wrong_star": {
        "fa": "اشتباه! یک ستاره مصرف شد — دوباره تلاش کن",
        "en": "Wrong! A star was used — try again",
        "ru": "Неверно! Потрачена звезда — попробуйте снова",
        "zh": "错误！消耗一颗星星 — 再试一次",
        "ar": "خطأ! تم استخدام نجمة — حاول مرة أخرى",
    },
    "timeout_star": {
        "fa": "زمان تمام شد! یک ستاره مصرف شد — دوباره",
        "en": "Time's up! A star was used — try again",
        "ru": "Время вышло! Потрачена звезда — попробуйте снова",
        "zh": "时间到！消耗一颗星星 — 再试一次",
        "ar": "انتهى الوقت! تم استخدام نجمة — حاول مرة أخرى",
    },
    "space_continue": {
        "fa": "SPACE → ادامه", "en": "SPACE → continue", "ru": "SPACE → далее",
        "zh": "SPACE → 继续", "ar": "SPACE → متابعة",
    },
    "second_try_warn": {
        "fa": "⚠ این دومین تلاش شماست. پاسخ اشتباه = از دست دادن جان",
        "en": "⚠ This is your second try. Wrong answer = lose a life",
        "ru": "⚠ Это вторая попытка. Неверный ответ = потеря жизни",
        "zh": "⚠ 这是第二次尝试。答错 = 失去一条生命",
        "ar": "⚠ هذه محاولتك الثانية. الإجابة الخاطئة = فقدان روح",
    },
    "star_hint": {
        "fa": "ستاره‌های شما", "en": "Your stars", "ru": "Ваши звёзды",
        "zh": "你的星星", "ar": "نجومك",
    },
    "star_hint2": {
        "fa": "پاسخ اشتباه با ستاره جبران می‌شود",
        "en": "Wrong answers can be recovered with stars",
        "ru": "Неверный ответ можно исправить звездой",
        "zh": "答错可用星星弥补",
        "ar": "يمكن تعويض الإجابة الخاطئة بالنجوم",
    },
    "final_note": {
        "fa": "امتیاز نهایی = نمرهٔ آموزشی×۰.۶ + امتیاز بازی نرمال‌شده×۰.۴",
        "en": "Final = Educational×0.6 + Normalized Game×0.4",
        "ru": "Итог = Учебный×0.6 + Норм. игровой×0.4",
        "zh": "最终 = 教育分×0.6 + 归一化游戏分×0.4",
        "ar": "النهائي = التعليمي×0.6 + اللعبة المُطبَّعة×0.4",
    },
    "reason_lives": {
        "fa": "کم شدن جان", "en": "Out of lives", "ru": "Кончились жизни",
        "zh": "生命耗尽", "ar": "نفاد الأرواح",
    },
    "reason_collision": {
        "fa": "برخورد با مانع", "en": "Hit an obstacle", "ru": "Столкновение с препятствием",
        "zh": "撞到障碍", "ar": "اصطدام بعائق",
    },
    "reason_wrong": {
        "fa": "پاسخ‌های اشتباه", "en": "Wrong answers", "ru": "Неверные ответы",
        "zh": "错误答案", "ar": "إجابات خاطئة",
    },
    "tip_speed": {
        "fa": "۱/۲/۳ بزنید یا ESC برای بازگشت",
        "en": "Press 1/2/3 or ESC to go back",
        "ru": "Нажмите 1/2/3 или ESC для возврата",
        "zh": "按 1/2/3 或 ESC 返回",
        "ar": "اضغط 1/2/3 أو ESC للعودة",
    },
    "no_valid_q": {
        "fa": "هیچ سؤال معتبری یافت نشد", "en": "No valid questions found",
        "ru": "Действительных вопросов не найдено", "zh": "未找到有效题目",
        "ar": "لم يتم العثور على أسئلة صالحة",
    },
    "excel_added": {
        "fa": "سؤال از اکسل اضافه شد", "en": "questions added from Excel",
        "ru": "вопросов добавлено из Excel", "zh": "题目已从 Excel 添加",
        "ar": "سؤال تمت إضافته من Excel",
    },
    "errors": {
        "fa": "خطا", "en": "errors", "ru": "ошибок", "zh": "错误", "ar": "أخطاء",
    },
    "sample_created": {
        "fa": "فایل نمونه ساخته شد", "en": "Sample file created",
        "ru": "Шаблон создан", "zh": "模板已生成", "ar": "تم إنشاء الملف النموذجي",
    },
    "defaults_restored": {
        "fa": "سؤالات پیش‌فرض بازگردانی شد", "en": "Default questions restored",
        "ru": "Вопросы по умолчанию восстановлены", "zh": "默认题库已恢复",
        "ar": "تمت استعادة الأسئلة الافتراضية",
    },
    "no_openpyxl": {
        "fa": "openpyxl نصب نیست", "en": "openpyxl is not installed",
        "ru": "openpyxl не установлен", "zh": "未安装 openpyxl",
        "ar": "openpyxl غير مثبت",
    },
}

SUBJECT_NAMES = {
    "fa": {"ریاضی": "ریاضی", "علوم": "علوم", "فارسی": "فارسی",
           "مطالعات اجتماعی": "مطالعات اجتماعی", "عربی": "عربی"},
    "en": {"ریاضی": "Mathematics", "علوم": "Science", "فارسی": "Persian",
           "مطالعات اجتماعی": "Social Studies", "عربی": "Arabic"},
    "ru": {"ریاضی": "Математика", "علوم": "Естествознание", "فارسی": "Персидский",
           "مطالعات اجتماعی": "Обществознание", "عربی": "Арабский"},
    "zh": {"ریاضی": "数学", "علوم": "科学", "فارسی": "波斯语",
           "مطالعات اجتماعی": "社会研究", "عربی": "阿拉伯语"},
    "ar": {"ریاضی": "الرياضيات", "علوم": "العلوم", "فارسی": "الفارسية",
           "مطالعات اجتماعی": "الدراسات الاجتماعية", "عربی": "العربية"},
}

THEME_NAMES = {
    "fa": ["آغاز مأموریت", "شهر آلوده", "منطقهٔ صنعتی", "آخرین فرصت", "نجات زمین"],
    "en": ["Mission Start", "Polluted City", "Industrial Zone", "Last Chance", "Earth Rescue"],
    "ru": ["Начало миссии", "Загрязнённый город", "Промзона", "Последний шанс", "Спасение Земли"],
    "zh": ["任务开始", "污染城市", "工业区", "最后机会", "拯救地球"],
    "ar": ["بداية المهمة", "مدينة ملوثة", "المنطقة الصناعية", "الفرصة الأخيرة", "إنقاذ الأرض"],
}

QUIZ_CORRECT_MSG = {
    "fa": "آفرین! +۱۰۰ امتیاز و +۱ جون",
    "en": "Great! +100 points & +1 life",
    "ru": "Отлично! +100 очков и +1 жизнь",
    "zh": "太棒了！+100 分，+1 生命",
    "ar": "أحسنت! +100 نقطة و +1 روح",
}
QUIZ_WRONG_MSG = {
    "fa": "جواب درست: {ans}",
    "en": "Correct answer: {ans}",
    "ru": "Правильный ответ: {ans}",
    "zh": "正确答案：{ans}",
    "ar": "الإجابة الصحيحة: {ans}",
}
QUIZ_TIMEOUT_MSG = {
    "fa": "زمان تمام شد! جواب درست: {ans}",
    "en": "Time's up! Correct answer: {ans}",
    "ru": "Время вышло! Правильный ответ: {ans}",
    "zh": "时间到！正确答案：{ans}",
    "ar": "انتهى الوقت! الإجابة الصحيحة: {ans}",
}


def tr(key):
    v = T.get(key)
    if isinstance(v, dict):
        return v.get(LANG, v.get("fa", key))
    return str(v)


def fa(text):
    """
    Apply Persian/Arabic shaping ONLY for fa and ar.
    اعمال شکل‌دهی فارسی/عربی فقط برای fa و ar.
    """
    if LANG not in ("fa", "ar"):
        return str(text)
    if not HAS_PERSIAN:
        return str(text)
    try:
        return get_display(arabic_reshaper.reshape(str(text)))
    except Exception:
        return str(text)


def fa_num(n):
    s = str(n)
    if LANG == "fa":
        return s.translate(str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹"))
    if LANG == "ar":
        return s.translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))
    return s


def subject_name(raw):
    return SUBJECT_NAMES.get(LANG, SUBJECT_NAMES["fa"]).get(raw, raw)


def theme_name(idx):
    return THEME_NAMES.get(LANG, THEME_NAMES["fa"])[idx]


# ============================================================
# Settings / تنظیمات
# ============================================================
BASE_W, BASE_H = 1000, 560
FPS = 60
GROUND_Y = BASE_H - 80

START_LIVES = 3
MAX_LIVES = 5
STAR_LIMIT = 5

SPEED_LEVELS = [
    {"mult": 1.0, "base": 6,  "color": (70, 160, 90),  "dark": (50, 120, 65)},
    {"mult": 1.5, "base": 8,  "color": (215, 165, 55), "dark": (170, 125, 40)},
    {"mult": 2.0, "base": 11, "color": (205, 75, 75),  "dark": (155, 50, 50)},
]
DIFFICULTY_TIME = {"easy": 20, "medium": 12, "hard": 7}
THEME_THRESHOLD = 300
SCORES_FILE = "tick_tock_scores.json"

THEMES = [
    {"sky_top": (135, 200, 235), "sky_bot": (200, 230, 250),
     "ground": (170, 140, 95), "ground_dark": (130, 100, 60),
     "sun": (255, 225, 110), "cloud": (255, 255, 255)},
    {"sky_top": (160, 145, 125), "sky_bot": (210, 190, 160),
     "ground": (120, 100, 80), "ground_dark": (85, 70, 55),
     "sun": (210, 160, 100), "cloud": (190, 180, 170)},
    {"sky_top": (170, 110, 70),  "sky_bot": (220, 160, 100),
     "ground": (90, 70, 55),   "ground_dark": (60, 45, 35),
     "sun": (240, 140, 80), "cloud": (180, 130, 100)},
    {"sky_top": (90, 50, 70),    "sky_bot": (150, 90, 90),
     "ground": (70, 55, 50),   "ground_dark": (45, 35, 30),
     "sun": (200, 100, 90), "cloud": (130, 90, 100)},
    {"sky_top": (110, 200, 180), "sky_bot": (220, 245, 200),
     "ground": (110, 170, 90), "ground_dark": (80, 130, 60),
     "sun": (255, 240, 130), "cloud": (255, 255, 255)},
]

_RAW_QUESTIONS = {
    "ریاضی": [
        ("حاصل (-۵) + ۸ کدام است؟", ["۳", "-۳", "۱۳", "-۱۳"], 0, "easy", "۸ − ۵ = ۳"),
        ("حاصل ۷ − ۱۲ کدام است؟", ["۵", "-۵", "۱۹", "-۱۹"], 1, "easy", "۷ − ۱۲ = −۵"),
        ("اگر x + 3 = 10 باشد، x چند است؟", ["۵", "۶", "۷", "۸"], 2, "easy", "x = 10 − 3 = 7"),
        ("مساحت مربعی به ضلع ۶ چند است؟", ["۱۲", "۲۴", "۳۶", "۶۴"], 2, "easy", "ضلع × ضلع = ۳۶"),
        ("حاصل ۲³ چند است؟", ["۴", "۶", "۸", "۹"], 2, "easy", "۲×۲×۲ = ۸"),
        ("کدام عدد اول است؟", ["۹", "۱۵", "۱۷", "۲۱"], 2, "medium", "۱۷ فقط بر ۱ و خودش بخش‌پذیر است"),
        ("حاصل (-۳) × (-۴) کدام است؟", ["-۱۲", "۱۲", "-۷", "۷"], 1, "medium", "منفی × منفی = مثبت"),
        ("محیط مستطیل با ابعاد ۴ و ۷ چند است؟", ["۱۱", "۲۲", "۲۸", "۳۲"], 1, "medium", "۲×(۴+۷) = ۲۲"),
        ("ب.م.م ۱۲ و ۱۸ چند است؟", ["۲", "۳", "۶", "۱۲"], 2, "medium", "بزرگ‌ترین مقسوم‌علیه مشترک ۶ است"),
        ("۱۵٪ از ۲۰۰ چند است؟", ["۱۵", "۲۰", "۲۵", "۳۰"], 3, "medium", "۰.۱۵×۲۰۰ = ۳۰"),
    ],
    "علوم": [
        ("کدام اندامک مسئول تولید انرژی در سلول است؟", ["هسته", "میتوکندری", "ریبوزوم", "واکوئل"], 1, "medium", "میتوکندری مرکز تولید ATP است"),
        ("واحد اندازه‌گیری نیرو در SI چیست؟", ["کیلوگرم", "نیوتن", "ژول", "وات"], 1, "easy", "نیوتن یکای نیرو است"),
        ("کدام حالت ماده حجم ثابت دارد؟", ["گاز", "مایع", "پلاسما", "همه"], 1, "medium", "مایع حجم ثابت، شکل متغیر دارد"),
        ("بزرگ‌ترین سیارهٔ منظومهٔ شمسی؟", ["زمین", "زحل", "مشتری", "نپتون"], 2, "easy", "مشتری بزرگ‌ترین است"),
        ("در فتوسنتز کدام گاز مصرف می‌شود؟", ["اکسیژن", "نیتروژن", "کربن‌دی‌اکسید", "هلیوم"], 2, "easy", "گیاه CO₂ مصرف و O₂ تولید می‌کند"),
        ("بیشترین بخش هوا از چه گازی است؟", ["اکسیژن", "نیتروژن", "آرگون", "کربن‌دی‌اکسید"], 1, "medium", "حدود ۷۸٪ نیتروژن"),
        ("کدام تغییر شیمیایی است؟", ["ذوب یخ", "زنگ زدن آهن", "خرد شدن شیشه", "تبخیر آب"], 1, "medium", "زنگ‌زدن تغییر شیمیایی است"),
        ("جاذبهٔ زمین به کدام سمت است؟", ["بالا", "مرکز زمین", "افقی", "تصادفی"], 1, "easy", "جاذبه به سمت مرکز زمین"),
        ("کدام اندام غذا را هضم نمی‌کند؟", ["معده", "روده باریک", "مری", "روده بزرگ"], 2, "hard", "مری فقط لولهٔ عبور است"),
        ("واحد جرم در SI چیست؟", ["گرم", "کیلوگرم", "پوند", "نیوتن"], 1, "easy", "یکای جرم کیلوگرم است"),
    ],
    "فارسی": [
        ("در «کتاب را خواندم»، «کتاب» چه نقشی دارد؟", ["نهاد", "مفعول", "متمم", "مسند"], 1, "easy", "کتاب مفعول است"),
        ("جمع «درخت» کدام است؟", ["درخته", "درختان", "درخت‌ها", "درختی"], 1, "easy", "درختان یا درخت‌ها"),
        ("مترادف «شاد» چیست؟", ["غمگین", "خوشحال", "خسته", "عصبانی"], 1, "easy", "شاد = خوشحال"),
        ("زمان فعل «خواندم»؟", ["حال", "گذشته", "آینده", "مستقبل"], 1, "easy", "خواندم = گذشته"),
        ("در «علی رفت»، «علی» چه نقشی دارد؟", ["نهاد", "مفعول", "متمم", "مسند"], 0, "easy", "علی نهاد است"),
        ("متضاد «بزرگ» چیست؟", ["کوچک", "بلند", "زیاد", "کم"], 0, "easy", "بزرگ ↔ کوچک"),
        ("در «گل زیباست»، «زیبا» چه نوع کلمه‌ای است؟", ["اسم", "فعل", "صفت", "قید"], 2, "medium", "زیبا صفت است"),
        ("جمع «کتاب» کدام است؟", ["کتابا", "کتب", "کتابین", "کاتبان"], 1, "easy", "کتب جمع مکسر کتاب"),
        ("در «او به مدرسه رفت»، «مدرسه» چه نقشی دارد؟", ["نهاد", "مفعول", "متمم", "مسند"], 2, "medium", "با «به» متمم است"),
        ("کدام جمله پرسشی است؟", ["برو خانه", "کجا می‌روی؟", "او آمد", "کتاب بخوان"], 1, "easy", "علامت سؤال دارد"),
    ],
    "مطالعات اجتماعی": [
        ("پایتخت ایران کجاست؟", ["شیراز", "تهران", "اصفهان", "تبریز"], 1, "easy", "تهران پایتخت است"),
        ("بزرگ‌ترین دریاچهٔ شمال ایران؟", ["خلیج فارس", "دریای عمان", "دریای خزر", "دریای سرخ"], 2, "easy", "دریای خزر در شمال"),
        ("خشک‌ترین بیابان ایران؟", ["کویر مرکزی", "بیابان لوت", "بیابان نمک", "کویر اردکان"], 1, "medium", "لوت گرم‌ترین و خشک‌ترین است"),
        ("کدام منبع تجدیدپذیر است؟", ["نفت", "زغال‌سنگ", "انرژی خورشیدی", "گاز طبیعی"], 2, "medium", "خورشید تجدیدپذیر است"),
        ("ایران در کدام قاره است؟", ["اروپا", "آفریقا", "آسیا", "اقیانوسیه"], 2, "easy", "ایران در آسیا"),
        ("بیشترین جمعیت ایران در چه سکونتگاهی؟", ["روستا", "شهر", "عشایر", "یکسان"], 1, "easy", "اکثر جمعیت شهرنشین"),
        ("جنگل‌های شمال ایران چه نوعی هستند؟", ["سوزنی‌برگ", "پهن‌برگ", "مخلوط", "حرا"], 1, "medium", "جنگل‌های هیرکانی پهن‌برگ"),
        ("کدام کشور همسایهٔ شرقی ایران است؟", ["ترکیه", "عراق", "افغانستان", "ارمنستان"], 2, "easy", "افغانستان در شرق"),
        ("بزرگ‌ترین واحد تقسیمات کشوری؟", ["بخش", "شهرستان", "استان", "دهستان"], 2, "easy", "استان بزرگ‌ترین واحد"),
        ("بیشترین مصرف آب در ایران کدام بخش؟", ["صنعت", "شرب", "کشاورزی", "خدمات"], 2, "medium", "حدود ۹۰٪ کشاورزی"),
    ],
    "عربی": [
        ("معنی «مَدْرَسَة» چیست؟", ["خانه", "مدرسه", "مسجد", "بازار"], 1, "easy", "مدرسه محل درس است"),
        ("معنی «کِتاب» چیست؟", ["کتاب", "قلم", "میز", "دفتر"], 0, "easy", "کتاب = کتاب"),
        ("جمع «طالِب» کدام است؟", ["طالبات", "طُلّاب", "طالبون", "طلیب"], 1, "medium", "طالب → طُلّاب"),
        ("«البَیت» یعنی چه؟", ["خانه", "مدرسه", "مسجد", "باغ"], 0, "easy", "بیت = خانه"),
        ("کدام یک ضمیر است؟", ["هُوَ", "کِتاب", "قَلَم", "باب"], 0, "medium", "هُوَ ضمیر «او»"),
        ("معنی «قَلَم» چیست؟", ["کتاب", "خودکار", "میز", "در"], 1, "easy", "قلم = خودکار"),
        ("«مُعَلِّم» یعنی چه؟", ["دانش‌آموز", "معلم", "مدیر", "پدر"], 1, "easy", "معلم = مُعَلِّم"),
        ("جمع «مُعَلِّم» کدام است؟", ["معلمین", "مُعَلِّمون", "معالم", "معلمی"], 1, "medium", "جمع مذکر سالم"),
        ("«کَتَبَ» یعنی چه؟", ["خواند", "نوشت", "رفت", "آمد"], 1, "easy", "کَتَبَ = نوشت"),
        ("«ماء» یعنی چه؟", ["آب", "خاک", "هوا", "آتش"], 0, "easy", "ماء = آب"),
    ],
}


def build_default_questions():
    bank = {}
    for subject, items in _RAW_QUESTIONS.items():
        for q, opts, idx, diff, expl in items:
            bank.setdefault(subject, []).append({
                "subject": subject, "question": q, "options": list(opts),
                "correct": idx, "difficulty": diff, "explanation": expl,
            })
    return bank


# ============================================================
# Font management / مدیریت فونت
# ============================================================
_FONT_CACHE = {}

FONT_CANDIDATES = {
    "fa": [
        "Vazirmatn-Regular.ttf", "Vazirmatn-Medium.ttf", "Vazirmatn-Bold.ttf",
        "C:/Windows/Fonts/tahomabd.ttf", "C:/Windows/Fonts/tahoma.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "/System/Library/Fonts/Supplemental/Tahoma.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
    ],
    "ar": [
        "Vazirmatn-Regular.ttf", "C:/Windows/Fonts/tahomabd.ttf",
        "C:/Windows/Fonts/tahoma.ttf", "C:/Windows/Fonts/arial.ttf",
        "/System/Library/Fonts/Supplemental/Tahoma.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Regular.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
    ],
    "en": [
        "C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/segoeui.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    ],
    "ru": [
        "C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/segoeui.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ],
    "zh": [
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/msyhbd.ttc",
        "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/simsun.ttc",
        "C:/Windows/Fonts/msjh.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Light.ttc",
        "/Library/Fonts/Arial Unicode.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf",
    ],
}


def _find_font_file(lang):
    for p in FONT_CANDIDATES.get(lang, []):
        if os.path.exists(p):
            return p
    return None


def load_font(size, bold=False, lang=None):
    if lang is None:
        lang = LANG
    key = (size, bold, lang)
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    path = _find_font_file(lang)
    font = None
    if path:
        try:
            font = pygame.font.Font(path, size)
        except Exception:
            font = None
    if font is None:
        try:
            font = pygame.font.SysFont("arial", size, bold=bold)
        except Exception:
            font = pygame.font.Font(None, size)
    _FONT_CACHE[key] = font
    return font


def reload_fonts_for_language():
    _FONT_CACHE.clear()


def has_chinese_font():
    return _find_font_file("zh") is not None


def make_gradient(w, h, top, bot):
    surf = pygame.Surface((w, h))
    for y in range(h):
        t = y / max(1, h - 1)
        r = int(top[0]*(1-t) + bot[0]*t)
        g = int(top[1]*(1-t) + bot[1]*t)
        b = int(top[2]*(1-t) + bot[2]*t)
        pygame.draw.line(surf, (r, g, b), (0, y), (w, y))
    return surf


def load_scores():
    if os.path.exists(SCORES_FILE):
        try:
            with open(SCORES_FILE, "r", encoding="utf-8") as f:
                return {"high": int(json.load(f).get("high", 0))}
        except Exception:
            pass
    return {"high": 0}


def save_scores(d):
    try:
        with open(SCORES_FILE, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("save error:", e)


EXCEL_COLUMNS = ["subject", "grade", "topic", "question",
                 "option_a", "option_b", "option_c", "option_d",
                 "correct_answer", "difficulty", "explanation"]


def excel_to_bank(path):
    if not HAS_EXCEL:
        return {}, ["openpyxl not installed"]
    errors, bank = [], {}
    try:
        wb = load_workbook(path, data_only=True)
    except Exception as e:
        return {}, [f"open error: {e}"]
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}, ["empty file"]
    header = [str(c).strip().lower() if c else "" for c in rows[0]]
    for r in ["subject", "question", "option_a", "option_b", "option_c",
              "option_d", "correct_answer", "difficulty"]:
        if r not in header:
            return {}, [f"missing column: {r}"]
    idx = {name: i for i, name in enumerate(header) if name}
    for i, row in enumerate(rows[1:], start=2):
        if all(c is None or str(c).strip() == "" for c in row):
            continue
        try:
            def g(k):
                j = idx.get(k)
                if j is None or j >= len(row):
                    return ""
                v = row[j]
                return "" if v is None else str(v).strip()
            subject = g("subject")
            question = g("question")
            oa, ob, oc, od = g("option_a"), g("option_b"), g("option_c"), g("option_d")
            ca, diff = g("correct_answer").upper(), g("difficulty").lower()
            expl = g("explanation")
            if not subject or not question:
                errors.append(f"row {i}: empty subject/question"); continue
            if not (oa and ob and oc and od):
                errors.append(f"row {i}: empty option"); continue
            if ca not in ("A", "B", "C", "D"):
                errors.append(f"row {i}: answer must be A/B/C/D"); continue
            if diff not in ("easy", "medium", "hard"):
                errors.append(f"row {i}: invalid difficulty"); continue
            bank.setdefault(subject, []).append({
                "subject": subject, "question": question,
                "options": [oa, ob, oc, od], "correct": "ABCD".index(ca),
                "difficulty": diff, "explanation": expl or "",
            })
        except Exception as e:
            errors.append(f"row {i}: {e}")
    return bank, errors


def generate_excel_template(path):
    if not HAS_EXCEL:
        return False, "openpyxl not installed"
    try:
        wb = Workbook(); ws = wb.active; ws.title = "questions"
        ws.append(EXCEL_COLUMNS)
        for subject, items in _RAW_QUESTIONS.items():
            for q, opts, idx, diff, expl in items:
                ws.append([subject, "7", "", q, opts[0], opts[1], opts[2],
                           opts[3], "ABCD"[idx], diff, expl])
        wb.save(path)
        return True, path
    except Exception as e:
        return False, str(e)


def open_file_dialog(title, save=False, default_name="questions.xlsx"):
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk(); root.withdraw()
        path = (filedialog.asksaveasfilename(
                    title=title, defaultextension=".xlsx", initialfile=default_name,
                    filetypes=[("Excel", "*.xlsx")]) if save
                else filedialog.askopenfilename(
                    title=title, filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")]))
        root.destroy()
        return path or None
    except Exception as e:
        print("dialog error:", e)
        return None


# ============================================================
# Flag drawing / رسم پرچم‌ها
# ============================================================
def draw_flag(surf, x, y, w, h, lang):
    if lang == "fa":
        band = h // 3
        pygame.draw.rect(surf, (35, 130, 70), (x, y, w, band))
        pygame.draw.rect(surf, (255, 255, 255), (x, y + band, w, band))
        pygame.draw.rect(surf, (200, 50, 50), (x, y + 2 * band, w, h - 2 * band))
        cx = x + w // 2
        cy = y + h // 2
        red = (200, 50, 50)
        pygame.draw.rect(surf, red, (cx - 2, cy - band // 3, 4, (2 * band) // 3))
        pygame.draw.arc(surf, red,
                        (cx - band // 2, cy - band // 3, band // 2, (2 * band) // 3),
                        -math.pi / 2, math.pi / 2, 3)
        pygame.draw.arc(surf, red,
                        (cx, cy - band // 3, band // 2, (2 * band) // 3),
                        math.pi / 2, 3 * math.pi / 2, 3)
        pygame.draw.circle(surf, red, (cx, cy - band // 3 - 3), 3)
        pygame.draw.rect(surf, (60, 60, 60), (x, y, w, h), 2)

    elif lang == "en":
        pygame.draw.rect(surf, (0, 60, 145), (x, y, w, h))
        pygame.draw.line(surf, (255, 255, 255), (x, y), (x + w, y + h), max(4, h // 5))
        pygame.draw.line(surf, (255, 255, 255), (x + w, y), (x, y + h), max(4, h // 5))
        pygame.draw.line(surf, (200, 20, 30), (x, y), (x + w, y + h), max(2, h // 10))
        pygame.draw.line(surf, (200, 20, 30), (x + w, y), (x, y + h), max(2, h // 10))
        pygame.draw.rect(surf, (255, 255, 255), (x + w // 2 - h // 5, y, h // 2.5, h))
        pygame.draw.rect(surf, (255, 255, 255), (x, y + h // 2 - h // 5, w, h // 2.5))
        pygame.draw.rect(surf, (200, 20, 30), (x + w // 2 - h // 8, y, h // 4, h))
        pygame.draw.rect(surf, (200, 20, 30), (x, y + h // 2 - h // 8, w, h // 4))
        pygame.draw.rect(surf, (60, 60, 60), (x, y, w, h), 2)

    elif lang == "zh":
        pygame.draw.rect(surf, (200, 30, 30), (x, y, w, h))
        cx = x + int(w * 0.22)
        cy = y + int(h * 0.28)
        r = int(h * 0.18)
        _star_poly(surf, cx, cy, r, (255, 220, 40))
        for sx, sy in [(0.40, 0.16), (0.50, 0.30), (0.50, 0.48), (0.40, 0.62)]:
            _star_poly(surf, x + int(w * sx), y + int(h * sy),
                       max(3, int(h * 0.07)), (255, 220, 40))
        pygame.draw.rect(surf, (60, 60, 60), (x, y, w, h), 2)

    elif lang == "ru":
        band = h // 3
        pygame.draw.rect(surf, (255, 255, 255), (x, y, w, band))
        pygame.draw.rect(surf, (30, 60, 160), (x, y + band, w, band))
        pygame.draw.rect(surf, (200, 30, 30), (x, y + 2 * band, w, h - 2 * band))
        pygame.draw.rect(surf, (60, 60, 60), (x, y, w, h), 2)

    elif lang == "ar":
        band = h // 3
        pygame.draw.rect(surf, (30, 30, 30), (x, y, w, band))
        pygame.draw.rect(surf, (255, 255, 255), (x, y + band, w, band))
        pygame.draw.rect(surf, (20, 100, 50), (x, y + 2 * band, w, h - 2 * band))
        pygame.draw.polygon(surf, (200, 30, 30),
                            [(x, y), (x + w // 3, y + h // 2), (x, y + h)])
        pygame.draw.rect(surf, (60, 60, 60), (x, y, w, h), 2)


def _star_poly(surf, cx, cy, r, col):
    pts = []
    for i in range(10):
        a = math.radians(i * 36 - 90)
        rr = r if i % 2 == 0 else r * 0.4
        pts.append((cx + math.cos(a) * rr, cy + math.sin(a) * rr))
    pygame.draw.polygon(surf, col, pts)


def draw_language_switch_icon(surf, cx, cy, size=18):
    r = size
    pygame.draw.circle(surf, (240, 240, 250), (cx, cy), r)
    pygame.draw.circle(surf, (60, 80, 120), (cx, cy), r, 2)
    pygame.draw.arc(surf, (60, 80, 120), (cx - r, cy - r, 2 * r, 2 * r),
                    -math.pi / 3, math.pi / 3, 2)
    pygame.draw.arc(surf, (60, 80, 120), (cx - r, cy - r, 2 * r, 2 * r),
                    math.pi - math.pi / 3, math.pi + math.pi / 3, 2)
    pygame.draw.line(surf, (60, 80, 120), (cx - r, cy), (cx + r, cy), 2)
    pygame.draw.line(surf, (60, 80, 120), (cx, cy - r), (cx, cy + r), 2)
    ax, ay = cx, cy - r - 5
    pygame.draw.arc(surf, (80, 160, 220), (ax - 12, ay - 5, 24, 10), 0, math.pi, 2)
    pygame.draw.polygon(surf, (80, 160, 220),
                        [(ax + 12, ay), (ax + 8, ay - 4), (ax + 8, ay + 4)])


# ============================================================
# Text rendering helper / کمک‌تابع رندر متن
# ============================================================
def render_text(text, size, color=(255, 255, 255), bold=False, lang=None):
    """
    Render text with the correct font and shaping for the given language.
    رندر متن با فونت و شکل‌دهی درست برای زبان داده‌شده.
    This is the ONLY place where shaping is applied.
    این تنها جایی است که شکل‌دهی اعمال می‌شود.
    """
    if lang is None:
        lang = LANG
    font = load_font(size, bold=bold, lang=lang)
    s = str(text)
    if lang in ("fa", "ar") and HAS_PERSIAN:
        try:
            s = get_display(arabic_reshaper.reshape(s))
        except Exception:
            pass
    try:
        return font.render(s, True, color)
    except Exception:
        # Fallback: try with default font
        try:
            return pygame.font.Font(None, size).render(str(text), True, color)
        except Exception:
            return pygame.Surface((1, 1))


# ============================================================
# Tick-Tock Bot / ربات تاک‌تاک
# ============================================================
class TickTockBot:
    def __init__(self, x=120):
        self.w, self.h = 64, 80
        self.x = x
        self.y = GROUND_Y - self.h
        self.vy = 0
        self.on_ground = True
        self.anim = 0.0
        self.blink = 0
        self.gear_angle = 0.0
        self.wind_key_angle = 0.0

    def jump(self):
        if self.on_ground:
            self.vy = -16
            self.on_ground = False

    def update(self):
        self.vy += 1
        self.y += self.vy
        if self.y >= GROUND_Y - self.h:
            self.y = GROUND_Y - self.h
            self.vy = 0
            self.on_ground = True
        self.anim += 0.22 if self.on_ground else 0.08
        self.gear_angle = (self.gear_angle + 3) % 360
        if self.on_ground:
            self.wind_key_angle = (self.wind_key_angle + 2) % 360
        if self.blink > 0:
            self.blink -= 1

    def rect(self):
        return pygame.Rect(self.x + 8, self.y + 8, self.w - 16, self.h - 12)

    def _draw_gear(self, surf, cx, cy, r, teeth, col, ang):
        pts = []
        for i in range(teeth * 2):
            a = math.radians(ang + i * (360 / (teeth * 2)))
            rr = r if i % 2 == 0 else r * 0.72
            pts.append((cx + math.cos(a) * rr, cy + math.sin(a) * rr))
        pygame.draw.polygon(surf, col, pts)
        pygame.draw.circle(surf, (60, 45, 30), (cx, cy), int(r * 0.35))
        pygame.draw.circle(surf, (140, 115, 80), (cx, cy), int(r * 0.18))

    def draw(self, surf):
        x, y = int(self.x), int(self.y)
        w, h = self.w, self.h
        sh = pygame.Surface((w + 12, 14), pygame.SRCALPHA)
        pygame.draw.ellipse(sh, (0, 0, 0, 70), (0, 0, w + 12, 14))
        surf.blit(sh, (x - 6, GROUND_Y - 10))
        body_cx = x + w // 2
        body_cy = y + h // 2 + 4
        body_r = w // 2 - 2
        pygame.draw.circle(surf, (150, 115, 70), (body_cx, body_cy), body_r)
        pygame.draw.circle(surf, (190, 150, 95), (body_cx, body_cy), body_r - 3)
        pygame.draw.circle(surf, (110, 80, 45), (body_cx, body_cy), body_r, 2)
        self._draw_gear(surf, body_cx - 10, body_cy + 6, 11, 8, (170, 140, 95), self.gear_angle)
        self._draw_gear(surf, body_cx + 10, body_cy + 10, 9, 7, (150, 120, 80), -self.gear_angle * 1.3)
        self._draw_gear(surf, body_cx, body_cy - 8, 8, 6, (185, 155, 110), self.gear_angle * 0.8)
        key_x = x - 10
        key_y = body_cy - 10
        pygame.draw.line(surf, (200, 200, 210), (key_x, key_y),
                         (key_x - 10, key_y - 10), 3)
        kx2, ky2 = key_x - 10, key_y - 10
        for a in (0, 90):
            ang = math.radians(self.wind_key_angle + a)
            dx, dy = math.cos(ang) * 8, math.sin(ang) * 8
            pygame.draw.line(surf, (220, 220, 230),
                             (kx2 - dx, ky2 - dy), (kx2 + dx, ky2 + dy), 3)
        pygame.draw.circle(surf, (150, 150, 160), (kx2, ky2), 3)
        head_r = 20
        head_cx = body_cx
        head_cy = y + 14
        pygame.draw.circle(surf, (120, 90, 55), (head_cx, head_cy), head_r)
        pygame.draw.circle(surf, (165, 130, 85), (head_cx, head_cy), head_r - 3)
        pygame.draw.circle(surf, (80, 58, 35), (head_cx, head_cy), head_r, 2)
        eye_r = 6
        for ex in (head_cx - 9, head_cx + 9):
            if self.blink > 0:
                pygame.draw.line(surf, (60, 45, 30),
                                 (ex - eye_r, head_cy),
                                 (ex + eye_r, head_cy), 3)
            else:
                pygame.draw.circle(surf, (245, 240, 225), (ex, head_cy), eye_r)
                pygame.draw.circle(surf, (60, 45, 30), (ex, head_cy), eye_r, 2)
                pygame.draw.circle(surf, (30, 25, 20), (ex, head_cy), 3)
                pygame.draw.circle(surf, (255, 255, 255), (ex - 2, head_cy - 2), 1)
        pygame.draw.arc(surf, (80, 58, 35),
                        (head_cx - 8, head_cy + 4, 16, 10),
                        math.pi, 2 * math.pi, 2)
        for wx in (x + 14, x + w - 14):
            wy = GROUND_Y - 8
            self._draw_gear(surf, wx, wy, 11, 10, (90, 75, 55), self.gear_angle * 1.5)
            pygame.draw.circle(surf, (50, 40, 28), (wx, wy), 4)
        pygame.draw.line(surf, (150, 150, 160),
                         (head_cx, head_cy - head_r),
                         (head_cx, head_cy - head_r - 8), 2)
        pygame.draw.circle(surf, (230, 80, 60),
                           (head_cx, head_cy - head_r - 9), 3)


class Obstacle:
    def __init__(self, kind="rock"):
        self.kind = kind
        self.w = random.randint(34, 52)
        self.h = random.randint(38, 58)
        self.x = BASE_W + 20
        self.y = GROUND_Y - self.h
        self.speed = 7

    def update(self): self.x -= self.speed

    def rect(self):
        return pygame.Rect(self.x + 6, self.y + 6, self.w - 12, self.h - 8)

    def draw(self, surf):
        pygame.draw.ellipse(surf, (0, 0, 0, 50),
                            (self.x + 3, GROUND_Y - 6, self.w - 6, 12))
        if self.kind == "rock":
            pygame.draw.polygon(surf, (108, 108, 118), [
                (self.x, self.y + self.h),
                (self.x + self.w // 2, self.y),
                (self.x + self.w, self.y + self.h)])
            pygame.draw.polygon(surf, (150, 150, 162), [
                (self.x + 8, self.y + self.h - 4),
                (self.x + self.w // 2, self.y + 10),
                (self.x + self.w // 2 + 4, self.y + self.h - 4)])
        else:
            pygame.draw.rect(surf, (92, 92, 102),
                             (self.x, self.y + 8, self.w, self.h - 8), border_radius=4)
            pygame.draw.rect(surf, (62, 62, 72),
                             (self.x - 4, self.y, self.w + 8, 12), border_radius=4)
            pygame.draw.line(surf, (140, 140, 150),
                             (self.x + self.w // 2, self.y + 14),
                             (self.x + self.w // 2, self.y + self.h - 6), 2)


class Plant:
    def __init__(self):
        self.w, self.h = 32, 44
        self.x = BASE_W + 20
        self.y = GROUND_Y - self.h - random.choice([0, 50, 80])
        self.speed = 7

    def update(self): self.x -= self.speed

    def rect(self):
        return pygame.Rect(self.x, self.y, self.w, self.h)

    def draw(self, surf):
        pygame.draw.ellipse(surf, (0, 0, 0, 40),
                            (self.x + 2, GROUND_Y - 6, self.w - 4, 10))
        pygame.draw.polygon(surf, (140, 90, 60), [
            (self.x + 4, self.y + self.h - 16),
            (self.x + self.w - 4, self.y + self.h - 16),
            (self.x + self.w - 8, self.y + self.h),
            (self.x + 8, self.y + self.h)])
        pygame.draw.circle(surf, (60, 180, 80),
                           (self.x + self.w // 2, self.y + 12), 12)
        pygame.draw.circle(surf, (90, 210, 100),
                           (self.x + self.w // 2 - 7, self.y + 18), 8)
        pygame.draw.circle(surf, (90, 210, 100),
                           (self.x + self.w // 2 + 7, self.y + 18), 8)


class Star:
    def __init__(self):
        self.w = self.h = 28
        self.x = BASE_W + 20
        self.y = GROUND_Y - random.choice([100, 140, 180]) - self.h
        self.speed = 7
        self.rot = 0

    def update(self):
        self.x -= self.speed
        self.rot += 4

    def rect(self):
        return pygame.Rect(self.x, self.y, self.w, self.h)

    def draw(self, surf):
        cx = self.x + self.w // 2
        cy = self.y + self.h // 2
        pts = []
        for i in range(10):
            a = math.radians(self.rot + i * 36 - 90)
            r = 14 if i % 2 == 0 else 6
            pts.append((cx + math.cos(a) * r, cy + math.sin(a) * r))
        pygame.draw.polygon(surf, (255, 200, 40), pts)
        pygame.draw.polygon(surf, (255, 240, 130), pts, 2)


class Particle:
    def __init__(self, x, y, color, speed=3, life=30):
        self.x, self.y = x, y
        ang = random.uniform(0, math.tau)
        sp = random.uniform(0.5, speed)
        self.vx = math.cos(ang) * sp
        self.vy = math.sin(ang) * sp - 1
        self.life = life
        self.max_life = life
        self.color = color
        self.size = random.randint(2, 4)

    def update(self):
        self.x += self.vx
        self.y += self.vy
        self.vy += 0.15
        self.life -= 1

    def draw(self, surf):
        if self.life <= 0:
            return
        a = int(255 * self.life / self.max_life)
        s = pygame.Surface((self.size * 2, self.size * 2), pygame.SRCALPHA)
        pygame.draw.circle(s, (*self.color, a), (self.size, self.size), self.size)
        surf.blit(s, (self.x - self.size, self.y - self.size))


class Game:
    def __init__(self):
        pygame.init()
        pygame.display.set_caption("Tick-Tock Bot — ATLAS FBG")
        self.window = pygame.display.set_mode((BASE_W, BASE_H), pygame.RESIZABLE)
        self.canvas = pygame.Surface((BASE_W, BASE_H))
        self.clock = pygame.time.Clock()
        self.fullscreen = False

        self.default_bank = build_default_questions()
        self.excel_bank = {}
        self.bank = self._merge()
        self.subjects = list(self.bank.keys())
        self.scores = load_scores()

        self.theme_skies = [make_gradient(BASE_W, GROUND_Y, t["sky_top"], t["sky_bot"])
                            for t in THEMES]

        self.state = "lang_select"
        self.running = True
        self.intro_start = pygame.time.get_ticks()
        self.message = ""
        self.message_timer = 0

        self.selected_subject = None
        self.selected_speed_idx = 0
        self.menu_page = 0
        self.page_size = 6

        self.buttons = []
        self.reset_play()

    def reset_play(self):
        self.player = TickTockBot()
        self.obstacles = []
        self.plants = []
        self.stars = []
        self.particles = []
        self.passive_score = 0.0
        self.bonus_score = 0
        self.theme_pts = 0.0
        self.lives = START_LIVES
        self.star_inventory = 0
        self.star_collected_total = 0
        self.star_used_total = 0
        self.spawn_timer = 60
        self.plant_timer = 300
        self.star_timer = 800
        self.speed_mult = SPEED_LEVELS[self.selected_speed_idx]["mult"]
        self.base_speed = SPEED_LEVELS[self.selected_speed_idx]["base"]
        self.invincible_timer = 0
        self.quiz = None
        self.quiz_start_ms = 0
        self.quiz_retry = False
        self.quiz_feedback = ""
        self.quiz_feedback_until = 0
        self.edu_correct = 0
        self.edu_total = 0
        self.theme_index = 0
        self.game_over_reason = ""

    def _merge(self):
        m = {}
        for k, v in self.default_bank.items():
            m.setdefault(k, []).extend(v)
        for k, v in self.excel_bank.items():
            m.setdefault(k, []).extend(v)
        return m

    def set_msg(self, text, dur=120):
        self.message = text
        self.message_timer = dur

    def game_score_raw(self):
        return int(self.passive_score + self.bonus_score)

    def game_score_final(self):
        return int(self.game_score_raw() * self.speed_mult)

    def edu_score(self):
        if self.edu_total == 0:
            return 0
        return (self.edu_correct / self.edu_total) * 100

    def game_score_norm(self):
        return min(100.0, self.game_score_final() / 50.0)

    def final_score_100(self):
        return self.edu_score() * 0.6 + self.game_score_norm() * 0.4

    def final_score_1000(self):
        return int(self.final_score_100() * 10)

    def screen_to_canvas(self, pos):
        ww, wh = self.window.get_size()
        scale = min(ww / BASE_W, wh / BASE_H)
        nw, nh = int(BASE_W * scale), int(BASE_H * scale)
        ox, oy = (ww - nw) // 2, (wh - nh) // 2
        mx, my = pos
        cx = int((mx - ox) / scale)
        cy = int((my - oy) / scale)
        if 0 <= cx < BASE_W and 0 <= cy < BASE_H:
            return cx, cy
        return None

    def add_button(self, rect, tag):
        self.buttons.append((pygame.Rect(rect), tag))

    def load_excel(self):
        if not HAS_EXCEL:
            self.set_msg(tr("no_openpyxl") + " — pip install openpyxl", 200); return
        path = open_file_dialog(tr("load_excel"))
        if not path: return
        bank, errors = excel_to_bank(path)
        if not bank:
            self.set_msg(tr("no_valid_q"), 200)
            for e in errors[:5]: print(e)
            return
        total = sum(len(v) for v in bank.values())
        for k, v in bank.items():
            self.excel_bank.setdefault(k, []).extend(v)
        self.bank = self._merge()
        self.subjects = list(self.bank.keys())
        msg = f"{fa_num(total)} {tr('excel_added')}"
        if errors:
            msg += f" ({fa_num(len(errors))} {tr('errors')})"
        self.set_msg(msg, 180)
        for e in errors[:5]: print(e)

    def gen_template(self):
        if not HAS_EXCEL:
            self.set_msg(tr("no_openpyxl"), 150); return
        path = open_file_dialog(tr("download_sample"), save=True,
                                default_name="tick_tock_questions.xlsx")
        if not path: return
        ok, msg = generate_excel_template(path)
        self.set_msg(tr("sample_created") if ok else f"error: {msg}", 150)

    def reset_defaults(self):
        self.excel_bank = {}
        self.bank = self._merge()
        self.subjects = list(self.bank.keys())
        self.set_msg(tr("defaults_restored"), 120)

    def handle_events(self):
        for e in pygame.event.get():
            if e.type == pygame.QUIT:
                self.running = False
            elif e.type == pygame.VIDEORESIZE:
                self.window = pygame.display.set_mode((e.w, e.h), pygame.RESIZABLE)
            elif e.type == pygame.KEYDOWN:
                self._on_key(e.key)
            elif e.type == pygame.MOUSEBUTTONDOWN and e.button == 1:
                self._on_click(e.pos)

    def _on_click(self, pos):
        cp = self.screen_to_canvas(pos)
        if cp is None: return
        if self.state == "intro":
            if (pygame.time.get_ticks() - self.intro_start) > 1200:
                self.state = "menu"
            return
        for rect, tag in self.buttons:
            if rect.collidepoint(cp):
                self._dispatch(tag)
                return

    def _set_language(self, lang):
        global LANG
        LANG = lang
        reload_fonts_for_language()
        pygame.display.set_caption(
            f"{tr('game_title')} — {tr('game_subtitle')} — ATLAS FBG")

    def _dispatch(self, tag):
        if tag.startswith("lang_"):
            self._set_language(tag.split("_")[1])
            self.state = "intro"
            self.intro_start = pygame.time.get_ticks()
            return
        if tag == "change_language":
            self.state = "lang_select"
            return
        if tag == "load_excel":   self.load_excel()
        elif tag == "gen_template": self.gen_template()
        elif tag == "reset_defaults": self.reset_defaults()
        elif tag == "prev_page":
            if self.menu_page > 0: self.menu_page -= 1
        elif tag == "next_page":
            mp = max(0, (len(self.subjects) - 1) // self.page_size)
            if self.menu_page < mp: self.menu_page += 1
        elif tag.startswith("subj_"):
            i = int(tag.split("_")[1])
            if i < len(self.subjects):
                self.selected_subject = self.subjects[i]
                self.state = "select_speed"
        elif tag.startswith("spd_"):
            i = int(tag.split("_")[1])
            self.selected_speed_idx = i
            self.reset_play()
            self.state = "playing"
        elif tag == "pause_continue": self.state = "playing"
        elif tag == "pause_restart":
            self.reset_play(); self.state = "playing"
        elif tag == "pause_menu": self.state = "menu"
        elif tag.startswith("quiz_opt_"):
            self._answer_quiz(int(tag.split("_")[2]))
        elif tag == "quiz_dismiss":
            self.quiz_feedback_until = 0
        elif tag == "go_restart":
            self.reset_play(); self.state = "playing"
        elif tag == "go_menu": self.state = "menu"

    def _on_key(self, key):
        if key == pygame.K_F11:
            self.fullscreen = not self.fullscreen
            self.window = pygame.display.set_mode(
                (0, 0) if self.fullscreen else (BASE_W, BASE_H),
                pygame.FULLSCREEN if self.fullscreen else pygame.RESIZABLE)
            return
        if key == pygame.K_l and self.state not in ("lang_select", "intro"):
            self.state = "lang_select"
            return
        if self.state == "intro":
            if (pygame.time.get_ticks() - self.intro_start) > 1200:
                self.state = "menu"
            return
        if key == pygame.K_ESCAPE:
            if self.state == "playing": self.state = "paused"
            elif self.state == "paused": self.state = "playing"
            elif self.state == "menu": self.running = False
            elif self.state == "select_speed": self.state = "menu"
            elif self.state == "gameover": self.state = "menu"
            elif self.state == "lang_select": self.state = "menu"
        elif self.state == "menu":
            if pygame.K_1 <= key <= pygame.K_9:
                idx = key - pygame.K_1 + self.menu_page * self.page_size
                if idx < len(self.subjects):
                    self.selected_subject = self.subjects[idx]
                    self.state = "select_speed"
            elif key == pygame.K_e: self.load_excel()
            elif key == pygame.K_t: self.gen_template()
            elif key == pygame.K_r: self.reset_defaults()
            elif key == pygame.K_RIGHT: self._dispatch("next_page")
            elif key == pygame.K_LEFT: self._dispatch("prev_page")
        elif self.state == "select_speed":
            if key in (pygame.K_1, pygame.K_2, pygame.K_3):
                self._dispatch(f"spd_{key - pygame.K_1}")
        elif self.state == "playing":
            if key in (pygame.K_SPACE, pygame.K_UP, pygame.K_w):
                self.player.jump()
        elif self.state == "paused":
            if key in (pygame.K_RETURN, pygame.K_SPACE):
                self.state = "playing"
            elif key == pygame.K_r:
                self.reset_play(); self.state = "playing"
            elif key == pygame.K_m:
                self.state = "menu"
        elif self.state == "quiz":
            now = pygame.time.get_ticks()
            if now < self.quiz_feedback_until:
                if key in (pygame.K_SPACE, pygame.K_RETURN):
                    self.quiz_feedback_until = 0
                return
            if self.quiz is not None:
                if key in (pygame.K_1, pygame.K_2, pygame.K_3, pygame.K_4):
                    self._answer_quiz(key - pygame.K_1)
        elif self.state == "gameover":
            if key == pygame.K_r: self._dispatch("go_restart")
            elif key == pygame.K_m: self._dispatch("go_menu")

    def _start_quiz(self):
        if not self.selected_subject:
            return
        pool = self.bank.get(self.selected_subject, [])
        if not pool: return
        item = random.choice(pool)
        opts = list(item["options"])
        correct_text = opts[item["correct"]]
        random.shuffle(opts)
        self.quiz = {
            "question": item["question"],
            "options": opts,
            "correct": opts.index(correct_text),
            "difficulty": item.get("difficulty", "medium"),
            "explanation": item.get("explanation", ""),
        }
        self.quiz_retry = False
        self.quiz_feedback = ""
        self.quiz_feedback_until = 0
        self.quiz_start_ms = pygame.time.get_ticks()
        self.state = "quiz"

    def _answer_quiz(self, idx):
        q = self.quiz
        if q is None or idx >= len(q["options"]):
            return
        if idx == q["correct"]:
            self.edu_correct += 1
            self.edu_total += 1
            self.bonus_score += 100
            self.lives = min(MAX_LIVES, self.lives + 1)
            fb = QUIZ_CORRECT_MSG.get(LANG, QUIZ_CORRECT_MSG["fa"])
            if q["explanation"]:
                fb += "\n" + q["explanation"]
            self.quiz_feedback = fb
            self._spark(400, 260, (100, 230, 120), 25)
        else:
            self.edu_total += 1
            if not self.quiz_retry and self.star_inventory > 0:
                self.star_inventory -= 1
                self.star_used_total += 1
                self.quiz_retry = True
                self.quiz_feedback = tr("wrong_star")
                self.quiz_start_ms = pygame.time.get_ticks()
                self.quiz_feedback_until = pygame.time.get_ticks() + 1500
                return
            self.lives -= 1
            fb = QUIZ_WRONG_MSG.get(LANG, QUIZ_WRONG_MSG["fa"]).format(
                ans=q["options"][q["correct"]])
            if q["explanation"]:
                fb += "\n" + q["explanation"]
            self.quiz_feedback = fb
            self._spark(400, 260, (230, 80, 80), 20)
        self.quiz_feedback_until = pygame.time.get_ticks() + 2600
        self.quiz = None
        if self.lives <= 0:
            self.game_over_reason = tr("reason_lives")

    def _timeout(self):
        q = self.quiz
        self.edu_total += 1
        if not self.quiz_retry and self.star_inventory > 0:
            self.star_inventory -= 1
            self.star_used_total += 1
            self.quiz_retry = True
            self.quiz_feedback = tr("timeout_star")
            self.quiz_start_ms = pygame.time.get_ticks()
            self.quiz_feedback_until = pygame.time.get_ticks() + 1500
            return
        self.lives -= 1
        fb = QUIZ_TIMEOUT_MSG.get(LANG, QUIZ_TIMEOUT_MSG["fa"]).format(
            ans=q["options"][q["correct"]])
        if q["explanation"]:
            fb += "\n" + q["explanation"]
        self.quiz_feedback = fb
        self.quiz_feedback_until = pygame.time.get_ticks() + 2600
        self.quiz = None
        if self.lives <= 0:
            self.game_over_reason = tr("reason_wrong")

    def _spark(self, x, y, color, count):
        for _ in range(count):
            self.particles.append(Particle(x, y, color))

    def _end_game(self):
        self.state = "gameover"
        f = self.final_score_1000()
        if f > self.scores["high"]:
            self.scores["high"] = f
            save_scores(self.scores)

    def update(self):
        if self.message_timer > 0:
            self.message_timer -= 1
        if self.state == "intro":
            if (pygame.time.get_ticks() - self.intro_start) > 5500:
                self.state = "menu"
        elif self.state == "playing":
            self._update_playing()
        elif self.state == "quiz":
            self._update_quiz()

    def _update_playing(self):
        self.player.update()
        if self.invincible_timer > 0:
            self.invincible_timer -= 1
        self.passive_score += 0.15
        self.theme_pts += 0.15 * self.speed_mult
        self.theme_index = min(len(THEMES) - 1, int(self.theme_pts / THEME_THRESHOLD))
        self.spawn_timer -= 1
        if self.spawn_timer <= 0:
            self.obstacles.append(Obstacle(random.choice(["rock", "trash"])))
            self.spawn_timer = max(30, random.randint(60, 110) - int(self.theme_pts / 40))
        self.plant_timer -= 1
        if self.plant_timer <= 0:
            self.plants.append(Plant())
            self.plant_timer = random.randint(350, 650)
        self.star_timer -= 1
        if self.star_timer <= 0:
            self.stars.append(Star())
            self.star_timer = random.randint(600, 1100)
        for o in self.obstacles: o.speed = self.base_speed; o.update()
        for p in self.plants:    p.speed = self.base_speed; p.update()
        for s in self.stars:     s.speed = self.base_speed; s.update()
        for pt in self.particles[:]:
            pt.update()
            if pt.life <= 0: self.particles.remove(pt)
        self.obstacles = [o for o in self.obstacles if o.x + o.w > -60]
        self.plants = [p for p in self.plants if p.x + p.w > -60]
        self.stars = [s for s in self.stars if s.x + s.w > -60]
        prect = self.player.rect()
        for s in self.stars[:]:
            if prect.colliderect(s.rect()):
                self.stars.remove(s)
                self.star_inventory = min(STAR_LIMIT, self.star_inventory + 1)
                self.star_collected_total += 1
                self.bonus_score += 50
                self._spark(s.x + 14, s.y + 14, (255, 220, 90), 15)
        hit = None
        if self.invincible_timer <= 0:
            for o in self.obstacles:
                if prect.colliderect(o.rect()):
                    hit = o; break
        if hit is not None:
            self.obstacles.remove(hit)
            self.lives -= 1
            self.invincible_timer = 90
            self._spark(hit.x, hit.y, (200, 100, 100), 15)
            if self.lives <= 0:
                self.game_over_reason = tr("reason_collision")
                self._end_game()
                return
        for p in self.plants[:]:
            if prect.colliderect(p.rect()):
                self.plants.remove(p)
                self._start_quiz()
                return

    def _update_quiz(self):
        if self.quiz is None:
            if pygame.time.get_ticks() >= self.quiz_feedback_until:
                if self.lives <= 0:
                    self._end_game()
                else:
                    self.state = "playing"
            return
        limit = DIFFICULTY_TIME.get(self.quiz["difficulty"], 12)
        elapsed = (pygame.time.get_ticks() - self.quiz_start_ms) / 1000.0
        if elapsed >= limit:
            self._timeout()

    def present(self):
        ww, wh = self.window.get_size()
        scale = min(ww / BASE_W, wh / BASE_H)
        nw, nh = int(BASE_W * scale), int(BASE_H * scale)
        scaled = pygame.transform.smoothscale(self.canvas, (nw, nh))
        self.window.fill((15, 15, 25))
        self.window.blit(scaled, ((ww - nw) // 2, (wh - nh) // 2))
        pygame.display.flip()

    def draw_text(self, c, text, size_key, color, x, y, center=False, lang=None):
        """
        Draw text using the unified renderer.
        رسم متن با رندرر یکپارچه.
        size_key: "tiny" | "small" | "body" | "med" | "large" | "xlarge" | "huge"
        """
        sizes = {
            "tiny": 15, "small": 18, "body": 22, "med": 30,
            "large": 44, "xlarge": 58, "huge": 72,
        }
        sz = sizes.get(size_key, 22)
        surf = render_text(text, sz, color, lang=lang)
        if center:
            c.blit(surf, (x - surf.get_width() // 2, y))
        else:
            c.blit(surf, (x, y))

    def draw_button(self, c, rect, text, size_key, tag, base_col, hover_col=None,
                    text_col=(255, 255, 255), radius=10, border=True):
        rect = pygame.Rect(rect)
        mp = self.screen_to_canvas(pygame.mouse.get_pos())
        is_hover = mp is not None and rect.collidepoint(mp)
        col = hover_col if (is_hover and hover_col) else base_col
        pygame.draw.rect(c, col, rect, border_radius=radius)
        if border:
            pygame.draw.rect(c, (255, 255, 255, 80 if is_hover else 40),
                             rect, 2, border_radius=radius)
        self.draw_text(c, text, size_key, text_col,
                       rect.centerx, rect.centery - 12, center=True)
        self.add_button(rect, tag)

    def draw_lang_switch_button(self, c):
        btn = pygame.Rect(15, 15, 120, 42)
        mp = self.screen_to_canvas(pygame.mouse.get_pos())
        is_hover = mp is not None and btn.collidepoint(mp)
        base = (55, 95, 130) if not is_hover else (80, 125, 165)
        pygame.draw.rect(c, base, btn, border_radius=10)
        pygame.draw.rect(c, (255, 255, 255), btn, 2, border_radius=10)
        draw_language_switch_icon(c, btn.x + 26, btn.y + btn.h // 2, 15)
        self.draw_text(c, LANG.upper(), "small", (255, 255, 255),
                       btn.x + 50, btn.y + 11)
        self.add_button(btn, "change_language")

    def draw(self):
        self.buttons = []
        c = self.canvas
        if self.state == "lang_select": self._draw_lang_select(c)
        elif self.state == "intro": self._draw_intro(c)
        elif self.state == "menu": self._draw_menu(c)
        elif self.state == "select_speed": self._draw_speed(c)
        elif self.state == "playing": self._draw_playing(c)
        elif self.state == "quiz": self._draw_playing(c); self._draw_quiz(c)
        elif self.state == "paused": self._draw_playing(c); self._draw_pause(c)
        elif self.state == "gameover": self._draw_playing(c); self._draw_gameover(c)
        if self.state in ("menu", "select_speed", "playing", "paused", "gameover"):
            self.draw_lang_switch_button(c)
        if self.message_timer > 0 and self.state in ("menu", "select_speed"):
            self._draw_message(c)
        self.present()

    # ----- Language selection / انتخاب زبان -----
    def _draw_lang_select(self, c):
        sky = make_gradient(BASE_W, BASE_H, (20, 40, 80), (60, 130, 165))
        c.blit(sky, (0, 0))
        tm = pygame.time.get_ticks() / 1000.0
        for i in range(35):
            x = (i * 79 + tm * 18) % BASE_W
            y = (i * 137 + tm * 10) % BASE_H
            a = int(100 + 90 * math.sin(tm * 1.5 + i))
            s = pygame.Surface((5, 5), pygame.SRCALPHA)
            pygame.draw.circle(s, (255, 255, 200, a), (2, 2), 2)
            c.blit(s, (x, y))
        pygame.draw.rect(c, (70, 110, 55), (0, GROUND_Y, BASE_W, BASE_H - GROUND_Y))
        pygame.draw.rect(c, (45, 80, 40), (0, GROUND_Y, BASE_W, 4))

        self.draw_text(c, "Tick-Tock Bot", "large", (255, 255, 255),
                       BASE_W // 2, 70, center=True, lang="en")
        self.draw_text(c, "Choose your language", "body", (255, 240, 190),
                       BASE_W // 2, 130, center=True, lang="en")

        langs = ["fa", "en", "zh", "ru", "ar"]
        cols = [
            (60, 140, 90), (50, 90, 160), (180, 60, 60),
            (90, 70, 140), (160, 120, 50),
        ]
        card_w, card_h = 170, 220
        gap = 15
        total_w = len(langs) * card_w + (len(langs) - 1) * gap
        start_x = (BASE_W - total_w) // 2
        card_y = 185

        for i, lang in enumerate(langs):
            x = start_x + i * (card_w + gap)
            rect = pygame.Rect(x, card_y, card_w, card_h)
            mp = self.screen_to_canvas(pygame.mouse.get_pos())
            is_hover = mp is not None and rect.collidepoint(mp)
            col = cols[i]
            if is_hover:
                col = (min(255, col[0] + 45), min(255, col[1] + 45), min(255, col[2] + 45))
            pygame.draw.rect(c, col, rect, border_radius=14)
            pygame.draw.rect(c, (255, 255, 255) if is_hover else (220, 220, 220),
                             rect, 3, border_radius=14)

            flag_w, flag_h = 130, 85
            flag_x = x + (card_w - flag_w) // 2
            flag_y = card_y + 18
            draw_flag(c, flag_x, flag_y, flag_w, flag_h, lang)

            # Name of the language rendered in its own font
            name = LANG_NAMES[lang]
            self.draw_text(c, name, "med", (255, 255, 255),
                           x + card_w // 2, card_y + 118, center=True, lang=lang)

            # Code (English)
            self.draw_text(c, lang.upper(), "small", (230, 230, 230),
                           x + card_w // 2, card_y + 175, center=True, lang="en")

            self.add_button(rect, f"lang_{lang}")

        if not has_chinese_font():
            self.draw_text(c, "⚠ Chinese font missing — install a CJK font",
                           "tiny", (255, 180, 80),
                           BASE_W // 2, BASE_H - 60, center=True, lang="en")

        self.draw_text(c, "ATLAS FBG — alifarshbafkhalili@gmail.com",
                       "small", (220, 220, 240),
                       BASE_W // 2, BASE_H - 35, center=True, lang="en")

    def _draw_background(self, c):
        t = THEMES[self.theme_index]
        c.blit(self.theme_skies[self.theme_index], (0, 0))
        sx, sy = BASE_W - 110, 90
        for r, a in [(55, 30), (42, 80), (32, 255)]:
            s = pygame.Surface((r * 2, r * 2), pygame.SRCALPHA)
            pygame.draw.circle(s, (*t["sun"], a), (r, r), r)
            c.blit(s, (sx - r, sy - r))
        tm = pygame.time.get_ticks() / 1000.0
        for i, cx0 in enumerate((150, 380, 650, 880)):
            cx = (cx0 - tm * (15 + i * 5)) % (BASE_W + 200) - 100
            cy = 70 + (i % 3) * 35
            self._cloud(c, cx, cy, t["cloud"])
        pygame.draw.rect(c, t["ground"], (0, GROUND_Y, BASE_W, BASE_H - GROUND_Y))
        pygame.draw.rect(c, t["ground_dark"], (0, GROUND_Y, BASE_W, 6))
        off = (pygame.time.get_ticks() // 10) % 60
        for i in range(-60, BASE_W + 60, 60):
            x = i - off
            pygame.draw.line(c, t["ground_dark"],
                             (x, GROUND_Y + 22), (x + 30, GROUND_Y + 22), 2)
        if self.theme_index >= 3:
            for i in range(24):
                sx2 = (i * 137) % BASE_W
                sy2 = (i * 71) % 150
                pygame.draw.circle(c, (255, 255, 200), (sx2, sy2), 1)

    def _cloud(self, c, x, y, col):
        s = pygame.Surface((100, 50), pygame.SRCALPHA)
        pygame.draw.circle(s, (*col, 220), (30, 30), 22)
        pygame.draw.circle(s, (*col, 220), (55, 25), 26)
        pygame.draw.circle(s, (*col, 220), (80, 30), 20)
        pygame.draw.circle(s, (*col, 200), (50, 35), 22)
        c.blit(s, (x, y))

    def _draw_playing(self, c):
        self._draw_background(c)
        for o in self.obstacles: o.draw(c)
        for p in self.plants: p.draw(c)
        for s in self.stars: s.draw(c)
        for pt in self.particles: pt.draw(c)
        if self.invincible_timer <= 0 or (self.invincible_timer // 5) % 2 == 0:
            self.player.draw(c)
        self._draw_hud(c)

    def _draw_hud(self, c):
        score_txt = f"{tr('score')}: {fa_num(self.game_score_raw())}"
        s1 = render_text(score_txt, 30, (30, 30, 30))
        s2 = render_text(score_txt, 30, (255, 255, 255))
        x = BASE_W - s2.get_width() - 20
        c.blit(s1, (x + 2, 17)); c.blit(s2, (x, 15))
        hs = render_text(f"{tr('high_score')}: {fa_num(self.scores['high'])}",
                         18, (50, 40, 30))
        c.blit(hs, (150, 20))
        for i in range(MAX_LIVES):
            col = (220, 50, 70) if i < self.lives else (150, 150, 150)
            self._heart(c, 24 + i * 26, 44, col)
        for i in range(STAR_LIMIT):
            col = (255, 210, 60) if i < self.star_inventory else (140, 140, 140)
            self._star_icon(c, BASE_W - 30 - i * 26, 50, 10, col)
        tn = theme_name(self.theme_index)
        self.draw_text(c, f"{tr('stage')}: {tn}", "small", (255, 255, 240),
                       BASE_W // 2, 15, center=True)
        spd_name = tr("speed_names")[self.selected_speed_idx]
        subj_disp = subject_name(self.selected_subject) if self.selected_subject else ""
        self.draw_text(c, f"{tr('subject_label')}: {subj_disp}   |   {tr('speed_label')}: {spd_name}",
                       "small", (60, 50, 40), 20, 90)
        pause_btn = pygame.Rect(BASE_W - 60, 55, 44, 26)
        self.draw_button(c, pause_btn, "II", "body", "pause_continue",
                         (60, 60, 80), (90, 90, 110), radius=6)

    def _heart(self, c, x, y, col):
        pygame.draw.circle(c, col, (x - 5, y - 2), 7)
        pygame.draw.circle(c, col, (x + 5, y - 2), 7)
        pygame.draw.polygon(c, col, [(x - 11, y), (x + 11, y), (x, y + 12)])

    def _star_icon(self, c, x, y, r, col):
        pts = []
        for i in range(10):
            a = math.radians(i * 36 - 90)
            rr = r if i % 2 == 0 else r * 0.45
            pts.append((x + math.cos(a) * rr, y + math.sin(a) * rr))
        pygame.draw.polygon(c, col, pts)

    def _draw_intro(self, c):
        sky = make_gradient(BASE_W, BASE_H, (25, 55, 95), (60, 130, 165))
        c.blit(sky, (0, 0))
        tm = pygame.time.get_ticks() / 1000.0
        for i in range(35):
            x = (i * 79 + tm * 18) % BASE_W
            y = (i * 137 + tm * 10) % BASE_H
            a = int(100 + 90 * math.sin(tm * 1.5 + i))
            s = pygame.Surface((5, 5), pygame.SRCALPHA)
            pygame.draw.circle(s, (255, 255, 200, a), (2, 2), 2)
            c.blit(s, (x, y))
        elapsed = (pygame.time.get_ticks() - self.intro_start) / 1000.0
        if elapsed < 1.0:
            alpha = int(255 * elapsed / 1.0)
            rise = int(30 * (1 - elapsed))
        elif elapsed < 4.0:
            alpha = 255; rise = 0
        elif elapsed < 5.2:
            alpha = int(255 * (1 - (elapsed - 4.0) / 1.2)); rise = 0
        else:
            alpha = 0; rise = 0
        pygame.draw.rect(c, (70, 110, 55), (0, GROUND_Y, BASE_W, BASE_H - GROUND_Y))
        pygame.draw.rect(c, (45, 80, 40), (0, GROUND_Y, BASE_W, 4))

        line1 = tr("game_subtitle")
        line2 = tr("game_title")
        line3 = tr("credit")
        line4 = "alifarshbafkhalili@gmail.com"

        s1 = render_text(line1, 44, (255, 255, 255))
        s2 = render_text(line2, 58, (255, 240, 190))
        s3 = render_text(line3, 18, (210, 225, 255))
        s4 = render_text(line4, 18, (255, 180, 120))
        for s in (s1, s2, s3, s4):
            s.set_alpha(alpha)
        sh1 = render_text(line1, 44, (10, 30, 50)); sh1.set_alpha(alpha)
        sh2 = render_text(line2, 58, (10, 30, 50)); sh2.set_alpha(alpha)
        cx = BASE_W // 2
        y1 = 110 + rise
        y2 = 165 + rise
        y3 = 250 + rise
        y4 = 285 + rise
        c.blit(sh1, (cx - s1.get_width() // 2 + 2, y1 + 2))
        c.blit(s1, (cx - s1.get_width() // 2, y1))
        c.blit(sh2, (cx - s2.get_width() // 2 + 3, y2 + 3))
        c.blit(s2, (cx - s2.get_width() // 2, y2))
        c.blit(s3, (cx - s3.get_width() // 2, y3))
        c.blit(s4, (cx - s4.get_width() // 2, y4))
        if alpha > 0:
            lw = int(300 * min(1.0, elapsed / 2.0))
            lx = cx - lw // 2
            ly = y4 + 35
            line_surf = pygame.Surface((max(1, lw), 3), pygame.SRCALPHA)
            line_surf.fill((255, 220, 130, alpha))
            c.blit(line_surf, (lx, ly))

        bot = TickTockBot(x=-80)
        t_walk = min(1.0, max(0, (elapsed - 0.3) / 2.2))
        eased = 1 - (1 - t_walk) ** 3
        target_x = BASE_W // 2 - 260
        bot.x = int(-80 + eased * (target_x + 80))
        bot.y = GROUND_Y - bot.h
        bot.anim = tm * 10
        if int(tm * 0.4) % 3 == 0 and (tm * 10) % 5 < 1:
            bot.blink = 3
        bot.draw(c)

        if alpha > 0 and elapsed > 1.0:
            hint_alpha = int(180 + 70 * math.sin(tm * 3))
            hint = render_text(tr("click_to_start"), 18, (220, 230, 255))
            hint.set_alpha(min(alpha, hint_alpha))
            c.blit(hint, (BASE_W // 2 - hint.get_width() // 2, BASE_H - 45))

    def _draw_menu(self, c):
        c.blit(self.theme_skies[0], (0, 0))
        tm = pygame.time.get_ticks() / 1000.0
        for i, cx0 in enumerate((150, 400, 700)):
            cx = (cx0 - tm * 20) % (BASE_W + 200) - 100
            self._cloud(c, cx, 60 + i * 25, (255, 255, 255))
        pygame.draw.rect(c, (170, 140, 95), (0, GROUND_Y, BASE_W, BASE_H - GROUND_Y))
        pygame.draw.rect(c, (130, 100, 60), (0, GROUND_Y, BASE_W, 6))

        title = tr("game_title")
        tsh = render_text(title, 58, (20, 50, 20))
        tmn = render_text(title, 58, (40, 90, 40))
        cx = BASE_W // 2
        c.blit(tsh, (cx - tmn.get_width() // 2 + 3, 23))
        c.blit(tmn, (cx - tmn.get_width() // 2, 20))

        self.draw_text(c, tr("game_subtitle"), "small", (60, 50, 40),
                       cx, 90, center=True)
        self.draw_text(c, "ATLAS FBG — alifarshbafkhalili@gmail.com",
                       "tiny", (80, 70, 60), cx, 115, center=True, lang="en")
        self.draw_text(c, tr("choose_subject"), "body", (40, 40, 40),
                       cx, 145, center=True)

        start = self.menu_page * self.page_size
        shown = self.subjects[start:start + self.page_size]
        for i, raw_name in enumerate(shown):
            num = start + i + 1
            count = len(self.bank[raw_name])
            disp = subject_name(raw_name)
            label = f"{fa_num(num)}.  {disp}   ({fa_num(count)} {tr('question_count')})"
            rect = pygame.Rect(cx - 220, 185 + i * 42, 440, 34)
            self.draw_button(c, rect, label, "body", f"subj_{start+i}",
                             (75, 130, 90), (110, 170, 120),
                             text_col=(255, 255, 255), radius=8)

        max_page = max(0, (len(self.subjects) - 1) // self.page_size)
        if max_page > 0:
            self.draw_text(c, f"{tr('page')} {fa_num(self.menu_page+1)} {tr('of')} {fa_num(max_page+1)}",
                           "small", (40, 40, 60), cx, 455, center=True)
            prev_btn = pygame.Rect(cx - 200, 450, 30, 26)
            next_btn = pygame.Rect(cx + 170, 450, 30, 26)
            self.draw_button(c, prev_btn, "<", "body", "prev_page",
                             (90, 90, 110), (120, 120, 140), radius=6, text_col=(255, 255, 255))
            self.draw_button(c, next_btn, ">", "body", "next_page",
                             (90, 90, 110), (120, 120, 140), radius=6, text_col=(255, 255, 255))

        y_btn = BASE_H - 60
        self.draw_button(c, (100, y_btn, 240, 38), tr("load_excel"),
                         "small", "load_excel", (55, 95, 75), (80, 130, 100))
        self.draw_button(c, (370, y_btn, 240, 38), tr("download_sample"),
                         "small", "gen_template", (55, 80, 120), (80, 110, 155))
        self.draw_button(c, (640, y_btn, 240, 38), tr("reset_default"),
                         "small", "reset_defaults", (120, 80, 55), (155, 110, 80))

    def _draw_speed(self, c):
        c.blit(self.theme_skies[0], (0, 0))
        tm = pygame.time.get_ticks() / 1000.0
        for i, cx0 in enumerate((150, 400, 700)):
            cx = (cx0 - tm * 20) % (BASE_W + 200) - 100
            self._cloud(c, cx, 60 + i * 25, (255, 255, 255))
        pygame.draw.rect(c, (170, 140, 95), (0, GROUND_Y, BASE_W, BASE_H - GROUND_Y))

        cx = BASE_W // 2
        disp = subject_name(self.selected_subject) if self.selected_subject else ""
        title = f"{tr('subject_label')}: {disp}"
        tsh = render_text(title, 44, (20, 40, 20))
        tmn = render_text(title, 44, (30, 60, 30))
        c.blit(tsh, (cx - tmn.get_width() // 2 + 2, 72))
        c.blit(tmn, (cx - tmn.get_width() // 2, 70))
        self.draw_text(c, tr("choose_speed"), "body", (40, 40, 40),
                       cx, 135, center=True)

        names = tr("speed_names")
        descs = tr("speed_desc")
        for i, sp in enumerate(SPEED_LEVELS):
            x = 90 + i * 290
            y = 195
            rect = pygame.Rect(x, y, 250, 230)
            mp = self.screen_to_canvas(pygame.mouse.get_pos())
            is_hover = mp is not None and rect.collidepoint(mp)
            col = sp["dark"] if is_hover else sp["color"]
            pygame.draw.rect(c, col, rect, border_radius=16)
            pygame.draw.rect(c, (255, 255, 255), rect, 3, border_radius=16)
            self.draw_text(c, fa_num(i + 1), "huge", (255, 255, 255),
                           x + 125, y + 15, center=True)
            self.draw_text(c, names[i], "med", (255, 255, 255),
                           x + 125, y + 105, center=True)
            self.draw_text(c, f"{tr('mult')} x{sp['mult']}", "body", (255, 255, 255),
                           x + 125, y + 150, center=True)
            self.draw_text(c, descs[i], "small", (240, 240, 240),
                           x + 125, y + 185, center=True)
            self.add_button(rect, f"spd_{i}")

        self.draw_text(c, tr("tip_speed"), "small", (60, 40, 20),
                       cx, BASE_H - 40, center=True)

    def _draw_quiz(self, c):
        ov = pygame.Surface((BASE_W, BASE_H), pygame.SRCALPHA)
        ov.fill((10, 20, 30, 220))
        c.blit(ov, (0, 0))
        if self.quiz is None:
            self._quiz_feedback(c)
            return
        q = self.quiz
        diff = q["difficulty"]
        limit = DIFFICULTY_TIME[diff]
        elapsed = (pygame.time.get_ticks() - self.quiz_start_ms) / 1000.0
        remain = max(0, limit - elapsed)
        bw = 600
        bx = (BASE_W - bw) // 2
        by = 45
        pygame.draw.rect(c, (60, 60, 80), (bx, by, bw, 20), border_radius=10)
        ratio = remain / limit
        col = (80, 220, 120) if ratio > 0.5 else ((240, 200, 80) if ratio > 0.25 else (240, 80, 80))
        pygame.draw.rect(c, col, (bx, by, int(bw * ratio), 20), border_radius=10)
        pygame.draw.rect(c, (255, 255, 255), (bx, by, bw, 20), 2, border_radius=10)
        self.draw_text(c, f"{tr('time')}: {fa_num(int(math.ceil(remain)))} {tr('seconds')}  |  {tr(diff)}",
                       "body", (255, 255, 255), BASE_W // 2, by + 24, center=True)

        # Question is always in its original language (Persian)
        # سؤال همیشه به زبان اصلی خود (فارسی) است
        qtext = str(q["question"])
        qsize = 30
        surf = render_text(qtext, qsize, (255, 255, 255), lang="fa")
        if surf.get_width() > BASE_W - 80:
            surf = render_text(qtext, 22, (255, 255, 255), lang="fa")
        if surf.get_width() > BASE_W - 80:
            surf = render_text(qtext, 18, (255, 255, 255), lang="fa")
        c.blit(surf, (BASE_W // 2 - surf.get_width() // 2, 125))

        cx0 = BASE_W // 2 - 260
        for i, opt in enumerate(q["options"]):
            bx2 = cx0 + (i % 2) * 260
            by2 = 215 + (i // 2) * 85
            rect = pygame.Rect(bx2, by2, 240, 70)
            mp = self.screen_to_canvas(pygame.mouse.get_pos())
            is_hover = mp is not None and rect.collidepoint(mp)
            col = (60, 90, 130) if is_hover else (40, 60, 90)
            pygame.draw.rect(c, col, rect, border_radius=10)
            pygame.draw.rect(c, (120, 180, 240), rect, 2, border_radius=10)
            self.draw_text(c, fa_num(i + 1), "med", (255, 220, 90),
                           bx2 + 15, by2 + 18)
            ot = str(opt)
            ts = render_text(ot, 22, (255, 255, 255), lang="fa")
            if ts.get_width() > rect.w - 55:
                ts = render_text(ot, 18, (255, 255, 255), lang="fa")
            c.blit(ts, (bx2 + 50, by2 + (70 - ts.get_height()) // 2))
            self.add_button(rect, f"quiz_opt_{i}")

        if self.star_inventory > 0:
            self.draw_text(c, f"{tr('star_hint')}: {fa_num(self.star_inventory)} — {tr('star_hint2')}",
                           "small", (255, 220, 120), BASE_W // 2, BASE_H - 30, center=True)
        if self.quiz_retry:
            self.draw_text(c, tr("second_try_warn"), "body", (255, 180, 80),
                           BASE_W // 2, 170, center=True)
        self._quiz_feedback(c)

    def _quiz_feedback(self, c):
        if pygame.time.get_ticks() < self.quiz_feedback_until:
            lines = self.quiz_feedback.split("\n")
            y = 380
            for line in lines:
                # Feedback may be in the current language OR contain Persian explanation
                # بازخورد ممکن است به زبان فعلی یا توضیح فارسی باشد
                if any("\u0600" <= ch <= "\u06FF" for ch in line) and LANG not in ("fa", "ar"):
                    surf = render_text(line, 22, (255, 255, 200), lang="fa")
                else:
                    surf = render_text(line, 22, (255, 255, 200))
                if surf.get_width() > BASE_W - 60:
                    surf = render_text(line, 18, (255, 255, 200))
                c.blit(surf, (BASE_W // 2 - surf.get_width() // 2, y))
                y += 32
            self.draw_text(c, tr("space_continue"), "small", (200, 200, 220),
                           BASE_W // 2, BASE_H - 30, center=True)

    def _draw_pause(self, c):
        ov = pygame.Surface((BASE_W, BASE_H), pygame.SRCALPHA)
        ov.fill((0, 0, 0, 180))
        c.blit(ov, (0, 0))
        title = tr("pause_title")
        tsh = render_text(title, 58, (20, 20, 30))
        tmn = render_text(title, 58, (255, 240, 180))
        cx = BASE_W // 2
        c.blit(tsh, (cx - tmn.get_width() // 2 + 3, BASE_H // 2 - 137))
        c.blit(tmn, (cx - tmn.get_width() // 2, BASE_H // 2 - 140))
        self.draw_button(c, (cx - 130, BASE_H // 2 - 30, 260, 46),
                         tr("continue_btn"), "body", "pause_continue",
                         (55, 110, 70), (80, 150, 100))
        self.draw_button(c, (cx - 130, BASE_H // 2 + 30, 260, 46),
                         tr("restart_btn"), "body", "pause_restart",
                         (110, 95, 55), (150, 130, 80))
        self.draw_button(c, (cx - 130, BASE_H // 2 + 90, 260, 46),
                         tr("menu_btn"), "body", "pause_menu",
                         (100, 60, 60), (140, 85, 85))

    def _draw_gameover(self, c):
        ov = pygame.Surface((BASE_W, BASE_H), pygame.SRCALPHA)
        ov.fill((0, 0, 0, 205))
        c.blit(ov, (0, 0))
        cx = BASE_W // 2
        title = tr("gameover_title")
        tsh = render_text(title, 58, (30, 10, 10))
        tmn = render_text(title, 58, (255, 130, 130))
        c.blit(tsh, (cx - tmn.get_width() // 2 + 2, 52))
        c.blit(tmn, (cx - tmn.get_width() // 2, 50))

        edu = self.edu_score()
        game_final = self.game_score_final()
        total = self.final_score_1000()
        cards = [
            (tr("edu_score"), f"{fa_num(int(edu))} {tr('of_100')}", (80, 200, 120)),
            (tr("game_score"), f"{fa_num(game_final)}", (240, 180, 80)),
            (tr("final_score"), f"{fa_num(total)} {tr('of_1000')}", (120, 200, 255)),
        ]
        for i, (lbl, val, col) in enumerate(cards):
            x = 60 + i * 300
            y = 110
            w, h = 280, 110
            pygame.draw.rect(c, (30, 40, 60), (x, y, w, h), border_radius=12)
            pygame.draw.rect(c, col, (x, y, w, h), 3, border_radius=12)
            self.draw_text(c, lbl, "small", (200, 200, 220),
                           x + w // 2, y + 12, center=True)
            self.draw_text(c, val, "med", col,
                           x + w // 2, y + 50, center=True)

        correct = self.edu_correct
        total_ans = self.edu_total
        wrong = total_ans - correct
        spd_name = tr("speed_names")[self.selected_speed_idx]
        spd_mult = SPEED_LEVELS[self.selected_speed_idx]["mult"]
        lines = [
            f"{tr('correct_answers')}: {fa_num(correct)}   {tr('wrong_answers')}: {fa_num(wrong)}   {tr('total_answers')}: {fa_num(total_ans)}",
            f"{tr('speed_label')}: {spd_name}   {tr('mult')}: x{spd_mult}",
            f"{tr('lives_left')}: {fa_num(max(0, self.lives))}   {tr('stars_used')}: {fa_num(self.star_used_total)}",
            f"{tr('stage_reached')}: {theme_name(self.theme_index)}",
            f"{tr('your_record')}: {fa_num(self.scores['high'])} {tr('of_1000')}",
        ]
        y = 240
        for line in lines:
            self.draw_text(c, line, "small", (220, 220, 230), cx, y, center=True)
            y += 26

        self.draw_text(c, tr("final_note"), "small", (180, 180, 200),
                       cx, BASE_H - 125, center=True)
        self.draw_button(c, (cx - 230, BASE_H - 80, 210, 44),
                         tr("restart_btn"), "body", "go_restart",
                         (55, 120, 75), (80, 160, 105))
        self.draw_button(c, (cx + 20, BASE_H - 80, 210, 44),
                         tr("menu_btn"), "body", "go_menu",
                         (100, 90, 60), (140, 125, 85))

    def _draw_message(self, c):
        a = min(255, self.message_timer * 3)
        s = render_text(self.message, 22, (255, 255, 200))
        bg = pygame.Surface((s.get_width() + 30, s.get_height() + 14), pygame.SRCALPHA)
        bg.fill((20, 30, 50, min(220, a)))
        bg.blit(s, (15, 7))
        bg.set_alpha(a)
        c.blit(bg, (BASE_W // 2 - bg.get_width() // 2, BASE_H - 120))

    def run(self):
        while self.running:
            self.clock.tick(FPS)
            self.handle_events()
            self.update()
            self.draw()
        pygame.quit()


def main():
    if not HAS_PERSIAN:
        print("=" * 60)
        print("pip install arabic-reshaper python-bidi")
        print("=" * 60)
    if not HAS_EXCEL:
        print("pip install openpyxl")
        print("=" * 60)
    if not has_chinese_font():
        print("⚠ Chinese font not found on this system.")
    Game().run()


if __name__ == "__main__":
    main()