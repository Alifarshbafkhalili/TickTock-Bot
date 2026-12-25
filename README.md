📤 راهنمای کامل انتشار در GitHub + README پنج‌زبانه
🚀 گام‌به‌گام: چطور پروژه را در GitHub بگذارید
گام ۱: ساخت حساب GitHub (اگر ندارید)
به github.com بروید و ثبت‌نام کنید.
گام ۲: ساخت مخزن جدید (New Repository)
1.	روی + بالای صفحه کلیک کنید → New repository
2.	تنظیمات:
o	Repository name: TickTock-Bot
o	Description: School & Academy Gamification Platform | پلتفرم گیمیفیکیشن مدارس و آموزشگاهی | ATLAS FBG
o	Public را انتخاب کنید
o	Add a README file را تیک بزنید
o	Add .gitignore → Python
o	Choose a license → MIT License
3.	روی Create repository کلیک کنید
گام ۳: آپلود فایل‌ها
روش ساده (مرورگر):
1.	در صفحهٔ مخزن، روی Add file → Upload files
2.	فایل‌های زیر را بکشید و رها کنید:
o	tick_tock_bot.py
o	README.md (محتوای زیر)
o	requirements.txt
o	LICENSE
o	screenshots/ (اختیاری — چند اسکرین‌شات از بازی)
3.	روی Commit changes کلیک کنید
روش حرفه‌ای (Git CLI):
bash
# در پوشهٔ پروژه
git init
git add .
git commit -m "Initial commit: Tick-Tock Bot v0.2"
git branch -M main
git remote add origin https://github.com/USERNAME/TickTock-Bot.git
git push -u origin main
گام ۴: فایل requirements.txt
text
pygame>=2.5.0
arabic-reshaper>=3.0.0
python-bidi>=0.4.2
openpyxl>=3.1.0
گام ۵: فایل LICENSE (MIT)
text
MIT License

Copyright (c) 2025 Ali Farshbaf Khalili — ATLAS FBG Accelerator

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
گام ۶: فایل README.md (کامل، پنج‌زبانه)
markdown
<div align="center">

# 🤖⏰ Tick-Tock Bot
# 🤖⏰ ربات تاک‌تاک
# 🤖⏰ Тик-Так Бот
# 🤖⏰ 滴答机器人
# 🤖⏰ روبوت تيك توك

**School & Academy Gamification Platform**
**پلتفرم گیمیفیکیشن مدارس و آموزشگاهی**
**Платформа геймификации для школ и академий**
**学校与培训机构游戏化平台**
**تطبيق الألعاب التعليمية للمدارس والمعاهد**

[![Python](https://img.shields.io/badge/Python-3.8%2B-blue)](https://python.org)
[![Pygame](https://img.shields.io/badge/Pygame-2.5%2B-green)](https://pygame.org)
[![License](https://img.shields.io/badge/License-MIT-yellow)](LICENSE)
[![Languages](https://img.shields.io/badge/Languages-5-orange)](#-languages--زبان‌ها)
[![Status](https://img.shields.io/badge/Status-Conceptual%20Version-purple)](#)

**An ATLAS FBG Accelerator Production**
**اثری از شتابدهنده فرا بعد گستران اطلس ATLAS FBG**
📧 [alifarshbafkhalili@gmail.com](mailto:alifarshbafkhalili@gmail.com)

</div>

---

## 🌍 Languages / زبان‌ها / Языки / 语言 / اللغات

| Language | فارسی | English | Русский | 中文 | العربية |
|----------|-------|---------|---------|------|---------|
| **Code** | `fa` | `en` | `ru` | `zh` | `ar` |
| **Direction** | RTL | LTR | LTR | LTR | RTL |

The game starts with a **language selection screen**. All UI text, menus, feedback, and HUD are displayed in the chosen language.

بازی با **صفحهٔ انتخاب زبان** شروع می‌شود. تمام متن‌های رابط کاربری، منوها، بازخورد و HUD به زبان انتخابی نمایش داده می‌شوند.

---

## 🇮🇷 فارسی

### دربارهٔ بازی
**ربات تاک‌تاک** یک پلتفرم گیمیفیکیشن برای مدارس و آموزشگاه‌هاست. بازیکن با هدایت ربات چرخ‌دنده‌ای تاک‌تاک، موانع را رد می‌کند، گیاهان را جمع‌آوری می‌کند و با پاسخ‌دادن به سؤالات درسی (ریاضی، علوم، فارسی، مطالعات اجتماعی، عربی) امتیاز و جان کسب می‌کند. هدف نهایی، نجات زمین از آلودگی و تبدیل آن به سیاره‌ای سبز است.

### ✨ ویژگی‌ها
- 🎯 گیمیفیکیشن آموزش و امتحان برای مدارس و آموزشگاه‌ها
- 🌐 **پنج‌زبانه**: فارسی، انگلیسی، روسی، چینی، عربی
- 📚 ۵ درس با بانک سؤال پیش‌فرض (۵۰ سؤال)
- 📊 بارگذاری سؤالات از اکسل (xlsx)
- 🎨 ۵ تم بصری پویا بر اساس پیشرفت
- ⚡ ۳ سطح سرعت با ضریب امتیاز
- ❤️ سیستم جان، ⭐ ستارهٔ ذخیره برای جبران پاسخ اشتباه
- 🧮 نمرهٔ نهایی = ۶۰٪ آموزشی + ۴۰٪ بازی
- 🏆 ذخیرهٔ رکورد در JSON
- 🖥️ تمام‌صفحه (F11) و پنجرهٔ قابل تغییر اندازه
- 🔄 دکمهٔ تغییر زبان در همهٔ صفحات

### 📋 نیازمندی‌ها
- **Python 3.8** یا بالاتر
- **Pygame 2.5+**
- **arabic-reshaper** و **python-bidi** (برای فارسی و عربی)
- **openpyxl** (برای بارگذاری اکسل)
- **فونت CJK** (برای چینی — در ویندوز ۱۰/۱۱ از پیش نصب است)

### ⚙️ نصب
```bash
# ۱.克隆 مخزن
git clone https://github.com/USERNAME/TickTock-Bot.git
cd TickTock-Bot

# ۲. نصب پیش‌نیازها
pip install -r requirements.txt

# ۳. اجرا
python tick_tock_bot.py
🎮 کنترل‌ها
کلید	عملکرد
Space / ↑ / W	پرش
ESC	توقف / بازگشت
1–4	انتخاب گزینه در کوییز
F11	تمام‌صفحه
L	تغییر زبان
E	بارگذاری اکسل
T	دانلود قالب نمونه
R	بازگشت به پیش‌فرض
📊 امتیازدهی
بخش	وزن
نمرهٔ آموزشی (درصد پاسخ‌های درست)	۶۰٪
امتیاز بازی نرمال‌شده	۴۰٪
نمرهٔ نهایی	از ۱۰۰۰
📁 فرمت اکسل
ستون‌های لازم: subject, grade, topic, question, option_a, option_b, option_c, option_d, correct_answer (A/B/C/D), difficulty (easy/medium/hard), explanation
________________________________________
🇬🇧 English
About the Game
Tick-Tock Bot is a gamification platform for schools and academies. The player guides the gear-driven Tick-Tock Bot to dodge obstacles, collect plants, and answer school questions (Math, Science, Persian, Social Studies, Arabic) to earn points and lives. The ultimate goal is to save Earth from pollution and turn it into a green planet.
✨ Features
•	🎯 Gamified education & exams for schools and academies
•	🌐 5 languages: Persian, English, Russian, Chinese, Arabic
•	📚 5 subjects with a default bank of 50 questions
•	📊 Excel (xlsx) question import
•	🎨 5 dynamic visual themes based on progress
•	⚡ 3 speed levels with score multiplier
•	❤️ Lives system, ⭐ stored stars to recover from wrong answers
•	🧮 Final score = 60% educational + 40% game score
•	🏆 High score saved in JSON
•	🖥️ Fullscreen (F11) and resizable window
•	🔄 Language switch button on all screens
📋 Requirements
•	Python 3.8+
•	Pygame 2.5+
•	arabic-reshaper and python-bidi (for Persian & Arabic)
•	openpyxl (for Excel import)
•	CJK font (for Chinese — pre-installed on Windows 10/11)
⚙️ Installation
bash
# 1. Clone the repository
git clone https://github.com/USERNAME/TickTock-Bot.git
cd TickTock-Bot

# 2. Install dependencies
pip install -r requirements.txt

# 3. Run the game
python tick_tock_bot.py
🎮 Controls
Key	Action
Space / ↑ / W	Jump
ESC	Pause / Back
1–4	Select quiz option
F11	Fullscreen
L	Change language
E	Load Excel
T	Download sample template
R	Reset to defaults
📊 Scoring
Component	Weight
Educational score (% correct)	60%
Normalized game score	40%
Final score	out of 1000
📁 Excel Format
Required columns: subject, grade, topic, question, option_a, option_b, option_c, option_d, correct_answer (A/B/C/D), difficulty (easy/medium/hard), explanation
________________________________________
🇷🇺 Русский
О игре
Тик-Так Бот — платформа геймификации для школ и академий. Игрок управляет роботом Тик-Так Бот с шестерёнками, уклоняется от препятствий, собирает растения и отвечает на школьные вопросы (математика, естествознание, персидский, обществознание, арабский), зарабатывая очки и жизни. Цель — спасти Землю от загрязнения и превратить её в зелёную планету.
✨ Возможности
•	🎯 Геймификация обучения и экзаменов для школ и академий
•	🌐 5 языков: персидский, английский, русский, китайский, арабский
•	📚 5 предметов, банк из 50 вопросов по умолчанию
•	📊 Импорт вопросов из Excel (xlsx)
•	🎨 5 динамических визуальных тем по мере прогресса
•	⚡ 3 уровня скорости с множителем очков
•	❤️ Система жизней, ⭐ звёзды для исправления ошибок
•	🧮 Итоговый балл = 60% учебный + 40% игровой
•	🏆 Рекорд сохраняется в JSON
•	🖥️ Полноэкранный режим (F11) и изменяемое окно
•	🔄 Кнопка смены языка на всех экранах
📋 Требования
•	Python 3.8+
•	Pygame 2.5+
•	arabic-reshaper и python-bidi (для персидского и арабского)
•	openpyxl (для импорта Excel)
•	Шрифт CJK (для китайского — предустановлен в Windows 10/11)
⚙️ Установка
bash
# 1. Клонировать репозиторий
git clone https://github.com/USERNAME/TickTock-Bot.git
cd TickTock-Bot

# 2. Установить зависимости
pip install -r requirements.txt

# 3. Запустить игру
python tick_tock_bot.py
🎮 Управление
Клавиша	Действие
Space / ↑ / W	Прыжок
ESC	Пауза / Назад
1–4	Выбор ответа
F11	Полный экран
L	Сменить язык
E	Загрузить Excel
T	Скачать шаблон
R	Сброс
📊 Подсчёт очков
Компонент	Вес
Учебный балл (% правильных)	60%
Нормализованный игровой балл	40%
Итоговый балл	из 1000
________________________________________
🇨🇳 中文
关于游戏
滴答机器人 是一个面向学校和培训机构的游戏化平台。玩家操控带齿轮的滴答机器人躲避障碍、收集植物，并回答学校题目（数学、科学、波斯语、社会研究、阿拉伯语）来获得分数和生命。最终目标是拯救被污染的地球，让它变成绿色星球。
✨ 功能特点
•	🎯 面向学校和培训机构的游戏化教育与考试
•	🌐 5 种语言：波斯语、英语、俄语、中文、阿拉伯语
•	📚 支持 5 个科目，默认题库 50 题
•	📊 支持从 Excel (xlsx) 导入题目
•	🎨 随进度变化的 5 种动态视觉主题
•	⚡ 3 种速度等级及分数倍率
•	❤️ 生命系统，⭐ 储存星星可弥补错误答案
•	🧮 最终得分 = 60% 教育分 + 40% 游戏分
•	🏆 最高分保存至 JSON
•	🖥️ 全屏 (F11) 与可调整窗口
•	🔄 所有界面均有语言切换按钮
📋 系统要求
•	Python 3.8+
•	Pygame 2.5+
•	arabic-reshaper 和 python-bidi（用于波斯语和阿拉伯语）
•	openpyxl（用于 Excel 导入）
•	CJK 字体（用于中文 — Windows 10/11 已预装）
⚙️ 安装
bash
# 1. 克隆仓库
git clone https://github.com/USERNAME/TickTock-Bot.git
cd TickTock-Bot

# 2. 安装依赖
pip install -r requirements.txt

# 3. 运行游戏
python tick_tock_bot.py
🎮 操作
按键	功能
Space / ↑ / W	跳跃
ESC	暂停 / 返回
1–4	选择答案
F11	全屏
L	更改语言
E	加载 Excel
T	下载模板
R	恢复默认
📊 计分
项目	权重
教育分（正确率%）	60%
归一化游戏分	40%
最终得分	满分 1000
________________________________________
🇸🇦 العربية
عن اللعبة
روبوت تيك توك هي منصة تعليمية تفاعلية للمدارس والمعاهد. يتحكم اللاعب في الروبوت ذي التروس «تيك توك» لتفادي العوائق، وجمع النباتات، والإجابة على الأسئلة المدرسية (الرياضيات، العلوم، الفارسية، الدراسات الاجتماعية، العربية) لكسب النقاط والأرواح. الهدف النهائي هو إنقاذ الأرض من التلوث وتحويلها إلى كوكب أخضر.
✨ المميزات
•	🎯 تطبيق الألعاب التعليمية للمدارس والمعاهد
•	🌐 5 لغات: الفارسية، الإنجليزية، الروسية، الصينية، العربية
•	📚 5 مواد مع بنك أسئلة افتراضي (50 سؤالاً)
•	📊 استيراد الأسئلة من Excel (xlsx)
•	🎨 5 سمات بصرية ديناميكية حسب التقدم
•	⚡ 3 مستويات سرعة مع مضاعف النقاط
•	❤️ نظام الأرواح، ⭐ نجوم مخزنة لتعويض الإجابات الخاطئة
•	🧮 الدرجة النهائية = 60% تعليمية + 40% لعبة
•	🏆 حفظ الرقم القياسي في JSON
•	🖥️ وضع ملء الشاشة (F11) ونافذة قابلة للتغيير
•	🔄 زر تغيير اللغة في جميع الشاشات
📋 المتطلبات
•	Python 3.8+
•	Pygame 2.5+
•	arabic-reshaper و python-bidi (للفارسية والعربية)
•	openpyxl (لاستيراد Excel)
•	خط CJK (للصينية — مثبت مسبقًا في Windows 10/11)
⚙️ التثبيت
bash
# 1. استنساخ المستودع
git clone https://github.com/USERNAME/TickTock-Bot.git
cd TickTock-Bot

# 2. تثبيت التبعيات
pip install -r requirements.txt

# 3. تشغيل اللعبة
python tick_tock_bot.py
🎮 التحكم
المفتاح	الإجراء
Space / ↑ / W	القفز
ESC	إيقاف مؤقت / رجوع
1–4	اختيار الإجابة
F11	ملء الشاشة
L	تغيير اللغة
E	تحميل Excel
T	تنزيل النموذج
R	استعادة الافتراضي
📊 نظام النقاط
المكوّن	الوزن
الدرجة التعليمية (% الصحيحة)	60%
نقاط اللعبة المُطبَّعة	40%
الدرجة النهائية	من 1000
________________________________________
🏢 About ATLAS FBG / دربارهٔ ATLAS FBG
ATLAS FBG Accelerator is ready to collaborate on building full original versions and even metaverse, virtual reality (VR), and augmented reality (AR) editions of this project.
شتابدهندهٔ ATLAS FBG آمادهٔ همکاری برای ساخت نسخه‌های اصلی و حتی نسخه‌های متاورس، واقعیت مجازی (VR) و واقعیت افزوده (AR) این پروژه است.
Ускоритель ATLAS FBG готов к сотрудничеству в создании полноценных оригинальных версий, а также версий для метавселенной, виртуальной реальности (VR) и дополненной реальности (AR).
ATLAS FBG 加速器 准备好合作开发 完整原创版本，甚至 元宇宙、虚拟现实 (VR) 和增强现实 (AR) 版本。
مسرع ATLAS FBG مستعد للتعاون في بناء نسخات أصلية كاملة وحتى نسخ الميتافيرس والواقع الافتراضي (VR) والواقع المعزز (AR).
📞 Contact / تماس
📧 Email: alifarshbafkhalili@gmail.com
________________________________________
🗺️ Roadmap / نقشهٔ راه
•	☑ 
Conceptual version (v0.2) — 5 languages, Excel import, 5 themes
•	□ 
Full original version — expanded question bank, more subjects
•	□ 
Mobile version (Android / iOS)
•	□ 
Metaverse edition
•	□ 
VR edition
•	□ 
AR edition
________________________________________
📄 License / مجوز / Лицензия / 许可证 / الترخيص
MIT License — see LICENSE
________________________________________
👤 Author / نویسنده / Автор / 作者 / المؤلف
Ali Frashbaf Khalili — ATLAS FBG Accelerator
علی فرشباف خلیلی — شتابدهنده فرا بعد گستران اطلس ATLAS FBG
📧 alifarshbafkhalili@gmail.com
________________________________________
<div align="center">
Made with ❤️ by ATLAS FBG Accelerator
ساخته‌شده با ❤️ توسط شتابدهندهٔ ATLAS FBG
</div> ```
