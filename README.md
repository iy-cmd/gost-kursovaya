# gost-kursovaya — скилл для курсовых по ГОСТ РБ (приоритет — МТЭК)

Скилл для **написания, сборки, нормоконтроля и автоисправления** курсовых проектов (`КП`) и курсовых работ (`КР`) по стандартам Республики Беларусь (**ГОСТ 7.32-2017**, **СТБ 7.1-2024**, **ГОСТ 2.104-2006**) с приоритетом методических рекомендаций **УО «Молодечненский торгово-экономический колледж» Белкоопсоюза (2025–2026)**.

## Подключение к Antigravity / агентам

Создай символическую ссылку в папку глобальных скиллов Antigravity (`~/.gemini/config/skills/` или `~/.agents/skills/`):

```bash
ln -s "/home/i_y/gost-kursovaya" ~/.gemini/config/skills/gost-kursovaya
```

Или скопируй папку в `.agents/skills/gost-kursovaya` внутри нужного рабочего проекта.

## Быстрый старт (CLI)

```bash
# 1. Аудит .docx (автоопределение mtek-kp / mtek-kr / gost + проверка стиля humanizer-ru)
python3 scripts/gost_check.py "Курсовая.docx"
python3 scripts/gost_check.py "Курсовая.docx" --profile mtek-kp --json

# 1a. Проверка / очистка текста от ИИ-штампов и мусора (humanizer-ru)
python3 scripts/lint_style.py текст.txt
python3 scripts/clean_paste.py текст.txt --check
python3 scripts/check_facts.py до.txt после.txt

# 2. Генерация готового .docx из JSON-спецификации
python3 scripts/build_mtek_docx.py --init-spec work.json
python3 scripts/build_mtek_docx.py --spec work.json --out "ПЗ_Курсовая.docx"

# 3. Автоисправление существующего .docx (и наложение рамок/штампов МТЭК)
python3 scripts/fix_mtek_docx.py "Черновик.docx" --profile mtek-kp --out "Курсовая_fixed.docx"
```

## Состав скилла

- `SKILL.md` — главная инструкция скилла (два сценария: сборка с нуля и аудит/правка).
- `references/profiles/molodechno-tek.md` — нормы МТЭК (КП с рамками Формы 2/2а, КР без рамок, поля, пробельные строки, запреты).
- `references/coursework-writing.md` — методика написания содержания и работы с кодом проекта.
- `references/humanizer-academic.md` — анти-ИИ редактура курсовых (`humanizer-ru` под ГОСТ/МТЭК).
- `references/title-page.md` — макеты титульных листов МТЭК (КП, КР) и коды документов.
- `references/assignment-sheet.md` — двусторонний бланк задания МТЭК и канонический план разделов.
- `references/bibliography-rb.md` — библиография по СТБ 7.1-2024 и табл. 3.1 МТЭК.
- `references/wordcraft.md` — проверенный справочник команд WordCraft MCP.
- `references/checklist.md` — чек-лист перед сдачей.
- `references/gost-7.32-2017.md` — базовый стандарт ГОСТ 7.32-2017 (РБ).
- `assets/` — готовые шаблоны `mtek-kp-template.docx`, `mtek-kr-template.docx`, `mtek-assignment-template.docx`.
- `scripts/` — `gost_check.py`, `build_mtek_docx.py`, `fix_mtek_docx.py`, `mtek_common.py`, `lint_style.py`, `rules.json`, `clean_paste.py`, `check_facts.py`.
