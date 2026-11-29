# Работа с документом через WordCraft MCP

WordCraft — headless-редактор Word. Управляется **прямыми MCP-инструментами** (`open_document`, `save_document`, `type_text`, `select_text`, `insert_table`, `inspect_document`, `render_page`, `list_documents`) и **командами** через `execute` / `batch`.

> **Важно про рамки и штампы МТЭК (`КП`):** WordCraft корректно отображает, сохраняет и нумерует (`PAGE`, `NUMPAGES`) рамки и основные надписи ГОСТ 2.104-2006 (Форма 2 / 2а) из шаблонов `assets/mtek-kp-template.docx`, но **создавать/обновлять сами штампы удобнее и надёжнее через Python-скрипты** (`scripts/build_mtek_docx.py` / `scripts/fix_mtek_docx.py`), а WordCraft использовать для точечных правок, формул, таблиц, обновления `TOC` и визуальной приёмки (`render_page`)!

---

## Типовой цикл

1. **Открыть документ:**
   `open_document({path: "/abs/path/Курсовая.docx"})` → вернёт `id` документа (`doc`).
2. **Посмотреть структуру и макет:**
   - `inspect_document({doc: id})` — блоки, стили, runs, таблицы, секции.
   - `execute({doc: id, command: "document.layout", params: {}})` — страницы, число строк, секции, футеры.
   - `execute({doc: id, command: "document.paragraph", params: {path: [i]}})` — точные свойства конкретного абзаца.
3. **Обновить оглавление и поля (после сборки/правок):**
   ```json
   batch({
     doc: id,
     commands: [
       {command: "references.updateToc", params: {}},
       {command: "references.updateFields", params: {all: true}}
     ]
   })
   ```
4. **Визуально проверить страницы:**
   `render_page({doc: id, page: 1})` (титул), `page: 2` (СОДЕРЖАНИЕ и Форма 2), `page: 3` (ВВЕДЕНИЕ и Форма 2а) и т.д.
5. **Сохранить и закрыть:**
   `save_document({doc: id, path: "/abs/path/Курсовая.docx"})`
   `execute({command: "file.closeDocument", params: {id: id}})`

---

## Проверенные команды `execute` (с точными именами параметров!)

### Страница и поля (в pt; `1 см ≈ 28.35 pt`, `1 мм ≈ 2.835 pt`)
- `layout.size` — `{"name": "A4"}`
- `layout.margins` — для `mtek-kp` со штампом Формы 2а (30 / 11 / 15 / 28 мм, зазор ≥ 5 мм до рамки):
  `{"left": 85.05, "right": 31.2, "top": 42.5, "bottom": 79.4}`
  (для титула `mtek-kp` нижнее `56.7`; для `mtek-kr` верхнее `56.7`, нижнее `56.7`, правое `28.35`; для чистого ГОСТ правое `42.5`, верхнее/нижнее `56.7`).
- `layout.hyphenation` — `{"value": false}` (запрет автопереносов по МТЭК п. 3.2.1!).
- `layout.differentFirstPage` — `{}` (отключает номер на первой странице секции).
- `layout.pageNumberFormat` — `{"format": "decimal", "start": 2}` (`start: 3`, если вкладывается лист задания).
- `layout.break` — `{"kind": "nextPage"}` (разрыв секции со следующей страницы).

### Стили (точные поля `CharProps` и `ParaProps`)
- **Основной стиль `Normal` (МТЭК):**
  ```json
  execute({
    command: "styles.modify",
    params: {
      style: "Normal",
      chr: {"font": "Times New Roman", "size": 14, "bold": false, "color": "000000", "underline": false},
      para: {"align": "justify", "indentFirst": 42.5, "spaceBefore": 0, "spaceAfter": 0, "lineSpacing": {"rule": "multiple", "value": 1.0}}
    }
  })
  ```
- **Заголовки разделов `Heading 1` / `Heading 2` (МТЭК — не полужирные!):**
  ```json
  execute({
    command: "styles.modify",
    params: {
      style: "Heading 1",
      chr: {"font": "Times New Roman", "size": 14, "bold": false, "color": "000000"},
      para: {"align": "left", "indentFirst": 42.5, "spaceBefore": 0, "spaceAfter": 0, "keepNext": true, "keepLines": true, "lineSpacing": {"rule": "multiple", "value": 1.0}}
    }
  })
  ```
- Посмотреть все стили: `styles.manage` (`{"sort": "recommended"}`).

### Абзацы, текст и форматирование
- Выделение: `select_text({text: "...", occurrence: 1})` или `execute({command: "caret.set", params: {pos: {story: "body", path: [blockIdx], off: 0}}})`.
- Отступы и выравнивание абзаца:
  - `para.indents` — `{"left": 0, "firstLine": 42.5}` (42.5 pt = 1.5 см; 35.4 pt = 1.25 см)
  - `para.lineSpacing` — `{"value": 1.0}` (или `1.5` для ГОСТ)
  - `para.spacing` — `{"before": 0, "after": 0}`
  - `para.align` — `{"value": "justify" | "center" | "left" | "right"}`
  - `para.keepNext` / `para.keepLines` / `para.pageBreakBefore` / `para.widowControl` — `{"value": true}`
- Форматирование символов:
  - `format.font` (`{"name": "Times New Roman"}`), `format.size` (`{"size": 14}`), `format.bold` (`{"value": false}`), `format.underline` (`{"value": false}`), `format.color` (`{"color": "000000"}`).

### Структура, оглавление, формулы, таблицы
- `insert.pageBreak` (`{}`)
- `insert.pageNumber` (`{"position": "bottom", "align": "center"}` — только для `mtek-kr` / `gost` без штампов!)
- `references.toc` — `{"levels": 3, "pageNumbers": true, "rightAlign": true, "tabLeader": "dot", "headingStyles": true, "tcFields": true}`
- `references.updateToc` (`{}`), `references.updateFields` (`{"all": true}`)
- `insert.equation` — `{"latex": "T = \\frac{T_i}{N_i}", "display": true}` (формулы собирать через `insert.equation`, не пробелами!).
- `insert_table` (прямой MCP-инструмент) — сразу вставляет заполненную таблицу; далее:
  - `table.borders` (`{"kind": "all", "width": 0.5, "color": "000000"}`)
  - `table.rowHeight` (`{"height": 22.7, "rule": "atLeast"}` — 8 мм минимум по МТЭК!)
  - `table.repeatHeader` (`{}` на шапке)
- `insert.picture` — `{"path": "...", "width": 396.9, "alt": "Рисунок ..."}` (далее `arrange.wrap` `{"wrap": "inline"}` и `para.align` `{"value": "center"}`).

### Экспорт PDF / PNG
- `file.exportPdf` (`{"path": "...", "strict": true}`)
- `file.exportPng` (`{"path": "...", "page": 1}`)
