---
name: wordcraft-gotchas
description: Operational gotchas for WordCraft MCP docx editing - write-root, batch tool, select patterns, styles, lists, tables, equations. Read before any WordCraft editing session; while debugging "bad anchor", styles.modify schema errors, list numbering, broken formulas or inherited formatting.
---

Reference, read on demand: one rule per line, grouped by object. Every rule was learned by burning tool calls in a real session - do not re-derive them.

## Файлы и write-root

- Песочница WordCraft НЕ видит `~/Projects` (и вообще мир вне своего enforced-корня) — править файл «прямо там, где лежит» нельзя. Мост — `~/Documents`, общий для обеих ФС: cp файла в `~/Documents/wc_<работа>/` → правка и save там → `cp` назад в проект → сверка md5 стейджа и финала. Стейджинг после возврата вычистить.
- Документ живёт под doc-id, выданным при открытии. После падения сессии или в новом сеансе id умирает - переоткрыть `wordcraft_open_document` (id в старых вызовах не переиспользовать).
- `wordcraft_key` / `wordcraft_click` / `wordcraft_screenshot` требуют desktop-режим (`wordcraft --control 7981`) - обычно недоступен, всё делать командами.

## Команды и пакет

- Пакетные правки - отдельный инструмент `wordcraft_batch`. `batch` / `batch.run` / `wordcraft_batch` как команда внутри `wordcraft_execute` не работают.
- Схема параметров не угадывается: перед первой правкой темы вызвать `wordcraft_list_commands {query}` по ней (styles / format / table / list / select / edit). Ключи проверять там же: `lineSpacing:{rule:"multiple", value:1.5}`; ParaProps: `align, firstLine, spaceBefore, spaceAfter, indentLeft, lineSpacing`. Канал - только шлюз `mcp({tool:"wordcraft_list_commands", args:{query:…}})`: `mcp({search})` команды не находит (они данные, а не инструменты), неймспейс-прокси есть лишь у cadcraft - там `wordcraft_*` «not found».
- `text.insert` многострочным текстом - только с `paragraphs:true`.
- `insert.footer` / `insert.header` оставляют каретку в колонтитуле - сразу `insert.closeHeader`.
- `wordcraft_render_page` возвращает страницу целиком (порядка 180К символов контекста за вызов): формулы и табуляции проверять в scale 1.3–1.4, прочую вёрстку - меньшим масштабом и только затронутые страницы; все страницы подряд не рендерить.

## Выделение

- Основной паттерн позиционирования: `select.text {text, occurrence}` → команды на выделении.
- `select.range` с Pos `{path, off}` хрупок на вручную построенных путях («bad anchor») - путь брать из `wordcraft_inspect_document`, не конструировать; в Pos обязателен `story:"body"`, без него «bad `anchor`» даже на пути из inspect.
- `caret.right {extend:true}` на границе абзаца прыгает на следующий абзац; `text.delete` там сливает абзацы (откат - `edit.undoTo`).
- `select.text {text:"\f"}` находит разрыв страницы; после удаления остаётся пустой абзац (безвредно).

## Таблицы

- `table.selectRow` берёт строку по фокусу, не по якорю: после `table.selectTable` это последняя строка. Для шапки - заново `select.text` в ячейку 1-й строки, затем `table.selectRow`.
- После `wordcraft_insert_table` каретка остаётся в первой ячейке - наружу через `select.range` на путь абзаца после таблицы (взять из `wordcraft_inspect_document`).
- Полезное: `para.pageBreakBefore`, `table.properties {headerRow, allowBreak}`, `table.repeatHeader`, `styles.copyFrom` (требует `styles:[…имена]`).

## Стили и списки

- `para.normal` / `para.style {"Normal"}` снимают numPr (нумерацию); `list.define {apply}` вешает стиль ListParagraph. Рецепт пункта списка: select → `text.insert` без «– » → `list.define {num:2, apply:true, levels:[{format:"bullet", text:"–", follow:"space", align:"left", alignedAt:0, indentAt:35.4, font:"Times New Roman"}]}` → `para.indents {left:0, firstLine:35.4}`.
- Не использовать `list.define` с `levels:[{style:"Normal"}]` - связка стиля с уровнем нумерует чужие абзацы (вводные, даже футер). Лечение - один `edit.undo`.
- `pageBreakBefore`, зашитый в стиле, невидим: `styles.manage` его в `format` не показывает, в props абзаца его тоже нет - «разрывов нет» по инспекции не вывод. Детект - распаковкой OOXML python-ом (`unzip` в системе нет): посчитать `pageBreakBefore` в `word/styles.xml` (зашитые в стиль) и в `word/document.xml` (прямые props); рендер - только визуальное подтверждение. Лечение - `para.pageBreakBefore {value:false}` на каждом абзаце стиля (прямой prop перебивает стиль).

## Формулы и уравнения

- Формулу с номером собирать плейсхолдерами: в текст вставить маркеры вида `EQ31`/`SUB31` (уникальные, в прозе не встречаются), затем `select.text {text:"EQ31"}` → `insert.equation {latex, display:false, edit:false}`. Массовая замена - одним batch.
- Сложный latex сначала проверить одной формулой и рендером, потом гнать массу: `\max` уезжает в нижний индекс и съедает остаток уравнения; рендер до массы ловит это дёшево.
- Готовую формулу править `equation.set {latex}` по выделению диапазона, не пересозданием.
- После массовой замены - проверка остатка: `wordcraft_get_text` и grep по `EQ\d`/`SUB\d` (и `<!-- allow:` из humanizer-линтера), иначе забытый плейсхолдер доедет до финала и будет пойман только рендером, если вообще.

## Наследование форматирования

- Прямое форматирование (`para.align`, `para.indents`, `para.tabs`) живёт на абзаце и наследуется всем следующим абзацам цепочки Enter: центрирование уезжает в прозу, табуляции формульных абзацев отрывают номер заголовка от текста. После блока нестандартного форматирования чистить сразу: `select.range` по затронутым абзацам → `para.set {props:{align:"justify", firstLine:35.4, indentLeft:0, ...}}`.
- `para.tabs {clearAll:true}` по всему документу задевает и формульные абзацы - после чистки восстановить `para.tabs {set:[...]}` на каждом формульном абзаце (позиции держать под рукой).
