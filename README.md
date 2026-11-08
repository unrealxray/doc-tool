# doc-tool

Единый CLI-инструмент и Python-библиотека для чтения, навигации по оглавлению, полнотекстового поиска, извлечения таблиц и изображений, рендеринга страниц, конвертации и безопасной замены текста с сохранением форматирования в офисных документах и PDF.

Каноническая копия для вызовов внутри Vault расположена в `05 Skills/scripts/doc-tool.py`, а также обёрнута в MCP-сервер `vault-doc` (`05 Skills/scripts/mcp/doc_mcp.py`).

## Поддерживаемые форматы

| Формат | Расширения | Единица диапазона (`--range`) |
|---|---|---|
| Word | `.docx`, `.docm` | `block` (абзац или таблица, 1-based) |
| PDF | `.pdf` | `page` (страница, 1-based) |
| PowerPoint | `.pptx`, `.pptm` | `slide` (слайд, 1-based) |
| Excel | `.xlsx`, `.xlsm` | `row` (строка в выбранных листах, 1-based) |

Конвертация между `.md`, `.docx`, `.odt`, `.html` поддерживается через Pandoc (с автоматическим текстовым экспортом в `.md`).

## Команды CLI

```bash
python doc_tool.py info    <file>                             # сводка: объём, метаданные, листы/слайды/страницы
python doc_tool.py outline <file>                             # дерево заголовков / слайдов / закладок с номерами блоков/страниц
python doc_tool.py read    <file> [--range A-B] [--sheet S]   # чтение текста всего файла или диапазона
python doc_tool.py search  <file> <query> [--regex] [-i]      # поиск совпадений с точным адресом и контекстом
python doc_tool.py tables  <file> [--range A-B] [--sheet S]   # извлечение таблиц в формате Markdown
python doc_tool.py replace <file> <old> <new> [--apply]       # замена текста с сохранением стилей runs (docx, pptx, xlsx)
python doc_tool.py images  <file> [--output DIR]              # извлечение встроенных изображений (с дедупликацией)
python doc_tool.py render  <file.pdf> [--range A-B] [--dpi N] # рендер страниц PDF в PNG
python doc_tool.py convert <file> --to FORMAT [-o OUT]        # конвертация (md / docx / odt / html)
```

## Безопасность и маршрутизация вывода (`10 Output`)

- **`replace` по умолчанию работает в режиме dry-run:** без флага `--apply` файл не изменяется, выводится только статистика совпадений по блокам/слайдам/листам.
- При передаче `--apply` без `--in-place` и без явного `--output` изменённая копия автоматически сохраняется в `10 Output/` (в соответствии с правилом `Clean Root Invariant & 10 Output Policy`), не перезаписывая исходник.
- Извлечённые изображения (`images`), отрендеренные страницы (`render`) и сконвертированные файлы (`convert`) также по умолчанию направляются в `10 Output/`.

## Зависимости

- `python-docx` (`.docx` / `.docm`)
- `pymupdf` (`fitz`) или `pypdf` (`.pdf`)
- `python-pptx` (`.pptx` / `.pptm`)
- `openpyxl` (`.xlsx` / `.xlsm`)
- `pandoc` (опционально, для конвертации форматов)
