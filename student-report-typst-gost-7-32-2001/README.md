# Студенческие отчёты в Typst и Word

Начни с [инструкции](SKILL.md). Для лабораторных, курсовых, ВКР и докладов есть [примеры вычитки и проверки содержания](references/writing.md).

- [Шаблоны](templates/) — модульный проект с тремя вариантами титула.
- [Создание проекта](scripts/init_project.py) — шесть поддиректорий и корневой сборщик.
- [Экспорт DOCX](scripts/export_docx.py) — редактируемый Word из той же модели Typst.
- [Проверка](scripts/preflight.py) — данные, ссылки, PDF и структура DOCX.

Сначала создаётся структура, затем выбирается титул: `lab`, `mai-course` или `generic`. Для задания без титула укажи `--title none`. Профили оформления: `student-lab`, `student-course`, `gost-2001-strict`. Сборка не выбирает неизвестный титул молча.

```bash
python3 scripts/init_project.py /tmp/my-report --title lab
# Заполнить реквизиты и главы, добавить реальные изображения/таблицы.
typst compile /tmp/my-report/report.typ /tmp/my-report/report.pdf
python3 scripts/export_docx.py /tmp/my-report/report.typ /tmp/my-report/report.docx
python3 scripts/preflight.py /tmp/my-report/report.typ /tmp/my-report/report.pdf --docx /tmp/my-report/report.docx
```

В DOCX работают многоуровневая нумерация глав, отдельный список источников и автоматическое оглавление. Для расчёта страниц оглавления при экспорте доступен `--refresh-toc`. Требуются LibreOffice и `pypdf`.

[Формат проекта](references/project-format.md) · [Титулы](references/title-pages.md) · [DOCX и ограничения](references/docx.md) · [ГОСТ 2001](references/gost-7.32-2001.md)

Запусти проверки командой `python3 -m unittest discover -s tests -v`. Для полного прогона нужны Typst, шрифты проекта, python-docx, Poppler, LibreOffice и pypdf.
