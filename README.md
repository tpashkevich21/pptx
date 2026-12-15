# pptx

Навык для работы с презентациями PowerPoint (`.pptx`, `.potx`, `.pptm`, `.ppsx`): создать колоду с
нуля, прочитать текст, таблицы, данные диаграмм и заметки докладчика, отредактировать готовую
презентацию или шаблон, добавить, удалить и переставить слайды, собрать файл обратно после правки XML
и проверить его перед выдачей.

Исходный навык — `pptx` из набора Anthropic Agent Skills (лицензия Apache 2.0, см. `LICENSE.txt`).
Эта версия адаптирована для OpenCode и Codex и для обычного рабочего компьютера, а не только для
Linux-песочницы.

## Установка

Папка уже лежит в общем каталоге навыков:

```text
C:\Users\User\.agents\skills\pptx\
```

- **OpenCode** и **Codex** читают пользовательские навыки из `~/.agents/skills/<имя>/`
  (в Windows это `C:\Users\User\.agents\skills\`).
- Для отдельного проекта скопируйте папку в `.agents/skills/pptx/` внутри репозитория.
- Имя папки должно совпадать с полем `name` во frontmatter — здесь это `pptx`.
- Перезапускать ничего не нужно: навык подхватывается при следующем запросе, если описание подходит
  под задачу.

## Зависимости

| Компонент | Зачем | Обязателен |
|---|---|---|
| Python 3.9+ | все скрипты | да |
| `python-pptx` | чтение текста, правка, дублирование слайдов | да |
| `Pillow` | сетки миниатюр | для `thumbnail.py` |
| `defusedxml`, `lxml` | разбор и правка XML презентации | да |
| LibreOffice | презентация → PDF и картинки, миниатюры, визуальная проверка | нет, но без него нет визуальной проверки |
| `pdftoppm` (poppler), `pymupdf` или `pypdfium2` | PDF → картинки | один из трёх |
| Node.js 18+ и `pptxgenjs` | создание презентаций скриптом | только если презентация создаётся |

```powershell
python -m pip install python-pptx pillow defusedxml lxml
python -m pip install pymupdf          # или поставьте poppler, подойдёт и pypdfium2
```

Для создания презентаций `pptxgenjs` ставится в рабочую папку проекта, а не глобально:

```powershell
npm init -y
npm install pptxgenjs
node build.js
```

Путь к LibreOffice можно задать переменной окружения `SOFFICE_PATH`, если программа установлена в
нестандартное место; иначе скрипты ищут её в `PATH` и в стандартных каталогах Windows и macOS.

LibreOffice — не Microsoft Office. На машине, где установлен только Office, конвертация в PDF и
миниатюры работать не будут: навык скажет об этом прямо, а не выдаст непроверенный результат.

## Быстрый старт

```powershell
# прочитать презентацию
python "C:\Users\User\.agents\skills\pptx\scripts\slide_text.py" deck.pptx

# сетка миниатюр всех слайдов (нужен LibreOffice)
python "C:\Users\User\.agents\skills\pptx\scripts\thumbnail.py" deck.pptx deck-thumbs

# правка существующей презентации
python -c "import sys,zipfile; zipfile.ZipFile(sys.argv[1]).extractall('unpacked')" deck.pptx
python "C:\Users\User\.agents\skills\pptx\scripts\add_slide.py" unpacked slide2.xml --after slide2.xml
python "C:\Users\User\.agents\skills\pptx\scripts\clean.py" unpacked
python "C:\Users\User\.agents\skills\pptx\scripts\pack.py" unpacked out.pptx
python "C:\Users\User\.agents\skills\pptx\scripts\office\validate.py" out.pptx --original deck.pptx
```

## Что изменено по сравнению с исходным архивом

- `SKILL.md` переписан под переносимый формат: убраны отсылки к артефактам Claude, к песочнице и к
  предустановленным пакетам; добавлены проверка окружения, установка `pptxgenjs` в папку проекта,
  команды, одинаково работающие в PowerShell, cmd и bash, честное поведение при недоступной
  визуальной проверке, финальный чек-лист.
- Описание сокращено до лимита 1024 символа и дополнено русскими формулировками запросов
  («сделай презентацию», «оформи слайды», «прочитай pptx»).
- `scripts/office/soffice.py` заменён на версию с поиском `soffice` в стандартных каталогах Windows и
  macOS, поддержкой `SOFFICE_PATH` и `LD_PRELOAD`-шимом только для Linux.
- `scripts/thumbnail.py`: если `pdftoppm` не установлен, PDF разбирается через PyMuPDF или
  pypdfium2; ошибка перечисляет, что можно поставить.
- `scripts/pack.py` — новый: собирает `.pptx` из распакованной папки без `zip` и `Compress-Archive`,
  пишет только файлы с разделителем `/` и `[Content_Types].xml` первым. В Windows это единственный
  надёжный способ собрать файл обратно.
- Все скрипты печатают в UTF-8, иначе в консоли Windows русский текст и русские имена файлов
  превращаются в мусор.
- В `office/validate.py` подсказка про удаление папок из архива переведена с `zip -dq` на `pack.py`.

## Проверка

Выполнено на этой машине (Windows, Python 3.12, LibreOffice не установлен):

- `slide_text.py` прочитал тестовую презентацию с кириллицей и таблицей.
- `office/validate.py` на презентации, созданной `python-pptx`: `All validations PASSED!`; повторная
  проверка после распаковки и `pack.py` — тоже без ошибок, в том числе с `--original`.
- `add_slide.py` продублировал слайд, `clean.py` не нашёл лишних файлов, `pack.py` собрал файл из 42
  частей.
- Запасной путь PDF → картинки через PyMuPDF проверен на отдельном PDF: картинка создана.
- `thumbnail.py` без LibreOffice завершается понятной ошибкой
  `soffice not found: install LibreOffice or set SOFFICE_PATH to soffice.exe`.
- Создание презентации через `pptxgenjs` и визуальная проверка слайдов не выполнялись: на машине нет
  LibreOffice, разрешение на установку npm-пакетов не запрашивалось.

## Лицензия

Apache License 2.0, полный текст — в `LICENSE.txt`.
