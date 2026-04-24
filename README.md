# clean_wb_kiz

Маленькая Windows-утилита для обрезки крипто-ключа из КИЗов в xlsx-шаблоне
WB («Сборочные задания»). Перетаскиваешь xlsx на иконку .exe — рядом
появляется `*_cleaned.xlsx`, уже готовый для загрузки в кабинет WB.

Собирается автоматически в GitHub Actions на `windows-latest` (через
PyInstaller `--onefile --windowed`). Выходной `.exe` публикуется как
артефакт workflow-ран'а.

## Как получить .exe (первый раз)

### Вариант A — через веб-интерфейс GitHub

1. Создай новый **public** (или private) репозиторий в GitHub,
   например `clean-wb-kiz`.
2. Залей в него содержимое этой папки (кнопка «Add file → Upload files»):
   - `clean_wb_kiz.py`
   - `.github/workflows/build.yml`
   - `README.md`
3. Как только файлы лягут в `main` / `master`, во вкладке **Actions**
   запустится workflow «Build clean_wb_kiz.exe». Ждать ~2–3 минуты.
4. Открой завершившийся ран → внизу блок **Artifacts** → скачай
   `clean_wb_kiz-exe.zip`. Внутри — `clean_wb_kiz.exe`.
5. Вытащи .exe на рабочий стол целевого Windows-компа — он
   самодостаточный (Python не нужен).

### Вариант B — через `git push`

```bash
cd clean_wb_kiz_app/
git init
git add .
git commit -m "initial"
git remote add origin https://github.com/<ваш-юзернейм>/clean-wb-kiz.git
git branch -M main
git push -u origin main
```

Actions запустятся автоматически, экзешник появится в артефактах.

## Как пользоваться .exe

1. `clean_wb_kiz.exe` — на рабочий стол.
2. Перетащить на него один или несколько `.xlsx` с шаблоном WB.
3. Появится MessageBox с отчётом:
   ```
   ✅ template-sgtin-WB-GI-232874701.xlsx
       → template-sgtin-WB-GI-232874701_cleaned.xlsx
       листы: Сборочные задания
       обрезано: 51, уже ок: 0, невалидных: 0 (всего строк: 51)
   ```
4. `*_cleaned.xlsx` — загружаешь в кабинет WB.

Исходный файл не меняется.

## Что именно делает

- Ищет колонку с заголовком «**КИЗ**» в первой строке на любом листе xlsx
  (регистронезависимо; также распознаются «код маркировки», «код идентификации»,
  «chestny znak», «chz»).
- Для каждой строки со 2-й до последней: если значение матчит
  `^01\d{14}21.{13}` и длиннее 31 символа — обрезает до 31.
- Если уже 31 — не трогает. Если мимо формата — не трогает и считает невалидным.
- Сохраняет результат рядом с исходником под именем `{имя}_cleaned.xlsx`
  (с сохранением всех стилей/формул/порядка строк).

## Пересборка при изменениях

Любая правка `clean_wb_kiz.py` → `git push` → Actions автоматически
перезапустятся, новый `.exe` появится в артефактах последнего ран'а.

## Локальный запуск без сборки (Mac/Linux/Windows с Python)

```bash
pip install openpyxl
python3 clean_wb_kiz.py /path/to/template.xlsx
```

Результат — окошко tkinter с отчётом, рядом с исходником — `_cleaned.xlsx`.
