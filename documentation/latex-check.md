# Как сравнить index с XeLaTeX

Запускайте из корня проекта в PowerShell 7. Здесь установлены TeX Live 2025 для Cygwin (`C:\tools\cygwin`), Times New Roman, Symbol, MT Extra, Cambria Math и Python 3.13. Нужны `fonttools`, `numpy`, `scipy`, `pymupdf`, `olefile` и `pillow`. Модули PyMuPDF и olefile также ищутся в `build/stage7/pdf/`. Перед пересборкой убедитесь, что никто не редактирует формулу, и штатно завершите занятый сервер.

### Без Word

```powershell
pwsh -NoProfile -File .\build.ps1
pwsh -NoProfile -File .\tests\latex\build.ps1
.\build\Release\FormulaTests.exe --palette
python -X utf8 tests/latex/verify.py
python -X utf8 tests/latex/pixels.py
python -X utf8 tests/latex/atlas.py
```

В `build/stage7/latex/` появятся `10.pdf`, `12.pdf`, `14.pdf` и три `palette-*.pdf`. Смотрите `palette-diff.csv` для глифов, смещений и ширин, `pixels.csv` и `symbols.pdf` для масок. Чтобы сравнить две версии вёрстки при том же наборе ячеек, до правки сохраните копию `indices.csv` под именем `before.csv`. Существующий исторический файл сохраните отдельно. После изменения палитры пересоберите эталоны.

### Формулы в Word

Используйте [отдельный тестовый Word](../ARCHITECTURE.md#отдельный-экземпляр-word) с зарегистрированной Release-сборкой и без открытых окон index. Для каждого прогона выберите новое имя. Ключ `-Measure` дополнительно выполняет 100 правок. При проверке по готовым документам можно начать с `Proof.py`, задав `$run = 'inline-1'`.

```powershell
$run = 'proof-' + (Get-Date -Format yyyyMMdd-HHmmss)
pwsh -NoProfile -STA -File .\tests\ProofWord.ps1 -Run $run -Capture
python -X utf8 tests/Proof.py $run
python -X utf8 tests/MathTypeProof.py $run
python -X utf8 tests/PrintProof.py $run
```

В `build/stage7/$run/` сравните экспорт исходного документа (`14.pdf`) с той же страницей эталона. Положение при вставке уже учтено. В `compare.csv` положительное `aligned_above` означает подъём над строкой. Параметр `-CompareScript` нужен только для отдельной проверки старого способа обработки копии. `print.pdf` сохраняет натуральный размер. `MathTypeProof.py` использует [сохранённые снимки](gui-reference/mt7/) без запуска MathType.

### Что важно для сравнения

- Набирайте формулы независимо в [reference.tex](../tests/latex/reference.tex) и [Write-Sample](../tests/ProofWord.ps1). Сверяйте порядок и структуру полей. Страницы 1–17 общие, 18–19 — проверки пределов index. При добавлении страниц обновите проверки количества и нумерацию.
- Для размеров Word нужны **10, 12, 14 bp** по 1/72 дюйма. Оставляйте `\displaystyle`, индексы 58 и 42 %, Times New Roman, наклонный Symbol для строчных греческих букв и Cambria Math для конструкций. `symbol.py` читает глифы из Windows Symbol. Подстановка другого шрифта изменит метрики. Проверяйте сообщения компилятора и `verify.py`.
- Сохраните прямые `a` с обеих сторон и отступ в один кегль. При наложении совмещайте базовую линию текста и начало образца. Не растягивайте рисунок до общей ширины. Для растра 384 dpi соответствуют 400 % при 96 DPI или 200 % при 192 DPI. Сверяйте отдельно метрики, маски и отсутствие касаний. [Примеры отличий](stage7.md).
