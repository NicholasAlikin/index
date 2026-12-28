# index.

Редактор формул для Windows x64 и настольного Microsoft Word. Формулы открываются в отдельном окне и остаются редактируемыми в DOCX.

## Установка и обновление

Для надстройки нужны **Word x64** и **.NET Framework 4.x**. Права администратора не требуются.

1. Скачайте [index-word-x64.zip](https://github.com/NicholasAlikin/index/releases/latest/download/index-word-x64.zip) из [последнего релиза](https://github.com/NicholasAlikin/index/releases/latest).
2. Сохраните документы и закройте Word. Если index уже запущен, выберите **Σ → Выход из index** в области уведомлений.
3. Распакуйте весь архив в постоянную папку, например `%LOCALAPPDATA%\Programs\index`. При обновлении замените файлы в прежней папке.
4. Запустите `Index.WordSetup.exe`, проверьте путь и нажмите **Подключить**. Откройте Word и выберите вкладку **index**.

<p><img src="documentation/readme/setup.png" width="418" alt="Окно подключения вкладки index к Word с путём к папке программы"></p>

Храните редактор `index.exe`, надстройку `Index.Word.dll` и утилиту `Index.WordSetup.exe` вместе. После переноса повторите шаг 4 в новой папке. В архиве также есть [памятка](documentation/INSTALL.txt) и [инструкция по установке](documentation/Index.WordSetup.md).

## Вкладка index в Word

Вставляйте формулы в текст или на отдельную строку. Для [автоматической нумерации](documentation/guide.md#настройка-нумерации) выберите **Номер справа** или **Номер слева**. Нажмите **Вставить ссылку…** и дважды щёлкните номер в документе или найдите формулу [по номеру или тегу](documentation/guide.md#ссылки-и-теги). После перестановки или удаления формул нажмите **Обновить**, чтобы пересчитать номера и ссылки.

<p><img src="documentation/readme/word.png" width="780" alt="Вкладка index в Word с переключателем index и MathType и двумя формулами с номерами справа"></p>

В группе **Сочетания клавиш** выберите **index** или **MathType**. Выбор сохраняется в текущем DOCX. Если надстройка MathType не загружена, сочетания сразу работают в index.

| Клавиши в Word | Вставка формулы |
|---|---|
| `Ctrl+Alt+Q` | В строку |
| `Alt+Q` | Отдельной строкой |
| `Alt+Shift+Q` | С номером справа |

## Как работает редактор

Word автоматически запускает `index.exe` в режиме OLE-сервера, когда вы вставляете формулу index или открываете её двойным щелчком. Если сервер уже работает, он открывает новое окно редактора.

<p><img src="documentation/readme/editor.png" width="706" alt="Окно index с двумя рядами палитр и суммой ряда из обратных квадратов"></p>

Нажмите `Ctrl+S`, чтобы обновить формулу в Word и продолжить правку. При закрытии окна index передаст изменения в Word и останется в области уведомлений под значком **Σ**. Для просмотра и печати документа достаточно сохранённого в DOCX векторного изображения.

В верхнем ряду палитр выбирайте символы, например знаки сравнения. В нижнем — шаблоны дробей, корней, матриц и других конструкций. Между полями переходите клавишей `Tab`.

<p><img src="documentation/readme/relations.png" width="168" alt="Палитра знаков отношений"> <img src="documentation/readme/matrices.png" width="158" alt="Палитра шаблонов матриц"></p>

## Обмен с LaTeX

В редакторе нажмите `Ctrl+Alt+V` и введите код LaTeX. Проверьте формулу в области предпросмотра и нажмите `Ctrl+Enter` для вставки.

<p><img src="documentation/readme/latex-preview.png" width="620" alt="Код LaTeX и предпросмотр определённого интеграла в index"></p>

После вставки можно изменить пределы интегрирования или дописать результат.

<p><img src="documentation/readme/latex-result.png" width="405" alt="Тот же интеграл в редакторе с добавленным результатом π/4"></p>

`Ctrl+Alt+C` копирует выделение или всю формулу как LaTeX. Устанавливать TeX не нужно. Поддерживаются [математические фрагменты](documentation/guide.md#обмен-с-latex) без пользовательских макросов.

## Сборка

- PowerShell 7, Visual Studio 2022 или Build Tools 2022 с MSVC v143 x64, MFC и ATL, Windows SDK и C++ CMake tools for Windows.
- Для надстройки — компилятор C# из .NET Framework 4.x и сборки Office, Microsoft.Office.Interop.Word и Extensibility в GAC.

Перед пересборкой закройте Word и выйдите из index через **Σ**. Из корня проекта выполните команды сборки и запуска редактора.

```powershell
pwsh -NoProfile -File .\build.ps1
.\bin\index.exe
```

Сборка Release создаёт `bin\index-word-x64.zip`. Параметр `-EditorOnly` собирает только редактор, `-PackageOnly` пересобирает утилиту и архив из готовых EXE и DLL. Для подключения вкладки выполните `pwsh -NoProfile -File .\WordAddin.ps1`, для отключения добавьте `-Remove`.

[Руководство](documentation/guide.md) · [Архитектура и проверки](ARCHITECTURE.md) · [История](documentation/history/) · [План](PLAN.md)
