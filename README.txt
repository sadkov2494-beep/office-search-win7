Офисный поисковик v4.2.0
========================

Скачать готовый EXE
-------------------
Релизы GitHub (после сборки Actions):
  https://github.com/sadkov2494-beep/office-search-win7/releases

Прямая ссылка на последний релиз (когда появится файл):
  https://github.com/sadkov2494-beep/office-search-win7/releases/latest
  → скачайте OfficeSearch.exe

Что это
-------
Локальный поиск по документам. Интернет не нужен.
Один файл OfficeSearch.exe для Windows 7 / 8 / 10 / 11 (x64).

Куда сохраняется база
---------------------
Рядом с OfficeSearch.exe:
  file_index.db     — индекс поиска
  config.json       — папки и настройки
  office_search.log — журнал индексации

Форматы
-------
txt, csv, log, md, xml, html
docx, doc, rtf
xlsx, xls
pdf (OCR до 350 стр., до 150 МБ)
pptx, ppt
odt, ods, odp

Запуск
------
1. Скачайте OfficeSearch.exe
2. Запустите, откройте http://127.0.0.1:7777
3. Настройки → папки → Полная переиндексация

Сборка у себя (Python 3.8.10 для Win7)
--------------------------------------
  build_exe.bat

Поиск
-----
  вир · автор:Иванов · тип:pdf · изменен:вчера · "фраза"
