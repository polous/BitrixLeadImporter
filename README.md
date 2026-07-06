# Bitrix Lead Importer

Самодостаточное WinForms-приложение для создания сделок в Bitrix из Google Sheets или локального `.xlsx`.

## Что делает

- по умолчанию загружает Google Sheets через CSV-export;
- умеет читать локальный `.xlsx`;
- импортирует только заданный диапазон строк;
- распознает разные форматы колонок по алиасам из `appsettings.json`;
- нормализует российские телефоны в формат `+7XXXXXXXXXX`;
- выбирает ответственного менеджера из выпадающего поля с поиском;
- проверяет дубли внутри файла и в Bitrix по телефону/email;
- создает сделки через `batch`;
- пишет лог импорта в `data/import-log.json`.

## Webhook

Webhook не показывается в форме. Он хранится в файле `.env` рядом с приложением:

```text
BITRIX_WEBHOOK=https://...
```

В репозитории хранится только `.env.example`; рабочий `.env` не коммитится.
При локальной публикации `.env` автоматически вшивается в single-file exe, если файл есть рядом с проектом.

## Google Sheets analytics

Для обновления онлайн-таблицы аналитики нужен service account Google. Рабочий файл
`google-service-account.json` не коммитится; в репозитории есть только
`google-service-account.example.json`.

При локальной публикации `google-service-account.json` автоматически вшивается в exe,
если файл есть рядом с проектом.

## Запуск из исходников

```powershell
dotnet run --project .\BitrixLeadImporter.csproj
```

## Публикация в один exe

```powershell
dotnet publish .\BitrixLeadImporter.csproj -c Release
```

Готовые файлы будут в `bin\Release\net9.0-windows\win-x64\publish`.

## Настройка колонок

Если названия колонок Excel/Google Sheets отличаются, добавь их в `ColumnAliases` в `appsettings.json` или в `data/settings.json`.

Минимальные данные строки: компания или контакт, а также телефон или email.

В диапазоне строк `0` означает значение по умолчанию: начало определяется автоматически после заголовка, конец читается до последней строки.
