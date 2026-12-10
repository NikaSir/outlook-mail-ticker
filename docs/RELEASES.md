# Сборка и выпуск Outlook Mail Ticker

## Доступные версии

| Канал | Версия | Источник |
| --- | --- | --- |
| GitHub Releases | `0.4.12` | [Тег и ZIP Windows x64](https://github.com/NikaSir/outlook-mail-ticker/releases/tag/v0.4.12) |
| Сборка из `main` | `0.4.15` | [Коммит `6a6e9c1`](https://github.com/NikaSir/outlook-mail-ticker/commit/6a6e9c1a3f936f366e2d670673c296db2cac1210) · [Windows x64 CI](https://github.com/NikaSir/outlook-mail-ticker/actions/runs/48074386662) |

Артефакт Actions хранится по правилам GitHub Actions. Для постоянной ссылки на скачивание служит ZIP на странице [GitHub Releases](https://github.com/NikaSir/outlook-mail-ticker/releases).

SHA-256 опубликованного архива `Outlook_Mail_Ticker_0.4.12_Windows_x64.zip` указан в метаданных GitHub. Значение `526f396a8009ae28ebe3ab58b19a59c53e13866b886e2058b9820cf1ee368e4f`. [Релиз](https://github.com/NikaSir/outlook-mail-ticker/releases/tag/v0.4.12)

## Сборка и проверки

Локальная сборка запускается из `Build.cmd` в Windows x64. В CI применяется версия компилятора, заданная в [workflow Windows](../.github/workflows/windows-build.yml), и референсные сборки .NET Framework 4.8.

Проверка `Build Windows x64` запускает регрессионные тесты, сверяет версию манифеста, EXE и заголовка `README.txt`, проверяет архитектуру и ресурсы, сравнивает хеши двух сборок и запускает деморежим из распакованного ZIP. Сценарии с рабочим профилем классического Outlook и переносом плашки между физическими мониторами проверяются отдельно.

Файлы внутри ZIP получают дату и время упаковки. В CI применяется московское время, при локальной упаковке используется время компьютера. Для сравнения SHA-256 в одном запуске CI обе копии ZIP получают одну и ту же отметку времени.

## Публикация

1. Выберите точный коммит в `main` с успешной проверкой `Build Windows x64`.
2. Скачайте ZIP из этого запуска. Сверьте номер версии в имени и SHA-256 со сводкой CI. Подробности изменений возьмите из [истории версий](../CHANGELOG.md).
3. При публикации создайте релиз с тегом `v<версия>` на этом коммите, приложите проверенный ZIP и укажите его SHA-256.

Рабочий процесс собирает ZIP и сохраняет артефакт. GitHub Release создаётся вручную.
