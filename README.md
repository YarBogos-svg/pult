# Пульт

Личный пульт парсеров. Основной способ запуска на Windows 11 — готовый `Pult.exe`.

## Установка на Windows

1. Открой [последний релиз](https://github.com/YarBogos-svg/pult/releases/latest).
2. Скачай `Pult-Windows.zip` и распакуй архив.
3. Запусти `Install-Pult.bat`.
4. Ярлык **Пульт** появится на рабочем столе. Python ставить не нужно.

Можно не устанавливать программу и просто открыть `Pult.exe` из распакованной папки.

При первом запуске пульт сам скачает Chromium той ревизии, которую требует встроенный Playwright, в `%LOCALAPPDATA%\ms-playwright`. Старые папки `chromium-*` от прошлых установок не считаются готовым браузером. Excel, логи, логины и `articles.xlsx` лежат в `%LOCALAPPDATA%\Pult`. Кнопка **Папка данных** открывает эту папку.

Если окно закрылось с ошибкой, смотри `%LOCALAPPDATA%\Pult\logs\pult-crash.log`.

## Обновления

Кнопка **Обновить** в установленном `.exe` проверяет GitHub Releases и ставит новый `Pult-Windows.zip`. Исходные `.py` файлы внутри сборки не перезаписываются.

## Сборка

GitHub Actions на `windows-latest` собирает `Pult.exe` через PyInstaller (`--onedir --windowed`). На pull request workflow только собирает и проверяет `.exe`. После пуша в `main` архив попадает в релиз.

Локально на Windows:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\build_windows.ps1
powershell -ExecutionPolicy Bypass -File .\scripts\smoke_windows.ps1
```

Старый запуск через установленный Python остаётся в `Pult-Source.zip` и в `ЗАПУСК ПУЛЬТА.bat`.
