# Print Word — массовая печать документов Word

Утилита для массовой печати документов **Microsoft Word** из PowerShell с возможностью запуска как обычного `.exe` файла.

## Возможности

* Печать документов Word (`.doc` / `.docx`)
* Запуск двойным кликом через `print-word.exe`
* Не требует открытия PowerShell пользователем
* Исходный код доступен в `print-word.ps1`

---

## Быстрый старт

### Вариант 1 — готовый EXE

1. Скачайте `print-word.exe` из репозитория или раздела **Releases**.
2. Запустите файл двойным кликом.
3. Следуйте инструкциям программы.

### Вариант 2 — запуск скрипта

```powershell
powershell -ExecutionPolicy Bypass -File .\print-word.ps1
```

---

## Структура проекта

```text
.
├── print-word.ps1      # исходный PowerShell-скрипт
├── print-word.exe      # собранный исполняемый файл
└── README.md
```

---

## Сборка EXE из PowerShell-скрипта

### 1. Откройте PowerShell от имени администратора

**Win → PowerShell → ПКМ → Запуск от имени администратора**

### 2. Установите модуль PS2EXE (один раз)

```powershell
Install-Module -Name ps2exe -Scope CurrentUser -Force
```

На запросы про **NuGet** и **ненадёжный репозиторий** ответьте `Y`.

### 3. Соберите EXE

```powershell
invoke-ps2exe -inputfile "d:\print-word.ps1" -outputfile "d:\print-word.exe" -sta -title "massovaya pechat"
```

> **Важно:** используйте **абсолютные пути**, а не относительные.

### 4. Готово

Файл `print-word.exe` можно запускать двойным кликом.

---

## Полезные флаги PS2EXE

| Флаг                           | Назначение                    |
| ------------------------------ | ----------------------------- |
| `-iconfile "C:\path\icon.ico"` | Установить собственную иконку |
| `-title "Моя программа"`       | Заголовок окна                |
| `-noconsole`                   | Скрыть окно PowerShell        |

Пример:

```powershell
invoke-ps2exe `
  -inputfile "d:\print-word.ps1" `
  -outputfile "d:\print-word.exe" `
  -iconfile "d:\icon.ico" `
  -title "Массовая печать" `
  -noconsole
```

---

## Требования

* Windows 10 / 11
* Microsoft Word (установленный локально)
* PowerShell 5.1+ (для запуска `.ps1`)
* Модуль `ps2exe` (только для сборки `.exe`)

---

## Антивирусы и Windows Defender

Файлы, собранные через **PS2EXE**, иногда определяются антивирусами как **false positive** (ложное срабатывание). Это распространённая ситуация для самособранных PowerShell‑приложений.

Если Defender предупреждает о файле:

* добавьте `print-word.exe` в исключения;
* либо подпишите EXE цифровым сертификатом.

---

## Лицензия

Используйте и модифицируйте проект на своё усмотрение.

---

## Автор

Проект создан для автоматизации **массовой печати документов Microsoft Word** под Windows.
