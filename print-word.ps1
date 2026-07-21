# ============================================================
# BatchPrint-WordDocs.ps1
# Массовая печать Word-документов с выбором файлов
# Подавляет диалог "Поля выходят за пределы печатаемой области"
# ============================================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Скрытое окно-владелец — чтобы диалоги были поверх всех окон
$owner = New-Object System.Windows.Forms.Form
$owner.TopMost = $true
$owner.ShowInTaskbar = $false
$owner.WindowState = 'Minimized'
$owner.StartPosition = 'Manual'
$owner.Location = New-Object System.Drawing.Point(-32000, -32000)
$owner.Size = New-Object System.Drawing.Size(1, 1)
$owner.Show()

# --- Шаг 1: Выбор файлов (.docx) ---
$openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
$openFileDialog.Filter = 'Word Documents (*.docx)|*.docx'
$openFileDialog.FilterIndex = 1
$openFileDialog.Multiselect = $true
$openFileDialog.Title = 'Выберите файлы для печати'

if ($openFileDialog.ShowDialog($owner) -ne [System.Windows.Forms.DialogResult]::OK) {
    $owner.Close()
    Write-Host 'Файлы не выбраны. Выход.' -ForegroundColor Red
    pause
    exit
}

$selectedFiles = $openFileDialog.FileNames
Write-Host "Выбрано файлов: $($selectedFiles.Count)" -ForegroundColor Cyan

# --- Шаг 2: Настройки печати ---
$settingsForm = New-Object System.Windows.Forms.Form
$settingsForm.Text = 'Настройки печати'
$settingsForm.Size = New-Object System.Drawing.Size(360, 210)
$settingsForm.StartPosition = 'CenterScreen'
$settingsForm.TopMost = $true
$settingsForm.FormBorderStyle = 'FixedDialog'
$settingsForm.MaximizeBox = $false
$settingsForm.MinimizeBox = $false

# Количество копий
$labelCopies = New-Object System.Windows.Forms.Label
$labelCopies.Text = 'Количество копий:'
$labelCopies.Location = New-Object System.Drawing.Point(12, 15)
$labelCopies.AutoSize = $true
$settingsForm.Controls.Add($labelCopies)

$numBox = New-Object System.Windows.Forms.NumericUpDown
$numBox.Location = New-Object System.Drawing.Point(140, 12)
$numBox.Size = New-Object System.Drawing.Size(70, 23)
$numBox.Minimum = 1
$numBox.Maximum = 99
$numBox.Value = 1
$settingsForm.Controls.Add($numBox)

# Информация о дуплексе
$labelDuplexInfo = New-Object System.Windows.Forms.Label
$labelDuplexInfo.Text = 'Односторонняя / двусторонняя печать настраивается'
$labelDuplexInfo.Location = New-Object System.Drawing.Point(12, 55)
$labelDuplexInfo.AutoSize = $true
$labelDuplexInfo.ForeColor = [System.Drawing.Color]::Gray
$settingsForm.Controls.Add($labelDuplexInfo)

$labelDuplexInfo2 = New-Object System.Windows.Forms.Label
$labelDuplexInfo2.Text = 'в свойствах принтера по умолчанию (Панель управления).'
$labelDuplexInfo2.Location = New-Object System.Drawing.Point(12, 72)
$labelDuplexInfo2.AutoSize = $true
$labelDuplexInfo2.ForeColor = [System.Drawing.Color]::Gray
$settingsForm.Controls.Add($labelDuplexInfo2)

# Информация о тестовой печати
$labelTestPrint = New-Object System.Windows.Forms.Label
$labelTestPrint.Text = 'Перед массовой печатью проверьте вывод на одном документе!'
$labelTestPrint.Location = New-Object System.Drawing.Point(12, 100)
$labelTestPrint.AutoSize = $true
$labelTestPrint.ForeColor = [System.Drawing.Color]::DarkOrange
$labelTestPrint.Font = New-Object System.Drawing.Font($labelTestPrint.Font, [System.Drawing.FontStyle]::Bold)
$settingsForm.Controls.Add($labelTestPrint)

# Кнопки
$okButton = New-Object System.Windows.Forms.Button
$okButton.Text = 'OK'
$okButton.Location = New-Object System.Drawing.Point(140, 135)
$okButton.Size = New-Object System.Drawing.Size(80, 25)
$okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
$settingsForm.Controls.Add($okButton)

$cancelButton = New-Object System.Windows.Forms.Button
$cancelButton.Text = 'Отмена'
$cancelButton.Location = New-Object System.Drawing.Point(230, 135)
$cancelButton.Size = New-Object System.Drawing.Size(80, 25)
$cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
$settingsForm.Controls.Add($cancelButton)

$settingsForm.AcceptButton = $okButton
$settingsForm.CancelButton = $cancelButton

if ($settingsForm.ShowDialog($owner) -ne [System.Windows.Forms.DialogResult]::OK) {
    $owner.Close()
    Write-Host 'Отменено. Выход.' -ForegroundColor Red
    pause
    exit
}

$copies = [int]$numBox.Value
Write-Host "Копий: $copies" -ForegroundColor Cyan

# --- Шаг 3: Подтверждение ---
$fileList = ($selectedFiles | ForEach-Object { (Get-Item $_).Name }) -join "`n"

$confirmText = @"
Будет напечатано:

Файлов: $($selectedFiles.Count)
Копий каждого: $copies
Режим печати — согласно свойствам принтера

Файлы:
$fileList

Продолжить?
"@

$confirmResult = [System.Windows.Forms.MessageBox]::Show(
    $owner,
    $confirmText,
    'Подтверждение печати',
    [System.Windows.Forms.MessageBoxButtons]::YesNo,
    [System.Windows.Forms.MessageBoxIcon]::Question
)

if ($confirmResult -ne [System.Windows.Forms.DialogResult]::Yes) {
    $owner.Close()
    Write-Host 'Печать отменена.' -ForegroundColor Yellow
    pause
    exit
}

# --- Шаг 4: Печать ---
Write-Host "`nЗапуск печати..." -ForegroundColor Green

$successCount = 0
$failCount = 0
$Word = $null

try {
    $Word = New-Object -ComObject Word.Application
    $Word.Visible = $false

    # Подавляем ВСЕ диалоги (включая "узкие поля")
    $Word.DisplayAlerts = 0   # wdAlertsNone

    # Фоновая печать ОТКЛЮЧЕНА — каждый документ печатается синхронно
    $Word.Options.PrintBackground = $false

    $missing = [System.Reflection.Missing]::Value

    foreach ($filePath in $selectedFiles) {
        $fileName = Split-Path $filePath -Leaf
        Write-Host "  [$($successCount + $failCount + 1)/$($selectedFiles.Count)] $fileName " -NoNewline

        # Сбрасываем $Doc перед каждой итерацией, чтобы в catch
        # случайно не закрыть документ от предыдущего файла
        $Doc = $null

        try {
            $Doc = $Word.Documents.Open($filePath)

            # Печать через InvokeMember.
            # Реальная сигнатура Document.PrintOut:
            # Background, Append, Range, OutputFileName, From, To, Item,
            # Copies, Pages, PageType, PrintToFile, Collate,
            # ActivePrinterMacGX, ManualDuplexPrint
            # (лишнего параметра "FileName" между Collate и ActivePrinterMacGX нет)
            Write-Host "(копий: $copies)" -NoNewline
            $Doc.GetType().InvokeMember(
                'PrintOut',
                [System.Reflection.BindingFlags]::InvokeMethod,
                $null,
                $Doc,
                @(
                    $false,        # Background
                    $missing,      # Append
                    $missing,      # Range
                    $missing,      # OutputFileName
                    $missing,      # From
                    $missing,      # To
                    $missing,      # Item
                    [int]$copies,  # Copies
                    $missing,      # Pages
                    $missing,      # PageType
                    $missing,      # PrintToFile
                    $missing,      # Collate
                    $missing,      # ActivePrinterMacGX
                    $false         # ManualDuplexPrint
                )
            )

            $Doc.Close([ref]$false)  # Закрыть без сохранения
            $Doc = $null
            Write-Host 'OK' -ForegroundColor Green
            $successCount++
        }
        catch {
            Write-Host "ОШИБКА: $_" -ForegroundColor Red
            if ($null -ne $Doc) {
                try { $Doc.Close([ref]$false) } catch {}
            }
            $failCount++
        }
    }
}
finally {
    # Этот блок выполнится в любом случае, даже если что-то упало
    # выше по коду (например, не удалось создать COM-объект Word) —
    # так процесс WINWORD.EXE не останется висеть в диспетчере задач.
    if ($null -ne $Word) {
        try { $Word.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Word) | Out-Null
    }
    [System.GC]::Collect()
    $owner.Close()
}

# --- Итог ---
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host '  Готово!' -ForegroundColor Green
Write-Host "  Успешно: $successCount" -ForegroundColor Green
if ($failCount -gt 0) {
    Write-Host "  С ошибками: $failCount" -ForegroundColor Red
}
Write-Host '========================================' -ForegroundColor Cyan

pause
