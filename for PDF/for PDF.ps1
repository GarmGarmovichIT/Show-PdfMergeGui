function Show-PdfMergeGui {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    # --- Проверка модуля ---
    try {
        Import-Module PSWriteOffice -ErrorAction Stop -WarningAction SilentlyContinue
    } catch {
        [System.Windows.Forms.MessageBox]::Show(
            "Модуль PSWriteOffice не установлен или не загрузился.`n`n" +
            "Установите его командой:`n  Install-Module -Name PSWriteOffice -Scope CurrentUser -Force`n`n" +
            "Детали: $($_.Exception.Message)",
            "Ошибка", "OK", "Error") | Out-Null
        return
    }

    # =================================================================
    #  Форма
    # =================================================================
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "PDF: объединение и изменение размера"
    $form.Size = New-Object System.Drawing.Size(860, 720)
    $form.MinimumSize = New-Object System.Drawing.Size(800, 660)
    $form.StartPosition = "CenterScreen"
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 9)

    # --- Группа: файлы ---
    $grpFiles = New-Object System.Windows.Forms.GroupBox
    $grpFiles.Text = "Исходные PDF файлы (всего: 0)"
    $grpFiles.Location = New-Object System.Drawing.Point(10, 10)
    $grpFiles.Size = New-Object System.Drawing.Size(430, 400)
    $grpFiles.Anchor = "Top,Left,Bottom"
    $form.Controls.Add($grpFiles)

    $lstFiles = New-Object System.Windows.Forms.ListBox
    $lstFiles.Location = New-Object System.Drawing.Point(10, 25)
    $lstFiles.Size = New-Object System.Drawing.Size(305, 360)
    $lstFiles.Anchor = "Top,Left,Bottom"
    $lstFiles.SelectionMode = "MultiExtended"
    $lstFiles.HorizontalScrollbar = $true
    $lstFiles.AllowDrop = $true
    $grpFiles.Controls.Add($lstFiles)

    $btnAdd    = New-Object System.Windows.Forms.Button
    $btnAdd.Text = "Добавить..."
    $btnAdd.Location = New-Object System.Drawing.Point(325, 25)
    $btnAdd.Size = New-Object System.Drawing.Size(95, 28)
    $btnAdd.Anchor = "Top,Right"
    $grpFiles.Controls.Add($btnAdd)

    $btnRemove = New-Object System.Windows.Forms.Button
    $btnRemove.Text = "Удалить"
    $btnRemove.Location = New-Object System.Drawing.Point(325, 60)
    $btnRemove.Size = New-Object System.Drawing.Size(95, 28)
    $btnRemove.Anchor = "Top,Right"
    $grpFiles.Controls.Add($btnRemove)

    $btnUp     = New-Object System.Windows.Forms.Button
    $btnUp.Text = "Вверх"
    $btnUp.Location = New-Object System.Drawing.Point(325, 95)
    $btnUp.Size = New-Object System.Drawing.Size(95, 28)
    $btnUp.Anchor = "Top,Right"
    $grpFiles.Controls.Add($btnUp)

    $btnDown   = New-Object System.Windows.Forms.Button
    $btnDown.Text = "Вниз"
    $btnDown.Location = New-Object System.Drawing.Point(325, 130)
    $btnDown.Size = New-Object System.Drawing.Size(95, 28)
    $btnDown.Anchor = "Top,Right"
    $grpFiles.Controls.Add($btnDown)

    # --- Группа: настройки ---
    $grpSettings = New-Object System.Windows.Forms.GroupBox
    $grpSettings.Text = "Настройки"
    $grpSettings.Location = New-Object System.Drawing.Point(450, 10)
    $grpSettings.Size = New-Object System.Drawing.Size(390, 215)
    $grpSettings.Anchor = "Top,Right"
    $form.Controls.Add($grpSettings)

    $lblPageSize = New-Object System.Windows.Forms.Label
    $lblPageSize.Text = "Формат страницы:"
    $lblPageSize.Location = New-Object System.Drawing.Point(10, 28)
    $lblPageSize.Size = New-Object System.Drawing.Size(155, 20)
    $grpSettings.Controls.Add($lblPageSize)

    $cmbPageSize = New-Object System.Windows.Forms.ComboBox
    $cmbPageSize.DropDownStyle = "DropDownList"
    $cmbPageSize.Location = New-Object System.Drawing.Point(170, 25)
    $cmbPageSize.Size = New-Object System.Drawing.Size(210, 24)
    $cmbPageSize.Anchor = "Top,Left,Right"
    [void]$cmbPageSize.Items.AddRange(@("Custom","A4","Letter"))
    $cmbPageSize.SelectedIndex = 1
    $grpSettings.Controls.Add($cmbPageSize)

    $lblResizeMode = New-Object System.Windows.Forms.Label
    $lblResizeMode.Text = "Режим вписывания:"
    $lblResizeMode.Location = New-Object System.Drawing.Point(10, 63)
    $lblResizeMode.Size = New-Object System.Drawing.Size(155, 20)
    $grpSettings.Controls.Add($lblResizeMode)

    $cmbResizeMode = New-Object System.Windows.Forms.ComboBox
    $cmbResizeMode.DropDownStyle = "DropDownList"
    $cmbResizeMode.Location = New-Object System.Drawing.Point(170, 60)
    $cmbResizeMode.Size = New-Object System.Drawing.Size(210, 24)
    [void]$cmbResizeMode.Items.AddRange(@("Fit","Fill","Stretch"))
    $cmbResizeMode.SelectedIndex = 0
    $grpSettings.Controls.Add($cmbResizeMode)

    $lblMargin = New-Object System.Windows.Forms.Label
    $lblMargin.Text = "Поля (pt):"
    $lblMargin.Location = New-Object System.Drawing.Point(10, 98)
    $lblMargin.Size = New-Object System.Drawing.Size(155, 20)
    $grpSettings.Controls.Add($lblMargin)

    $numMargin = New-Object System.Windows.Forms.NumericUpDown
    $numMargin.Location = New-Object System.Drawing.Point(170, 95)
    $numMargin.Size = New-Object System.Drawing.Size(80, 24)
    $numMargin.Minimum = 0
    $numMargin.Maximum = 200
    $numMargin.Value = 18
    $grpSettings.Controls.Add($numMargin)

    $chkCompress = New-Object System.Windows.Forms.CheckBox
    $chkCompress.Text = "Сжать после объединения (lossless)"
    $chkCompress.Location = New-Object System.Drawing.Point(10, 135)
    $chkCompress.Size = New-Object System.Drawing.Size(300, 24)
    $grpSettings.Controls.Add($chkCompress)

    # --- Группа: результат ---
    $grpOutput = New-Object System.Windows.Forms.GroupBox
    $grpOutput.Text = "Результат"
    $grpOutput.Location = New-Object System.Drawing.Point(450, 235)
    $grpOutput.Size = New-Object System.Drawing.Size(390, 90)
    $grpOutput.Anchor = "Top,Right"
    $form.Controls.Add($grpOutput)

    $lblOutput = New-Object System.Windows.Forms.Label
    $lblOutput.Text = "Итоговый файл:"
    $lblOutput.Location = New-Object System.Drawing.Point(10, 28)
    $lblOutput.Size = New-Object System.Drawing.Size(150, 20)
    $grpOutput.Controls.Add($lblOutput)

    $txtOutput = New-Object System.Windows.Forms.TextBox
    $txtOutput.Location = New-Object System.Drawing.Point(10, 50)
    $txtOutput.Size = New-Object System.Drawing.Size(280, 24)
    $txtOutput.Anchor = "Top,Left,Right"
    $grpOutput.Controls.Add($txtOutput)

    $btnBrowse = New-Object System.Windows.Forms.Button
    $btnBrowse.Text = "Обзор..."
    $btnBrowse.Location = New-Object System.Drawing.Point(295, 48)
    $btnBrowse.Size = New-Object System.Drawing.Size(85, 28)
    $btnBrowse.Anchor = "Top,Right"
    $grpOutput.Controls.Add($btnBrowse)

    # --- Группа: журнал ---
    $grpLog = New-Object System.Windows.Forms.GroupBox
    $grpLog.Text = "Журнал"
    $grpLog.Location = New-Object System.Drawing.Point(10, 420)
    $grpLog.Size = New-Object System.Drawing.Size(830, 215)
    $grpLog.Anchor = "Top,Bottom,Left,Right"
    $form.Controls.Add($grpLog)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Multiline = $true
    $txtLog.ScrollBars = "Vertical"
    $txtLog.ReadOnly = $true
    $txtLog.Location = New-Object System.Drawing.Point(10, 22)
    $txtLog.Size = New-Object System.Drawing.Size(810, 185)
    $txtLog.Anchor = "Top,Bottom,Left,Right"
    $txtLog.Font = New-Object System.Drawing.Font("Consolas", 9)
    $txtLog.BackColor = [System.Drawing.Color]::FromArgb(250,250,250)
    $grpLog.Controls.Add($txtLog)

    # --- Кнопки ---
    $btnMerge = New-Object System.Windows.Forms.Button
    $btnMerge.Text = "Объединить"
    $btnMerge.Location = New-Object System.Drawing.Point(620, 645)
    $btnMerge.Size = New-Object System.Drawing.Size(130, 34)
    $btnMerge.Anchor = "Bottom,Right"
    $form.Controls.Add($btnMerge)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = "Закрыть"
    $btnClose.Location = New-Object System.Drawing.Point(760, 645)
    $btnClose.Size = New-Object System.Drawing.Size(80, 34)
    $btnClose.Anchor = "Bottom,Right"
    $form.Controls.Add($btnClose)

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = "Готово"
    $lblStatus.Location = New-Object System.Drawing.Point(10, 653)
    $lblStatus.Size = New-Object System.Drawing.Size(600, 20)
    $lblStatus.Anchor = "Bottom,Left,Right"
    $form.Controls.Add($lblStatus)

    $form.AcceptButton = $btnMerge
    $form.CancelButton = $btnClose

    # =================================================================
    #  Вспомогательные функции
    # =================================================================
    function Update-FileCount {
        $grpFiles.Text = "Исходные PDF файлы (всего: $($lstFiles.Items.Count))"
    }

    function Write-Log {
        param(
            [string]$Message,
            [ValidateSet("Info","Ok","Warn","Error")][string]$Level = "Info"
        )
        $prefix = switch ($Level) {
            "Ok"    { "[OK] " }
            "Warn"  { "[!]  " }
            "Error" { "[X]  " }
            default { "[i]  " }
        }
        $stamp = Get-Date -Format "HH:mm:ss"
        $txtLog.AppendText("[$stamp] $prefix$Message`r`n")
        $txtLog.SelectionStart = $txtLog.Text.Length
        $txtLog.ScrollToCaret()
        $lblStatus.Text = $Message
        [System.Windows.Forms.Application]::DoEvents()
    }

    function Set-ControlsEnabled {
        param([bool]$Enabled)
        @($lstFiles,$btnAdd,$btnRemove,$btnUp,$btnDown,
          $btnMerge,$btnBrowse,$txtOutput,
          $cmbPageSize,$cmbResizeMode,$numMargin,$chkCompress) |
            ForEach-Object { $_.Enabled = $Enabled }
        if ($Enabled) { $form.Cursor = [System.Windows.Forms.Cursors]::Default }
        else          { $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor }
    }

    # =================================================================
    #  Обработчики событий
    # =================================================================
    $btnAdd.Add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Multiselect = $true
        $dlg.Filter = "PDF файлы (*.pdf)|*.pdf|Все файлы (*.*)|*.*"
        if ($dlg.ShowDialog() -eq "OK") {
            foreach ($f in $dlg.FileNames) { [void]$lstFiles.Items.Add($f) }
            Update-FileCount
            Write-Log "Добавлено файлов: $($dlg.FileNames.Count)" "Ok"
        }
    })

    $btnRemove.Add_Click({
        if ($lstFiles.SelectedIndices.Count -eq 0) { return }
        $indices = @($lstFiles.SelectedIndices) | Sort-Object -Descending
        foreach ($i in $indices) { $lstFiles.Items.RemoveAt($i) }
        Update-FileCount
        Write-Log "Удалено файлов: $($indices.Count)"
    })

    $btnUp.Add_Click({
        if ($lstFiles.SelectedIndex -le 0) { return }
        $i = $lstFiles.SelectedIndex
        $item = $lstFiles.SelectedItem
        $lstFiles.Items.RemoveAt($i)
        $lstFiles.Items.Insert($i - 1, $item)
        $lstFiles.SelectedIndex = $i - 1
    })

    $btnDown.Add_Click({
        if ($lstFiles.SelectedIndex -lt 0 -or
            $lstFiles.SelectedIndex -ge $lstFiles.Items.Count - 1) { return }
        $i = $lstFiles.SelectedIndex
        $item = $lstFiles.SelectedItem
        $lstFiles.Items.RemoveAt($i)
        $lstFiles.Items.Insert($i + 1, $item)
        $lstFiles.SelectedIndex = $i + 1
    })

    $btnBrowse.Add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = "PDF файлы (*.pdf)|*.pdf"
        $dlg.DefaultExt = "pdf"
        $dlg.FileName = "merged.pdf"
        if ($lstFiles.Items.Count -gt 0) {
            try { $dlg.InitialDirectory = Split-Path -Parent ([string]$lstFiles.Items[0]) } catch {}
        }
        if ($dlg.ShowDialog() -eq "OK") {
            $txtOutput.Text = $dlg.FileName
        }
    })

    # Drag & drop в список файлов
    $lstFiles.Add_DragEnter({
        if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $_.Effect = [System.Windows.Forms.DragDropEffects]::Copy
        }
    })
    $lstFiles.Add_DragDrop({
        $dropped = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
        $added = 0
        foreach ($f in $dropped) {
            if ($f -match '\.pdf$' -and (Test-Path -LiteralPath $f)) {
                [void]$lstFiles.Items.Add($f); $added++
            }
        }
        Update-FileCount
        Write-Log "Перетащено файлов: $added" "Ok"
    })

    $btnClose.Add_Click({ $form.Close() })

    # =================================================================
    #  Основная операция
    # =================================================================
    $btnMerge.Add_Click({
        # --- Базовая валидация ---
        if ($lstFiles.Items.Count -lt 1) {
            [System.Windows.Forms.MessageBox]::Show("Добавьте хотя бы один PDF файл.", "Внимание", "OK", "Warning") | Out-Null
            return
        }
        if ([string]::IsNullOrWhiteSpace($txtOutput.Text)) {
            [System.Windows.Forms.MessageBox]::Show("Укажите путь к итоговому файлу.", "Внимание", "OK", "Warning") | Out-Null
            return
        }
        
        $files = @($lstFiles.Items)
        $missing = $files | Where-Object { -not (Test-Path -LiteralPath $_) }
        if ($missing.Count -gt 0) {
            [System.Windows.Forms.MessageBox]::Show("Не найдены файлы:`n$($missing -join "`n")", "Ошибка", "OK", "Error") | Out-Null
            return
        }

        $out        = $txtOutput.Text
        $pageSize   = $cmbPageSize.SelectedItem.ToString()
        $resizeMode = $cmbResizeMode.SelectedItem.ToString()
        $margin     = [double]$numMargin.Value
        $compress   = $chkCompress.Checked

        # --- Предварительная проверка на наличие цифровых подписей (обновленная версия) ---
        Set-ControlsEnabled $false
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        Write-Log "Предварительная проверка файлов..." "Info"

        $signedFiles = @()
        foreach ($f in $files) {
            try {
                # Используем актуальный командлет Get-OfficePdfSignature вместо устаревшего Get-OfficePdfPreflight
                $signatureReport = Get-OfficePdfSignature -Path $f -ErrorAction Stop
                # Проверяем, есть ли в отчете информация о подписях
                if ($signatureReport.Signatures -and $signatureReport.Signatures.Count -gt 0) {
                    $signedFiles += (Split-Path $f -Leaf)
                }
            } catch {
                # Если проверка конкретного файла не удалась, пропускаем, слияние выдаст ошибку позже
            }
        }

        if ($signedFiles.Count -gt 0) {
            $msg = "Операция прервана: обнаружены PDF-файлы с цифровой подписью.`n`n" +
                   "Движок OfficeIMO.Pdf не поддерживает перезапись подписанных документов.`n`n" +
                   "Проблемные файлы:`n" + ($signedFiles -join "`n") + "`n`n" +
                   "Пожалуйста, используйте неподписанные версии этих файлов."
            [System.Windows.Forms.MessageBox]::Show($msg, "Цифровая подпись PDF", "OK", "Warning") | Out-Null
            Write-Log "Заблокировано: найдены подписанные файлы ($($signedFiles.Count))." "Warn"
            Set-ControlsEnabled $true
            return
        }

        # --- Запуск слияния ---
        $txtLog.Clear()
        $form.Refresh()

        Write-Log "=== Старт ==="
        Write-Log "Файлов на входе: $($files.Count)"
        Write-Log "Итоговый файл: $out"

        try {
            Write-Log "Выполняется объединение..."
            
            $mergeParams = @{
                Path       = $files
                OutputPath = $out
            }

            # Добавляем опции страницы, если выбран не Custom
            if ($pageSize -ne 'Custom') {
                $mergeParams.Options = New-OfficePdfMergeOptions -PageSize $pageSize -ResizeMode $resizeMode -ResizeMargin $margin
            }

            # Используем актуальную команду из PSWriteOffice
            Merge-OfficeDocument @mergeParams
            Write-Log "Объединение завершено." "Ok"

            # --- Блок сжатия ---
            if ($compress) {
                Write-Log "Сжатие (оптимизация)..."
                $opt = [System.IO.Path]::ChangeExtension($out, ".optimized.pdf")
                try {
                    Compress-OfficePdf -Path $out -OutputPath $opt -ErrorAction Stop
                    Move-Item -LiteralPath $opt -Destination $out -Force
                    Write-Log "Сжатие завершено." "Ok"
                } catch {
                    try {
                        Optimize-OfficePdf -Path $out -OutputPath $opt -ErrorAction Stop
                        Move-Item -LiteralPath $opt -Destination $out -Force
                        Write-Log "Сжатие завершено." "Ok"
                    } catch {
                        Write-Log "Не удалось сжать: командлет сжатия недоступен в этой версии." "Warn"
                    }
                }
            }

            $sizeKb = [math]::Round((Get-Item -LiteralPath $out).Length / 1KB, 1)
            Write-Log "=== Готово: $out ($sizeKb KB) ===" "Ok"

            [System.Windows.Forms.MessageBox]::Show(
                "Операция завершена успешно.`n`nФайл: $out`nРазмер: $sizeKb KB",
                "Успех", "OK", "Information") | Out-Null
        }
        catch {
            $err = $_.Exception.Message
            Write-Log "ОШИБКА: $err" "Error"
            [System.Windows.Forms.MessageBox]::Show(
                "Ошибка при объединении:`n`n$err", "Ошибка", "OK", "Error") | Out-Null
        }
        finally {
            Set-ControlsEnabled $true
        }
    })

    # =================================================================
    #  Запуск
    # =================================================================
    [void]$form.ShowDialog()
    $form.Dispose()
}

# Запуск
Show-PdfMergeGui