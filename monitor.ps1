<#
.SYNOPSIS
    Мониторинг системных ресурсов с сохранением в Excel
.DESCRIPTION
    Собирает данные с локального или удаленного компьютера
#>

# 1. Настройки (ввод параметров)
$ComputerName = Read-Host "Введите имя компьютера для мониторинга (по умолчанию: localhost)" 
if ([string]::IsNullOrWhiteSpace($ComputerName)) {
    $ComputerName = "localhost"
}

$Duration = [int](Read-Host "Введите длительность мониторинга в минутах (по умолчанию: 10)")
if ($Duration -le 0) {
    $Duration = 10
}

$Interval = [int](Read-Host "Введите интервал сбора данных в секундах (по умолчанию: 1)")
if ($Interval -le 0) {
    $Interval = 1
}

# 2. Инициализация Excel
$excelPath = "$env:USERPROFILE\Desktop\SystemReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)

    # Заголовки (изменены согласно требованиям)
    $headers = @(
        "Дата",
        "Время (HH:mm:ss)",
        "Миллисекунды",
        "Используемая RAM (GB)",
        "Доступная RAM (GB)",
        "Файл подкачки (GB)",
        "Используется файла подкачки (GB)",
        "Запись на диск (%)",
        "Чтение с диска (%)",
        "Нагрузка CPU (%)",
        "Диск C: Занято (GB)",
        "Диск C: Свободно (GB)"
    )
    
    for ($i=0; $i -lt $headers.Count; $i++) {
        $sheet.Cells.Item(1, $i+1) = $headers[$i]
        $sheet.Cells.Item(1, $i+1).Font.Bold = $true
        $sheet.Cells.Item(1, $i+1).Interior.ColorIndex = 15
    }
    $row = 2
}
catch {
    Write-Host "Ошибка при создании Excel: $_" -ForegroundColor Red
    exit 1
}

# 3. Проверка подключения
Write-Host "Проверяем подключение к $ComputerName..." -ForegroundColor Cyan
try {
    if (-not (Test-Connection -ComputerName $ComputerName -Count 1 -Quiet)) {
        throw "Компьютер недоступен"
    }
    $osInfo = Get-WmiObject -Class Win32_OperatingSystem -ComputerName $ComputerName -ErrorAction Stop
    Write-Host "Подключение успешно!" -ForegroundColor Green
}
catch {
    Write-Host "Ошибка подключения: $_" -ForegroundColor Red
    try {
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    } catch {}
    exit 1
}

# 4. Основной цикл
$endTime = (Get-Date).AddMinutes($Duration)
Write-Host "`nСбор данных начат (до $($endTime.ToString('HH:mm:ss')))..." -ForegroundColor Cyan
Write-Host "Интервал сбора: $Interval секунд" -ForegroundColor Cyan

try {
    $lastCollectionTime = Get-Date
    while ((Get-Date) -lt $endTime) {
        $startTime = Get-Date
        $currentDateTime = Get-Date
        $timeWithoutMs = $currentDateTime.ToString("HH:mm:ss")
        $milliseconds = $currentDateTime.ToString("fff")
        $remaining = ($endTime - $currentDateTime).TotalMinutes
        
        Write-Progress -Activity "Мониторинг $ComputerName" -Status "Осталось: $([math]::Round($remaining,1)) мин | Следующий сбор: $($startTime.AddSeconds($Interval).ToString('HH:mm:ss.fff'))" -PercentComplete (100 - ($remaining/$Duration*100))

        try {
            # Сбор данных
            $cpu = (Get-WmiObject -Class Win32_Processor -ComputerName $ComputerName | Measure-Object -Property LoadPercentage -Average).Average
            $os = Get-WmiObject -Class Win32_OperatingSystem -ComputerName $ComputerName
            $diskPerf = Get-WmiObject -Class Win32_PerfFormattedData_PerfDisk_LogicalDisk -Filter "Name='C:'" -ComputerName $ComputerName
            $diskInfo = Get-WmiObject -Class Win32_LogicalDisk -Filter "DeviceID='C:'" -ComputerName $ComputerName
            
            # Получаем данные о виртуальной памяти через Win32_PageFileUsage
            $pageFileUsage = Get-WmiObject -Class Win32_PageFileUsage -ComputerName $ComputerName -ErrorAction SilentlyContinue
            $pageFile = Get-WmiObject -Class Win32_PageFile -ComputerName $ComputerName -ErrorAction SilentlyContinue
            
            # Расчет значений RAM
            $usedRAM = [math]::Round(($os.TotalVisibleMemorySize - $os.FreePhysicalMemory) / 1MB, 2)
            $freeRAM = [math]::Round($os.FreePhysicalMemory / 1MB, 2)
            
            # Корректный расчет виртуальной памяти
            $totalPageFileSize = [math]::Round(($os.TotalVirtualMemorySize - $os.TotalVisibleMemorySize) / 1MB, 2)
            $usedPageFile = [math]::Round(($os.TotalVirtualMemorySize - $os.FreeVirtualMemory) / 1MB, 2)
            
            # Если не удалось получить через WMI, используем альтернативный метод
            if ($totalPageFileSize -eq 0 -and $pageFile) {
                $totalPageFileSize = [math]::Round(($pageFile | Measure-Object -Property FileSize -Sum).Sum / 1GB, 2)
            }
            if ($usedPageFile -eq 0 -and $pageFileUsage) {
                $usedPageFile = [math]::Round(($pageFileUsage | Measure-Object -Property CurrentUsage -Sum).Sum / 1MB, 2)
            }
            
            # Корректировка показателей
            $diskWrite = [math]::Min([math]::Round($diskPerf.PercentDiskWriteTime, 2), 100)
            $diskRead = [math]::Min([math]::Round($diskPerf.PercentDiskReadTime, 2), 100)
            $cpu = [math]::Min([math]::Round($cpu, 2), 100)
            
            # Данные о диске
            $diskUsed = [math]::Round(($diskInfo.Size - $diskInfo.FreeSpace) / 1GB, 2)
            $diskFree = [math]::Round($diskInfo.FreeSpace / 1GB, 2)

            # Запись в Excel (изменена структура столбцов)
            $sheet.Cells.Item($row, 1) = $currentDateTime.ToString("yyyy-MM-dd")
            $sheet.Cells.Item($row, 2) = $timeWithoutMs
            $sheet.Cells.Item($row, 3) = $milliseconds
            $sheet.Cells.Item($row, 4) = $usedRAM
            $sheet.Cells.Item($row, 5) = $freeRAM
            $sheet.Cells.Item($row, 6) = $totalPageFileSize
            $sheet.Cells.Item($row, 7) = $usedPageFile
            $sheet.Cells.Item($row, 8) = $diskWrite
            $sheet.Cells.Item($row, 9) = $diskRead
            $sheet.Cells.Item($row, 10) = $cpu
            $sheet.Cells.Item($row, 11) = $diskUsed
            $sheet.Cells.Item($row, 12) = $diskFree

            $collectionDuration = (Get-Date) - $startTime
            Write-Host "[$($currentDateTime.ToString('yyyy-MM-dd HH:mm:ss.fff'))] CPU: $cpu% | RAM: $usedRAM/$($usedRAM+$freeRAM)GB | Файл подкачки: $usedPageFile/$totalPageFileSize GB | Диск C: $diskUsed/$diskFree GB | Время сбора: $($collectionDuration.TotalMilliseconds.ToString('0.00')) мс" -ForegroundColor DarkGray
            
            $row++
        }
        catch {
            Write-Host "[$($currentDateTime.ToString('yyyy-MM-dd HH:mm:ss.fff'))] Ошибка сбора данных: $_" -ForegroundColor Yellow
        }

        # Точная пауза для соблюдения интервала
        $elapsed = (Get-Date) - $startTime
        $sleepTime = $Interval - $elapsed.TotalSeconds
        
        if ($sleepTime -gt 0) {
            $sleepMilliseconds = [math]::Max(1, [int]($sleepTime * 1000))
            Start-Sleep -Milliseconds $sleepMilliseconds
        }
    }
}
catch {
    Write-Host "`nМониторинг прерван!" -ForegroundColor Yellow
}

# 5. Завершение
Write-Progress -Activity "Мониторинг" -Completed
Write-Host "`nМониторинг завершен!" -ForegroundColor Green

try {
    $usedRange = $sheet.UsedRange
    $usedRange.EntireColumn.AutoFit()
    
    $workbook.SaveAs($excelPath)
    Write-Host "Отчет сохранен: $excelPath" -ForegroundColor Cyan
    
    $workbook.Close($true)
    $excel.Quit()
    
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($sheet) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
catch {
    Write-Host "Ошибка при сохранении Excel: $_" -ForegroundColor Red
    try {
        $workbook.Close($false)
        $excel.Quit()
    } catch {}
    exit 1
}

# Предложение открыть файл
$openFile = Read-Host "Хотите открыть полученный файл? (Y/N)"
if ($openFile -eq "Y" -or $openFile -eq "y") {
    try {
        Start-Process $excelPath
    }
    catch {
        Write-Host "Не удалось открыть файл: $_" -ForegroundColor Yellow
    }
}