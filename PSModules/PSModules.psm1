$formatoFecha = "yyyy-MM-dd HH:mm:ss";
$jiraUrl = 'https://umane.emeal.nttdata.com/jiraito/rest/api/2';

$headers = New-Object "System.Collections.Generic.Dictionary[[String],[String]]";
$headers.Add("Content-Type", "application/json");
$headers.Add("Authorization", "Basic dXNyX2d2ZWxhc2NiMTpycHJQTXJQSGRJcVgwWFNIODhESlJ4d3hhQ3hNNzd0dU0wS3Fxaw==");

$hoy = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss");
# Definir las horas de trabajo por día
$jornadaIni = 8;
$jornadaFin = 18;
$horasTrabajoPorDia = 9;
$jornadaAlmuerzo = 1;

function writeLog {
    [CmdletBinding()]
    param (
        [Parameter (Mandatory = $true)] $msg
    )
    if ($global:ambiente -ne "PROD") {
        Write-Host $msg;
    }
}
function setAnimation {
    param(
        [Parameter (Mandatory = $true)] $animItem
    )
    if ($global:ambiente -eq "PROD") {
        $anim = @("|","/","-","\","|");
        $CursorLeft = $BuildStatus.Length;
        [Console]::SetCursorPosition($CursorLeft + 2, $CursorTop + 1);
        write-Host $anim[$animItem] -ForegroundColor Green;
        $animItem = $animItem + 1;
        if ($animItem -eq 4) { $animItem = 0; }
    }
    return $animItem;
}
function setValidDate {
    param(
        [Parameter (Mandatory = $true)] $fecha
    )
    $result = '';
    if ($fecha) {
        $dateVal = $fecha.Substring(0,19).Replace("T", " ");
        $dateVal = toDateTimeCOL -fecha $dateVal;
        $result = $dateVal.toString($formatoFecha);
    }
    return $result;
}
function getSprintName {
    param (
        [Parameter (Mandatory = $true)] $sprintData
    )
    $postName = $sprintData.indexOf("name=");
    $temp1 = $sprintData.substring($postName + 5, 50);
    $posComa = $temp1.indexOf(",");
    $temp2 = $temp1.substring(0, $posComa);
    $sprintData = $temp2.replace("Sprint ", "");
    return $sprintData;
}
function makJiraQuery {
    param (
        [Parameter (Mandatory = $true)] $query,
        [Parameter (Mandatory = $true)] $fields
    )
   
    $endpoint = $jiraUrl + '/search?jql='+ $query +'&fields='+ $fields +'&startAt='+ ($i-1) +'&maxResults=50';    
    Write-Host $endpoint;
    $response = Invoke-RestMethod $endpoint -Method 'GET' -Headers $headers;
    return $response;
}
function reportError {
    param (
        [Parameter (Mandatory = $true)] $section,
        [Parameter (Mandatory = $true)] $errorMsg,
        [Parameter (Mandatory = $true)] $errorTrace
    )
    Write-Host " [Error] $section";
    Write-Host $errorMsg;
    Write-Host $errorTrace;
    Write-Host " ";
}
function toDateTimeCOL {
    param(
        [Parameter (Mandatory = $true)] $fecha
    )
    if ($fecha) {
        $dateTime = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
        $hours = -7;
        $dateTime = $dateTime.AddHours($hours);
        return $dateTime;
    }
}
function valFechas {
    param(
        [Parameter (Mandatory = $true)] $fecha1,
        [Parameter (Mandatory = $true)] $fecha2
    )
    $fechaInicial = [DateTime]::ParseExact($fecha1, $formatoFecha, $null);
    $fechaFinal = [DateTime]::ParseExact($fecha2, $formatoFecha, $null);
    if ($fechaInicial -gt $fechaFinal) {
        return 1;
    } elseif ($fechaInicial -lt $fechaFinal) {
        return -1;
    } else {
        return 0;
    }
}
function getNextMonday {
    param(
        [Parameter (Mandatory = $true)] $fecha
    )
    while ($fecha.DayOfWeek -ne 'Monday') {
        $fecha = $fecha.AddDays(1);
    }
    return $fecha;
}
function getFestivosYear {
    param(
        [Parameter (Mandatory = $true)] $year
    )
    $HOLIDAYS = '[
        { "date": "01-01", "daysToSum": 0, "nextMonday": 0, "name": "Anho Nuevo" },
        { "date": "01-06", "daysToSum": 0, "nextMonday": 1, "name": "Dia de los Reyes Magos" },
        { "date": "03-19", "daysToSum": 0, "nextMonday": 1, "name": "Dia de San Jose" },
        { "date": "", "daysToSum": -3, "nextMonday": 0, "name": "Jueves Santo" },
        { "date": "", "daysToSum": -2, "nextMonday": 0, "name": "Viernes Santo" },
        { "date": "05-01", "daysToSum": 0, "nextMonday": 0, "name": "Dia del Trabajo" },
        { "date": "", "daysToSum": 40, "nextMonday": 1, "name": "Ascension del Senhor" },
        { "date": "", "daysToSum": 60, "nextMonday": 1, "name": "Corphus Christi" },
        { "date": "", "daysToSum": 71, "nextMonday": 1, "name": "Sagrado Corazon de Jesus" },
        { "date": "06-29", "daysToSum": 0, "nextMonday": 1, "name": "San Pedro y San Pablo" },
        { "date": "07-20", "daysToSum": 0, "nextMonday": 0, "name": "Dia de la Independencia" },
        { "date": "08-07", "daysToSum": 0, "nextMonday": 0, "name": "Batalla de Boyaca" },
        { "date": "08-15", "daysToSum": 0, "nextMonday": 1, "name": "La Asuncion de la Virgen" },
        { "date": "10-12", "daysToSum": 0, "nextMonday": 1, "name": "Dia de la Raza" },
        { "date": "11-01", "daysToSum": 0, "nextMonday": 1, "name": "Todos los Santos" },
        { "date": "11-11", "daysToSum": 0, "nextMonday": 1, "name": "Independencia de Cartagena" },
        { "date": "12-08", "daysToSum": 0, "nextMonday": 0, "name": "Dia de la Inmaculada Concepcion" },
        { "date": "12-25", "daysToSum": 0, "nextMonday": 0, "name": "Dia de Navidad" }
    ]';
    $HOLIDAYS = $HOLIDAYS | ConvertFrom-Json;

    $holidaysArray = '[';
    $coma = '';

    $easterSunday = getEasterSunday -year $year;

    foreach($element in $HOLIDAYS) {
        if ($element.daysToSum -eq 0) {
            $date = [DateTime]::ParseExact($year+"-"+$element.date+" 00:00:00", $formatoFecha, $null);
        } else {
            $date = $easterSunday.AddDays($element.daysToSum);
        }
        if ($element.nextMonday) {
            $date = getNextMonday -fecha $date;
        }
        $holiday = $coma + '{"date":"'+ $date.toString($formatoFecha) +'", "name":"'+ $element.name +'","static":"'+ $element.nextMonday +'"}';
        $coma = ',';
        $holidaysArray += $holiday;
    }
    $holidaysArray += ']';
    $holidaysArray = $holidaysArray | ConvertFrom-Json;
    return $holidaysArray;
}
function validarDiaFestivo {
    param(
        [Parameter (Mandatory = $true)] $fecha
    )
    $esDiaFestivo = $false;
    $year = $fecha.toString('yyyy');
    $festivos = getFestivosYear -year $year;

    foreach($festivo in $festivos) {
        $diaFestivo = [DateTime]::ParseExact($festivo.date, $formatoFecha, $null);
        if ($fecha.toString('yyyy-MM-dd') -eq $diaFestivo.toString('yyyy-MM-dd') -and $esDiaFestivo -eq $false) {
            $esDiaFestivo = $true;
        }
    }
    return $esDiaFestivo;
}
function contarDias {
    param(
        [Parameter (Mandatory = $true)] $indiceCambio,
        [Parameter (Mandatory = $true)] $fechaInicio,
        [Parameter (Mandatory = $true)] $fechaFin
    )
    $result = '';
    $diasHabiles = 0;
    $diasNoHabiles = 0;
    $fechaInicial = [DateTime]::ParseExact($fechaInicio, $formatoFecha, $null);
    $fechaFinal = [DateTime]::ParseExact($fechaFin, $formatoFecha, $null);
    if ($indiceCambio -gt 0) {
        $fechaInicial = $fechaInicial.AddDays(1);
    }
    while ($fechaInicial -le $fechaFinal) {
        if ($fechaInicial.DayOfWeek -ne 'Saturday' -and $fechaInicial.DayOfWeek -ne 'Sunday') {
            $esDiaFestivo = validarDiaFestivo -fecha $fechaInicial;
            if ($esDiaFestivo -eq $false) {
                $diasHabiles += 1;
            } else {
                $diasNoHabiles += 1;
            }
        } else {
            $diasNoHabiles += 1;
        }
        $fechaInicial = $fechaInicial.AddDays(1);
    }
    $result = '{"diasHabiles":'+ $diasHabiles +',"diasNoHabiles":'+ $diasNoHabiles +'}';
    $result = $result | ConvertFrom-Json;
    return $result;
}
function calcPercert {
    param(
        [Parameter (Mandatory = $true)] $base,
        [Parameter (Mandatory = $true)] $divid
    )
    $result = 0;
    if ($divid -gt 0) {
        $result = ($base / $divid) * 100;
    }
    return $result;
}
function makJiraIssue {
    param (
        [Parameter (Mandatory = $true)] $query
    )
    $endPoint = $jiraUrl +'/issue/'+ $query;
    #Write-Host $endpoint;
    $response = Invoke-RestMethod $endPoint -Method 'GET' -Headers $headers;
    return $response;
}
function getEasterSunday {
    param(
        [Parameter (Mandatory = $true)] $year
    )
    # $a = $year % 19;
    # $b = $year % 4;
    # $c = $year % 7;
    # $d = (19 * $a + 24) % 30;
    # $e = (2 * $b + 4 * $c + 6 * $d + 5) / 7;
    # $day = [Math]::Floor(22 + $d + $e);

    # $cero = "";
    # $date = '';
    # if ($day -ge 1 -and $day -le 31) {
    #     if ($day -le 9) { $cero = '0'; }
	# 	$date = $year.toString()+"-03-"+$cero+$day.toString()+" 00:00:00";
	# } else {
    #     $day = $day - 31
    #     if ($day -le 9) { $cero = "0"; }
    #     $date = $year.toString()+"-04-"+$cero+$day.toString()+" 00:00:00";
	# }
    # $datePascua = [DateTime]::ParseExact($date, $formatoFecha, $null)
    $date = '2023-04-09 00:00:00';
    switch ($year) {
        '2026' { $date = '2026-04-05 00:00:00'; }
        '2025' { $date = '2025-04-20 00:00:00'; }
        '2024' { $date = '2024-03-31 00:00:00'; }
        '2022' { $date = '2022-04-17 00:00:00'; }
        '2021' { $date = '2021-04-04 00:00:00'; }
        '2020' { $date = '2020-04-12 00:00:00'; }
        '2019' { $date = '2019-04-21 00:00:00'; }
    }
    $datePascua = [DateTime]::ParseExact($date, $formatoFecha, $null)    
    return $datePascua;
}
function makCvsToXlsx {
    param(
        [Parameter (Mandatory = $true)] $workPath,
        [Parameter (Mandatory = $true)] $fileName,
        [Parameter (Mandatory = $true)] $fileExt,
        [Parameter (Mandatory = $false)] $delete = $false
    )    

    try {
        writeLog "Convirtiendo...";

        $inputCSV = $workPath + $fileName + ".csv";
        $outputXLSX = Join-Path -Path $workPath -ChildPath ('{0}.xlsx' -f $fileName);

        if (Test-Path -LiteralPath $outputXLSX -PathType Leaf) {
            Remove-Item -Path $outputXLSX -Force;
        }

        ### Create a new Excel Workbook with one empty sheet
        $excel = New-Object -ComObject excel.application;
        $workbook = $excel.Workbooks.Add(1);
        $worksheet = $workbook.worksheets.Item(1);

        ### Build the QueryTables.Add command
        ### QueryTables does the same as when clicking "Data » From Text" in Excel
        $TxtConnector = ("TEXT;" + $inputCSV);
        $Connector = $worksheet.QueryTables.add($TxtConnector,$worksheet.Range("A1"));
        $query = $worksheet.QueryTables.item($Connector.name);

        ### Set the delimiter (, or ;) according to your regional settings
        $query.TextFileOtherDelimiter = "#"; # $Excel.Application.International(5);

        ### Set the format to delimited and text for every column
        ### A trick to create an array of 2s is used with the preceding comma
        $query.TextFileParseType  = 1;
        $query.TextFileColumnDataTypes = ,2 * $worksheet.Cells.Columns.Count;
        $query.AdjustColumnWidth = 1;

        ### Execute & delete the import query
        $query.Refresh();
        $query.Delete();

        ### Save & close the Workbook as XLSX. Change the output extension for Excel 2003
        $Workbook.SaveAs($outputXLSX,51);

        ### Delete Input CSV
        if ($delete) {
            Remove-Item -Path $inputCSV -Force
        }

    } catch {
        reportError -section "Convirtiendo a Excel" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    }

    # close excel
    $excel.Quit();

    # garbage collection
    $null = [System.Runtime.Interopservices.Marshal]::ReleaseComObject($worksheet);
    $null = [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook);
    $null = [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel);
    [System.GC]::Collect();
    [System.GC]::WaitForPendingFinalizers();
}
function ReadExcelProceso {
    param(
        [Parameter (Mandatory = $true)] $excelName,
        [Parameter (Mandatory = $true)] $sheetName
    )

    $existe = Test-Path -LiteralPath $excelName -PathType Leaf;
    if ($existe -eq $false) {
        throw "No encontro archivo para procesar: $($excelName)";
    }

    $coma = "";
    $csvList = "";
    $filePrefijo = "-$($sheetName)";

    try {
        $ExcelObj = New-Object -ComObject excel.application;
        $ExcelObj.Visible = $false;
        $ExcelWorkBook = $ExcelObj.Workbooks.Open($excelName);

        Start-Sleep -Seconds 10;

        $ExcelWorkSheet = $ExcelWorkBook.Sheets.Item($sheetName);

        $cantRows = $ExcelWorkSheet.UsedRange.Rows.Count;
        $cantColumns = $ExcelWorkSheet.UsedRange.Columns.Count;
        $letras = "ABCDEFGHIJKLMNOPQRSTUVWXYZABCDEFGHIJKLMNOPQRSTUVWXYZ";
        $prefijo = "";
        if ($cantColumns -gt 26) { $prefijo = "A"; }
        $pos2 = $($prefijo + $letras.Substring($cantColumns - 1, 1));
        $rangeId = "A1:$($pos2)$($cantRows)";
        $DataRange = $ExcelWorkSheet.Range($rangeId);
    
        $csvName = ($excelName.Replace(".xlsx", "")) + $filePrefijo + ".csv";
        DeleteFile -fileDeleted $csvName;
        $xlCSVWindows = 23;
        $DataRange.WorkSheet.SaveAs($csvName, $xlCSVWindows);

        $csvList += $coma + $csvName;
    } catch {
        reportError -section "Incidencias:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
        writeLog "No lee hoja: $($sheetName)";
    }
    $coma = ";";
    $ExcelWorkBook.Close();
    $ExcelObj.Quit();
    return $csvList;
}
function ProcesarHojaDatos {
    param (
        [Parameter (Mandatory = $true)] $hojaData,
        [Parameter (Mandatory = $true)] $hojaName,
        [Parameter (Mandatory = $true)] $csvProceso,
        [Int32] $celdaId = 6
    )
    try {
        # Rango datos actuales
        $hojaNumRows = $hojaData.UsedRange.Rows.Count;
        $hojaNumCols = $hojaData.UsedRange.Columns.Count + 1;

        # Limpiar caracteres especiales del CSV
        $csvProcesoLimpio = $csvProceso.Replace(".csv", "Limpio.csv");
        Get-Content $csvProceso -Encoding utf7 |
        ForEach-Object {
            [Text.Encoding]::ASCII.GetString([Text.Encoding]::GetEncoding('Cyrillic').GetBytes($_))
        } | Set-Content $csvProcesoLimpio;
        DeleteFile -fileDeleted $csvProceso;
        
        # Recargar CSV limpio
        $dataProceso = Import-Csv $csvProcesoLimpio -Encoding utf8;
        DeleteFile -fileDeleted $csvProcesoLimpio;

        #region * Arma registros y carga a Excel Global
        foreach($registro in $dataProceso) {
            $valArray = ($registro.PSObject.Properties).Value
            $idReq = $valArray[$celdaId];
            $found = $hojaData.Cells.Find($idReq);
            if (!$found) {
                writeLog "$($hojaName) >> Procesando Id: $($idReq)";
                $numCol = 1;
                $hojaNumRows += 1;
                foreach($valor in $valArray) {
                    $hojaData.Cells.Item($hojaNumRows, $numCol) = $valor;
                    $numCol += 1;
                    if ($numCol -ge $hojaNumCols) {
                        break;
                    }
                    $animItem = setAnimation -animItem $animItem;
                }
            } else {
                writeLog "$($hojaName) >> Actualizando Id: $($idReq)";
                $numCol = 1;
                $hojaNumRow = $found.Row;
                foreach($valor in $valArray) {
                    $hojaData.Cells.Item($hojaNumRow, $numCol) = $valor;
                    $numCol += 1;
                    if ($numCol -ge $hojaNumCols) {
                        break;
                    }
                    $animItem = setAnimation -animItem $animItem;                    
                }
            }
            $animItem = setAnimation -animItem $animItem;
        }
    }
    catch {
        reportError -section "ProcesarHojaDatos: " -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    }
}

function ProcesarHojaWorklog {
    param (
        [Parameter (Mandatory = $true)] $hojaData,
        [Parameter (Mandatory = $true)] $hojaName,
        [Parameter (Mandatory = $true)] $csvProceso,
        [Int32] $celdaId = 1
    )
    try {
        # Rango datos actuales
        $hojaNumRows = $hojaData.UsedRange.Rows.Count;
        $hojaNumCols = $hojaData.UsedRange.Columns.Count + 1;

        # Limpiar caracteres especiales del CSV
        $csvProcesoLimpio = $csvProceso.Replace(".csv", "Limpio2.csv");
        Get-Content $csvProceso -Encoding utf7 |
        ForEach-Object {
            [Text.Encoding]::ASCII.GetString([Text.Encoding]::GetEncoding('Cyrillic').GetBytes($_))
        } | Set-Content $csvProcesoLimpio;
        DeleteFile -fileDeleted $csvProceso;
        
        # Recargar CSV limpio
        $dataProceso = Import-Csv $csvProcesoLimpio -Encoding utf8;
        DeleteFile -fileDeleted $csvProcesoLimpio;

        #region * Arma registros y carga a Excel Global
        foreach($registro in $dataProceso) {
            $valArray = ($registro.PSObject.Properties).Value
            $idReq = $valArray[$celdaId];
            $found = $hojaData.Cells.Find($idReq);
            if (!$found) {
                writeLog "$($hojaName) >> Procesando WorklogId: $($idReq)";
                $numCol = 1;
                $hojaNumRows += 1;
                foreach($valor in $valArray) {
                    $hojaData.Cells.Item($hojaNumRows, $numCol) = $valor;
                    $numCol += 1;
                    if ($numCol -ge $hojaNumCols) {
                        break;
                    }
                    $animItem = setAnimation -animItem $animItem;
                }
            } else {
                writeLog "$($hojaName) >> Actualizando WorklogId: $($idReq)";
                $numCol = 1;
                $hojaNumRow = $found.Row;
                foreach($valor in $valArray) {
                    $hojaData.Cells.Item($hojaNumRow, $numCol) = $valor;
                    $numCol += 1;
                    if ($numCol -ge $hojaNumCols) {
                        break;
                    }
                    $animItem = setAnimation -animItem $animItem;                    
                }
            }
            $animItem = setAnimation -animItem $animItem;
        }
    }
    catch {
        reportError -section "ProcesarHojaDatos: " -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    }
}
function DeleteFile {
    param(
        [Parameter (Mandatory = $true)] $fileDeleted
    )
    if (Test-Path -LiteralPath $fileDeleted -PathType Leaf) {
        Remove-Item $fileDeleted;
    }    
}
function addHorasFecha([DateTime]$fechaBase, [int]$horas) {
    # Ajustar horario laboral
    $horaBase = [Int]$fechaBase.toString("HH");
    if ($horaBase -lt $jornadaIni) {
        $fechaBase = $fechaBase.toString("yyyy-MM-dd") + " 08:00:00";
    } elseif ($horaBase -ge 18) {
        $fechaBase = $fechaBase.AddDays(1).toString("yyyy-MM-dd") + " 08:00:00";
    }

    # Valida fecha base festivo
    $laboral = $false;
    while($laboral -eq $false) {
        $festivo = validarDiaFestivo -fecha $fechaBase;
        if ($fechaBase.DayOfWeek -eq 'Saturday' -or $fechaBase.DayOfWeek -eq 'Sunday' -or $festivo -eq $true) {
            $fechaBase = $fechaBase.AddDays(1).toString("yyyy-MM-dd") + " 08:00:00";
        } else {
            $laboral = $true;
        }
    }

    # Calcular los días completos
    $diasCompletos = ([Math]::Floor($horas / $horasTrabajoPorDia));
    
    # Calcular las horas restantes
    $horasRestantes = $horas % $horasTrabajoPorDia;
    
    # Sumar días completos
    for ($i = 0; $i -lt $diasCompletos; $i++) {
        $fechaBase = $fechaBase.AddDays(1);
        $festivo = validarDiaFestivo -fecha $fechaBase;
        if ($fechaBase.DayOfWeek -eq 'Saturday' -or $fechaBase.DayOfWeek -eq 'Sunday' -or $festivo -eq $true) {
            $i--;
        }
    }

    # Sumar horas restantes
    $fechaBase = $fechaBase.AddHours($horasRestantes);
    $horaBase = [Int]$fechaBase.toString("HH");
    if ($horaBase -gt $jornadaFin) {
        $horasPaso = $horaBase - $jornadaFin;
        $fechaBase = $fechaBase.AddDays(1);

        # Valida fecha base festivo
        $laboral = $false;
        while($laboral -eq $false) {
            $festivo = validarDiaFestivo -fecha $fechaBase;
            if ($fechaBase.DayOfWeek -eq 'Saturday' -or $fechaBase.DayOfWeek -eq 'Sunday' -or $festivo -eq $true) {
                $fechaBase = $fechaBase.AddDays(1);
            } else {
                $laboral = $true;
            }
        }

        # Adiciona horas restantes
        $fechaBase = [DateTime]::Parse($fechaBase.ToString("yyyy-MM-dd"));
        $Time = [System.Timespan]::Parse("$($jornadaIni):00");
        $fechaBase = $fechaBase.Add($Time);
        $nuevaFecha = $fechaBase.AddHours($horasPaso);
    } else {
        $nuevaFecha = $fechaBase;
    }
    
    return $nuevaFecha;
}
function getOptionValue{ 
    param (
        $datos, 
        $campo, 
        $id
    )
    $result = "";
    if ($null -ne $id) { 
        $id = $id[0];
        $idNumber = $id -as [int32];
        if ($id -ne "" -and $null -ne $idNumber) {
            foreach($registro in $datos) {
                if($registro.campo -eq $campo) {
                    foreach($valor in $registro.opciones) {
                        if($valor.id -eq $id) {
                            $result = $valor.opcion;
                            break;
                        }
                    }
                }
                if ($result -ne "") {
                    break;
                }
            }
        } elseif ($id -ne "" -and $null -eq $idNumber) {
            $result = $id;
        }
    }
    return $result;
}

function getFinalDate {
    param(
        [Parameter (Mandatory = $true)] $periodoFile,
        [Parameter (Mandatory = $true)] $dias
    )
    $periodoDate = Get-Content -Raw -Path $periodoFile | ConvertFrom-Json;
    $fechaBase = [DateTime]::ParseExact($periodoDate.fecha, "yyyy-MM-dd", $null);
    $PeriodoFin = (Get-Date).AddHours(7).ToString("yyyy-MM-dd HH:mm");    
    if($dias -gt 0) {
        $PeriodoFin = ($fechaBase).AddDays($dias).ToString("yyyy-MM-dd HH:mm");
    }
    
    return $PeriodoFin;
}

function setPeriodo {
    param(
        [Parameter (Mandatory = $true)] $periodoFile,
        [Parameter (Mandatory = $true)] $dias
    )
    $periodoDate = Get-Content -Raw -Path $periodoFile | ConvertFrom-Json;
    $fechaBase = [DateTime]::ParseExact($periodoDate.fecha, "yyyy-MM-dd", $null);
    $PeriodoIni = ($fechaBase).ToString("yyyy-MM-dd");    
    $PeriodoFin = getFinalDate -periodoFile $periodoFile -dias $dias;
    $result = " AND created > '2023-12-01' AND (updated > '$($PeriodoIni)' AND updated <= '$($PeriodoFin)')";
    writeLog "Periodo: $($result)";
    return $result;
}

function filtrarIssuesPeriodo {
    param(
        [Parameter (Mandatory = $true)] $periodoFile,
        [Parameter (Mandatory = $true)] $issues,
        [Parameter (Mandatory = $true)] $dias
    )
    $periodoDate = Get-Content -Raw -Path $periodoFile | ConvertFrom-Json;
    $fechaBase = [DateTime]::ParseExact($periodoDate.fecha, "yyyy-MM-dd", $null);
    $PeriodoIni = ($fechaBase).ToString("yyyy-MM-dd");
    $PeriodoFin = getFinalDate -periodoFile $periodoFile -dias $dias;
    $result = @()

    if ($issues.length -gt 0) {
        for ($k = 0; $k -lt $issues.length; $k++) {
            $issueDate = setValidDate -fecha ('' + $issues[$k].updated);
            if ($issueDate -ge $PeriodoIni -and $issueDate -le $PeriodoFin) {
                $result += $issues[$k]
            }
        }
    }

    #writeLog "Periodo: $($result)";
    return $result;
}

function procesarSubTasksSoporte {
    param(
        [Parameter (Mandatory = $true)] $issueSubtasks
    )

    $servicioSubTask = "";
    $listaWorkLogs = '[';
    $coma = "";

    if ($issueSubtasks.length -gt 0) {           
        for ($k=0; $k -lt $issueSubtasks.length; $k=$k+1) {                
            $subTaskId = $issueSubtasks[$k].key;            
            $subTaskResponse = $issueSubtasks[$k];
            writeLog "Tipo subissue: $($subTaskResponse.fields.issuetype.name)";
            if($subTaskResponse.fields.issuetype.name -eq "Sub-Requirements"){
                #Diagnostico
                $servicioSubTask = "S1";
                $subTaskName = "Diagnostico";
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Documentation"){
                #Pendiente de Cliente
                $servicioSubTask = "S2";
                $subTaskName = "Pendiente de Cliente";
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Construction"){
                #En Corrección
                $servicioSubTask = "S3";
                $subTaskName = "En Correccion";
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Deployment"){
                #Pendiente de Cambio
                $servicioSubTask = "S4";       
                $subTaskName = "Pendiente de Cambio";             
            } 

            $issueQuery = $subTaskId + '/worklog';
            $workLogResponse = makJiraIssue $issueQuery;
            $subTaskWorkLog = $workLogResponse.worklogs;

            if($subTaskWorkLog.length -gt 0 -and $servicioSubTask -ne "") {
                #writeLog "Work logs: $($subTaskWorkLog.length)";
                for ($i=0; $i -lt $subTaskWorkLog.length; $i=$i+1) {
                    $workLogItem = $subTaskWorkLog[$i];
                    if($workLogItem.comment.Length -gt 40){
                        $workLogComment = $workLogItem.comment.Substring(0,40);
                    } else {
                        $workLogComment = $workLogItem.comment;
                    }
                    $workLogComment = $workLogComment -replace "`t", "";
                    $workLogComment = $workLogComment -replace "#", "";
                    $workLogComment = $workLogComment -replace "`r", "";
                    $workLogComment = $workLogComment -replace "`n", "";
                    $workLogComment = $workLogComment -replace '"', '';
                    $mesWorklog = $workLogItem.started.Substring(5,2) + '/1/' + $workLogItem.started.Substring(0,4);
                    $listaWorkLogs += $coma + '{"idJira":"'+$issueIdJira+'","WorklogId":'+$workLogItem.id+',"Mes":"'+$mesWorklog+'","Servicio":"'+$servicioSubTask+
                    '","TimeSpend":'+ $workLogItem.timeSpentSeconds/60/60+',"Autor":"'+ $workLogItem.author.displayName+ '","Descripcion":"'+ $subTaskName + 
                    '","Comentario":"' + $workLogComment + '"}';
                    $coma = ',';
                }
            } 
        }                
    } 

    $listaWorkLogs += ']';

    return $listaWorkLogs;
}

function procesarSubTasksMantenimiento {
    param(
        [Parameter (Mandatory = $true)] $issueSubtasks
    )

    $servicioSubTask = "";
    $listaWorkLogs = '[';
    $coma = "";

    if ($issueSubtasks.length -gt 0) {           
        for ($k=0; $k -lt $issueSubtasks.length; $k=$k+1) {                
            $subTaskId = $issueSubtasks[$k].key;
            
            $subTaskResponse = $issueSubtasks[$k];
            writeLog "Tipo subissue: $($subTaskResponse.fields.issuetype.name)";
            if($subTaskResponse.fields.issuetype.name -eq "Sub-Functional Analysis"){
                #Análisis
                $servicioSubTask = "S1";
                $subTaskName = "Análisis";
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Technical Design"){
                #Diseño
                $servicioSubTask = "S2";
                $subTaskName = "Diseño";
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Construction"){
                #Desarrollo
                $servicioSubTask = "S3";
                $subTaskName = "Desarrollo";
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Generic Subtask"){
                #Uso de IA
                $servicioSubTask = "S4";    
                $subTaskName = "Uso de IA";                
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Acceptance Tests"){
                #Pruebas
                $servicioSubTask = "S5";
                $subTaskName = "Soporte QA";
            } elseif($subTaskResponse.fields.issuetype.name -eq "Sub-Global Management" -or 
                        $subTaskResponse.fields.issuetype.name -eq "Sub-Presential" -or 
                        $subTaskResponse.fields.issuetype.name -eq "Sub-Management"){
                #Gestión
                $servicioSubTask = "S0";    
                if($issueSubtasks[$k].fields.summary.Length -gt 60){
                    $subTaskName = $issueSubtasks[$k].fields.summary.Substring(0,60);
                } else {
                    $subTaskName = $issueSubtasks[$k].fields.summary;
                }
                $subTaskName = $subTaskName -replace "`t", "";
                $subTaskName = $subTaskName -replace "#", "";
                $subTaskName = $subTaskName -replace "`r", "";
                $subTaskName = $subTaskName -replace "`n", "";
                $subTaskName = $subTaskName -replace '"', '';
            }

            $issueQuery = $subTaskId + '/worklog';
            $workLogResponse = makJiraIssue $issueQuery;
            $subTaskWorkLog = $workLogResponse.worklogs;

            if($subTaskWorkLog.length -gt 0 -and $servicioSubTask -ne "") {
                if($servicioSubTask -eq "S0"){
                    $subTaskWorkLog = filtrarIssuesPeriodo -periodoFile $periodoFile -issues $subTaskWorkLog -dias $diasPeriodo;
                }
                #writeLog "Work logs: $($subTaskWorkLog.length)";
                for ($i=0; $i -lt $subTaskWorkLog.length; $i=$i+1) {
                    $workLogItem = $subTaskWorkLog[$i];

                    $workLogComment = $workLogItem.comment
                    if($workLogItem.comment.Length -gt 50){
                        $workLogComment = $workLogItem.comment.Substring(0,50);
                    } else {
                        $workLogComment = $workLogItem.comment;
                    }
                    $workLogComment = $workLogComment -replace "`t", "";
                    $workLogComment = $workLogComment -replace "#", "";
                    $workLogComment = $workLogComment -replace "`r", "";
                    $workLogComment = $workLogComment -replace "`n", "";
                    $workLogComment = $workLogComment -replace '"', '';
                    $mesWorklog = $workLogItem.started.Substring(5,2) + '/1/' + $workLogItem.started.Substring(0,4);
                    $listaWorkLogs += $coma + '{"idJira":"'+$issueIdJira+'","WorklogId":'+$workLogItem.id+',"Mes":"'+$mesWorklog+'","Servicio":"'+$servicioSubTask+
                    '","TimeSpend":'+ $workLogItem.timeSpentSeconds/60/60+',"Autor":"'+ $workLogItem.author.displayName+ '","Descripcion":"'+ $subTaskName + 
                    '","Comentario":"' + $workLogComment + '"}';
                    $coma = ',';
                }
            } 
        }                
    } 

    $listaWorkLogs += ']';

    return $listaWorkLogs;
}

#Se calculan a que tipo de esfuerzo se relaciona cada estado
function calcularIncrementosSoporte {
    param(
        [string]$estadoAnterior,
        [string]$estado
    )

    #S1=Escalado; S2=Diagnostico; S3=Correccion; S4=Pendiente cliente; S5=Pendiente cambio
    switch ($estadoAnterior) {
        "Closed" {
            return @{"diasHabiles"=0; "diasBloqueo"=0; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false}
        }
        "Delivered" {
            return @{"diasHabiles"=0; "diasBloqueo"=0; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false}
        }
        "Open" {
            switch ($estado) {                
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$true; S2=$false; S3=$false; S4=$false; S5=$false} }
            }
        }
        "Under Study" {
            switch ($estado) {                
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$true; S2=$false; S3=$false; S4=$false; S5=$false} }
            }
        }
        "Free status 1" {
            switch ($estado) {
                default { return @{"diasHabiles"=0; "diasBloqueo"=1; "esBloqueo"=$false; S1=$false; S2=$true; S3=$false; S4=$false; S5=$false} }
            }
        }
        "Free status 2" {
            switch ($estado) {
                default { return @{"diasHabiles"=0; "diasBloqueo"=1; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$true; S5=$false} }
            }
        }
        "Free status 3" {
            switch ($estado) {
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$true} }
            }
        }
        "Free status 4" {
            switch ($estado) {
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$false; S2=$false; S3=$true; S4=$false; S5=$false} }
            }
        }
        default {
            return @{"diasHabiles"=0; "diasBloqueo"=0; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false}
        }
    }
}

function calcularIncrementosMantenimiento {
    param(
        [string]$estadoAnterior,
        [string]$estado,
        [string]$componente
    )

    #S1=Analisis; S2=Diseño; S3=Desarrollo; S4=Estimacion; S5=Soporte
    switch ($estadoAnterior) {
        "Closed" {
            return @{"diasHabiles"=0; "diasBloqueo"=0; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false};
        }
        "Delivered" {
            return @{"diasHabiles"=0; "diasBloqueo"=0; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false};
        }
        "Open" {
            return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$true; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false};
        }
        "Under Study" {            
            if(!!$componente -and $componente.Contains("Operac")){
                return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$true};
            } else {
                return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$true; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false};
            }
        }
        "In Progress" {
            switch ($estado) {                
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$true; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false} }
            }
        }
        "Blocked" {
            switch ($estado) {               
                default { return @{"diasHabiles"=0; "diasBloqueo"=1; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false} }
            }
        }
        "Free status 1" {
            switch ($estado) {
                default { return @{"diasHabiles"=0; "diasBloqueo"=1; "esBloqueo"=$false; S1=$false; S2=$true; S3=$false; S4=$false; S5=$false; S5_1=$false} }
            }
        }
        "Free status 2" {
            switch ($estado) {
                default { return @{"diasHabiles"=0; "diasBloqueo"=1; "esBloqueo"=$true; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false} }
            }
        }
        "Free status 3" {
            switch ($estado) {
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$false; S2=$false; S3=$false; S4=$false; S5=$true; S5_1=$false} }
            }
        }
        "Free status 4" {
            switch ($estado) {
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$false; S2=$false; S3=$true; S4=$false; S5=$true; S5_1=$false} }
            }
        }
        "Free status 5" {
            switch ($estado) {
                default { return @{"diasHabiles"=1; "diasBloqueo"=0; "esBloqueo"=$false; S1=$false; S2=$false; S3=$false; S4=$true; S5=$false; S5_1=$false} }
            }
        }
        default {
            return @{"diasHabiles"=0; "diasBloqueo"=0; "esBloqueo"=$false; S1=$false; S2=$false; S3=$false; S4=$false; S5=$false; S5_1=$false}
        }
    }
}

function makCalEsfuerzoHorasMantenimientoServicios {
    param($chLogHist, $fecBase, $componente);
    #region * Arma array transiciones
    $fechaPrimerCambio = $fecBase;
    $fechaUltimoCambio = $fecBase;
    $fechaCierre = "";
    $fechaQA = "";
    $listaCambios = '[';
    $cambio = "";
    $coma = "";
    #writeLog "Log histories: $($chLogHist.Count)"
    if ($chLogHist.length -gt 0) {
        for ($k=0; $k -lt $chLogHist.length; $k=$k+1) {
            $fechaCambioEstado = setValidDate -fecha ('' + $chLogHist[$k].created);
            #writeLog "Fecha cambio estado: $($fechaCambioEstado)";
            $issuesChLngItems = $chLogHist[$k].items;
            for ($n=0; $n -lt $issuesChLngItems.length; $n=$n+1) {
                if ($issuesChLngItems[$n].field -eq 'status') {
                    $cambio = $coma + '{"fechaInicio":"'+ $fechaUltimoCambio +'","fechaFin":"'+ $fechaCambioEstado +'","estadoAnterior":"'+ $issuesChLngItems[$n].fromString +'","estado":"'+ $issuesChLngItems[$n].toString +'"}';
                    #writeLog "Lista Cambios: $($cambio)";
                    $listaCambios += $cambio;
                    $coma = ',';
                    $fechaUltimoCambio = $fechaCambioEstado;
                }
                $animItem = setAnimation -animItem $animItem;
            }
            $animItem = setAnimation -animItem $animItem;
        }    
    } else {
        $cambio = $coma + '{"fechaInicio":"'+ $fechaPrimerCambio +'","fechaFin":"'+ $hoy +'","estadoAnterior":"'+ $issueEstado +'","estado":"'+ $issueEstado +'"}';
        $listaCambios += $cambio;
        $animItem = setAnimation -animItem $animItem;
    }
    $listaCambios += ']';
    #writeLog "Lista Cambios: $($listaCambios)";
    $cambiosJson = $listaCambios | ConvertFrom-Json;
    #endregion
    #region *Calculo dias: Jornada 5x8 (40 horas)
    
    $diasFDS = 0;
    $indiceCambio = 0;
    $intraDia = 1;
    $effortS1 = 0;
    $effortS2 = 0;
    $effortS3 = 0;
    $effortS4 = 0;
    $effortS5 = 0;
    $effortS5_1 = 0;
    
    for ($m=0; $m -lt $cambiosJson.length; $m=$m+1) {
        $cambio = $cambiosJson[$m];

        if(($cambio.estado -eq "Closed" -or $cambio.estado -eq "Delivered") -and "" -eq $fechaCierre){
            $fechaCierre = $cambio.fechaFin;
        }

        if(($cambio.estado -eq "Free status 3" -or $cambio.estado -eq "Free status 4") -and "" -eq $fechaQA){
            $fechaQA = $cambio.fechaFin;
        }
        
        $fechaUltimoCambio = $cambio.fechaFin;
        
        #* Contar Días
        $arrNumDias = contarDias -indiceCambio $indiceCambio -fechaInicio $cambio.fechaInicio -fechaFin $cambio.fechaFin;
        
        $diasFDS += $arrNumDias.diasNoHabiles;

        # Obtener incrementos
        $incremento = calcularIncrementosMantenimiento $cambio.estadoAnterior $cambio.estado        
        
        #* Estandariza fechas
        $dateIni = [DateTime]::ParseExact($cambio.fechaInicio, $formatoFecha, $null);
        $dateEnd = $dateIni;
        if ($cambio.fechaFin -ne "") {
            $dateEnd = [DateTime]::ParseExact($cambio.fechaFin, $formatoFecha, $null);
        }                
        #* Valida intra día
        $intraDia = $false;
        $sameHour = $false;
        if ($dateIni.ToString("yyyy-MM-dd") -eq $dateEnd.ToString("yyyy-MM-dd")) {
            $intraDia = $true;
            if ($dateIni.ToString("HH") -eq $dateEnd.ToString("HH")) {
                $sameHour = $true;
            }
        }
        #* Calcula esfuerzo (horas)
        if (!$incremento.esBloqueo) {
            if ($sameHour -eq $true) {
                $effort += 0;
            } else {
                #* Horas jornada
                $jornadaHoras = $jornadaFin - $jornadaIni - $jornadaAlmuerzo;
                #* Horario
                $horaStart = [Int]$dateIni.toString("HH");
                $horaEnded = [Int]$dateEnd.toString("HH");
                if ($intraDia) {
                    #* Esfuerzo intra-dia
                    if($incremento.S1) {
                        $effortS1 += $horaEnded - $horaStart;
                    } elseif ($incremento.S2) {
                        $effortS2 += $horaEnded - $horaStart;
                    } elseif ($incremento.S3) {
                        $effortS3 += $horaEnded - $horaStart;
                    } elseif ($incremento.S4) {
                        $effortS4 += $horaEnded - $horaStart;
                    } elseif ($incremento.S5) {
                        $effortS5 += $horaEnded - $horaStart;
                    } elseif ($incremento.S5_1) {
                        $effortS5_1 += $horaEnded - $horaStart;
                    }
                } else {
                    #* Reconfirma inicio
                    if ($horaStart -lt $jornadaIni) {
                        $fecha = $dateIni.toString("yyyy-MM-dd") + " 0$($jornadaIni):00:00";
                        $dateIni = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    } elseif($horaStart -ge $jornadaFin) {
                        $fecha = $dateIni.AddDays(1).toString("yyyy-MM-dd") + " 0$($jornadaIni):00:00";
                        $dateIni = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    }
                    #* Reconfirma final
                    if ($horaEnded -gt $jornadaFin) {
                        $fecha = $dateEnd.toString("yyyy-MM-dd") + " $($jornadaFin):00:00";
                        $dateEnd = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    } elseif ($horaEnded -lt $jornadaIni) {
                        $fecha = $dateEnd.AddDays(-1).toString("yyyy-MM-dd") + " $($jornadaFin):00:00";
                        $dateEnd = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    }
                    #* Contar días
                    $arrNumDias = contarDias -indiceCambio $indiceCambio -fechaInicio ($dateIni.toString($formatoFecha)) -fechaFin ($dateEnd.toString($formatoFecha));
                    $effortDays = [Int]$arrNumDias.diasHabiles;
                    if ($effortDays -ge 2) {                        
                        $effortDays = ($effortDays - 2) * $jornadaHoras;
                    } else {
                        $effortDays = 0;
                    }
                    #* Horario
                    $fecha = $dateIni.toString("yyyy-MM-dd") + " $($jornadaFin):00:00";
                    if ($jornadaFin -eq "24") {
                        $fecha = $dateIni.AddDays(1).toString("yyyy-MM-dd") + " 00:00:00";
                    }
                    $horasIni = (([DateTime]::ParseExact($fecha, $formatoFecha, $null)) - $dateIni).Hours;
                    if ($horasIni -gt $jornadaHoras) { $horasIni = $jornadaHoras; }

                    $fecha = $dateEnd.toString("yyyy-MM-dd") + " 0$($jornadaIni):00:00";
                    if ($jornadaFin -eq "24") {
                        $fecha = $dateEnd.toString("yyyy-MM-dd") + " 00:00:00";
                    }                    
                    $horasFin = ($dateEnd - ([DateTime]::ParseExact($fecha, $formatoFecha, $null))).Hours;
                    if ($horasFin -gt $jornadaHoras) { $horasFin = $jornadaHoras; }

                    if($incremento.S1) {
                        $effortS1 += $effortDays + $horasIni + $horasFin;
                    } elseif ($incremento.S2) {
                        $effortS2 += $effortDays + $horasIni + $horasFin;
                    } elseif ($incremento.S3) {
                        $effortS3 += $effortDays + $horasIni + $horasFin;
                    } elseif ($incremento.S4) {
                        $effortS4 += $effortDays + $horasIni + $horasFin;
                    } elseif ($incremento.S5) {
                        $effortS5 += $effortDays + $horasIni + $horasFin;
                    } elseif ($incremento.S5_1) {
                        $effortS5_1 += $effortDays + $horasIni + $horasFin;
                    }
                }
            }
        }
        $animItem = setAnimation -animItem $animItem;
    }
    #endregion

    $result = '{"fechaPrimerCambio":"'+ $fechaPrimerCambio +'","fechaUltimoCambio":"'+ $fechaUltimoCambio +'","esfuerzoS1":' + $effortS1 +',"esfuerzoS2":' + $effortS2 +
        ',"esfuerzoS3":' + $effortS3 + ',"esfuerzoS4":' + $effortS4 +',"esfuerzoS5":' + $effortS5 + ',"esfuerzoS5_1":' + $effortS5_1 + ', "fechaCierre":"' + $fechaCierre + 
        '", "fechaQA":"' + $fechaQA +'"}';
    
    $result = $result | ConvertFrom-Json;
    return $result;
}

function makCalEsfuerzoHorasSoporteServicios {
    param($chLogHist, $fecBase);
    #region * Arma array transiciones
    $fechaPrimerCambio = $fecBase;
    $fechaUltimoCambio = $fecBase;
    $ultimoCambio = "";
    $listaCambios = '[';
    $cambio = "";
    $coma = "";
    $fechaCierre = "";

    if ($chLogHist.length -gt 0) {
        for ($k=0; $k -lt $chLogHist.length; $k=$k+1) {
            $fechaCambioEstado = setValidDate -fecha ('' + $chLogHist[$k].created);
            $issuesChLngItems = $chLogHist[$k].items;
            for ($n=0; $n -lt $issuesChLngItems.length; $n=$n+1) {
                if ($issuesChLngItems[$n].field -eq 'status') {
                    $cambio = $coma + '{"fechaInicio":"'+ $fechaUltimoCambio +'","fechaFin":"'+ $fechaCambioEstado +'","estadoAnterior":"'+ $issuesChLngItems[$n].fromString +'","estado":"'+ $issuesChLngItems[$n].toString +'"}';
                    $listaCambios += $cambio;
                    $coma = ',';
                    $fechaUltimoCambio = $fechaCambioEstado;
                    $ultimoCambio = $issuesChLngItems[$n].toString;
                }
                $animItem = setAnimation -animItem $animItem;
            }
            $animItem = setAnimation -animItem $animItem;
        }

        if($ultimoCambio.estado -ne "Closed" -and $ultimoCambio.estado -ne "Delivered" -and $ultimoCambio.estado -ne ""){
            $cambio = $coma + '{"fechaInicio":"'+ $fechaUltimoCambio +'","fechaFin":"'+ $hoy +'","estadoAnterior":"'+ $ultimoCambio +'","estado":"'+ $ultimoCambio +'"}';
            $listaCambios += $cambio;
        }
    } else {
        $cambio = $coma + '{"fechaInicio":"'+ $fechaPrimerCambio +'","fechaFin":"'+ $hoy +'","estadoAnterior":"'+ $issueEstado +'","estado":"'+ $issueEstado +'"}';
        $listaCambios += $cambio;
        $animItem = setAnimation -animItem $animItem;
    }
    
    $listaCambios += ']';
    #writeLog "Lista Cambios: $($listaCambios)";
    $cambiosJson = $listaCambios | ConvertFrom-Json;
    #endregion
    #region *Calculo dias: Jornada 5x8 (40 horas)
    $diasFDS = 0;
    $diasBloqueo = 0;
    $indiceCambio = 0;
    $intraDia = 1;
    $effort = 0;
    $effortS1 = 0;
    $effortS2 = 0;
    $effortS3 = 0;
    $effortS4 = 0;
    $effortS5 = 0;
    for ($m=0; $m -lt $cambiosJson.length; $m=$m+1) {
        $cambio = $cambiosJson[$m];

        if($cambio.fechaInicio -ne ""){
            if(($cambio.estado -eq "Closed" -or $cambio.estado -eq "Delivered") -and "" -eq $fechaCierre){
                $fechaCierre = $cambio.fechaFin;
            }
            
            $fechaUltimoCambio = $cambio.fechaFin;
            #* Control segun Fecha Entrega Real
            if ($issueFecEntrReal -ne "" -and $cambio.fechaFin -gt $issueFecEntrReal) {
                $cambio.fechaFin = $issueFecEntrReal;
            }
            #* Contar Días
            $arrNumDias = contarDias -indiceCambio $indiceCambio -fechaInicio $cambio.fechaInicio -fechaFin $cambio.fechaFin;
            
            $diasFDS += $arrNumDias.diasNoHabiles;

            # Obtener incrementos
            $incremento = calcularIncrementosSoporte $cambio.estadoAnterior $cambio.estado

            #* Estandariza fechas
            $dateIni = [DateTime]::ParseExact($cambio.fechaInicio, $formatoFecha, $null);
            $dateEnd = $dateIni;
            if ($cambio.fechaFin -ne "") {
                $dateEnd = [DateTime]::ParseExact($cambio.fechaFin, $formatoFecha, $null);
            }                
            #* Valida intra día
            $intraDia = $false;
            $sameHour = $false;
            if ($dateIni.ToString("yyyy-MM-dd") -eq $dateEnd.ToString("yyyy-MM-dd")) {
                $intraDia = $true;
                if ($dateIni.ToString("HH") -eq $dateEnd.ToString("HH")) {
                    $sameHour = $true;
                }
            }
            
            if ($sameHour -eq $true) {
                $effort += 0;
            } else {
                #* Horas jornada
                $jornadaHoras = $jornadaFin - $jornadaIni - $jornadaAlmuerzo;
                #* Horario
                $horaStart = [Int]$dateIni.toString("HH");
                $horaEnded = [Int]$dateEnd.toString("HH");
                if ($intraDia) {
                    #* Esfuerzo intra-dia
                    #* Calcula esfuerzo (horas)
                    if (!$incremento.esBloqueo) {
                        $effort += $horaEnded - $horaStart;
                    } else {
                        $diasBloqueo += $horaEnded - $horaStart;
                    }

                    if($incremento.S1) {
                        $effortS1 += $horaEnded - $horaStart;
                    } elseif ($incremento.S2) {
                        $effortS2 += $horaEnded - $horaStart;
                    } elseif ($incremento.S3) {
                        $effortS3 += $horaEnded - $horaStart;
                    } elseif ($incremento.S4) {
                        $effortS4 += $horaEnded - $horaStart;
                    } elseif ($incremento.S5) {
                        $effortS5 += $horaEnded - $horaStart;
                    } 
                } else {
                    #* Reconfirma inicio
                    if ($horaStart -lt $jornadaIni) {
                        $fecha = $dateIni.toString("yyyy-MM-dd") + " 0$($jornadaIni):00:00";
                        $dateIni = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    } elseif($horaStart -ge $jornadaFin) {
                        $fecha = $dateIni.AddDays(1).toString("yyyy-MM-dd") + " 0$($jornadaIni):00:00";
                        $dateIni = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    }
                    #* Reconfirma final
                    if ($horaEnded -gt $jornadaFin) {
                        $fecha = $dateEnd.toString("yyyy-MM-dd") + " $($jornadaFin):00:00";
                        $dateEnd = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    } elseif ($horaEnded -lt $jornadaIni) {
                        $fecha = $dateEnd.AddDays(-1).toString("yyyy-MM-dd") + " $($jornadaFin):00:00";
                        $dateEnd = [DateTime]::ParseExact($fecha, $formatoFecha, $null);
                    }
                    #* Contar días
                    $arrNumDias = contarDias -indiceCambio $indiceCambio -fechaInicio ($dateIni.toString($formatoFecha)) -fechaFin ($dateEnd.toString($formatoFecha));
                    $effortDays = [int]$arrNumDias.diasHabiles;
                    if ($effortDays -ge 2) {
                        $effortDays = ($effortDays - 2) * $jornadaHoras;
                    } else {
                        $effortDays = 0;
                    }
                    #* Horario
                    $fecha = $dateIni.toString("yyyy-MM-dd") + " $($jornadaFin):00:00";
                    if ($jornadaFin -eq "24") {
                        $fecha = $dateIni.AddDays(1).toString("yyyy-MM-dd") + " 00:00:00";
                    }
                    $horasIni = (([DateTime]::ParseExact($fecha, $formatoFecha, $null)) - $dateIni).Hours;
                    if ($horasIni -gt $jornadaHoras) { $horasIni = $jornadaHoras; }

                    $fecha = $dateEnd.toString("yyyy-MM-dd") + " 0$($jornadaIni):00:00";
                    if ($jornadaFin -eq "24") {
                        $fecha = $dateEnd.toString("yyyy-MM-dd") + " 00:00:00";
                    }                    
                    $horasFin = ($dateEnd - ([DateTime]::ParseExact($fecha, $formatoFecha, $null))).Hours;
                    if ($horasFin -gt $jornadaHoras) { $horasFin = $jornadaHoras; }

                    if (!$incremento.esBloqueo) {
                        $effort += $effortDays + $horasIni + $horasFin;
                    } else {
                        $diasBloqueo += $effortDays + $horasIni + $horasFin;
                    }                    

                    if($incremento.S1) {
                        $effortS1 += $effortDays + $horasIni + $horasFin;
                    } elseif ($incremento.S2) {
                        $effortS2 += $effortDays + $horasIni + $horasFin
                    } elseif ($incremento.S3) {
                        $effortS3 += $effortDays + $horasIni + $horasFin
                    } elseif ($incremento.S4) {
                        $effortS4 += $effortDays + $horasIni + $horasFin
                    } elseif ($incremento.S5) {
                        $effortS5 += $effortDays + $horasIni + $horasFin
                    } 
                }                
            }

            $animItem = setAnimation -animItem $animItem;
        }
    }
    #endregion

    $result = '{"fechaPrimerCambio":"'+ $fechaPrimerCambio +'","fechaUltimoCambio":"'+ $fechaUltimoCambio +'","esfuerzo":"' + $effort +'","esfuerzoS1":' + $effortS1 +
        ',"esfuerzoS2":' + $effortS2 + ',"esfuerzoS3":' + $effortS3 +',"esfuerzoS4":' + $effortS4 +',"esfuerzoS5":' + $effortS5 + ',"bloqueo":' + $diasBloqueo + 
        ', "fechaCierre":"' + $fechaCierre + '"}';
    #writeLog "Result: $($result)";
    $result = $result | ConvertFrom-Json;
    return $result;
}
