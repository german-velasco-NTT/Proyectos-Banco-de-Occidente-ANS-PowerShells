#******************************************************************************
#* PowerShell que consulta historias y tareas registrados en Jira
#* genera detalle en archivos Excell que son asociados a Power BI (PBIX).
#* Generador online Authorization Token: https://www.debugbear.com/basic-auth-header-generator
#* ******************************************************************************
# DESA: powershell.exe -ExecutionPolicy Bypass -File "C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\BanOccidente-Jira-CABOK_SoporteMantenimiento.ps1" DESA/QA
# PROD: powershell.exe -ExecutionPolicy Bypass -File "C:\Users\jcastisi\NTT DATA EMEAL\ITS&S DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\PowerShells\BanOccidente-Jira-CABOK_SoporteMantenimiento.ps1" PROD
#region *Definiciones generales
#param([string]$ambiente="NO-DEF");
param([string]$ambiente="DESA");
#param([string]$ambiente="PROD");
switch ($ambiente) {
    'DESA' { 
        #$psPath = 'C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\';
        $workPath = 'C:\temp\BanOccidente\ANS\';
        #$workPathGlobal = 'C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\';
        $psPath = 'C:\Users\gvelascb\NTT DATA EMEAL\EAS - CoE DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\PowerShells\';
        $workPathGlobal = 'C:\Users\gvelascb\NTT DATA EMEAL\EAS - CoE DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\'
    }
    'QA' { 
        $psPath = 'C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\';
        $workPath = 'C:\temp\BanOccidente\ANS\';
        $workPathGlobal = 'C:\Users\jcastisi\NTT DATA EMEAL\ITS&S DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\';
    }
    'PROD' { 
        $psPath = 'C:\Users\jcastisi\NTT DATA EMEAL\ITS&S DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\PowerShells\';
        $workPath = 'C:\temp\BanOccidente\ANS\';
        $workPathGlobal = 'C:\Users\jcastisi\NTT DATA EMEAL\ITS&S DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\';
    }
    default {
        Write-Host " Debe ingresar el parámetro: -ambiente [DESA, QA, PROD]"
        exit;
    }
}
Import-Module (Resolve-Path($psPath + 'PSModules'));
$pages = 20;
$pageSize = 50;
$totPages = (50 * $pages) + 1;
$animItem = 0;
$CursorTop = [Console]::CursorTop;
$OutputEncoding = [System.Text.Encoding]::UTF8;
#endregion
Write-Host "*** Inica procesamiento extraccion datos Jira proyecto Banco de Occidente: Mantenimiento";
#region * Valores fijos
Write-Host " Carga valores fijos.                                              ";
$Entidad = "Banco de Occidente";
$Proyecto = "Leasing";
$Codigo = "EXT-000829-00009";
$issueLabel = "";
$issueComponente = "";
$Servicio = "Bolsa de Horas";
$TipoServicio = "Mantenimiento";
$animItem = setAnimation -animItem $animItem;

#endregion 
#region * Periodo
Write-Host " Determina periodo.                                                ";
$periodoFile = $psPath + 'BanOccidente-Periodo-Mantenimiento.json';
$diasPeriodo = 0;
$jqlPeriodo = setPeriodo -periodoFile $periodoFile -dias $diasPeriodo;

$animItem = setAnimation -animItem $animItem;
#endregion
#region * Datos Homologacion
$jsonHomologa = $psPath + 'BanOccidente-Homologa_Corrective_CombosFree.json';
$jsonOpciones = Get-Content -Raw -Path $jsonHomologa -Encoding UTF8 | ConvertFrom-Json;
Write-Host " Carga datos homologacion.                                         ";
#endregion
#region * Datos pruebas
$keyTest = "";
#$keyTest = "AND key = CABOK-14101"; $jqlPeriodo = "";
#endregion
#region * Datos consulta Jira
Write-Host " Define JQL.                                                       ";
$jqlQuery = "project = CABOK $($jqlPeriodo) $($keyTest)";
#$jqlQuery = "project = CABOK AND issuetype in (Corrective) $($jqlPeriodo) $($keyTest) &maxResults=1000&startAt=0";

$selectFields = 'id,key,summary,created,assignee,priority,status,resolution,aggregateprogress,labels,components,subtasks,customfield_24132,customfield_24133,
    customfield_24134,customfield_24135,customfield_10701,customfield_24136,customfield_23215,customfield_23216,customfield_23213,customfield_21900';
#* customfield_24132: Combo-1 - Talla
#* customfield_24133: Combo-2 - 
#* customfield_24134: Combo-3 - 
#* customfield_24135: Combo-4 - 
#* customfield_24136: Combo-5 - 
#* customfield_10701: Epic link
#* customfield_23215: Expected start date
#* customfield_23216: Real start date
#* customfield_23213: Expected delivery  date
#* customfield_21900: Real delivery date
$animItem = setAnimation -animItem $animItem;
#endregion 
#region * Variables 
$fileName = 'BanOccidente-Mantenimiento';
$fileResult = $workPath + $fileName + '.csv';
$fileResult2 = $workPath + $fileName + 'Worklog.csv';
$newLine = "`r`n";
$registros = "Entidad#Proyecto#Codigo#Periodo#Servicio#Tipo Servicio#Id Requerimiento#Descripcion#Label#Componente#Epica#Prioridad#"+
    "FechaInicial#FechaCierre#FechaInicioEsperada#FechaInicioReal#FechaCierreEsperada#FechaCierreReal#FechaQA#EsfuerzoS0#EsfuerzoS1#"+
    "EsfuerzoS2#EsfuerzoS3#EsfuerzoS4#EsfuerzoS5#EsfuerzoS5_1#incidenciasQA#FyFDS#Bloqueado#Dias Habiles#Dias Vencimiento#Estado#"+
    "Asignado#Talla#Modulo#Etapa#Tipo#Tipificacion#LeadTime#TimeToMarket#QaToClose$($newLine)";
$registrosWorkLog = "Id Requerimiento#WorklogId#Mes#Servicio#TimeSpend#Autor#Descripcion#Comentario$($newLine)";
$issues = $null;
$animItem = setAnimation -animItem $animItem;
Write-Host " Carga variables.                                                  ";
#endregion
#region * Recupera incidencias Jira
Write-Host " Recupera incidencias.                                             ";
$issuesFileRead = $false;
$issuesFile = $psPath + 'BanOccidente-Issues-Mantenimiento.json';
if (Test-Path -LiteralPath $issuesFile -PathType Leaf) {
    $response = Get-Content -Raw -Path $issuesFile | ConvertFrom-Json;
    if ($response.issues.length -gt 0) {
        $issuesFileRead = $true;
        foreach($issue in $response.issues) {
            $issues += @($issue);
            $animItem = setAnimation -animItem $animItem;
        }
    }
}
$calculoTotPage = $false;
if ($false -eq $issuesFileRead) {
    for ($i=1; $i -le $totPages; $i=$i+$pageSize) {
        try {
            $response = makJiraQuery -query $jqlQuery -fields $selectFields;
            if ($response.issues.length -gt 0) {
                foreach($issue in $response.issues) {
                    $issues += @($issue);
                }
                if ($calculoTotPage -eq $false) {
                    $totPages = ([Int32]($response.total / 50)+1) * $pageSize;
                    $calculoTotPage = $true;
                }
            }
            $animItem = setAnimation -animItem $animItem;
        }   
        catch {
            reportError -section "Recuperando issues de Jira" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
            exit;
        }
    }
}
$animItem = setAnimation -animItem $animItem;
#endregion
#region *Recorre ISSUES
Write-Host "Issues: $($issues.Length)                                          ";
foreach ($issue in $issues) {
    try {
        #region *Incidencia: Datos
        $issueIdJira = $issue.key;
        $issueEstado = $issue.fields.status.name;

        writeLog "Key: $($issueIdJira) Estado $($issueEstado)";

        
        $issuePrioridad = $issue.fields.priority.name;        
        $issueDescripcion = $issue.fields.summary;
        $issueDescripcion = $issueDescripcion -replace "`t", "";
        $issueDescripcion = $issueDescripcion -replace "#", "";
        $issueDescripcion = $issueDescripcion -replace "`r", "";
        $issueDescripcion = $issueDescripcion -replace "`n", "";
        $issueFecCreacionJR  = setValidDate -fecha ('' + $issue.fields.created);
        $fechaInicioEsperada = setValidDate -fecha ('' + $issue.fields.customfield_23215);
        $fechaInicioReal     = setValidDate -fecha ('' + $issue.fields.customfield_23216);
        $fechaCierreEsperada = setValidDate -fecha ('' + $issue.fields.customfield_23213);
        $fechaCierreReal     = setValidDate -fecha ('' + $issue.fields.customfield_21900);
        $issueLabels         = $issue.fields.labels;
        $issueComponente     = $issue.fields.components.name;  
        $issueAssignee       = $issue.fields.assignee.displayName;
        if($null -eq $issueAssignee){
            $issueAssignee       = $issue.fields.reporter.displayName;
        }
        $issueTalla          = getOptionValue -datos $jsonOpciones -campo "customfield_24132" -id $issue.fields.customfield_24132;
        $issueModulo         = getOptionValue -datos $jsonOpciones -campo "customfield_24133" -id $issue.fields.customfield_24133;
        $issueEtapa          = getOptionValue -datos $jsonOpciones -campo "customfield_24134" -id $issue.fields.customfield_24134;
        $issueTipo           = getOptionValue -datos $jsonOpciones -campo "customfield_24135" -id $issue.fields.customfield_24135;
        $issueTipificacion   = getOptionValue -datos $jsonOpciones -campo "customfield_24136" -id $issue.fields.customfield_24136;
        $issueEpica          = $issue.fields.customfield_10701
        $issueSubtasks       = $issue.fields.subtasks;

        $listaWorkLogs = procesarSubTasksMantenimiento -issueSubtasks $issueSubtasks;
                
        if ($false -eq $issuesFileRead) {
            #region * Get Log Cambios:
            $issueQuery = $issueIdJira + '?expand=changelog';
            $issueResponse = makJiraIssue $issueQuery;
            $issueChLogHist = $issueResponse.changelog.histories;                
            #endregion

            #region * Determina esfuerzo NTT
        
            $fechaPrimerCambio = $issueFecCreacionJR;

            $resultEsfuerzo = makCalEsfuerzoHorasMantenimientoServicios -chLogHist $issueChLogHist -fecBase $fechaPrimerCambio -componente $issueComponente;
            #writeLog "Esfuerzo NTT: $($effortNTT)";
            #endregion
        }

        #region * Reporte: Carga registro
        $fecPeriodo = $resultEsfuerzo.fechaPrimerCambio;
        $Periodo = $fecPeriodo.Substring(5,2) + "/1/" + $fecPeriodo.Substring(0,4);            

        if ($issueLabels.length -gt 0) {
            $issueLabel = $issueLabels[0];
        }

        $diasVencimiento = 3;
        $hoy = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss");
        if($null -ne $fechaCierreEsperada -and "" -ne $fechaCierreEsperada){
            if($fechaCierreEsperada -gt $hoy){
                writeLog "Cierre mayor que hoy";
                $dias = contarDias -indiceCambio 0 -fechaInicio $hoy -fechaFin $fechaCierreEsperada;
                $diasVencimiento = $dias.diasHabiles;
            } else {                 
                writeLog "Cierre menor que hoy";   
                $dias = contarDias -indiceCambio 0 -fechaInicio $fechaCierreEsperada -fechaFin $hoy;
                $diasVencimiento = -1 * $dias.diasHabiles;
            }
            #writeLog "Fecha cierre esperada: $($fechaCierreEsperada) Dias a vencimiento: $($diasVencimiento)";
        }                     
        
        if($issueEstado -eq "Closed" -or $issueEstado -eq "Delivered"){
            $diasVencimiento = 3;
        }

        $indiceCambio = 0;
        $qaToClose = 0;

        if("" -eq $fechaInicioReal){
            $fechaInicioReal = $issueFecCreacionJR
        }

        #se calcula el lead time y el time to market
        if("" -ne $fechaCierreReal -and $fechaInicioReal -lt $fechaCierreReal) {    
            if ($fechaInicioReal.Substring(0,10) -eq $fechaCierreReal.Substring(0,10)) {
                $indiceCambio = 1;
            } else {
                $indiceCambio = 0;
            }             
            $timeToMarket = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaInicioReal -fechaFin $fechaCierreReal;
            $timeToMarket = $timeToMarket.diasHabiles;
        }
        elseif($issueEstado -eq "Closed" -or $issueEstado -eq "Delivered"){            
            if ($fechaInicioReal.Substring(0,10) -eq $resultEsfuerzo.fechaCierre.Substring(0,10)) {
                $indiceCambio = 1;
            } else {
                $indiceCambio = 0;
            }  
            $timeToMarket = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaInicioReal -fechaFin $resultEsfuerzo.fechaCierre;
            $timeToMarket = $timeToMarket.diasHabiles;
            $fechaCierreReal = $resultEsfuerzo.fechaCierre;
        } else {                
            $timeToMarket = 0;
        }

        $fechaQA = "";

        if("" -ne $resultEsfuerzo.fechaQA){      
            if ($fechaInicioReal.Substring(0,10) -eq $resultEsfuerzo.fechaQA.Substring(0,10)) {
                $indiceCambio = 1;
            } else {
                $indiceCambio = 0;
            }            
            $leadTime = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaInicioReal -fechaFin $resultEsfuerzo.fechaQA;
            $leadTime = $leadTime.diasHabiles;
            $fechaQA = $resultEsfuerzo.fechaQA;
        } elseif($issueEstado -eq "Closed" -or $issueEstado -eq "Delivered"){  
            $leadTime = $timeToMarket;  
            $fechaQA = $fechaCierreReal;
        }
        else { 
            $leadTime = 0;
        }

        #writeLog "fechaQA: $($fechaQA)"
        #writeLog "fechaCierre: $($fechaCierreReal)"
        
        if("" -ne $fechaQA){
            if($timeToMarket -ne 0){
                if($fechaQA -eq $fechaCierreReal){
                    $qaToClose = 0;
                } else {
                    if ($fechaQA.Substring(0,10) -eq $fechaCierreReal.Substring(0,10)) {
                        $indiceCambio = 1;
                    } else {
                        $indiceCambio = 0;
                    }    
                    $qaToClose = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaQA -fechaFin $fechaCierreReal;                    
                    $qaToClose = $qaToClose.diasHabiles;
                }
            } else {
                if($fechaQA -eq $fechaCierreReal){
                    $qaToClose = 0;
                } else {
                    $qaToClose = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaQA -fechaFin $hoy;                    
                    $qaToClose = $qaToClose.diasHabiles;
                }
            }  
        }

        #writeLog "fecha inicio: $($issueFecCreacionJR)"            
        #writeLog "leadTime: $($leadTime)"
        #writeLog "timeToMarket: $($timeToMarket)"
        #writeLog "qaToClose: $($qaToClose)"
                    
        $registro = "$($Entidad)#$($Proyecto)#$($Codigo)#$($Periodo)#$($Servicio)#$($TipoServicio)#"+
        "$($issueIdJira)#$($issueDescripcion)#$($issueLabel)#$($issueComponente)#$($issueEpica)#$($issuePrioridad)#"+
        "$($resultEsfuerzo.fechaPrimerCambio)#$($resultEsfuerzo.fechaUltimoCambio)#$($fechaInicioEsperada)#"+
        "$($fechaInicioReal)#$($fechaCierreEsperada)#$($fechaCierreReal)#$($fechaQA)#$($resultEsfuerzo.esfuerzoS1)#"+
        "$($resultEsfuerzo.esfuerzoS2)#$($resultEsfuerzo.esfuerzoS3)#$($resultEsfuerzo.esfuerzoS4)#$($resultEsfuerzo.esfuerzoS5)#"+
        "$($resultEsfuerzo.esfuerzoS5_1)#$($incidenciasQA)#$($diasFDS)#$($diasBloqueo)#$($diasHabiles)#$($diasVencimiento)#"+
        "$($issueEstado)#$($issueAssignee)#$($issueTalla)#$($issueModulo)#$($issueEtapa)#$($issueTipo)#$($issueTipificacion)#"+
        "$($leadTime)#$($timeToMarket)#$($qaToClose)$($newLine)";
        $registros = $registros + $registro;

        $worklogItems = $listaWorkLogs | ConvertFrom-Json;

        writeLog "Work logs: $($worklogItems.length)";
        for ($m=0; $m -lt $worklogItems.length; $m=$m+1) {
            $workLogItem = $worklogItems[$m];
            $registroWorkLog = "$($issueIdJira)#$($workLogItem.WorklogId)#$($workLogItem.Mes)#$($workLogItem.Servicio)#" + 
            "$($workLogItem.TimeSpend)#$($workLogItem.Autor)#$($workLogItem.Descripcion)#$($workLogItem.Comentario)$($newLine)";

            $registrosWorkLog = $registrosWorkLog + $registroWorkLog;
        }
        #endregion
        
        $animItem = setAnimation -animItem $animItem;
    }
    catch {
        reportError -section "Parceo de datos" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
        exit;
    }
}
$animItem = setAnimation -animItem $animItem;
Write-Host " Reccorrio incidencias.                                            ";
#endregion
#region *Genera archivo CSV
try {
    if (Test-Path -LiteralPath $fileResult -PathType Leaf) {
        Remove-Item $fileResult;
    }
    $registros >> $fileResult;
    write-host " Genera archivo CSV: $($fileResult)                                ";
    makCvsToXlsx -workPath $workPath -fileName $fileName -fileExt "csv" -delete $true;
} catch { 
    $CursorTop += 5;
    reportError -section "Generando archivo" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}

try {
    if (Test-Path -LiteralPath $fileResult2 -PathType Leaf) {
        Remove-Item $fileResult2;
    }
    $registrosWorkLog >> $fileResult2;
    write-host " Genera archivo CSV: $($fileResult2)";     
    $fileNameWorklog = $fileName + 'Worklog';                         
    makCvsToXlsx -workPath $workPath -fileName $fileNameWorklog -fileExt "csv" -delete $true;
} catch { 
    $CursorTop += 5;
    reportError -section "Generando archivo Worklog" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}
#endregion
#region * Genera XLSX
try {
    $idHoja = "Hoja1";
    $excelTelef = "$($workPath)$($fileName).xlsx";
    $csvNames = ReadExcelProceso -excelName $excelTelef -sheetName $idHoja;
    $csvNames.split(";");

    $idHoja = "Hoja1";
    $excelTelef = "$($workPath)$($fileName)Worklog.xlsx";
    $csvNames2 = ReadExcelProceso -excelName $excelTelef -sheetName $idHoja;
    $csvNames2.split(";");
    $animItem = setAnimation -animItem $animItem;
} catch {
    reportError -section "Genera XLSX local:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}
$animItem = setAnimation -animItem $animItem;
Write-Host " Genero XLSX.                                                      ";
#endregion
#region * Sábanda Global
try {
    $idHojaReales = "Reales";
    $idHojaWorklog = "Worklog";
    $excelGlobal = "$($workPathGlobal)BanOccidente-IncidenciasMantenimiento.xlsx";
    $excelGlobalObj = New-Object -ComObject Excel.Application;
    $excelGlobalObj.Visible = $false;
    $workbookGlobal = $excelGlobalObj.Workbooks.Open($excelGlobal);
    Start-Sleep -Seconds 10;
    $hojaReales = $workbookGlobal.Sheets.Item($idHojaReales);
    $hojaWorklog = $workbookGlobal.Sheets.Item($idHojaWorklog);
    $animItem = setAnimation -animItem $animItem;
} catch {
    reportError -section "Sabana Global:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}
$animItem = setAnimation -animItem $animItem;
Write-Host " Alista sabana general.                                            ";
#endregion
#region * Carga CSV a Excel Global
try {
    $hojaDatos = $hojaReales;
    $hojaNombre = $idHojaReales;
    $csvFile = "$($workPath)$($fileName)-Hoja1.csv";
    ProcesarHojaDatos -hojaData $hojaDatos -hojaName $hojaNombre -csvProceso $csvFile;
    $hojaDatos = $hojaIncidentes;
    $hojaNombre = $idHojaIncidentes;
} catch {
    reportError -section "Carga CSV:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}

try {
    $hojaDatos = $hojaWorklog;
    $hojaNombre = $idHojaWorklog;
    $csvFile = "$($workPath)$($fileName)Worklog-Hoja1.csv";
    ProcesarHojaWorklog -hojaData $hojaDatos -hojaName $hojaNombre -csvProceso $csvFile;
    $hojaDatos = $hojaIncidentes;
    $hojaNombre = $idHojaIncidentes;
} catch {
    reportError -section "Carga CSV worklog:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}
$animItem = setAnimation -animItem $animItem;
Write-Host " Cargo CVS a sabana Global.                                        ";
#endregion
#region * Cierra sábana global
try {
    $workbookGlobal.Save();
    $workbookGlobal.Close();
    $excelGlobalObj.Quit();

    [System.GC]::Collect();
    [System.GC]::WaitForPendingFinalizers();
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbookGlobal);
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excelGlobalObj);
    Remove-Variable -Name excelGlobalObj;
} catch {
    reportError -section "Cerrando Sabana Global:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}
$animItem = setAnimation -animItem $animItem;
Write-Host " Cerro sabana global.                                              ";
#endregion
#region * Actualiza Periodo
Write-Host "Actualizo periodo.                                                 ";
$periodoNew = '{ "fecha": "' + (Get-date).ToString("yyyy-MM-dd") + '" }';
if ($diasPeriodo -gt 0) {
    $fechaFin = getFinalDate -periodoFile $periodoFile -dias $diasPeriodo;
    $periodoNew = '{ "fecha": "' + $fechaFin.Substring(0,10) + '" }';
}

Set-Content -Path $periodoFile -Value $periodoNew;
$animItem = setAnimation -animItem $animItem;
#endregion
Write-Host "*** Finaliza procesamiento extraccion datos Jira"
