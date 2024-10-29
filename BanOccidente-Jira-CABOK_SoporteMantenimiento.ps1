#******************************************************************************
#* PowerShell que consulta historias y tareas registrados en Jira
#* genera detalle en archivos Excell que son asociados a Power BI (PBIX).
#* Generador online Authorization Token: https://www.debugbear.com/basic-auth-header-generator
#* ******************************************************************************
# DESA: powershell.exe -ExecutionPolicy Bypass -File "C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\PowerShells\BanOccidente-Jira-CABOK_SoporteMantenimiento.ps1" DESA/QA
# PROD: powershell.exe -ExecutionPolicy Bypass -File "C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\PowerShells\BanOccidente-Jira-CABOK_SoporteMantenimiento.ps1" PROD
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
        $workPathGlobal = 'C:\Users\gvelascb\NTT DATA EMEAL\EAS - CoE DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\';
	    #$psPath = 'C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\PowerShells\';
	    #$workPathGlobal = 'C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\'
    }
    'QA' { 
        $psPath = 'C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\PowerShells\';
        $workPath = 'C:\temp\BanOccidente\ANS\';
        $workPathGlobal = 'C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\';
    }
    'PROD' { 
        $psPath = 'C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\PowerShells\';
        $workPath = 'C:\temp\BanOccidente\ANS\';
        $workPathGlobal = 'C:\Users\ycruzgar\OneDrive - NTT DATA EMEAL\ANS\';
    }
    default {
        Write-Host " Debe ingresar el parámetro: -ambiente [DESA, QA, PROD]"
        exit;
    }
}
Import-Module (Resolve-Path($psPath + 'PSModules'));
$pages = 30;
$pageSize = 50;
$totPages = (50 * $pages) + 1;
$animItem = 0;
$CursorTop = [Console]::CursorTop;
$formatoFecha = "yyyy-MM-dd HH:mm:ss";
$OutputEncoding = [System.Text.Encoding]::UTF8;
#endregion
Write-Host "*** Inica procesamiento extraccion datos Jira proyecto Banco de Occidente: Soporte y Mantenimiento";
#region * Valores fijos
Write-Host " Carga valores fijos.                                              ";
$Entidad = "Banco de Occidente";
$Proyecto = "Leasing";
$Codigo = "EXT-000829-00009";
$Servicio = "Bolsa de Horas";
$TipoServicio = "Soporte y Mantenimiento";
$entregaPrevista = "";
$entregaReal = "";
$tipoRelacion = "";
$idRelacionado = "";
$descripcionRelacionado = "";
$fechaRelacionado = "";
$valorANS_NTTD = (5 * 9);
$valorANSBanco = (7 * 9);
$animItem = setAnimation -animItem $animItem;
#endregion 
#region * Periodo
Write-Host " Determina periodo.                                                ";
$periodoFile = $psPath + 'BanOccidente-Periodo-SoporteMantenimiento.json';
$jqlPeriodo = setPeriodo -periodoFile $periodoFile;
$animItem = setAnimation -animItem $animItem;
#endregion
#region * Datos Homologacion
$jsonHomologa = $psPath + 'BanOccidente-Homologa_Support_CombosFree.json';
$jsonOpciones = Get-Content -Raw -Path $jsonHomologa -Encoding UTF8 | ConvertFrom-Json;
Write-Host " Carga datos homologacion.                                         ";
#endregion
#region * Datos pruebas
$keyTest = "";
#$keyTest = "AND key = CABOK-17294"; $jqlPeriodo = "";
#endregion
#region * Datos consulta Jira
Write-Host " Define JQL.                                                       ";
$jqlQuery = "project = CABOK AND issuetype in (Support) $($jqlPeriodo) $($keyTest)";
#$jqlQuery = "project = CABOK AND issuetype in (Support) AND created > '2024-01-01' updated > '2024-09-18'";
  
$selectFields = 'id,key,summary,created,assignee,priority,status,resolution,aggregateprogress,customfield_24122,customfield_21900,customfield_24132,customfield_24133,customfield_24134,customfield_24135,customfield_24136,customfield_24137,customfield_24138,customfield_24139,customfield_24111,customfield_24121,customfield_24123';
#* customfield_24122: Fecha 2 / Escalado NTT
#* customfield_21900: Fecha entrega real
#* customfield_24123: Fecha cierre
#* customfield_24121: Fecha creacion SM
#* customfield_24132: Combo-1 - Tipo de soporte
#* customfield_24133: Combo-2 - Funcionalidad principal
#* customfield_24134: Combo-3 - Tipificacion del Cierre
#* customfield_24135: Combo-4 - Actualizacion en DB
#* customfield_24136: Combo-5 - Modulo
#* customfield_24137: Combo-6 - Indicador de Horario Extra
#* customfield_24138: Combo-7 - Aplicativo
#* customfield_24139: Combo-8 - Etapa
#* customfield_24111: # de Incidente de Banco
#* customfield_24121: Fecha de creación SM
$animItem = setAnimation -animItem $animItem;
#endregion 
#region * Variables 
$fileName = 'BanOccidente-SoporteMantenimiento';
$fileResult = $workPath + $fileName + '.csv';
$newLine = "`r`n";
$registros = "Entidad#Proyecto#Codigo#Periodo#Servicio#Tipo Servicio#Id Requerimiento#Descripcion#Prevista#Real#Tipo Relacion#Id Relacionado#Descripcion Relacionado#Fecha Relacionado#Criticidad#Inicial#Final#Esfuerzo#FyFDS#Bloqueado#Efectividad#Dias Habiles#Cumple ANS#Estado#Asignado#Tipo de soporte#Funcionalidad principal#Tipificacion del Cierre#Actualizacion en DB#Modulo#Indicador de Horario Extra#Aplicativo#Etapa#Escalado#Vencimiento#Fecha Creacion SM#Esfuerzo BOCC#Cumple ANS BOCC$($newLine)";
$issues = $null;
$animItem = setAnimation -animItem $animItem;
Write-Host " Carga variables.                                                  ";
#endregion
#region * Recupera incidencias Jira
Write-Host " Recupera incidencias.                                             ";
$issuesFileRead = $false;
$issuesFile = $psPath + 'BanOccidente-Issues-SoporteMantenimiento.json';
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
        writeLog "Key: $($issueIdJira)";
        $issuePrioridad = $issue.fields.priority.name;
        $issueDescripcion = $issue.fields.summary -replace "`t", "";
        $issueDescripcion = $issueDescripcion -replace "#", "";
        $issueDescripcion = $issueDescripcion -replace "`r", "";
        $issueFecCreacionJR = setValidDate -fecha ('' + $issue.fields.created);
        $issueFecEscaladoNTT = setValidDate -fecha ('' + $issue.fields.customfield_24122);
        $issueFechaCierre = setValidDate -fecha ('' + $issue.fields.customfield_24123);
        $issueFecEntrReal = setValidDate -fecha ('' + $issue.fields.customfield_21900);
        $issueFecCreadoSM = setValidDate -fecha ('' + $issue.fields.customfield_24121);
        $issueEfectividad = 1;
        $issueEstado = $issue.fields.status.name;
        $issueAssignee = $issue.fields.assignee.displayName;
        $issueTipoSoporte           = getOptionValue -datos $jsonOpciones -campo "customfield_24132" -id $issue.fields.customfield_24132;
        $issueFuncionalidad         = getOptionValue -datos $jsonOpciones -campo "customfield_24133" -id $issue.fields.customfield_24133;
        $issueTipificacionCierre    = getOptionValue -datos $jsonOpciones -campo "customfield_24134" -id $issue.fields.customfield_24134;
        $issueActualizacionDB       = getOptionValue -datos $jsonOpciones -campo "customfield_24135" -id $issue.fields.customfield_24135;
        $issueModulo                = getOptionValue -datos $jsonOpciones -campo "customfield_24136" -id $issue.fields.customfield_24136;
        $issueIndicadorHorarioExtra = getOptionValue -datos $jsonOpciones -campo "customfield_24137" -id $issue.fields.customfield_24137;
        $issueAplicativo            = getOptionValue -datos $jsonOpciones -campo "customfield_24138" -id $issue.fields.customfield_24138;
        $issueEtapa                 = getOptionValue -datos $jsonOpciones -campo "customfield_24139" -id $issue.fields.customfield_24139;
        $issueIdPeticionBanco       = $issue.fields.customfield_24111;
        #endregion
        #region *Tipo Incidencia
        if ($null -ne $issueIdPeticionBanco -and $issueIdPeticionBanco.Substring(0,2) -eq "RF") {
            $issueTipoSoporte = "Peticion";
        }
        #endregion
        #region * Ajuste error digitación
        if ($null -eq $issueFecEscaladoNTT -and $issueFecEscaladoNTT -ne "" -and $issueFecEscaladoNTT.Substring(0,4) -eq "1944") {
            $issueFecEscaladoNTT = "2024-" + $issueFecEscaladoNTT.Substring(5,14);            
        }
        #endregion
        if ($false -eq $issuesFileRead) {
            #region * Get Log Cambios:
            $issueQuery = $issueIdJira + '?expand=changelog';
            $issueResponse = makJiraIssue $issueQuery;
        } else {
            $issueFile = $psPath + 'Issues\' + $issueIdJira + '.json';
            $issueResponse = Get-Content -Raw -Path $issueFile | ConvertFrom-Json;            
        }

        $issueChLogHist = $issueResponse.changelog.histories;
        #endregion
        
        #region * Determina esfuerzo NTT
        $effortNTT = 0; 
        #$fechaPrimerCambio = $issueFecCreacionJR;
        #if ($issueFecEscaladoNTT -ne "" -and $issueFecEscaladoNTT -lt $issueFecCreacionJR) { 
        #    $fechaPrimerCambio = $issueFecEscaladoNTT;
        #}

        #$effortNTT = makCalEsfuerzoHoras -chLogHist $issueChLogHist -fecBase $fechaPrimerCambio;
        #writeLog "Esfuerzo NTT: $($effortNTT)";
        #endregion

        #region * Determina esfuerzo BAN/OCC
        $effortBanco = 0;
        #writeLog "Fecha primer cambio: $($issueFecCreadoSM)";
        if ("" -ne $issueFecCreadoSM) { 
            if ($issueFecEscaladoNTT -ne $issueFecCreadoSM) {
                if ($issueFecCreadoSM -ne "" -and $issueFecCreadoSM -lt $issueFecCreacionJR) { 
                    $fechaPrimerCambio = $issueFecCreadoSM; 
                }
                
                if("" -eq $fechaPrimerCambio -or $null -eq $fechaPrimerCambio) {
                    $fechaPrimerCambio = $issueFecCreacionJR; 
                }
                #writeLog "Fecha primer cambio: $($fechaPrimerCambio)";
                $effortBanco = makCalEsfuerzoHoras -chLogHist $issueChLogHist -fecBase $fechaPrimerCambio;
            } else {
                $effortBanco = $effortNTT;
            }
        }
        #writeLog "Esfuerzo Banco: $($effortBanco)";
        #endregion
        
        
        #region * Valida ANS
        $ans = 'Si';
        if ($effortNTT -gt $valorANS_NTTD) {
            $ans = "No";
        }
        $ansBanco = 'Si';
        if ($effortBanco -gt $valorANSBanco) {
            $ansBanco = 'No';
        }
        #endregion
        #region * Calcula fecha vencimiento
        $fechaVencimiento = $null;
        if ($null -ne $issueFecEscaladoNTT -and $issueFecEscaladoNTT -ne "") {
            $fechaBase = [DateTime]::ParseExact($issueFecEscaladoNTT, $formatoFecha, $null);
            $fechaVencimiento = addHorasFecha $fechaBase $valorANS_NTTD;
        }
        #endregion
        #region * Reporte: Carga registro
        $fecPeriodo = $issueFecEscaladoNTT;
        if ($fecPeriodo -eq "") {
            $fecPeriodo = $fechaPrimerCambio;
        }
        $Periodo = $fecPeriodo.Substring(5,2) + "/1/" + $fecPeriodo.Substring(0,4);
        if($issueFechaCierre -ne "") { 
            $fechaUltimoCambio = $issueFechaCierre; 
        } elseif ($issueFecEntrReal -ne "") { 
            $fechaUltimoCambio = $issueFecEntrReal; 
        }

        #writeLog "Id Requerimiento#Descripcion#Prevista#Real#Inicial#Final#Escalado#Vencimiento#Fecha Creacion SM";
        #writeLog "$($issueIdJira)#$($issueDescripcion)#$($entregaPrevista)#$($entregaReal)#$($fechaPrimerCambio)#$($fechaUltimoCambio)#$($issueFecEscaladoNTT)#$($fechaVencimiento)#$($issueFecCreadoSM)";
        $registro = "$($Entidad)#$($Proyecto)#$($Codigo)#$($Periodo)#$($Servicio)#$($TipoServicio)#$($issueIdJira)#$($issueDescripcion)#$($entregaPrevista)#$($entregaReal)#$($tipoRelacion)#$($idRelacionado)#$($descripcionRelacionado)#$($fechaRelacionado)#$($issuePrioridad)#$($fechaPrimerCambio)#$($fechaUltimoCambio)#$($effortNTT)#$($diasFDS)#$($diasBloqueo)#$($issueEfectividad)#$($diasHabiles)#$($ans)#$($issueEstado)#$($issueAssignee)#$($issueTipoSoporte)#$($issueFuncionalidad)#$($issueTipificacionCierre)#$($issueActualizacionDB)#$($issueModulo)#$($issueIndicadorHorarioExtra)#$($issueAplicativo)#$($issueEtapa)#$($issueFecEscaladoNTT)#$($fechaVencimiento)#$($issueFecCreadoSM)#$($effortBanco)#$($ansBanco)$($newLine)";
        $registros = $registros + $registro;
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
#endregion
#region * Genera XLSX
try {
    $idHoja = "Hoja1";
    $excelTelef = "$($workPath)$($fileName).xlsx";
    $csvNames = ReadExcelProceso -excelName $excelTelef -sheetName $idHoja;
    $csvNames.split(";");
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
    $excelGlobal = "$($workPathGlobal)BanOccidente-IndicadoresGestion.xlsx";
    $excelGlobalObj = New-Object -ComObject Excel.Application;
    $excelGlobalObj.Visible = $false;
    $workbookGlobal = $excelGlobalObj.Workbooks.Open($excelGlobal);
    Start-Sleep -Seconds 10;
    $hojaReales = $workbookGlobal.Sheets.Item($idHojaReales);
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
    reportError -section "Generando CSV:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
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
Set-Content -Path $periodoFile -Value $periodoNew;
$animItem = setAnimation -animItem $animItem;
#endregion
Write-Host "*** Finaliza procesamiento extraccion datos Jira"
