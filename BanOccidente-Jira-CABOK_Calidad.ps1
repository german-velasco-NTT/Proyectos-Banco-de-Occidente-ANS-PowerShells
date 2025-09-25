#******************************************************************************
#* PowerShell que consulta historias y tareas registrados en Jira
#* genera detalle en archivos Excell que son asociados a Power BI (PBIX).
#* Generador online Authorization Token: https://www.debugbear.com/basic-auth-header-generator
#* ******************************************************************************
# DESA: powershell.exe -ExecutionPolicy Bypass -File "C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\BanOccidente-Jira-CABOK_Calidad.ps1" DESA/QA
# PROD: powershell.exe -ExecutionPolicy Bypass -File "C:\Users\jcastisi\NTT DATA EMEAL\ITS&S DevSecOps - Documents\Proyectos\Banco de Occidente\ANS\PowerShells\BanOccidente-Jira-CABOK_Calidad.ps1" PROD
#region *Definiciones generales
param([string]$ambiente="NO-DEF");
switch ($ambiente) {
    'DESA' { 
        $psPath = 'C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\PowerShells\';
        $workPath = 'C:\temp\BanOccidente\ANS\';
        $workPathGlobal = 'C:\Users\jcastisi\OneDrive - everis\Proyectos\.BanOccidente\ANS\';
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
$formatoFecha = "yyyy-MM-dd HH:mm:ss";
$OutputEncoding = [System.Text.Encoding]::UTF8;
#endregion
Write-Host "*** Inica procesamiento extraccion datos Jira proyecto Banco de Occidente: Calidad";
#region * Valores fijos
Write-Host " Carga valores fijos.                                              ";
$Entidad = "Banco de Occidente";
$Proyecto = "Leasing";
$Codigo = "EXT-000829-00009";
$Servicio = "Bolsa de Horas";
$TipoServicio = "Construccion de Software";
$entregaPrevista = "";
$entregaReal = "";
$jornadaIni = 8;
$jornadaFin = 18;
$valorANS = 40;
$hoy = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss");
$animItem = setAnimation -animItem $animItem;
#endregion 
#region * Periodo
Write-Host " Determina Periodo                                                 ";
$periodoFile = $psPath + 'BanOccidente-Periodo-Calidad.json';
$jqlPeriodo = setPeriodo -periodoFile $periodoFile -dias 0;
$animItem = setAnimation -animItem $animItem;
#endregion
#region * Datos Homologacion
Write-Host " Carga datos homologacion.                                         ";
$jsonHomologa = $psPath + 'BanOccidente-Homologa_Defect_CombosFree.json';
$jsonOpciones = Get-Content -Raw -Path $jsonHomologa -Encoding UTF8 | ConvertFrom-Json;
$animItem = setAnimation -animItem $animItem;
#endregion
#region * Datos pruebas
$keyTest = "";
# $keyTest = " AND key IN (CABOK-13535)"; $jqlPeriodo = "";
#endregion
#region * Datos consulta Jira
Write-Host " Define JQL.                                                       ";
$jqlQuery = "project = CABOK AND issuetype in (Sub-Defect) AND 'Parent issue type' ~ Corrective $($jqlPeriodo) $($keyTest)";
$selectFields = 'id,key,summary,created,assignee,priority,status,resolution,created,parent,customfield_23200';
# customfield_23200: Localizada en
$animItem = setAnimation -animItem $animItem;
#endregion 
#region * Variables 
Write-Host " Carga variables.                                                  ";
$fileName = 'BanOccidente-Calidad';
$fileResult = $workPath + $fileName + '.csv';
$newLine = "`r`n";
$registros = "Entidad#Proyecto#Codigo#Periodo#Servicio#Tipo Servicio#Id Requerimiento#Descripcion#Prevista#Real#Tipo Relacion#Id Relacionado#Descripcion Relacionado#Fecha Relacionado#Criticidad#Inicial#Final#Esfuerzo#FyFDS#Bloqueado#Efectividad#Dias Habiles#Cumple ANS#Estado#Asignado#Tipo de soporte#Funcionalidad principal#Tipificacion del Cierre#Actualizacion en DB#Modulo#Indicador de Horario Extra#Aplicativo#Etapa#Escalado#Vencimiento$($newLine)";
$issues = $null;
$animItem = setAnimation -animItem $animItem;
#endregion
#region * Recupera incidencias Jira
Write-Host " Recupera incidencias.                                             ";
$issuesFileRead = $false;
$issuesFile = $psPath + 'BanOccidente-Issues-Calidad.json';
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
if ($false -eq $issuesFileRead) {
    for ($i=1; $i -le $totPages; $i=$i+$pageSize) {
        try {
            $response = makJiraQuery -query $jqlQuery -fields $selectFields;
            if ($response.issues.length -gt 0) {
                foreach($issue in $response.issues) {
                    $issues += @($issue);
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
Write-Host "Recorre issues: $($issues.Length)                                          ";
foreach ($issue in $issues) {
    try {
        #region *Incidencia: Datos
        writeLog "Key: $($issue.key)";
        $issueIdJira                = $issue.fields.parent.key;
        $issuePrioridad             = $issue.fields.priority.name;
        $issueDescripcion           = $issue.fields.parent.fields.summary -replace "`t", "";
        $issueDescripcion           = $issueDescripcion -replace "#", "";
        $issueDescripcion           = $issueDescripcion -replace "`r", "";
        $issueFecCreacionJR         = setValidDate -fecha ('' + $issue.fields.created);
        $issueFecEscaladoNTT        = $issueFecCreacionJR;
        $issueEfectividad           = 1;
        $issueEstado                = $issue.fields.status.name;
        $issueAssignee              = $issue.fields.assignee.displayName;
        $issueIdRelacionado         = $issue.key;
        $issueDescRelacionado       = $issue.fields.summary -replace "`t", "";
        $issueDescRelacionado       = $issueDescRelacionado -replace "#", "";
        $issueDescRelacionado       = $issueDescRelacionado -replace "`r", "";
        $issueTipoRelacion          = $issue.fields.customfield_23200.value;
        $issueFecRelacionado        = $issueFecCreacionJR;
        $issueTipoSoporte           = "";
        $issueFuncionalidad         = "";
        $issueTipificacionCierre    = "";
        $issueActualizacionDB       = "";
        $issueModulo                = "";
        $issueIndicadorHorarioExtra = "";
        $issueAplicativo            = "";
        $issueEtapa                 = "";
        #endregion
        if ($false -eq $issuesFileRead) {
            #region * Log Cambios:
            $issueQuery = $issueIdJira + '?expand=changelog';
            $issueResponse = makJiraIssue $issueQuery;
            $issueChLogHist = $issueResponse.changelog.histories;
            $fechaPrimerCambio = $issueFecCreacionJR;
            if ($issueFecCreacionJR -ne "" -and $issueFecCreacionJR -lt $fechaPrimerCambio) { 
                $fechaPrimerCambio = $issueFecCreacionJR; 
            }
            $fechaUltimoCambio = $issueFecCreacionJR;
            $listaCambios = '[';
            $cambio = "";
            $coma = "";
            if ($issueChLocgHist.length -gt 0) {
                for ($k=0; $k -lt $issueChLogHist.length; $k=$k+1) {
                    $fechaCambioEstado = setValidDate -fecha ('' + $issueChLogHist[$k].created);
                    $issuesChLngItems = $issueChLogHist[$k].items;
                    for ($n=0; $n -lt $issuesChLngItems.length; $n=$n+1) {
                        if ($issuesChLngItems[$n].field -eq 'status') {
                            $cambio = $coma + '{"fechaInicio":"'+ $fechaUltimoCambio +'","fechaFin":"'+ $fechaCambioEstado +'","estadoAnterior":"'+ $issuesChLngItems[$n].fromString +'","estado":"'+ $issuesChLngItems[$n].toString +'"}';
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
            $cambiosJson = $listaCambios | ConvertFrom-Json;
            #endregion
            #region *Calculo dias: Jornada 5x8 (40 horas)
            $diasHabiles = 0;
            $diasFDS = 0;
            $diasBloqueo = 0;
            $indiceCambio = 0;
            $intraDia = 1;
            $effort = 0;
            for ($m=0; $m -lt $cambiosJson.length; $m=$m+1) {
                $cambio = $cambiosJson[$m];
                $fechaUltimoCambio = $cambio.fechaFin;
                #* Contar Días
                $arrNumDias = contarDias -indiceCambio $indiceCambio -fechaInicio $cambio.fechaInicio -fechaFin $cambio.fechaFin;
                $diasFDS += $arrNumDias.diasNoHabiles;
                $esBloqueo = $false;
                if ($cambio.estado -eq "Open" -or $cambio.estado -eq "In Progress" -or $cambio.estado -eq "Closed" -or $cambio.estado -eq "Delivered") {
                    if ($cambio.estadoAnterior -eq "Blocked" -or $cambio.estadoAnterior -eq "Pending information" -or $cambio.estadoAnterior -eq "Free status 2") {
                        $diasBloqueo += $arrNumDias.diasHabiles - $intraDia;
                        $esBloqueo = $true;
                    } else {
                        $diasHabiles += $arrNumDias.diasHabiles - $intraDia;
                    }
                } else {
                    $diasHabiles += $arrNumDias.diasHabiles;
                }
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
                if (!$esBloqueo) {
                    if ($sameHour -eq $true) {
                        $effort += 0;
                    } else {
                        #* Horas jornada
                        $jornadaHoras = $jornadaFin - $jornadaIni;
                        #* Horario
                        $horaStart = [Int]$dateIni.toString("HH");
                        $horaEnded = [Int]$dateEnd.toString("HH");
                        if ($intraDia) {
                            #* Esfuerzo intra-dia
                            $effort += $horaEnded - $horaStart;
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
                            $effortDays = $arrNumDias.diasHabiles;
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

                            $effort += $effortDays + $horasIni + $horasFin;
                        }
                    }
                }
                $animItem = setAnimation -animItem $animItem;
            }
            #endregion
        }
        #region * Valida ANS
        $ans = 'Si';
        if($effort -gt $valorANS) {
            $ans = "No";
        }
        #endregion
        #region * Calcula fecha vencimiento
        $fechaVencimiento = $null;
        if ($null -ne $issueFecCreacionJR -and $issueFecCreacionJR -ne "") {
            $fechaBase = [DateTime]::ParseExact($issueFecCreacionJR, $formatoFecha, $null);
            $fechaVencimiento = addHorasFecha $fechaBase $valorANS;
        }
        #endregion
        #region * Reporte: Carga registro
        $fecPeriodo = $issueFecCreacionJR;
        if ($fecPeriodo -eq "") {
            $fecPeriodo = $fechaPrimerCambio;
        }
        $Periodo = $fecPeriodo.Substring(5,2) + "/1/" + $fecPeriodo.Substring(0,4);
        $registro = "$($Entidad)#$($Proyecto)#$($Codigo)#$($Periodo)#$($Servicio)#$($TipoServicio)#$($issueIdJira)#$($issueDescripcion)#$($entregaPrevista)#$($entregaReal)#$($issueTipoRelacion)#$($issueIdRelacionado)#$($issueDescRelacionado)#$($issueFecRelacionado)#$($issuePrioridad)#$($fechaPrimerCambio)#$($fechaUltimoCambio)#$($effort)#$($diasFDS)#$($diasBloqueo)#$($issueEfectividad)#$($diasHabiles)#$($ans)#$($issueEstado)#$($issueAssignee)#$($issueTipoSoporte)#$($issueFuncionalidad)#$($issueTipificacionCierre)#$($issueActualizacionDB)#$($issueModulo)#$($issueIndicadorHorarioExtra)#$($issueAplicativo)#$($issueEtapa)#$($issueFecEscaladoNTT)#$($fechaVencimiento)$($newLine)";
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
Write-Host " Genero XLSX.                                                      ";
try {
    $idHoja = "Hoja1";
    $excelTelef = "$($workPath)$($fileName).xlsx";
    $csvNames = ReadExcelProceso -excelName $excelTelef -sheetName $idHoja;
    $csvList = $csvNames.split(";");
    $animItem = setAnimation -animItem $animItem;
} catch {
    reportError -section "Genera XLSX local:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
    exit;
}
$animItem = setAnimation -animItem $animItem;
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
    $celdaId = 11;
    ProcesarHojaDatos -hojaData $hojaDatos -hojaName $hojaNombre -csvProceso $csvFile -celdaId $celdaId;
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