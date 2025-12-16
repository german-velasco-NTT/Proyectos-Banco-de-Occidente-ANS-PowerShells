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
$diasPeriodo = 0;
$jqlPeriodo = setPeriodo -periodoFile $periodoFile -dias $diasPeriodo;
$animItem = setAnimation -animItem $animItem;
#endregion
#region * Datos Homologacion
$jsonHomologa = $psPath + 'BanOccidente-Homologa_Support_CombosFree.json';
$jsonOpciones = Get-Content -Raw -Path $jsonHomologa -Encoding UTF8 | ConvertFrom-Json;
Write-Host " Carga datos homologacion.                                         ";
#endregion
#region * Datos pruebas
$keyTest = "";
#$keyTest = "AND key in (CABOK-119,CABOK-12621,CABOK-12911,CABOK-13039,CABOK-13040,CABOK-13041,CABOK-13042,CABOK-13043,CABOK-13044,CABOK-13045,CABOK-13046,CABOK-13047,CABOK-13048,CABOK-13061,CABOK-13214,CABOK-13215,CABOK-13216,CABOK-13219,CABOK-13373,CABOK-13536,CABOK-13543,CABOK-13589,CABOK-13590,CABOK-13591,CABOK-13592,CABOK-13593,CABOK-13594,CABOK-13596,CABOK-13597,CABOK-13598,CABOK-13600,CABOK-13601,CABOK-13603,CABOK-13604,CABOK-13605,CABOK-13606,CABOK-13607,CABOK-13608,CABOK-13609,CABOK-13610,CABOK-13611,CABOK-13612,CABOK-13613,CABOK-13614,CABOK-13615,CABOK-13616,CABOK-13634,CABOK-13671,CABOK-13694,CABOK-13840,CABOK-13841,CABOK-13842,CABOK-13844,CABOK-13845,CABOK-13846,CABOK-13882,CABOK-13900,CABOK-13921,CABOK-14072,CABOK-14165,CABOK-14322,CABOK-14328,CABOK-14333,CABOK-14515,CABOK-14516,CABOK-14630,CABOK-14655,CABOK-14656,CABOK-14657,CABOK-14658,CABOK-14813,CABOK-14816,CABOK-15156,CABOK-15360,CABOK-7433,CABOK-7434,CABOK-9532,CABOK-15895,CABOK-12901,CABOK-16103,CABOK-16492,CABOK-13780,CABOK-17990,CABOK-18165,CABOK-18273,CABOK-18267,CABOK-17817,CABOK-17736,CABOK-18464,CABOK-18771,CABOK-18769,CABOK-18723,CABOK-19387,CABOK-19369,CABOK-19334,CABOK-19329,CABOK-19321,CABOK-19319,CABOK-19314,CABOK-19310,CABOK-19340,CABOK-19336,CABOK-19331,CABOK-19323,CABOK-19308,CABOK-19698,CABOK-20053,CABOK-20049,CABOK-22108,CABOK-22799,CABOK-22849,CABOK-23796,CABOK-25960,CABOK-26078,CABOK-21873,CABOK-27765,CABOK-27737,CABOK-28426,CABOK-28479,CABOK-28477,CABOK-28543,CABOK-28531,CABOK-28514,CABOK-28510,CABOK-28502,CABOK-28489,CABOK-28481,CABOK-28582,CABOK-28578,CABOK-28572,CABOK-28566,CABOK-28562,CABOK-28560)"; $jqlPeriodo = "";
#endregion
#region * Datos consulta Jira
Write-Host " Define JQL.                                                       ";
$jqlQuery = "project = CABOK AND issuetype in (Support) $($jqlPeriodo) $($keyTest)";
#$jqlQuery = "project = CABOK AND issuetype in (Support) AND created > '2024-01-01' updated > '2024-09-18'";
  
$selectFields = 'id,key,summary,created,assignee,priority,status,resolution,subtasks,description,aggregateprogress,customfield_24122,customfield_21900,customfield_24132,
customfield_24133,customfield_24134,customfield_24135,customfield_24136,customfield_24137,customfield_24138,customfield_24139,customfield_24111,customfield_24121,
customfield_24123,customfield_24112,customfield_24114
';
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
#* customfield_24112: Usuario Banco
#* customfield_24114: Solución
$animItem = setAnimation -animItem $animItem;
#endregion 
#region * Variables 
$fileName = 'BanOccidente-SoporteMantenimiento';
$fileResult = $workPath + $fileName + '.csv';
$fileResult2 = $workPath + $fileName + 'Detail.csv';
$newLine = "`r`n";
#$registros = "Entidad#Proyecto#Codigo#Periodo#Servicio#Tipo Servicio#Id Requerimiento#Descripcion#Prevista#Real#Tipo Relacion#Id Relacionado#Descripcion Relacionado#"+
#"Fecha Relacionado#Criticidad#Inicial#Final#Esfuerzo#FyFDS#Bloqueado#Efectividad#Dias Habiles#Cumple ANS#Estado#Asignado#Tipo de soporte#Funcionalidad principal#"+
#"Tipificacion del Cierre#Actualizacion en DB#Modulo#Indicador de Horario Extra#Aplicativo#Etapa#Escalado#Vencimiento#Fecha Creacion SM#"+
#"Esfuerzo BOCC#Cumple ANS BOCC$($newLine)";

$registros = "Entidad#Proyecto#Codigo#Periodo#Servicio#Tipo Servicio#Id Requerimiento#Descripcion#Prevista#Real#Tipo Relacion#Id Relacionado#Descripcion Relacionado#"+
"Fecha Relacionado#Criticidad#Inicial#Final#FechaCierre#Esfuerzo#FyFDS#Bloqueado#Efectividad#Dias Habiles#Cumple ANS#Estado#Asignado#Tipo de soporte#Funcionalidad principal#"+
"Tipificacion del Cierre#Actualizacion en DB#Modulo#Indicador de Horario Extra#Aplicativo#Etapa#Escalado#Vencimiento#Fecha Creacion SM#EsfuerzoS1#EsfuerzoS2#EsfuerzoS3#"+
"EsfuerzoS4#EsfuerzoS5#Esfuerzo BOCC#LeadTime#TimeToMarket#Cumple ANS BOCC$($newLine)";

$registrosDetail = "Tipo de Incidencia#Clave#Resumen#Responsable#Prioridad#Resolucion#Creada#Campo Libre Combo 1#Campo Libre Combo 2#Campo Libre Combo 3#"+
"Campo Libre Combo 4#Campo Libre Combo 5#Campo Libre Combo 6#Campo Libre Combo 7#Campo Libre Combo 8#Campo Libre Combo 9#Campo Libre Combo 10#Campo Libre Texto 1#"+
"Campo Libre Texto 2#Descripcion#Solucion#Fecha de Cambio de Solicitud#Campo Libre Fecha 1#Campo Libre Fecha 2#Campo Libre Fecha 3#Tiempo de respuesta (horas)#"+
"1 - Tiempo General#1 - Tiempo general de Soporte Correctivo#10-  Tiempo de Estudio - En proceso SE#11 - Tiempo de en Proceso - Entregado SE#"+
"12- Tiempo de Entregado - Cerrado SC#2 - Tiempo Abierto - Asignado#2 - Tiempo Abierto - Asignado SC#3 - Tiempo Asignado - En estudio#3 - Tiempo Asignado - En estudio SC#"+
"4 - Tiempo En estudio - En proceso#5 - Tiempo En proceso - A entregado#6 - Tiempo Entregado - A cerrado#7 Tiempo general Evolutivo#7- Tiempo General Soporte Evolutivo#"+
"8- Tiempo Abierto - Asigando SE#9- Tiempo Asignado - Estudio SE#Accepted with pending comments#Acciones#Acciones de reparacion#Accion de mitigacion#Action#"+
"Actividad pendiente#Activo automatizacion#Clave padre$($newLine)";

$registrosWorkLog = "Id Requerimiento#WorklogId#Mes#Servicio#TimeSpend#Autor#Descripcion#Comentario$($newLine)";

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
        Write-Host "IDFuncionalidad: $($issue.fields.customfield_24133)                                        ";
        Write-Host "Funcionalidad: $($issueFuncionalidad)                                          ";
        $issueTipificacionCierre    = getOptionValue -datos $jsonOpciones -campo "customfield_24134" -id $issue.fields.customfield_24134;
        $issueActualizacionDB       = getOptionValue -datos $jsonOpciones -campo "customfield_24135" -id $issue.fields.customfield_24135;
        $issueModulo                = getOptionValue -datos $jsonOpciones -campo "customfield_24136" -id $issue.fields.customfield_24136;
        $issueIndicadorHorarioExtra = getOptionValue -datos $jsonOpciones -campo "customfield_24137" -id $issue.fields.customfield_24137;
        $issueAplicativo            = getOptionValue -datos $jsonOpciones -campo "customfield_24138" -id $issue.fields.customfield_24138;
        $issueEtapa                 = getOptionValue -datos $jsonOpciones -campo "customfield_24139" -id $issue.fields.customfield_24139;
        $issueIdPeticionBanco       = $issue.fields.customfield_24111 -replace '\r?\n', '';
        $issueUsuarioBanco          = $issue.fields.customfield_24112 -replace '\r?\n', '';
        $issueSolucion              = $issue.fields.customfield_24114 -replace "`t", "";
        $issueSolucion              = $issueSolucion -replace "#", "";
        $issueSolucion              = $issueSolucion -replace '\r?\n', ' ';
        $issueDescripcionDetallada  = $issue.fields.description -replace "`t", "";
        $issueDescripcionDetallada  = $issueDescripcionDetallada -replace "#", "";
        $issueDescripcionDetallada  = $issueDescripcionDetallada -replace '\r?\n', ' ';
        $issueResolucion            = $issue.fields.resolution.name;
        $issueSubtasks              = $issue.fields.subtasks;

        $listaWorkLogs = procesarSubTasksSoporte -issueSubtasks $issueSubtasks;

        #endregion
        #region *Tipo Incidencia
        if ($null -ne $issueIdPeticionBanco -and '' -ne $issueIdPeticionBanco) {
            if($issueIdPeticionBanco.Substring(0,2) -eq "RF") {
                $issueTipoSoporte = "Peticion";
            }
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
            #write-host $issueQuery
            $issueResponse = makJiraIssue $issueQuery;
        } else {
            $issueFile = $psPath + 'Issues\' + $issueIdJira + '.json';
            $issueResponse = Get-Content -Raw -Path $issueFile | ConvertFrom-Json;            
        }

        $issueChLogHist = $issueResponse.changelog.histories;
        #endregion
        
        #region * Determina esfuerzo NTT
        $effortNTT = '{}'; 
        $fechaPrimerCambio = $issueFecCreacionJR;
        if ($issueFecEscaladoNTT -ne "" -and $issueFecEscaladoNTT -lt $issueFecCreacionJR) { 
            $fechaPrimerCambio = $issueFecEscaladoNTT;
        }

        #$effortNTT = makCalEsfuerzoHoras -chLogHist $issueChLogHist -fecBase $fechaPrimerCambio;
        $effortNTT = makCalEsfuerzoHorasSoporteServicios -chLogHist $issueChLogHist -fecBase $fechaPrimerCambio;
        #writeLog "Esfuerzo NTT: $($effortNTT)";
        #endregion

        #region * Determina esfuerzo BAN/OCC
        $effortBanco = '{}';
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
                #$effortBanco = makCalEsfuerzoHoras -chLogHist $issueChLogHist -fecBase $fechaPrimerCambio;
                $effortBanco = makCalEsfuerzoHorasSoporteServicios -chLogHist $issueChLogHist -fecBase $fechaPrimerCambio;
            } else {
                $effortBanco = $effortNTT;
            }
        }
        #writeLog "Esfuerzo Banco: $($effortBanco)";
        #endregion
        
        
        #region * Valida ANS
        $ans = 'Si';
        $esfuerzoNTT = [Int]$effortNTT.esfuerzo;
        if ($esfuerzoNTT -gt $valorANS_NTTD) {
            $ans = "No";
        }
        $ansBanco = 'Si';
        $esfuerzoBanco = [Int]$effortBanco.esfuerzo;
        if ($esfuerzoBanco -gt $valorANSBanco) {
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

        $indiceCambio = 0;

        #se calcula el lead time y el time to market
        if("" -ne $issueFechaCierre){
            #writeLog "Fecha de cierre: $($issueFechaCierre)";
            if ($fechaPrimerCambio.Substring(0,10) -eq $issueFechaCierre.Substring(0,10)) {
                $indiceCambio = 1;
            } else {
                $indiceCambio = 0;
            }
            $leadTime = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaPrimerCambio -fechaFin $issueFechaCierre;
            $leadTime = $leadTime.diasHabiles;
            #writeLog "Lead time: $($leadTime)";
        } elseif ($issueEstado -eq "Closed") {
            #writeLog "Fecha de cierre2: $($effortBanco.fechaCierre)";
            if ($fechaPrimerCambio.Substring(0,10) -eq $effortBanco.fechaCierre.Substring(0,10)) {
                $indiceCambio = 1;
            } else {
                $indiceCambio = 0;
            }
            $leadTime = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaPrimerCambio -fechaFin $effortBanco.fechaCierre;
            $leadTime = $leadTime.diasHabiles;
            $issueFechaCierre = $effortBanco.fechaCierre;
            #writeLog "Lead time: $($leadTime)";
        } else {
            $leadTime = 0;         
        }

        if("" -ne $issueFecEntrReal){
            #writeLog "Fecha de cierre: $($issueFecEntrReal)";
            if ($fechaPrimerCambio.Substring(0,10) -eq $issueFecEntrReal.Substring(0,10)) {
                $indiceCambio = 1;
            } else {
                $indiceCambio = 0;
            }
            $timeToMarket = contarDias -indiceCambio $indiceCambio -fechaInicio $fechaPrimerCambio -fechaFin $issueFecEntrReal;
            $timeToMarket = $timeToMarket.diasHabiles;
            #writeLog "timeToMarket: $($timeToMarket)";
        } elseif ($issueEstado -eq "Closed") {
            $timeToMarket = $leadTime;
            $issueFecEntrReal = $effortBanco.fechaCierre;
        }else {
            $timeToMarket = 0;
        }

        #writeLog "$($issueIdJira)#$($issueDescripcion)#$($entregaPrevista)#$($entregaReal)#$($fechaPrimerCambio)#$($fechaUltimoCambio)#$($issueFecEscaladoNTT)#$($fechaVencimiento)#$($issueFecCreadoSM)";
        $registro = "$($Entidad)#$($Proyecto)#$($Codigo)#$($Periodo)#$($Servicio)#$($TipoServicio)#$($issueIdJira)#$($issueDescripcion)#"+
            "$($entregaPrevista)#$($issueFecEntrReal)#$($tipoRelacion)#$($idRelacionado)#$($descripcionRelacionado)#$($fechaRelacionado)#$($issuePrioridad)#"+
            "$($fechaPrimerCambio)#$($fechaUltimoCambio)#$($issueFechaCierre)#$($effortNTT.esfuerzo)#$($diasFDS)#$($effortNTT.bloqueo)#$($issueEfectividad)#$($diasHabiles)#"+
            "$($ans)#$($issueEstado)#$($issueAssignee)#$($issueTipoSoporte)#$($issueFuncionalidad)#$($issueTipificacionCierre)#$($issueActualizacionDB)#"+
            "$($issueModulo)#$($issueIndicadorHorarioExtra)#$($issueAplicativo)#$($issueEtapa)#$($issueFecEscaladoNTT)#$($fechaVencimiento)#$($issueFecCreadoSM)#"+
            "$($effortNTT.esfuerzoS1)#$($effortNTT.esfuerzoS2)#$($effortNTT.esfuerzoS3)#$($effortNTT.esfuerzoS4)#$($effortNTT.esfuerzoS5)#$($effortBanco.esfuerzo)#"+
            "$($leadTime)#$($timeToMarket)#$($ansBanco)$($newLine)";
        $registros = $registros + $registro;

        #Carga del detalle de las incidencias
        $detail = "Soporte#$($issueIdJira)#$($issueDescripcion)#$($issueAssignee)#$($issuePrioridad)#$($issueResolucion)#$($issueFecCreacionJR)#$($issueTipoSoporte)#"+
        "$($issueFuncionalidad)#$($issueTipificacionCierre)#$($issueActualizacionDB)#$($issueModulo)#$($issueIndicadorHorarioExtra)#$($issueAplicativo)#$($issueEtapa)#"+
        "NA#NA#$($issueIdPeticionBanco)#$($issueUsuarioBanco)#$($issueDescripcionDetallada)#$($issueSolucion)#01/01/1999#$($issueFecCreadoSM)#$($issueFecEscaladoNTT)#"+
        "$($issueFechaCierre)#0#0#0#0#0#0#0#0#0#0#0#0#0#0#0#0#0#########$($newLine)";

        $registrosDetail = $registrosDetail + $detail;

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
    $registrosDetail >> $fileResult2;
    write-host " Genera archivo CSV: $($fileResult2)";     
    $fileNameDetail = $fileName + 'Detail';                         
    makCvsToXlsx -workPath $workPath -fileName $fileNameDetail -fileExt "csv" -delete $true;
} catch { 
    $CursorTop += 5;
    reportError -section "Generando archivo Detalle" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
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
    $excelTelef = "$($workPath)$($fileName)Detail.xlsx";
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
    $idDetail = "Detalle";
    $excelGlobal = "$($workPathGlobal)BanOccidente-IndicadoresGestion.xlsx";
    $excelGlobalObj = New-Object -ComObject Excel.Application;
    $excelGlobalObj.Visible = $false;
    $workbookGlobal = $excelGlobalObj.Workbooks.Open($excelGlobal);
    Start-Sleep -Seconds 10;
    $hojaReales = $workbookGlobal.Sheets.Item($idHojaReales);
    $hojaDetail = $workbookGlobal.Sheets.Item($idDetail);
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

try {
    $hojaDatos = $hojaDetail;
    $hojaNombre = $idDetail;
    $csvFile = "$($workPath)$($fileName)Detail-Hoja1.csv";
    ProcesarHojaWorklog -hojaData $hojaDatos -hojaName $hojaNombre -csvProceso $csvFile;
    $hojaDatos = $hojaIncidentes;
    $hojaNombre = $idHojaIncidentes;
} catch {
    reportError -section "Carga CSV detalle:" -errorMsg $_ -errorTrace $_.ScriptStackTrace;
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
