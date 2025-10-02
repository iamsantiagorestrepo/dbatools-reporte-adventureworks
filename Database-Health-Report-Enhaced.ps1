<#
.SYNOPSIS
    Script mejorado para generar informe de salud de base de datos con HTML optimizado
.DESCRIPTION
    Este script genera un informe completo de salud de SQL Server con visualización mejorada
    que incluye información de instancia, índices, espacio en disco, consumo de recursos y backups
.NOTES
    Autor: Santiago Guevara
    Versión: 2.7 - Diseño profesional mejorado
#>

# --- CONFIGURACIÓN PRINCIPAL ---
$SqlInstance = "localhost"
$Database = "AdventureWorks2022"
$ReportPath = "C:\DBAToolsProyecto\Reports"
$Credential = $null

# --- Configuración inicial ---
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

# Importar módulo dbatools
try {
    Import-Module dbatools -ErrorAction Stop
    Write-Host "✅ Módulo dbatools importado correctamente" -ForegroundColor Green
}
catch {
    Write-Error "❌ No se pudo importar el módulo dbatools. Por favor instálalo primero."
    exit 1
}

$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$ReportFileName = "Enhanced_Report_${Database}_${Timestamp}.html"
$FullReportPath = Join-Path $ReportPath $ReportFileName

# --- ESTILOS CSS MEJORADOS CON DISEÑO PROFESIONAL ---
$EnhancedStyle = @"
<style>
    :root {
        --primary-color: #2c3e50;
        --secondary-color: #34495e;
        --accent-color: #3498db;
        --success-color: #27ae60;
        --warning-color: #f39c12;
        --danger-color: #e74c3c;
        --light-bg: #f8f9fa;
        --card-bg: #ffffff;
        --border-color: #e1e8ed;
    }

    body {
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        margin: 0;
        padding: 20px;
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: #2c3e50;
        line-height: 1.6;
    }
    .container {
        max-width: 1400px;
        margin: 0 auto;
        background: white;
        border-radius: 15px;
        box-shadow: 0 10px 30px rgba(0,0,0,0.2);
        overflow: hidden;
    }
    .header {
        background: linear-gradient(135deg, var(--primary-color) 0%, var(--secondary-color) 100%);
        color: white;
        padding: 35px;
        text-align: center;
        position: relative;
        overflow: hidden;
    }
    .header::before {
        content: '';
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        bottom: 0;
        background: url('data:image/svg+xml,<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" opacity="0.1"><circle cx="50" cy="50" r="2" fill="white"/></svg>') repeat;
    }
    .header h1 {
        margin: 0;
        font-size: 2.3em;
        font-weight: 300;
        position: relative;
    }
    .subtitle {
        font-size: 1.1em;
        opacity: 0.9;
        margin-top: 10px;
        font-weight: 300;
        position: relative;
    }
    .metadata {
        display: flex;
        justify-content: center;
        gap: 20px;
        margin-top: 25px;
        flex-wrap: wrap;
        position: relative;
    }
    .metadata-item {
        background: rgba(255,255,255,0.15);
        padding: 10px 18px;
        border-radius: 25px;
        font-size: 0.9em;
        backdrop-filter: blur(10px);
        border: 1px solid rgba(255,255,255,0.2);
    }
    .content {
        padding: 30px;
        background: var(--light-bg);
    }
    .section {
        margin-bottom: 35px;
        padding: 25px;
        background: var(--card-bg);
        border-radius: 12px;
        box-shadow: 0 4px 15px rgba(0,0,0,0.08);
        border-left: 5px solid var(--accent-color);
        transition: transform 0.3s ease, box-shadow 0.3s ease;
    }
    .section:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 20px rgba(0,0,0,0.12);
    }
    .section h2 {
        color: var(--primary-color);
        margin-top: 0;
        border-bottom: 2px solid var(--border-color);
        padding-bottom: 12px;
        font-size: 1.5em;
        font-weight: 600;
        display: flex;
        align-items: center;
        gap: 10px;
    }
    .section h2::before {
        font-size: 1.2em;
    }
    .stats-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(250px, 1fr));
        gap: 20px;
        margin: 30px 0;
    }
    .stat-card {
        padding: 25px;
        border-radius: 12px;
        text-align: center;
        background: var(--card-bg);
        box-shadow: 0 4px 15px rgba(0,0,0,0.1);
        transition: all 0.3s ease;
        position: relative;
        overflow: hidden;
    }
    .stat-card::before {
        content: '';
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        height: 4px;
        background: linear-gradient(90deg, var(--success-color), var(--warning-color), var(--danger-color));
    }
    .stat-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 8px 25px rgba(0,0,0,0.15);
    }
    .stat-label {
        font-size: 0.9em;
        color: #7f8c8d;
        margin-bottom: 10px;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    .stat-value {
        font-size: 2.5em;
        font-weight: bold;
        margin: 12px 0;
        color: var(--primary-color);
    }
    .status-normal { border-top: 4px solid var(--success-color); }
    .status-warning { border-top: 4px solid var(--warning-color); }
    .status-critical { border-top: 4px solid var(--danger-color); }
    .two-column {
        display: grid;
        grid-template-columns: 1fr 1fr;
        gap: 30px;
    }

    /* PANEL DE ANÁLISIS DE PARCHES MEJORADO */
    .patch-analysis-panel {
        background: linear-gradient(135deg, #fff 0%, #f8f9fa 100%);
        border-radius: 12px;
        padding: 25px;
        border: 1px solid var(--border-color);
        box-shadow: 0 4px 15px rgba(0,0,0,0.08);
    }

    .patch-status {
        display: flex;
        align-items: center;
        gap: 15px;
        margin-bottom: 20px;
        padding: 15px;
        border-radius: 10px;
        background: #fff;
        box-shadow: 0 2px 10px rgba(0,0,0,0.05);
    }

    .patch-status.critical {
        background: linear-gradient(135deg, #ffe6e6 0%, #ffcccc 100%);
        border-left: 4px solid var(--danger-color);
    }

    .patch-status.warning {
        background: linear-gradient(135deg, #fff3e6 0%, #ffe6cc 100%);
        border-left: 4px solid var(--warning-color);
    }

    .patch-status.success {
        background: linear-gradient(135deg, #e6ffe6 0%, #ccffcc 100%);
        border-left: 4px solid var(--success-color);
    }

    .patch-icon {
        font-size: 2em;
    }

    .patch-info {
        flex: 1;
    }

    .patch-title {
        font-size: 1.2em;
        font-weight: 600;
        margin-bottom: 5px;
        color: var(--primary-color);
    }

    .patch-details {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
        gap: 15px;
        margin-top: 20px;
    }

    .patch-detail-item {
        background: white;
        padding: 15px;
        border-radius: 8px;
        border-left: 4px solid var(--accent-color);
        box-shadow: 0 2px 8px rgba(0,0,0,0.05);
    }

    .patch-detail-label {
        font-size: 0.8em;
        color: #7f8c8d;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 5px;
    }

    .patch-detail-value {
        font-size: 1em;
        font-weight: 600;
        color: var(--primary-color);
    }

    /* TABLAS RESPONSIVE MEJORADAS */
    .table-container {
        overflow-x: auto;
        margin: 20px 0;
        border-radius: 10px;
        box-shadow: 0 4px 15px rgba(0,0,0,0.08);
        background: white;
    }
    table {
        width: 100%;
        border-collapse: collapse;
        background: white;
        min-width: 800px;
    }
    th {
        background: linear-gradient(135deg, var(--primary-color) 0%, var(--secondary-color) 100%);
        color: white;
        padding: 15px 12px;
        text-align: left;
        font-weight: 600;
        font-size: 0.9em;
        white-space: nowrap;
        position: relative;
    }
    th::after {
        content: '';
        position: absolute;
        bottom: 0;
        left: 0;
        right: 0;
        height: 2px;
        background: rgba(255,255,255,0.3);
    }
    td {
        padding: 12px 10px;
        border-bottom: 1px solid var(--border-color);
        font-size: 0.85em;
        word-wrap: break-word;
    }
    tr:hover {
        background-color: #f8f9fa;
    }

    /* Estilos específicos para columnas */
    .col-small { width: 80px; }
    .col-medium { width: 120px; }
    .col-large { width: 200px; min-width: 150px; }

    .alert-section {
        margin-bottom: 25px;
    }
    .alert-critical, .alert-high, .alert-medium {
        padding: 15px;
        margin: 10px 0;
        border-radius: 10px;
        display: flex;
        align-items: center;
        gap: 15px;
        box-shadow: 0 3px 10px rgba(0,0,0,0.1);
    }
    .alert-critical {
        background: linear-gradient(135deg, #ffe6e6 0%, #ffcccc 100%);
        border-left: 4px solid var(--danger-color);
    }
    .alert-high {
        background: linear-gradient(135deg, #fff3e6 0%, #ffe6cc 100%);
        border-left: 4px solid var(--warning-color);
    }
    .alert-medium {
        background: linear-gradient(135deg, #fff8e6 0%, #fff2cc 100%);
        border-left: 4px solid var(--warning-color);
    }
    .no-data {
        text-align: center;
        padding: 40px;
        color: #7f8c8d;
        font-style: italic;
        background: var(--light-bg);
        border-radius: 10px;
        border: 2px dashed var(--border-color);
    }
    .footer {
        text-align: center;
        padding: 25px;
        background: var(--secondary-color);
        color: white;
        margin-top: 40px;
        font-size: 0.9em;
    }

    /* Colores para prioridades */
    .priority-critical { background-color: #ffe6e6 !important; }
    .priority-warning { background-color: #fff3e6 !important; }
    .priority-normal { background-color: #f8fff8 !important; }

    /* Badges para estados */
    .badge {
        padding: 6px 12px;
        border-radius: 15px;
        font-size: 0.75em;
        font-weight: bold;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    .badge-critical { background: var(--danger-color); color: white; }
    .badge-warning { background: var(--warning-color); color: white; }
    .badge-normal { background: var(--success-color); color: white; }
    .badge-rebuild { background: var(--danger-color); color: white; }
    .badge-reorganize { background: var(--warning-color); color: white; }
    .badge-ok { background: var(--success-color); color: white; }

    @media (max-width: 768px) {
        .two-column {
            grid-template-columns: 1fr;
        }
        .stats-grid {
            grid-template-columns: 1fr;
        }
        .metadata {
            flex-direction: column;
            align-items: center;
            gap: 10px;
        }
        .content {
            padding: 20px;
        }
        .section {
            padding: 20px;
            margin-bottom: 25px;
        }
        .patch-details {
            grid-template-columns: 1fr;
        }
    }
</style>
"@

# --- 1. INFORMACIÓN DE INSTANCIA Y VERSIÓN DEL MOTOR ---
function Get-SQLInstanceEnhancedInfo {
    Write-Host "🔧 Obteniendo información de instancia y versión..." -ForegroundColor Cyan

    $query = @"
    SELECT
        @@VERSION AS VersionCompleta,
        SERVERPROPERTY('ProductVersion') AS ProductVersion,
        SERVERPROPERTY('ProductLevel') AS ProductLevel,
        SERVERPROPERTY('Edition') AS Edition,
        SERVERPROPERTY('EngineEdition') AS EngineEdition,
        SERVERPROPERTY('Collation') AS Collation,
        SERVERPROPERTY('IsClustered') AS IsClustered,
        SERVERPROPERTY('IsHadrEnabled') As IsHadrEnabled,
        SERVERPROPERTY('MachineName') AS MachineName,
        SERVERPROPERTY('InstanceName') AS InstanceName,
        SERVERPROPERTY('IsIntegratedSecurityOnly') AS IsIntegratedSecurityOnly,
        SERVERPROPERTY('ServerName') AS ServerName,
        SERVERPROPERTY('BuildClrVersion') AS BuildClrVersion,
        SERVERPROPERTY('IsFullTextInstalled') AS IsFullTextInstalled
"@

    try {
        $instanceInfo = Invoke-DbaQuery -SqlInstance $SqlInstance -Database "master" -Query $query -ErrorAction Stop

        # Análisis de parches MEJORADO con información de última versión
        $currentVersion = $instanceInfo.ProductVersion
        $latestVersionInfo = Get-LatestSQLServerVersion -CurrentVersion $currentVersion

        $patchAnalysis = [PSCustomObject]@{
            VersionActual        = $currentVersion
            NivelProducto        = $instanceInfo.ProductLevel
            EstaParcheado        = ($instanceInfo.ProductLevel -ne "RTM")
            EstadoParches        = if ($instanceInfo.ProductLevel -eq "RTM") { "⚠️ NECESITA PARCHES" } else { "✅ PARCHEADO" }
            UltimaVersion        = $latestVersionInfo.LatestVersion
            RecomendacionParches = if ($instanceInfo.ProductLevel -eq "RTM") { "Actualizar a $($latestVersionInfo.LatestVersion)" } else { "Al día" }
            EnlaceVerificacion   = $latestVersionInfo.UpdateLink
            UltimaVerificacion   = (Get-Date).ToString("yyyy-MM-dd HH:mm")
        }

        return @{
            InstanceInfo  = $instanceInfo
            PatchAnalysis = $patchAnalysis
        }
    }
    catch {
        Write-Warning "⚠️ Error obteniendo información de instancia: $($_.Exception.Message)"
        return $null
    }
}

# Función auxiliar para obtener información de última versión (simulada)
function Get-LatestSQLServerVersion {
    param($CurrentVersion)

    # En un entorno real, aquí consultarías una API o base de datos de versiones
    # Por ahora simulamos con datos estáticos basados en la versión actual
    $versionMap = @{
        "16.0.1000.6" = @{ LatestVersion = "16.0.1105.1"; UpdateLink = "https://support.microsoft.com/kb/5014356" }
        "16.0.1105.1" = @{ LatestVersion = "16.0.1105.1"; UpdateLink = "https://support.microsoft.com/kb/5014356" }
        "16.0.1145.1" = @{ LatestVersion = "16.0.1145.1"; UpdateLink = "https://support.microsoft.com/kb/5014356" }
        "16.0.1165.1" = @{ LatestVersion = "16.0.1165.1"; UpdateLink = "https://support.microsoft.com/kb/5014356" }
    }

    if ($versionMap.ContainsKey($CurrentVersion)) {
        return $versionMap[$CurrentVersion]
    }
    else {
        # Versión genérica para SQL Server 2022
        return @{
            LatestVersion = "16.0.1165.1"
            UpdateLink    = "https://support.microsoft.com/en-us/topic/kb5014356-cumulative-update-15-for-sql-server-2022-5c0c6c44-6e74-48ce-9a6a-61c936804ca0"
        }
    }
}

# --- FUNCIÓN MEJORADA PARA MOSTRAR ANÁLISIS DE PARCHES ---
function Get-PatchAnalysisHTML {
    param($PatchAnalysis)

    if (-not $PatchAnalysis) {
        return '<div class="no-data">No se pudo analizar información de parches</div>'
    }

    $statusClass = if ($PatchAnalysis.EstaParcheado) { "success" } else { "critical" }
    $statusIcon = if ($PatchAnalysis.EstaParcheado) { "✅" } else { "⚠️" }
    $statusTitle = if ($PatchAnalysis.EstaParcheado) { "Sistema Actualizado" } else { "Actualización Requerida" }

    $html = @"
    <div class="patch-analysis-panel">
        <div class="patch-status $statusClass">
            <div class="patch-icon">$statusIcon</div>
            <div class="patch-info">
                <div class="patch-title">$statusTitle</div>
                <div><strong>Estado:</strong> $($PatchAnalysis.EstadoParches)</div>
            </div>
        </div>

        <div class="patch-details">
            <div class="patch-detail-item">
                <div class="patch-detail-label">Versión Actual</div>
                <div class="patch-detail-value">$($PatchAnalysis.VersionActual)</div>
            </div>
            <div class="patch-detail-item">
                <div class="patch-detail-label">Nivel de Producto</div>
                <div class="patch-detail-value">$($PatchAnalysis.NivelProducto)</div>
            </div>
            <div class="patch-detail-item">
                <div class="patch-detail-label">Última Versión</div>
                <div class="patch-detail-value">$($PatchAnalysis.UltimaVersion)</div>
            </div>
            <div class="patch-detail-item">
                <div class="patch-detail-label">Recomendación</div>
                <div class="patch-detail-value">$($PatchAnalysis.RecomendacionParches)</div>
            </div>
        </div>

        $(if (-not $PatchAnalysis.EstaParcheado) {
            "<div style='margin-top: 20px; padding: 15px; background: #fff3e6; border-radius: 8px; border-left: 4px solid #f39c12;'>
                <strong>🚨 Acción Requerida:</strong> Se recomienda aplicar los parches de seguridad más recientes.
                <br><small><strong>Enlace:</strong> <a href='$($PatchAnalysis.EnlaceVerificacion)' target='_blank'>$($PatchAnalysis.EnlaceVerificacion)</a></small>
            </div>"
        })

        <div style='margin-top: 15px; font-size: 0.8em; color: #7f8c8d; text-align: right;'>
            Última verificación: $($PatchAnalysis.UltimaVerificacion)
        </div>
    </div>
"@
    return $html
}

# --- 2. ESTADÍSTICAS Y MANTENIMIENTO DE ÍNDICES ---
function Get-EnhancedIndexMaintenance {
    Write-Host "📊 Analizando estadísticas y mantenimiento de índices..." -ForegroundColor Cyan

    $query = @"
    SELECT
        SCHEMA_NAME(t.schema_id) AS Esquema,
        t.name AS Tabla,
        i.name AS NombreIndice,
        i.type_desc AS TipoIndice,
        ips.avg_fragmentation_in_percent AS FragmentacionPorcentaje,
        ips.page_count AS Paginas,
        CASE
            WHEN ips.avg_fragmentation_in_percent BETWEEN 10 AND 30 THEN 'REORGANIZE'
            WHEN ips.avg_fragmentation_in_percent > 30 THEN 'REBUILD'
            ELSE 'NO APLICA'
        END AS RecomendacionMantenimiento,
        CASE
            WHEN ips.avg_fragmentation_in_percent BETWEEN 10 AND 30 THEN 'warning'
            WHEN ips.avg_fragmentation_in_percent > 30 THEN 'critical'
            ELSE 'normal'
        END AS NivelPrioridad
    FROM sys.tables t
    INNER JOIN sys.indexes i ON t.object_id = i.object_id
    INNER JOIN sys.dm_db_index_physical_stats(DB_ID(), NULL, NULL, NULL, 'LIMITED') ips
        ON t.object_id = ips.object_id AND i.index_id = ips.index_id
    WHERE t.is_ms_shipped = 0
        AND i.index_id > 0
        AND ips.avg_fragmentation_in_percent IS NOT NULL
    ORDER BY FragmentacionPorcentaje DESC
"@

    try {
        $indexData = Invoke-DbaQuery -SqlInstance $SqlInstance -Database $Database -Query $query -ErrorAction Stop

        # Procesar datos para mejor visualización
        $processedData = @()
        foreach ($index in $indexData) {
            $statusColor = switch ($index.NivelPrioridad) {
                "critical" { "priority-critical" }
                "warning" { "priority-warning" }
                default { "priority-normal" }
            }

            $badgeClass = switch ($index.RecomendacionMantenimiento) {
                "REBUILD" { "badge-rebuild" }
                "REORGANIZE" { "badge-reorganize" }
                default { "badge-ok" }
            }

            $processedData += [PSCustomObject]@{
                Esquema                    = $index.Esquema
                Tabla                      = $index.Tabla
                NombreIndice               = $index.NombreIndice
                TipoIndice                 = $index.TipoIndice
                FragmentacionPorcentaje    = [math]::Round($index.FragmentacionPorcentaje, 2)
                Paginas                    = $index.Paginas
                RecomendacionMantenimiento = "<span class='badge $badgeClass'>$($index.RecomendacionMantenimiento)</span>"
                NivelPrioridad             = $index.NivelPrioridad
                StatusColor                = $statusColor
            }
        }

        return $processedData
    }
    catch {
        Write-Warning "⚠️ Error obteniendo estadísticas de índices: $($_.Exception.Message)"
        return $null
    }
}

# --- 3. ESPACIO EN DISCO Y PARTICIONES ---
function Get-DiskSpaceEnhanced {
    Write-Host "💾 Analizando espacio en disco..." -ForegroundColor Cyan

    try {
        # Obtener información de archivos de base de datos
        $query = @"
        SELECT
            name AS NombreArchivo,
            type_desc AS Tipo,
            physical_name AS RutaFisica,
            CAST(size * 8.0 / 1024 AS DECIMAL(10,2)) AS TamañoMB,
            CAST(FILEPROPERTY(name, 'SpaceUsed') * 8.0 / 1024 AS DECIMAL(10,2)) AS EspacioUsadoMB,
            CAST((size - FILEPROPERTY(name, 'SpaceUsed')) * 8.0 / 1024 AS DECIMAL(10,2)) AS EspacioLibreMB,
            CAST((FILEPROPERTY(name, 'SpaceUsed') * 100.0 / size) AS DECIMAL(5,2)) AS PorcentajeUsado
        FROM sys.database_files
        ORDER BY type_desc, name
"@

        $dbFiles = Invoke-DbaQuery -SqlInstance $SqlInstance -Database $Database -Query $query -ErrorAction Stop

        $diskReport = @()
        foreach ($file in $dbFiles) {
            $estado = if ($file.PorcentajeUsado -gt 90) { "🔴 CRÍTICO" }
            elseif ($file.PorcentajeUsado -gt 80) { "🟡 ALERTA" }
            else { "🟢 NORMAL" }

            $recomendacion = if ($file.PorcentajeUsado -gt 90) { "Expandir archivo inmediatamente" }
            elseif ($file.PorcentajeUsado -gt 80) { "Monitorear crecimiento" }
            else { "Espacio adecuado" }

            $diskReport += [PSCustomObject]@{
                NombreArchivo   = $file.NombreArchivo
                Tipo            = $file.Tipo
                RutaFisica      = $file.RutaFisica
                TamañoMB        = $file.TamañoMB
                EspacioUsadoMB  = $file.EspacioUsadoMB
                EspacioLibreMB  = $file.EspacioLibreMB
                PorcentajeUsado = $file.PorcentajeUsado
                Estado          = $estado
                Recomendacion   = $recomendacion
            }
        }

        return $diskReport
    }
    catch {
        Write-Warning "⚠️ Error obteniendo información de espacio en disco: $($_.Exception.Message)"
        return $null
    }
}

# --- 4. CONSUMO DE RECURSOS ---
function Get-ResourceConsumptionEnhanced {
    Write-Host "🧠 Analizando consumo de recursos..." -ForegroundColor Cyan

    # Consultas más costosas a nivel de CPU
    $cpuQueries = @"
    SELECT TOP 10
        qs.total_worker_time/1000000.0 AS TotalCPUSegundos,
        qs.execution_count AS NumeroEjecuciones,
        (qs.total_worker_time/1000000.0)/qs.execution_count AS CPUPromedioSegundos,
        qs.max_worker_time/1000000.0 AS MaxCPUSegundos,
        qs.last_execution_time AS UltimaEjecucion,
        SUBSTRING(qt.text, (qs.statement_start_offset/2)+1,
            ((CASE qs.statement_end_offset
                WHEN -1 THEN DATALENGTH(qt.text)
                ELSE qs.statement_end_offset
            END - qs.statement_start_offset)/2) + 1) AS ConsultaSQL
    FROM sys.dm_exec_query_stats qs
    CROSS APPLY sys.dm_exec_sql_text(qs.sql_handle) qt
    ORDER BY TotalCPUSegundos DESC
"@

    # Estadísticas de memoria
    $memoryUsage = @"
    SELECT
        (SELECT CAST(COUNT(*) * 8/1024.0 AS DECIMAL(10,2))
         FROM sys.dm_os_buffer_descriptors
         WHERE database_id = DB_ID()) AS MemoriaUsadaMB,
        (SELECT CAST(SUM(size) * 8/1024.0 AS DECIMAL(10,2))
         FROM sys.master_files
         WHERE database_id = DB_ID() AND type = 0) AS TamañoDataMB
"@

    try {
        $topQueries = Invoke-DbaQuery -SqlInstance $SqlInstance -Database $Database -Query $cpuQueries -ErrorAction SilentlyContinue
        $memoryStats = Invoke-DbaQuery -SqlInstance $SqlInstance -Database $Database -Query $memoryUsage -ErrorAction SilentlyContinue

        # Procesar consultas para mejor visualización
        $processedQueries = @()
        foreach ($query in $topQueries) {
            $queryText = $query.ConsultaSQL
            if ($queryText.Length -gt 100) {
                $queryText = $queryText.Substring(0, 100) + "..."
            }

            $processedQueries += [PSCustomObject]@{
                TotalCPUSegundos    = [math]::Round($query.TotalCPUSegundos, 2)
                NumeroEjecuciones   = $query.NumeroEjecuciones
                CPUPromedioSegundos = [math]::Round($query.CPUPromedioSegundos, 4)
                UltimaEjecucion     = $query.UltimaEjecucion
                ConsultaSQL         = $queryText
                ConsultaCompleta    = $query.ConsultaSQL
            }
        }

        return @{
            TopCPUQueries = $processedQueries
            MemoryStats   = $memoryStats
        }
    }
    catch {
        Write-Warning "⚠️ Error obteniendo consumo de recursos: $($_.Exception.Message)"
        return @{
            TopCPUQueries = $null
            MemoryStats   = $null
        }
    }
}

# --- 5. HISTORIAL DE BACKUPS ---
function Get-BackupHistoryEnhanced {
    Write-Host "💾 Analizando historial de backups..." -ForegroundColor Cyan

    $query = @"
    SELECT TOP 10
        bs.database_name AS BaseDatos,
        CASE bs.type
            WHEN 'D' THEN 'Full'
            WHEN 'I' THEN 'Diferencial'
            WHEN 'L' THEN 'Log'
            ELSE bs.type END AS TipoBackup,
        bs.backup_start_date AS FechaInicio,
        bs.backup_finish_date AS FechaFin,
        DATEDIFF(MINUTE, bs.backup_start_date, bs.backup_finish_date) AS DuracionMinutos,
        CAST(bs.backup_size/1024/1024 AS DECIMAL(10,2)) AS TamañoMB,
        CAST(bs.compressed_backup_size/1024/1024 AS DECIMAL(10,2)) AS TamañoComprimidoMB,
        bmf.physical_device_name AS ArchivoBackup,
        CASE
            WHEN DATEDIFF(HOUR, bs.backup_finish_date, GETDATE()) > 24 THEN '🔴 ATRASADO'
            WHEN DATEDIFF(HOUR, bs.backup_finish_date, GETDATE()) > 12 THEN '🟡 ALERTA'
            ELSE '🟢 ACTUAL'
        END AS Estado,
        CASE
            WHEN DATEDIFF(HOUR, bs.backup_finish_date, GETDATE()) > 24 THEN 'Backup atrasado'
            WHEN DATEDIFF(HOUR, bs.backup_finish_date, GETDATE()) > 12 THEN 'Backup próximo a vencer'
            ELSE 'Backup al día'
        END AS Recomendacion
    FROM msdb.dbo.backupset bs
    INNER JOIN msdb.dbo.backupmediafamily bmf ON bs.media_set_id = bmf.media_set_id
    WHERE bs.database_name = '$Database'
      AND bs.backup_start_date > DATEADD(DAY, -30, GETDATE())
    ORDER BY bs.backup_start_date DESC
"@

    try {
        $backupData = Invoke-DbaQuery -SqlInstance $SqlInstance -Database "msdb" -Query $query -ErrorAction SilentlyContinue

        if ($backupData -and $backupData.Count -gt 0) {
            return $backupData
        }
        else {
            Write-Host "ℹ️ No se encontraron backups recientes para la base de datos $Database" -ForegroundColor Yellow
            return $null
        }
    }
    catch {
        Write-Warning "⚠️ Error obteniendo historial de backups: $($_.Exception.Message)"
        return $null
    }
}


# --- FUNCIÓN NUEVA: OBTENER INFORMACIÓN DE ARCHIVOS CRÍTICOS ---
function Get-CriticalFilesSummary {
    param($DiskInfo)

    if (-not $DiskInfo -or $DiskInfo.Count -eq 0) {
        return @{
            CriticalCount = 0
            WarningCount  = 0
            CriticalFiles = @()
            WarningFiles  = @()
        }
    }

    $criticalFiles = $DiskInfo | Where-Object { $_.Estado -eq "🔴 CRÍTICO" }
    $warningFiles = $DiskInfo | Where-Object { $_.Estado -eq "🟡 ALERTA" }

    return @{
        CriticalCount = $criticalFiles.Count
        WarningCount  = $warningFiles.Count
        CriticalFiles = $criticalFiles
        WarningFiles  = $warningFiles
    }
}

# --- FUNCIÓN PARA MOSTRAR RESUMEN DE ARCHIVOS EN LAS TARJETAS ESTADÍSTICAS ---
function Get-FilesSummaryForStats {
    param($CriticalFilesInfo)

    if ($CriticalFilesInfo.CriticalCount -gt 0) {
        return ">90% uso de espacio"
    }
    elseif ($CriticalFilesInfo.WarningCount -gt 0) {
        return "80-90% uso de espacio"
    }
    else {
        return "Espacio adecuado"
    }
}

# --- FUNCIONES AUXILIARES PARA TABLAS HTML MEJORADAS ---
function ConvertTo-HtmlTable {
    param($Data, $TableClass = "default-table")

    if (-not $Data -or $Data.Count -eq 0) {
        return '<div class="no-data">No hay datos disponibles</div>'
    }

    $html = "<div class='table-container'><table class='$TableClass'><thead><tr>"

    # Encabezados
    $firstRow = $Data | Select-Object -First 1
    $firstRow.PSObject.Properties | ForEach-Object {
        $html += "<th>$($_.Name)</th>"
    }
    $html += "</tr></thead><tbody>"

    # Filas
    foreach ($row in $Data) {
        $html += "<tr>"
        $row.PSObject.Properties | ForEach-Object {
            $html += "<td>$($_.Value)</td>"
        }
        $html += "</tr>"
    }

    $html += "</tbody></table></div>"
    return $html
}

function Get-InstanceTableHTML {
    param($InstanceData)

    $html = "<div class='table-container'><table class='instance-table'><tbody>"

    $InstanceData.PSObject.Properties | ForEach-Object {
        if ($_.Name -notin @("RowError", "RowState", "Table", "HasErrors", "ItemArray")) {
            $html += "<tr><td><strong>$($_.Name)</strong></td><td>$($_.Value)</td></tr>"
        }
    }

    $html += "</tbody></table></div>"
    return $html
}

function Get-IndexTableHTML {
    param($IndexData)

    if (-not $IndexData -or $IndexData.Count -eq 0) {
        return '<div class="no-data">No se encontraron datos de índices</div>'
    }

    $html = "<div class='table-container'><table class='index-table'><thead><tr>
        <th class='col-small'>Esquema</th>
        <th class='col-xlarge'>Tabla</th>
        <th class='col-xxlarge'>Índice</th>
        <th class='col-medium'>Tipo</th>
        <th class='col-xsmall'>Frag %</th>
        <th class='col-xsmall'>Páginas</th>
        <th class='col-medium'>Acción</th>
    </tr></thead><tbody>"

    foreach ($index in $IndexData) {
        # Acortar nombres largos pero mantener tooltip con nombre completo
        $tablaDisplay = if ($index.Tabla.Length -gt 25) {
            $index.Tabla.Substring(0, 22) + "..."
        }
        else {
            $index.Tabla
        }

        $indiceDisplay = if ($index.NombreIndice.Length -gt 30) {
            $index.NombreIndice.Substring(0, 27) + "..."
        }
        else {
            $index.NombreIndice
        }

        $html += "<tr class='$($index.StatusColor)'>
            <td>$($index.Esquema)</td>
            <td title='$($index.Tabla)'>$tablaDisplay</td>
            <td title='$($index.NombreIndice)'>$indiceDisplay</td>
            <td>$($index.TipoIndice)</td>
            <td style='text-align: center;'><strong>$($index.FragmentacionPorcentaje)%</strong></td>
            <td style='text-align: center;'>$($index.Paginas)</td>
            <td style='text-align: center;'>$($index.RecomendacionMantenimiento)</td>
        </tr>"
    }

    $html += "</tbody></table></div>"
    return $html
}

function Get-DiskTableHTML {
    param($DiskData)

    if (-not $DiskData -or $DiskData.Count -eq 0) {
        return '<div class="no-data">No se encontraron datos de archivos</div>'
    }

    $html = "<div class='table-container'><table class='disk-table'><thead><tr>
        <th class='col-large'>Archivo</th>
        <th class='col-small'>Tipo</th>
        <th class='col-small'>Tamaño (MB)</th>
        <th class='col-small'>Usado (MB)</th>
        <th class='col-small'>Libre (MB)</th>
        <th class='col-small'>% Usado</th>
        <th class='col-small'>Estado</th>
    </tr></thead><tbody>"

    foreach ($disk in $DiskData) {
        $statusClass = switch ($disk.Estado) {
            "🔴 CRÍTICO" { "priority-critical" }
            "🟡 ALERTA" { "priority-warning" }
            default { "priority-normal" }
        }

        $html += "<tr class='$statusClass'>
            <td>$($disk.NombreArchivo)</td>
            <td>$($disk.Tipo)</td>
            <td style='text-align: right;'>$([math]::Round($disk.TamañoMB, 1))</td>
            <td style='text-align: right;'>$([math]::Round($disk.EspacioUsadoMB, 1))</td>
            <td style='text-align: right;'>$([math]::Round($disk.EspacioLibreMB, 1))</td>
            <td style='text-align: center;'><strong>$($disk.PorcentajeUsado)%</strong></td>
            <td style='text-align: center;'>$($disk.Estado)</td>
        </tr>"
    }

    $html += "</tbody></table></div>"
    return $html
}

function Get-QueriesTableHTML {
    param($QueriesData)

    if (-not $QueriesData -or $QueriesData.Count -eq 0) {
        return '<div class="no-data">No se encontraron consultas costosas</div>'
    }

    $html = "<div class='table-container'><table class='queries-table'><thead><tr>
        <th class='col-small'>CPU Total (s)</th>
        <th class='col-small'>Ejecuciones</th>
        <th class='col-small'>CPU Promedio (s)</th>
        <th class='col-medium'>Última Ejecución</th>
        <th class='col-large'>Consulta SQL</th>
    </tr></thead><tbody>"

    foreach ($query in $QueriesData) {
        $html += "<tr>
            <td style='text-align: right;'><strong>$($query.TotalCPUSegundos)</strong></td>
            <td style='text-align: center;'>$($query.NumeroEjecuciones)</td>
            <td style='text-align: right;'>$($query.CPUPromedioSegundos)</td>
            <td>$($query.UltimaEjecucion)</td>
            <td style='font-family: monospace; font-size: 0.8em;'>$($query.ConsultaSQL)</td>
        </tr>"
    }

    $html += "</tbody></table></div>"
    return $html
}

# --- FUNCIONES AUXILIARES ---
function Get-AlertsSummary {
    param(
        $IndexStats,
        $DiskInfo,
        $BackupInfo,
        $InstanceInfo
    )

    $alerts = @()

    # Alertas de fragmentación
    if ($IndexStats -and $IndexStats.Count -gt 0) {
        $highFrag = ($IndexStats | Where-Object { $_.NivelPrioridad -eq "critical" }).Count
        if ($highFrag -gt 0) {
            $alerts += @{
                Tipo      = "FRAGMENTACIÓN"
                Mensaje   = "$highFrag índices necesitan REBUILD (fragmentación > 30%)"
                Severidad = "ALTA"
                Icono     = "🔴"
            }
        }

        $mediumFrag = ($IndexStats | Where-Object { $_.NivelPrioridad -eq "warning" }).Count
        if ($mediumFrag -gt 0) {
            $alerts += @{
                Tipo      = "FRAGMENTACIÓN"
                Mensaje   = "$mediumFrag índices necesitan REORGANIZE (fragmentación 10-30%)"
                Severidad = "MEDIA"
                Icono     = "🟡"
            }
        }
    }

    # Alertas de espacio en disco
    if ($DiskInfo -and $DiskInfo.Count -gt 0) {
        $criticalDisks = $DiskInfo | Where-Object { $_.Estado -eq "🔴 CRÍTICO" }
        if ($criticalDisks.Count -gt 0) {
            $fileNames = ($criticalDisks | Select-Object -First 3).NombreArchivo -join ", "
            if ($criticalDisks.Count -gt 3) { $fileNames += "..." }

            $alerts += @{
                Tipo      = "ESPACIO DISCO"
                Mensaje   = "$($criticalDisks.Count) archivos CRÍTICOS: $fileNames"
                Severidad = "CRÍTICA"
                Icono     = "💾"
            }
        }

        $warningDisks = $DiskInfo | Where-Object { $_.Estado -eq "🟡 ALERTA" }
        if ($warningDisks.Count -gt 0) {
            $alerts += @{
                Tipo      = "ESPACIO DISCO"
                Mensaje   = "$($warningDisks.Count) archivos en ALERTA (80-90% uso)"
                Severidad = "MEDIA"
                Icono     = "💾"
            }
        }
    }

    # Alertas de backups
    if ($BackupInfo -and $BackupInfo.Count -gt 0) {
        $lateBackups = $BackupInfo | Where-Object { $_.Estado -eq "🔴 ATRASADO" }
        if ($lateBackups.Count -gt 0) {
            $alerts += @{
                Tipo      = "BACKUP"
                Mensaje   = "Backups atrasados detectados"
                Severidad = "ALTA"
                Icono     = "⏰"
            }
        }
    }

    # Alerta si no hay información de parches
    if (-not $InstanceInfo -or -not $InstanceInfo.PatchAnalysis) {
        $alerts += @{
            Tipo      = "INFORMACIÓN"
            Mensaje   = "No se pudo obtener información completa de la instancia"
            Severidad = "MEDIA"
            Icono     = "ℹ️"
        }
    }

    return $alerts
}

# --- EJECUCIÓN PRINCIPAL ---
Write-Host "🚀 INICIANDO GENERACIÓN DE REPORTE MEJORADO..." -ForegroundColor Green
Write-Host "   Servidor: $SqlInstance" -ForegroundColor Yellow
Write-Host "   Base de datos: $Database" -ForegroundColor Yellow
Write-Host "   Ruta reportes: $ReportPath" -ForegroundColor Yellow

# Recopilar toda la información
Write-Host "`n📋 Recopilando información..." -ForegroundColor Cyan

$InstanceInfo = Get-SQLInstanceEnhancedInfo
$IndexStats = Get-EnhancedIndexMaintenance
$DiskInfo = Get-DiskSpaceEnhanced
$ResourceUsage = Get-ResourceConsumptionEnhanced
$BackupInfo = Get-BackupHistoryEnhanced

# Calcular métricas para el resumen
$TotalIndexes = if ($IndexStats -and $IndexStats.Count -gt 0) { $IndexStats.Count } else { 0 }
$IndexesNeedRebuild = if ($IndexStats -and $IndexStats.Count -gt 0) { ($IndexStats | Where-Object { $_.NivelPrioridad -eq "critical" }).Count } else { 0 }
$IndexesNeedReorganize = if ($IndexStats -and $IndexStats.Count -gt 0) { ($IndexStats | Where-Object { $_.NivelPrioridad -eq "warning" }).Count } else { 0 }

# OBTENER INFORMACIÓN DE ARCHIVOS CRÍTICOS - CORREGIDO
$CriticalFilesInfo = Get-CriticalFilesSummary -DiskInfo $DiskInfo
$CriticalDisks = $CriticalFilesInfo.CriticalCount
$WarningDisks = $CriticalFilesInfo.WarningCount

$FilesSummaryText = Get-FilesSummaryForStats -CriticalFilesInfo $CriticalFilesInfo

$Alerts = Get-AlertsSummary -IndexStats $IndexStats -DiskInfo $DiskInfo -BackupInfo $BackupInfo -InstanceInfo $InstanceInfo

# --- CONSTRUCCIÓN DEL HTML MEJORADO ---
Write-Host "🛠️ Construyendo reporte HTML..." -ForegroundColor Cyan

$HTML = @"
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Reporte Mejorado - $Database</title>
    $EnhancedStyle
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>🚀 Reporte de Salud de Base de Datos</h1>
            <div class="subtitle">Monitoreo Integral - $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss')</div>
            <div class="metadata">
                <div class="metadata-item">🖥️ Servidor: $SqlInstance</div>
                <div class="metadata-item">📁 Base de datos: $Database</div>
                $(if ($InstanceInfo -and $InstanceInfo.InstanceInfo) {
                    "<div class='metadata-item'>🔧 Versión: $($InstanceInfo.InstanceInfo.ProductVersion)</div>"
                })
            </div>
        </div>

        <div class="content">
            <!-- SECCIÓN DE ALERTAS -->
            $(if ($Alerts.Count -gt 0) {
                $alertsHtml = "<div class='alert-section'><h2>🚨 Alertas del Sistema</h2>"
                foreach ($alert in $Alerts) {
                    $alertClass = switch ($alert.Severidad) {
                        "CRÍTICA" { "alert-critical" }
                        "ALTA" { "alert-high" }
                        default { "alert-medium" }
                    }
                    $alertsHtml += "<div class='$alertClass'><span style='font-size: 1.5em;'>$($alert.Icono)</span> <div><strong>$($alert.Tipo):</strong> $($alert.Mensaje)</div></div>"
                }
                $alertsHtml += "</div>"
                $alertsHtml
            })

            <!-- RESUMEN EJECUTIVO MEJORADO -->
            <div class="stats-grid">
                <!-- ESTADO DE PARCHES - MEJORADO -->
                <div class="stat-card $(if ($InstanceInfo -and $InstanceInfo.PatchAnalysis.EstaParcheado) {'status-normal'} else {'status-warning'})">
                    <div class="stat-label">Estado de Parches</div>
                    <div class="stat-value">$(if ($InstanceInfo -and $InstanceInfo.PatchAnalysis) {
                        if ($InstanceInfo.PatchAnalysis.EstaParcheado) { '✅' } else { '⚠️' }
                    } else { '❓' })</div>
                    <div>$(if ($InstanceInfo -and $InstanceInfo.PatchAnalysis) {
                        $InstanceInfo.PatchAnalysis.EstadoParches
                    } else { 'No disponible' })</div>
                    $(if ($InstanceInfo -and $InstanceInfo.PatchAnalysis -and -not $InstanceInfo.PatchAnalysis.EstaParcheado) {
                        "<div style='font-size: 0.8em; margin-top: 5px;'>Última versión: $($InstanceInfo.PatchAnalysis.UltimaVersion)</div>"
                    })
                </div>

                <!-- ÍNDICES PARA REBUILD -->
                <div class="stat-card $(if ($IndexesNeedRebuild -eq 0) {'status-normal'} else {'status-critical'})">
                    <div class="stat-label">Índices para REBUILD</div>
                    <div class="stat-value">$IndexesNeedRebuild</div>
                    <div>de $TotalIndexes totales</div>
                </div>

                <!-- ARCHIVOS CRÍTICOS - SOLO MUESTRA INFORMACIÓN CUANDO HAY CRÍTICOS -->
                <div class="stat-card $(if ($CriticalDisks -eq 0) {'status-normal'} else {'status-critical'})">
                    <div class="stat-label">Archivos Críticos</div>
                    <div class="stat-value">$CriticalDisks</div>
                    <div>$FilesSummaryText</div>
                    $(if ($CriticalDisks -gt 0 -or $WarningDisks -gt 0) {
                        "<div style='font-size: 0.8em; margin-top: 5px;'>+$WarningDisks en alerta</div>"
                    })
                </div>

                <!-- ÍNDICES PARA REORGANIZE -->
                <div class="stat-card $(if ($IndexesNeedReorganize -eq 0) {'status-normal'} else {'status-warning'})">
                    <div class="stat-label">Índices para REORGANIZE</div>
                    <div class="stat-value">$IndexesNeedReorganize</div>
                    <div>Mantenimiento necesario</div>
                </div>
            </div>

            <!-- 1. INFORMACIÓN DE INSTANCIA Y VERSIÓN -->
            <div class="section">
                <h2>🔧 1. Información de Instancia y Versión del Motor</h2>
                <div class="two-column">
                    <div>
                        <h3>Detalles de la Instancia</h3>
                        $(if ($InstanceInfo -and $InstanceInfo.InstanceInfo) {
                            Get-InstanceTableHTML -InstanceData $InstanceInfo.InstanceInfo
                        } else {
                            '<div class="no-data">No se pudo obtener información de la instancia</div>'
                        })
                    </div>
                    <div>
                        <h3>Análisis de Parches</h3>
                        $(if ($InstanceInfo -and $InstanceInfo.PatchAnalysis) {
                            Get-PatchAnalysisHTML -PatchAnalysis $InstanceInfo.PatchAnalysis
                        } else {
                            '<div class="no-data">No se pudo analizar parches</div>'
                        })
                    </div>
                </div>
            </div>

            <!-- 2. ESTADÍSTICAS Y MANTENIMIENTO DE ÍNDICES -->
            <div class="section">
                <h2>📊 2. Estadísticas y Mantenimiento de Índices</h2>
                $(Get-IndexTableHTML -IndexData $IndexStats)
            </div>

            <!-- 3. ESPACIO EN DISCO Y ARCHIVOS -->
            <div class="section">
                <h2>💾 3. Espacio en Disco y Archivos</h2>
                $(if ($DiskInfo -and $DiskInfo.Count -gt 0) {
                    Get-DiskTableHTML -DiskData $DiskInfo
                } else {
                    '<div class="no-data">No se pudo obtener información de archivos</div>'
                })
            </div>

            <!-- 4. CONSUMO DE RECURSOS -->
            <div class="section">
                <h2>🧠 4. Consumo de Recursos</h2>
                <div class="two-column">
                    <div>
                        <h3>Consultas más Costosas (CPU)</h3>
                        $(if ($ResourceUsage.TopCPUQueries -and $ResourceUsage.TopCPUQueries.Count -gt 0) {
                            Get-QueriesTableHTML -QueriesData $ResourceUsage.TopCPUQueries
                        } else {
                            '<div class="no-data">No hay datos de consultas costosas</div>'
                        })
                    </div>
                    <div>
                        <h3>Estadísticas de Memoria</h3>
                        $(if ($ResourceUsage.MemoryStats -and $ResourceUsage.MemoryStats.Count -gt 0) {
                            ConvertTo-HtmlTable -Data $ResourceUsage.MemoryStats -TableClass "memory-table"
                        } else {
                            '<div class="no-data">No hay datos de consumo de memoria</div>'
                        })
                    </div>
                </div>
            </div>

            <!-- 5. HISTORIAL DE BACKUPS -->
            <div class="section">
                <h2>💾 5. Historial de Backups</h2>
                $(if ($BackupInfo -and $BackupInfo.Count -gt 0) {
                    ConvertTo-HtmlTable -Data $BackupInfo -TableClass "backup-table"
                } else {
                    '<div class="no-data">No se encontró historial de backups reciente</div>'
                })
            </div>
        </div>

        <div class="footer">
            <p>📋 Reporte generado automáticamente con PowerShell y dbatools by Santiago Guevara</p>
            <p>© 2025 - Sistema de Monitoreo de Bases de Datos</p>
        </div>
    </div>
</body>
</html>
"@

# --- GUARDAR REPORTE ---
try {
    if (!(Test-Path $ReportPath)) {
        New-Item -ItemType Directory -Path $ReportPath -Force | Out-Null
        Write-Host "✅ Directorio creado: $ReportPath" -ForegroundColor Green
    }

    $UTF8NoBOM = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($FullReportPath, $HTML, $UTF8NoBOM)

    Write-Host "`n✅ REPORTE MEJORADO GENERADO EXITOSAMENTE!" -ForegroundColor Green
    Write-Host "📁 Ubicación: $FullReportPath" -ForegroundColor Cyan

    # Resumen en consola
    Write-Host "`n📊 RESUMEN EJECUTIVO:" -ForegroundColor Yellow
    Write-Host "   • Estado de parches: $(if ($InstanceInfo -and $InstanceInfo.PatchAnalysis) { $InstanceInfo.PatchAnalysis.EstadoParches } else { 'No disponible' })" -ForegroundColor White
    if ($InstanceInfo -and $InstanceInfo.PatchAnalysis -and -not $InstanceInfo.PatchAnalysis.EstaParcheado) {
        Write-Host "   • Última versión disponible: $($InstanceInfo.PatchAnalysis.UltimaVersion)" -ForegroundColor Cyan
    }
    Write-Host "   • Índices para REBUILD: $IndexesNeedRebuild" -ForegroundColor $(if ($IndexesNeedRebuild -gt 0) { "Red" } else { "White" })
    Write-Host "   • Índices para REORGANIZE: $IndexesNeedReorganize" -ForegroundColor $(if ($IndexesNeedReorganize -gt 0) { "Yellow" } else { "White" })
    Write-Host "   • Archivos críticos: $CriticalDisks" -ForegroundColor $(if ($CriticalDisks -gt 0) { "Red" } else { "White" })
    Write-Host "   • Archivos en alerta: $WarningDisks" -ForegroundColor $(if ($WarningDisks -gt 0) { "Yellow" } else { "White" })

    # Preguntar si abrir el reporte
    $OpenReport = Read-Host "`n¿Desea abrir el reporte ahora? (S/N)"
    if ($OpenReport -eq 'S' -or $OpenReport -eq 's') {
        try {
            Start-Process $FullReportPath
            Write-Host "🌐 Abriendo reporte en el navegador..." -ForegroundColor Green
        }
        catch {
            Write-Host "⚠️ No se pudo abrir el reporte automáticamente. Ábralo manualmente desde: $FullReportPath" -ForegroundColor Yellow
        }
    }
}
catch {
    Write-Host "❌ Error al guardar el reporte: $($_.Exception.Message)" -ForegroundColor Red
}

Write-Host "`n🎯 SCRIPT COMPLETADO EXITOSAMENTE!" -ForegroundColor Green