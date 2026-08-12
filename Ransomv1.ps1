# ============================================================
# CONFIGURACIÓN Y GUARD-RAIL
# ============================================================

$targetPath = "C:\PurpleLab\demo\_files"

# ------------------------------------------------------------
# 1. Resolver y validar la ruta
# ------------------------------------------------------------

$resolved = (Resolve-Path `
    -LiteralPath $targetPath `
    -ErrorAction SilentlyContinue
).Path

if (-not $resolved) {

    # Si todavía no existe, la creamos.
    New-Item `
        -Path $targetPath `
        -ItemType Directory `
        -Force | Out-Null

    $resolved = (Resolve-Path `
        -LiteralPath $targetPath
    ).Path
}

$expectedPath = [System.IO.Path]::GetFullPath($targetPath).TrimEnd('\')
$resolvedNormalized = [System.IO.Path]::GetFullPath($resolved).TrimEnd('\')

# ------------------------------------------------------------
# 2. Comprobar que la ruta sea exactamente la esperada
# ------------------------------------------------------------

if ($resolvedNormalized -ne $expectedPath) {

    throw `
        "ABORTADO: la ruta '$resolved' no coincide con la esperada '$expectedPath'."
}

# ------------------------------------------------------------
# 3. Comprobar que sea un directorio
# ------------------------------------------------------------

if (-not (Test-Path `
    -LiteralPath $resolved `
    -PathType Container
)) {

    throw `
        "ABORTADO: '$resolved' no es un directorio."
}

# ------------------------------------------------------------
# 4. Evitar rutas protegidas
# ------------------------------------------------------------

$forbidden = @(
    "C:",
    "C:\Windows",
    "C:\Users",
    $env:USERPROFILE,
    $env:SystemRoot
)

if ($forbidden -contains $resolvedNormalized) {

    throw `
        "ABORTADO: '$resolved' es una ruta protegida."
}

Write-Host ""
Write-Host "Guard-rail OK." -ForegroundColor Green
Write-Host "Sandbox: $resolved" -ForegroundColor Green


# ============================================================
# CREATE - ARCHIVOS .TXT
# ============================================================

$txtFiles = @{

    "notas_reunion.txt" =
        "Notas de reunion`nFecha: $(Get-Date -Format 'yyyy-MM-dd')`nAsistentes: Equipo Operaciones`nPendientes: revisar presupuesto Q3"

    "lista_contactos.txt" =
        "Nombre;Departamento;Extension`nJuan Perez;Ventas;101`nMaria Lopez;Finanzas;102`nCarlos Ruiz;IT;103"

    "checklist.txt" =
        "Checklist semanal`n[ ] Respaldo de servidores`n[ ] Reporte de gastos`n[ ] Actualizar inventario"

    "changelog.txt" =
        "Changelog v1.0`n- Version inicial`n- Correccion de formato`n- Ajuste de plantillas"

    "readme.txt" =
        "Carpeta de archivos demo generada automaticamente para pruebas de laboratorio."
}

foreach ($f in $txtFiles.Keys) {

    $filePath = Join-Path `
        -Path $resolved `
        -ChildPath $f

    Set-Content `
        -LiteralPath $filePath `
        -Value $txtFiles[$f] `
        -Encoding UTF8
}


# ============================================================
# CREATE - ARCHIVOS .DOCX
# Requiere Microsoft Word instalado
# ============================================================

$word = $null

try {

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false

    $docTitles = @{

        "memorandum.docx" =
            "MEMORANDUM INTERNO`n`nPara: Todo el personal`nDe: Direccion General`nAsunto: Politicas de oficina`n`nSe recuerda respetar los horarios establecidos."

        "propuesta.docx" =
            "PROPUESTA COMERCIAL`n`nCliente: Empresa Ejemplo S.A.`nServicio: Consultoria`nVigencia: 30 dias"

        "acta.docx" =
            "ACTA DE REUNION`n`nSe levanta la presente acta para constancia de los acuerdos alcanzados en sesion ordinaria."

        "reporte_mensual.docx" =
            "REPORTE MENSUAL`n`nResumen de actividades del periodo. Metricas dentro de lo esperado."

        "carta.docx" =
            "Estimado cliente:`n`nPor medio de la presente le hacemos llegar un cordial saludo y la informacion solicitada."
    }

    foreach ($f in $docTitles.Keys) {

        $doc = $null

        try {

            $doc = $word.Documents.Add()

            $doc.Content.Text = $docTitles[$f]

            $filePath = Join-Path `
                -Path $resolved `
                -ChildPath $f

            # 16 = DOCX
            $doc.SaveAs2(
                $filePath,
                16
            )
        }
        finally {

            if ($doc -ne $null) {

                $doc.Close()

                [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                    $doc
                ) | Out-Null
            }
        }
    }
}
finally {

    if ($word -ne $null) {

        $word.Quit()

        [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
            $word
        ) | Out-Null
    }
}


# ============================================================
# CREATE - ARCHIVOS .PDF
# Requiere Microsoft Word instalado
# ============================================================

$word = $null

try {

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false

    $pdfTitles = @{

        "factura.pdf" =
            "FACTURA`n`nFolio: A-0001`nSubtotal: 1000.00`nIVA: 160.00`nTotal: 1160.00"

        "contrato.pdf" =
            "CONTRATO DE PRESTACION DE SERVICIOS`n`nEntre las partes se celebra el presente contrato bajo las clausulas siguientes."

        "manual.pdf" =
            "MANUAL DE USUARIO`n`n1. Introduccion`n2. Instalacion`n3. Configuracion`n4. Soporte"

        "politica.pdf" =
            "POLITICA DE PRIVACIDAD`n`nLa informacion recabada sera tratada conforme a la normativa vigente."

        "presupuesto.pdf" =
            "PRESUPUESTO ANUAL`n`nOperaciones: 500000`nMarketing: 200000`nTecnologia: 300000"
    }

    foreach ($f in $pdfTitles.Keys) {

        $doc = $null

        try {

            $doc = $word.Documents.Add()

            $doc.Content.Text = $pdfTitles[$f]

            $filePath = Join-Path `
                -Path $resolved `
                -ChildPath $f

            # 17 = PDF
            $doc.ExportAsFixedFormat(
                $filePath,
                17
            )
        }
        finally {

            if ($doc -ne $null) {

                $doc.Close()

                [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                    $doc
                ) | Out-Null
            }
        }
    }
}
finally {

    if ($word -ne $null) {

        $word.Quit()

        [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
            $word
        ) | Out-Null
    }
}


# ============================================================
# CREATE - ARCHIVOS .XLSX
# Requiere Microsoft Excel instalado
# ============================================================

$excel = $null

try {

    $excel = New-Object -ComObject Excel.Application

    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $xlsxData = @{

        "inventario.xlsx" = @(
            @("Producto","Cantidad","Precio"),
            @("Teclado","25","350"),
            @("Mouse","40","180"),
            @("Monitor","15","2500")
        )

        "nomina.xlsx" = @(
            @("Empleado","Puesto","Salario"),
            @("Juan Perez","Ventas","15000"),
            @("Maria Lopez","Finanzas","18000"),
            @("Carlos Ruiz","IT","20000")
        )

        "ventas_q1.xlsx" = @(
            @("Mes","Ingresos","Egresos"),
            @("Enero","120000","80000"),
            @("Febrero","135000","90000"),
            @("Marzo","150000","95000")
        )

        "clientes.xlsx" = @(
            @("Cliente","Ciudad","Estatus"),
            @("Empresa A","CDMX","Activo"),
            @("Empresa B","Monterrey","Activo"),
            @("Empresa C","Guadalajara","Inactivo")
        )

        "gastos.xlsx" = @(
            @("Concepto","Categoria","Monto"),
            @("Papeleria","Oficina","1200"),
            @("Internet","Servicios","800"),
            @("Cafe","Insumos","450")
        )
    }

    foreach ($f in $xlsxData.Keys) {

        $wb = $null
        $ws = $null

        try {

            $wb = $excel.Workbooks.Add()

            $ws = $wb.Worksheets.Item(1)

            $rows = $xlsxData[$f]

            for ($r = 0; $r -lt $rows.Count; $r++) {

                for ($c = 0; $c -lt $rows[$r].Count; $c++) {

                    $ws.Cells.Item(
                        $r + 1,
                        $c + 1
                    ) = $rows[$r][$c]
                }
            }

            $filePath = Join-Path `
                -Path $resolved `
                -ChildPath $f

            # 51 = XLSX
            $wb.SaveAs(
                $filePath,
                51
            )
        }
        finally {

            if ($wb -ne $null) {

                $wb.Close($false)

                [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                    $wb
                ) | Out-Null
            }

            if ($ws -ne $null) {

                [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
                    $ws
                ) | Out-Null
            }
        }
    }
}
finally {

    if ($excel -ne $null) {

        $excel.Quit()

        [System.Runtime.InteropServices.Marshal]::ReleaseComObject(
            $excel
        ) | Out-Null
    }
}


# ============================================================
# READ - CONTAR ARCHIVOS CREADOS
# ============================================================

$total = (
    Get-ChildItem `
        -LiteralPath $resolved `
        -File
).Count

Write-Host ""

Write-Host `
    "Archivos creados inicialmente: $total" `
    -ForegroundColor Cyan


# ============================================================
# READ - RECORRIDO ACOTADO
# NO RECURSIVO
# ============================================================

Write-Host ""
Write-Host "Recorriendo archivos..." -ForegroundColor Cyan

$archivos = Get-ChildItem `
    -LiteralPath $resolved `
    -File

foreach ($archivo in $archivos) {

    # Doble verificacion:
    # el archivo debe estar directamente dentro del target.

    if ($archivo.DirectoryName -ne $resolved) {

        Write-Warning `
            "Saltando fuera de scope: $($archivo.FullName)"

        continue
    }

    Write-Host `
        "  Procesando: $($archivo.Name) ($($archivo.Length) bytes)"
}

Write-Host ""

Write-Host `
    "Recorrido completado. $($archivos.Count) archivos dentro de scope." `
    -ForegroundColor Green


# ============================================================
# COPY / TRANSFORM
# Crear versiones Base64
# ============================================================

Write-Host ""
Write-Host "Generando archivos Base64..." -ForegroundColor Yellow

$archivos = Get-ChildItem `
    -LiteralPath $resolved `
    -File |
    Where-Object {
        $_.Extension -ne ".b64"
    }

foreach ($archivo in $archivos) {

    # --------------------------------------------------------
    # 1. Leer archivo como bytes
    # --------------------------------------------------------

    $bytes = [System.IO.File]::ReadAllBytes(
        $archivo.FullName
    )

    # --------------------------------------------------------
    # 2. Convertir bytes a Base64
    # --------------------------------------------------------

    $base64 = [System.Convert]::ToBase64String(
        $bytes
    )

    # --------------------------------------------------------
    # 3. Crear nombre
    #
    # ejemplo:
    # inventario.xlsx
    # inventario.xlsx.b64
    # --------------------------------------------------------

    $nombreNuevo = "{0}{1}.crypt" -f `
        $archivo.BaseName,
        $archivo.Extension

    # --------------------------------------------------------
    # 4. Crear ruta de destino
    # --------------------------------------------------------

    $destino = Join-Path `
        -Path $resolved `
        -ChildPath $nombreNuevo

    # --------------------------------------------------------
    # 5. Evitar sobrescribir
    # --------------------------------------------------------

    if (Test-Path -LiteralPath $destino) {

        Write-Warning `
            "Ya existe: $nombreNuevo"

        continue
    }

    # --------------------------------------------------------
    # 6. Guardar Base64
    # --------------------------------------------------------

    Set-Content `
        -LiteralPath $destino `
        -Value $base64 `
        -Encoding ASCII

    Write-Host `
        "Base64 creado: $($archivo.Name) -> $nombreNuevo" `
        -ForegroundColor Green
}


# ============================================================
# READ - MOSTRAR ESTADO ANTES DEL DELETE
# ============================================================

Write-Host ""
Write-Host "Estado antes de la limpieza:" -ForegroundColor Cyan

$archivos = Get-ChildItem `
    -LiteralPath $resolved `
    -File

foreach ($archivo in $archivos) {

    Write-Host `
        "  $($archivo.Name)"
}

Write-Host ""

Write-Host `
    "Total antes del DELETE: $($archivos.Count)" `
    -ForegroundColor Cyan


# ============================================================
# DELETE
# Eliminar TODO excepto los .xlsx
# ============================================================

Write-Host ""
Write-Host "Iniciando limpieza..." -ForegroundColor Yellow

$archivos = Get-ChildItem `
    -LiteralPath $resolved `
    -File

foreach ($archivo in $archivos) {

    # --------------------------------------------------------
    # Conservar únicamente archivos .xlsx
    # --------------------------------------------------------

    if ($archivo.Extension -ne ".crypt") {

        Write-Host `
            "Eliminando: $($archivo.Name)" `
            -ForegroundColor Red

        Remove-Item `
            -LiteralPath $archivo.FullName
    }
}

Write-Host ""

Write-Host `
    "Limpieza completada. Solo se conservaron archivos .crypt." `
    -ForegroundColor Green


# ============================================================
# READ / VERIFY
# Verificar resultado final
# ============================================================

$archivosFinales = Get-ChildItem `
    -LiteralPath $resolved `
    -File

Write-Host ""
Write-Host "Archivos que permanecen:" -ForegroundColor Cyan

foreach ($archivo in $archivosFinales) {

    Write-Host `
        "  $($archivo.Name) ($($archivo.Length) bytes)"
}

Write-Host ""

Write-Host `
    "Total final: $($archivosFinales.Count) archivos." `
    -ForegroundColor Green

# ============================================================
# VALIDACIÓN FINAL
# Confirmar que NO quedó ningún archivo que no sea .crypt
# ============================================================

$noXlsx = Get-ChildItem `
    -LiteralPath $resolved `
    -File |
    Where-Object {
        $_.Extension -ne ".crypt"
    }

if ($noXlsx.Count -eq 0) {

    Write-Host ""
    Write-Host `
        "VALIDACION OK: solamente existen archivos .crypt." `
        -ForegroundColor Green
}
else {

    Write-Warning `
        "ATENCION: quedaron archivos que no son .crypt."
}
