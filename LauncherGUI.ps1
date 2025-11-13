# Launcher de Scripts desde URL
# Permite descargar y ejecutar scripts PowerShell desde URLs remotas

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Crear formulario principal
$form = New-Object System.Windows.Forms.Form
$form.Text = "Launcher de Scripts PowerShell - Ejecutar desde URL"
$form.Size = New-Object System.Drawing.Size(900, 600)
$form.StartPosition = "CenterScreen"
$form.MinimumSize = New-Object System.Drawing.Size(800, 500)

# Panel superior para URL
$urlPanel = New-Object System.Windows.Forms.Panel
$urlPanel.Location = New-Object System.Drawing.Point(10, 10)
$urlPanel.Size = New-Object System.Drawing.Size(870, 80)
$urlPanel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$form.Controls.Add($urlPanel)

# Label para URL
$urlLabel = New-Object System.Windows.Forms.Label
$urlLabel.Location = New-Object System.Drawing.Point(10, 10)
$urlLabel.Size = New-Object System.Drawing.Size(850, 20)
$urlLabel.Text = "URL del Script (.ps1, .psm1, o script en texto plano):"
$urlPanel.Controls.Add($urlLabel)

# ComboBox para URL (permite historial)
$urlComboBox = New-Object System.Windows.Forms.ComboBox
$urlComboBox.Location = New-Object System.Drawing.Point(10, 35)
$urlComboBox.Size = New-Object System.Drawing.Size(680, 25)
$urlComboBox.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown
$urlComboBox.AutoCompleteMode = [System.Windows.Forms.AutoCompleteMode]::SuggestAppend
$urlComboBox.AutoCompleteSource = [System.Windows.Forms.AutoCompleteSource]::ListItems
$urlPanel.Controls.Add($urlComboBox)

# Botón para cargar/previsualizar
$buttonPreview = New-Object System.Windows.Forms.Button
$buttonPreview.Location = New-Object System.Drawing.Point(700, 33)
$buttonPreview.Size = New-Object System.Drawing.Size(80, 30)
$buttonPreview.Text = "Cargar"
$urlPanel.Controls.Add($buttonPreview)

# Botón para limpiar historial
$buttonClearHistory = New-Object System.Windows.Forms.Button
$buttonClearHistory.Location = New-Object System.Drawing.Point(790, 33)
$buttonClearHistory.Size = New-Object System.Drawing.Size(70, 30)
$buttonClearHistory.Text = "Limpiar"
$urlPanel.Controls.Add($buttonClearHistory)

# Panel central para previsualización
$previewPanel = New-Object System.Windows.Forms.Panel
$previewPanel.Location = New-Object System.Drawing.Point(10, 100)
$previewPanel.Size = New-Object System.Drawing.Size(870, 350)
$previewPanel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$form.Controls.Add($previewPanel)

# Label para previsualización
$previewLabel = New-Object System.Windows.Forms.Label
$previewLabel.Location = New-Object System.Drawing.Point(10, 10)
$previewLabel.Size = New-Object System.Drawing.Size(850, 20)
$previewLabel.Text = "Vista Previa del Script:"
$previewPanel.Controls.Add($previewLabel)

# RichTextBox para mostrar el script
$previewTextBox = New-Object System.Windows.Forms.RichTextBox
$previewTextBox.Location = New-Object System.Drawing.Point(10, 35)
$previewTextBox.Size = New-Object System.Drawing.Size(850, 305)
$previewTextBox.Font = New-Object System.Drawing.Font("Consolas", 9)
$previewTextBox.ReadOnly = $true
$previewTextBox.BackColor = [System.Drawing.Color]::White
$previewTextBox.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Both
$previewPanel.Controls.Add($previewTextBox)

# Panel inferior para opciones y acciones
$actionPanel = New-Object System.Windows.Forms.Panel
$actionPanel.Location = New-Object System.Drawing.Point(10, 460)
$actionPanel.Size = New-Object System.Drawing.Size(870, 100)
$actionPanel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$form.Controls.Add($actionPanel)

# CheckBox para mostrar antes de ejecutar
$checkBoxPreview = New-Object System.Windows.Forms.CheckBox
$checkBoxPreview.Location = New-Object System.Drawing.Point(10, 10)
$checkBoxPreview.Size = New-Object System.Drawing.Size(300, 20)
$checkBoxPreview.Text = "Mostrar previsualización antes de ejecutar"
$checkBoxPreview.Checked = $true
$actionPanel.Controls.Add($checkBoxPreview)

# CheckBox para ejecutar como Administrador
$checkBoxAdmin = New-Object System.Windows.Forms.CheckBox
$checkBoxAdmin.Location = New-Object System.Drawing.Point(10, 35)
$checkBoxAdmin.Size = New-Object System.Drawing.Size(300, 20)
$checkBoxAdmin.Text = "Ejecutar con privilegios elevados (si es posible)"
$actionPanel.Controls.Add($checkBoxAdmin)

# Label de estado
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Location = New-Object System.Drawing.Point(10, 65)
$statusLabel.Size = New-Object System.Drawing.Size(400, 20)
$statusLabel.Text = "Listo para cargar un script..."
$statusLabel.ForeColor = [System.Drawing.Color]::Blue
$actionPanel.Controls.Add($statusLabel)

# Botones de acción
$buttonExecute = New-Object System.Windows.Forms.Button
$buttonExecute.Location = New-Object System.Drawing.Point(500, 10)
$buttonExecute.Size = New-Object System.Drawing.Size(120, 35)
$buttonExecute.Text = "Ejecutar Script"
$buttonExecute.Enabled = $false
$buttonExecute.BackColor = [System.Drawing.Color]::LightGreen
$actionPanel.Controls.Add($buttonExecute)

$buttonSave = New-Object System.Windows.Forms.Button
$buttonSave.Location = New-Object System.Drawing.Point(630, 10)
$buttonSave.Size = New-Object System.Drawing.Size(120, 35)
$buttonSave.Text = "Guardar Script"
$buttonSave.Enabled = $false
$actionPanel.Controls.Add($buttonSave)

$buttonClear = New-Object System.Windows.Forms.Button
$buttonClear.Location = New-Object System.Drawing.Point(760, 10)
$buttonClear.Size = New-Object System.Drawing.Size(100, 35)
$buttonClear.Text = "Limpiar"
$actionPanel.Controls.Add($buttonClear)

# Variables globales
$global:scriptContent = $null
$global:scriptUrl = $null
$global:urlHistory = @()

# Cargar historial de URLs desde archivo temporal
$historyFile = Join-Path $env:TEMP "LauncherGUI_History.txt"
if (Test-Path $historyFile) {
    try {
        $global:urlHistory = Get-Content $historyFile -ErrorAction SilentlyContinue | Where-Object { $_ -and $_.Trim() }
        foreach ($url in $global:urlHistory) {
            $urlComboBox.Items.Add($url)
        }
        if ($global:urlHistory.Count -gt 0) {
            $urlComboBox.Text = $global:urlHistory[0]
        }
    } catch {
        # Ignorar errores al cargar historial
    }
}

# Función para guardar historial
function Save-UrlHistory {
    try {
        $global:urlHistory | Select-Object -Unique | Set-Content $historyFile -ErrorAction SilentlyContinue
    } catch {
        # Ignorar errores al guardar historial
    }
}

# Función para validar URL
function Test-Url {
    param($url)
    
    if ([string]::IsNullOrWhiteSpace($url)) {
        return $false
    }
    
    # Limpiar espacios al inicio y final
    $url = $url.Trim()
    
    # Validar formato básico
    if (-not ($url -match '^https?://')) {
        return $false
    }
    
    try {
        # Intentar crear URI (maneja caracteres especiales codificados)
        $uri = [System.Uri]::new($url)
        return ($uri.Scheme -eq "http" -or $uri.Scheme -eq "https")
    } catch {
        # Si falla, podría ser una URL con caracteres especiales sin codificar
        # Intentar codificar la URL
        try {
            $encodedUrl = [System.Uri]::EscapeUriString($url)
            $uri = [System.Uri]::new($encodedUrl)
            return ($uri.Scheme -eq "http" -or $uri.Scheme -eq "https")
        } catch {
            return $false
        }
    }
}

# Función para descargar script
function Get-ScriptFromUrl {
    param($url)
    
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $statusLabel.Text = "Descargando script..."
    $statusLabel.ForeColor = [System.Drawing.Color]::Blue
    $buttonPreview.Enabled = $false
    [System.Windows.Forms.Application]::DoEvents()
    
    try {
        # Validar URL
        if (-not (Test-Url -url $url)) {
            throw "URL no válida. Debe comenzar con http:// o https://"
        }
        
        # Descargar script con timeout
        try {
            $response = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 30 -ErrorAction Stop
        } catch [System.Net.WebException] {
            if ($_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
                throw "Error HTTP $statusCode : No se pudo descargar el script desde la URL. Verifique que la URL sea accesible."
            } else {
                throw "Error de red: No se pudo conectar con la URL. Verifique su conexión a internet y que la URL sea correcta. Detalles: $($_.Exception.Message)"
            }
        } catch {
            throw "Error al descargar el script: $($_.Exception.Message)"
        }
        
        # Verificar el tipo de contenido (opcional, no crítico)
        try {
            $contentType = $response.Headers['Content-Type']
            if ($contentType -and $contentType -notmatch 'text|script|application/x-sh|application/x-powershell|plain') {
                # Advertencia pero continuar (algunos servidores no envían Content-Type correcto)
                # No bloquear la descarga por esto
            }
        } catch {
            # Ignorar errores al obtener Content-Type
        }
        
        # Obtener el contenido como string
        # Asegurar que el contenido sea string (Invoke-WebRequest puede devolver byte[] en algunas versiones)
        $content = $response.Content
        $detectedEncoding = $null
        if ($content -is [byte[]]) {
            try {
                # Detectar BOM: UTF8 (EF BB BF), UTF16 LE (FF FE), UTF16 BE (FE FF)
                if ($content.Length -ge 3 -and $content[0] -eq 0xEF -and $content[1] -eq 0xBB -and $content[2] -eq 0xBF) {
                    $detectedEncoding = [System.Text.Encoding]::UTF8
                } elseif ($content.Length -ge 2 -and $content[0] -eq 0xFF -and $content[1] -eq 0xFE) {
                    $detectedEncoding = [System.Text.Encoding]::Unicode        # UTF-16 LE
                } elseif ($content.Length -ge 2 -and $content[0] -eq 0xFE -and $content[1] -eq 0xFF) {
                    $detectedEncoding = [System.Text.Encoding]::BigEndianUnicode # UTF-16 BE
                } else {
                    # Intentar UTF8 y si falla usar la codificación por defecto
                    try {
                        $detectedEncoding = [System.Text.Encoding]::UTF8
                        $null = $detectedEncoding.GetString($content) # prueba de decodificación
                    } catch {
                        $detectedEncoding = [System.Text.Encoding]::Default
                    }
                }
                $content = $detectedEncoding.GetString($content)
            } catch {
                # Fallback seguro
                $content = [System.Text.Encoding]::Default.GetString($content)
                $detectedEncoding = [System.Text.Encoding]::Default
            }
        }
        # Guardar la codificación detectada para uso posterior si se desea
        $global:scriptDetectedEncoding = $detectedEncoding
        
        if ([string]::IsNullOrWhiteSpace($content)) {
            throw "El script descargado está vacío. La respuesta del servidor no contiene contenido."
        }
        
        # Normalizar el contenido de forma segura (solo si es necesario)
        $originalLength = $content.Length
        
        # Remover BOM si existe al inicio (carácter invisible 0xFEFF)
        if ($content.Length -gt 0) {
            $firstCharCode = [int][char]$content[0]
            if ($firstCharCode -eq 65279 -or $firstCharCode -eq 0xFEFF) {
                $content = $content.Substring(1)
            }
        }
        
        # Normalizar saltos de línea solo si hay CR
        if ($content -match "`r") {
            $content = $content -replace "`r`n", "`n"  # CRLF a LF
            $content = $content -replace "`r", "`n"     # CR solo a LF
        }
        
        # Eliminar caracteres NULL si existen (muy raro pero puede causar problemas)
        if ($content -match "`0") {
            $content = $content.Replace([char]0, '')
        }
        
        # Verificar que el contenido no se haya vuelto vacío
        if ([string]::IsNullOrWhiteSpace($content)) {
            throw "El script se volvió vacío después de la normalización (tamaño original: $originalLength caracteres)"
        }
        
        # Guardar en variable global
        $global:scriptContent = $content
        $global:scriptUrl = $url
        
        # Agregar al historial
        if ($url -notin $global:urlHistory) {
            $global:urlHistory = @($url) + $global:urlHistory
            $urlComboBox.Items.Insert(0, $url)
            Save-UrlHistory
        }
        
        # Mostrar previsualización
        $previewTextBox.Clear()
        $previewTextBox.Text = $content
        $previewTextBox.SelectionStart = 0
        $previewTextBox.SelectionLength = 0
        
        # Habilitar botones
        $buttonExecute.Enabled = $true
        $buttonSave.Enabled = $true
        
        $statusLabel.Text = "Script cargado correctamente. Tamaño: $($content.Length) caracteres"
        $statusLabel.ForeColor = [System.Drawing.Color]::Green
        
        return $true
    } catch {
        $errorMsg = "Error al descargar el script: $($_.Exception.Message)"
        
        # Agregar más detalles del error si están disponibles
        if ($_.Exception.InnerException) {
            $errorMsg += "`nError interno: $($_.Exception.InnerException.Message)"
        }
        if ($_.Exception.Response) {
            $errorMsg += "`nCódigo de respuesta: $($_.Exception.Response.StatusCode)"
        }
        
        $statusLabel.Text = $errorMsg
        $statusLabel.ForeColor = [System.Drawing.Color]::Red
        $previewTextBox.Clear()
        $previewTextBox.Text = $errorMsg + "`n`nDetalles:`nTipo: $($_.Exception.GetType().FullName)`nLínea: $(Get-ErrorLineNumber $_)"
        $buttonExecute.Enabled = $false
        $buttonSave.Enabled = $false
        $global:scriptContent = $null
        $global:scriptUrl = $null
        
        [System.Windows.Forms.MessageBox]::Show(
            $errorMsg,
            "Error al Descargar",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        return $false
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $buttonPreview.Enabled = $true
    }
}

# Evento del botón Cargar
$buttonPreview.Add_Click({
    try {
        $url = $urlComboBox.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($url)) {
            [System.Windows.Forms.MessageBox]::Show(
                "Por favor, introduce una URL válida.",
                "Advertencia",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            return
        }
        
        # Llamar a la función de descarga
        $result = Get-ScriptFromUrl -url $url
        
        if (-not $result) {
            # La función ya mostró el error, solo actualizar estado
            $statusLabel.Text = "Error al cargar el script"
            $statusLabel.ForeColor = [System.Drawing.Color]::Red
        }
    } catch {
        # Capturar cualquier error no manejado
        $errorMsg = "Error inesperado: $($_.Exception.Message)"
        $statusLabel.Text = $errorMsg
        $statusLabel.ForeColor = [System.Drawing.Color]::Red
        $previewTextBox.Clear()
        $previewTextBox.Text = $errorMsg + "`n`nStack Trace:`n$($_.ScriptStackTrace)"
        
        [System.Windows.Forms.MessageBox]::Show(
            $errorMsg + "`n`nTipo: $($_.Exception.GetType().FullName)",
            "Error Inesperado",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    }
})

# Evento al presionar Enter en el ComboBox
$urlComboBox.Add_KeyDown({
    param($sender, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
        $buttonPreview.PerformClick()
        $e.Handled = $true
    }
})

# Evento del botón Ejecutar
$buttonExecute.Add_Click({
    if (-not $global:scriptContent) {
        [System.Windows.Forms.MessageBox]::Show(
            "Por favor, carga un script primero.",
            "Advertencia",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }
    
    # Confirmar ejecución
    if ($checkBoxPreview.Checked) {
        $result = [System.Windows.Forms.MessageBox]::Show(
            "¿Está seguro de que desea ejecutar este script?`n`n" +
            "URL: $global:scriptUrl`n" +
            "Tamaño: $($global:scriptContent.Length) caracteres`n`n" +
            "Advertencia: Solo ejecute scripts de fuentes confiables.",
            "Confirmar Ejecución",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        
        if ($result -ne [System.Windows.Forms.DialogResult]::Yes) {
            return
        }
    }
    
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $statusLabel.Text = "Ejecutando script..."
    $statusLabel.ForeColor = [System.Drawing.Color]::Blue
    $buttonExecute.Enabled = $false
    [System.Windows.Forms.Application]::DoEvents()
    
    try {
        # Normalizar el contenido del script antes de ejecutar
        $scriptText = $global:scriptContent
        
        # Remover BOM si aún existe (forma segura)
        # Eliminar cualquier carácter BOM inicial sin eliminar otros caracteres válidos
        $scriptText = $scriptText.TrimStart([char]0xFEFF)
        
        # Verificar que el script no esté vacío
        if ([string]::IsNullOrWhiteSpace($scriptText)) {
            throw "El script está vacío"
        }
        
        # Método preferido: Guardar en archivo temporal y ejecutar
        # Esto evita problemas de codificación y permite mejor manejo de errores
        $tempFile = [System.IO.Path]::GetTempFileName() + ".ps1"
        
        try {
            # Guardar script en archivo temporal con codificación UTF-8 sin BOM
            $utf8NoBOM = New-Object System.Text.UTF8Encoding $false
            [System.IO.File]::WriteAllText($tempFile, $scriptText, $utf8NoBOM)
            
            # Verificar que el archivo se creó correctamente
            if (-not (Test-Path $tempFile)) {
                throw "No se pudo crear el archivo temporal"
            }
            
            # Ejecutar desde archivo temporal usando Invoke-Expression o &
            # Usar & para mejor manejo de errores
            $null = & $tempFile
            
            $statusLabel.Text = "Script ejecutado correctamente"
            $statusLabel.ForeColor = [System.Drawing.Color]::Green
            
            [System.Windows.Forms.MessageBox]::Show(
                "El script se ha ejecutado correctamente.",
                "Éxito",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
        } catch {
            # Si falla con archivo temporal, intentar método directo como fallback
            try {
                $scriptBlock = [scriptblock]::Create($scriptText)
                & $scriptBlock
                
                $statusLabel.Text = "Script ejecutado correctamente"
                $statusLabel.ForeColor = [System.Drawing.Color]::Green
                
                [System.Windows.Forms.MessageBox]::Show(
                    "El script se ha ejecutado correctamente.",
                    "Éxito",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Information
                )
            } catch {
                throw "Error al ejecutar el script: $($_.Exception.Message)"
            }
        } finally {
            # Limpiar archivo temporal
            if (Test-Path $tempFile) {
                Remove-Item $tempFile -Force -ErrorAction SilentlyContinue
            }
        }
    } catch {
        $errorMsg = "Error al ejecutar el script: $($_.Exception.Message)"
        $statusLabel.Text = $errorMsg
        $statusLabel.ForeColor = [System.Drawing.Color]::Red
        
        $fullError = $errorMsg + "`n`n"
        $fullError += "Tipo de error: $($_.Exception.GetType().FullName)`n"
        $fullError += "Línea: $(Get-ErrorLineNumber $_)`n"
        if ($_.Exception.InnerException) {
            $fullError += "Error interno: $($_.Exception.InnerException.Message)"
        }
        
        [System.Windows.Forms.MessageBox]::Show(
            $fullError,
            "Error de Ejecución",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $buttonExecute.Enabled = $true
    }
})

# Evento del botón Guardar
$buttonSave.Add_Click({
    if (-not $global:scriptContent) {
        [System.Windows.Forms.MessageBox]::Show(
            "No hay ningún script cargado para guardar.",
            "Advertencia",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }
    
    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "PowerShell Scripts (*.ps1)|*.ps1|Todos los archivos (*.*)|*.*"
    $saveDialog.FileName = "script.ps1"
    $saveDialog.Title = "Guardar Script"
    
    if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            $global:scriptContent | Set-Content -Path $saveDialog.FileName -Encoding UTF8 -ErrorAction Stop
            [System.Windows.Forms.MessageBox]::Show(
                "Script guardado correctamente en:`n$($saveDialog.FileName)",
                "Éxito",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
            $statusLabel.Text = "Script guardado: $($saveDialog.FileName)"
            $statusLabel.ForeColor = [System.Drawing.Color]::Green
        } catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Error al guardar el script: $($_.Exception.Message)",
                "Error",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            )
        }
    }
})

# Evento del botón Limpiar
$buttonClear.Add_Click({
    $previewTextBox.Clear()
    $urlComboBox.Text = ""
    $global:scriptContent = $null
    $global:scriptUrl = $null
    $buttonExecute.Enabled = $false
    $buttonSave.Enabled = $false
    $statusLabel.Text = "Listo para cargar un script..."
    $statusLabel.ForeColor = [System.Drawing.Color]::Blue
})

# Evento del botón Limpiar Historial
$buttonClearHistory.Add_Click({
    $result = [System.Windows.Forms.MessageBox]::Show(
        "¿Está seguro de que desea limpiar el historial de URLs?",
        "Confirmar",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    
    if ($result -eq [System.Windows.Forms.DialogResult]::Yes) {
        $urlComboBox.Items.Clear()
        $urlComboBox.Text = ""
        $global:urlHistory = @()
        if (Test-Path $historyFile) {
            Remove-Item $historyFile -Force -ErrorAction SilentlyContinue
        }
    }
})

# Función segura para obtener el número de línea de un ErrorRecord/Exception
function Get-ErrorLineNumber {
    param($err)
    try {
        if ($null -ne $err) {
            if ($err.PSObject.Properties.Match('InvocationInfo')) {
                if ($err.InvocationInfo -and $err.InvocationInfo.ScriptLineNumber) { return $err.InvocationInfo.ScriptLineNumber }
            }
            if ($err.Exception -and $err.Exception.PSObject.Properties.Match('InvocationInfo')) {
                if ($err.Exception.InvocationInfo -and $err.Exception.InvocationInfo.ScriptLineNumber) { return $err.Exception.InvocationInfo.ScriptLineNumber }
            }
        }
    } catch {
        # ignorar
    }
    return "N/A"
}

# Mostrar formulario
$form.ShowDialog()