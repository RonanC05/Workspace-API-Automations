param([switch]$Elevated)

if (-not ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    if ($Elevated) { exit }
    Start-Process powershell.exe "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Elevated" -Verb RunAs
    exit
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# --- CONFIGURATION ---
$GAS_URL  = "https://script.google.com/macros/s/<YOUR_DEPLOYMENT_ID>/exec"
$SECRET   = "<YOUR_SECRET_TOKEN>"
$CONFIG   = "C:\ProgramData\CorpAssetManagement\config.ini"
$REG_PATH = "HKLM:\SOFTWARE\CorpAssetManagement"

# Abstracted mapping table
$STORE_MAP = @{
    "01"="01 Headquarters"; "02"="02 North Branch"; "03"="03 South Branch";
    "04"="04 East Branch";  "05"="05 West Branch"
}

# --- Self-healing config permissions ---
if (Test-Path $CONFIG) {
    try { icacls $CONFIG /grant "Users:(R)" 2>$null | Out-Null } catch {}
}

# --- Read store ID ---
$storeNumber = "PROMPT"
$storeId     = "PROMPT"
if (Test-Path $CONFIG) {
    try {
        $cfg = Get-Content $CONFIG -ErrorAction Stop | Where-Object { $_ -match "=" } | ForEach-Object {
            $k, $v = $_ -split "=", 2
            [PSCustomObject]@{ Key = $k.Trim(); Value = $v.Trim() }
        }
        $found = $cfg | Where-Object { $_.Key -eq "STORE_ID" }
        if ($found) {
            $storeNumber = $found.Value.ToUpper()
            $storeId     = if ($STORE_MAP.ContainsKey($storeNumber)) { $STORE_MAP[$storeNumber] } else { $storeNumber }
        }
    } catch { $storeNumber = "PROMPT"; $storeId = "PROMPT" }
}

# --- Read previously registered tag ---
$existingTag = ""
if (Test-Path $REG_PATH) {
    $existingTag = (Get-ItemProperty -Path $REG_PATH -Name "AssetTagID" -ErrorAction SilentlyContinue).AssetTagID
}

$needsStorePrompt = ($storeId -eq "PROMPT" -or $storeId -eq "UNKNOWN")

$yOffset  = if ($needsStorePrompt) { 55 } else { 0 }
$formH    = if ($needsStorePrompt) { 330 } else { 280 }
$yTag     = 50  + $yOffset
$yTxtTag  = 75  + $yOffset
$yExist   = 105 + $yOffset
$yStatus  = 130 + $yOffset
$yButtons = 200 + $yOffset

# ============================================================
#  UI GENERATION
# ============================================================
$form                 = New-Object Windows.Forms.Form
$form.Text            = "Register Asset Tag"
$form.Size            = New-Object Drawing.Size(360, $formH)
$form.StartPosition   = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox     = $false
$form.TopMost         = $true
$form.Font            = New-Object Drawing.Font("Segoe UI", 9)

if ($needsStorePrompt) {
    $lblStoreWarn           = New-Object Windows.Forms.Label
    $lblStoreWarn.Text      = "Branch number not found - please enter it (e.g. 01, 02):"
    $lblStoreWarn.Location  = New-Object Drawing.Point(20, 15)
    $lblStoreWarn.Size      = New-Object Drawing.Size(310, 18)
    $lblStoreWarn.ForeColor = [Drawing.Color]::Crimson
    $form.Controls.Add($lblStoreWarn)

    $txtStore          = New-Object Windows.Forms.TextBox
    $txtStore.Location = New-Object Drawing.Point(20, 38)
    $txtStore.Size     = New-Object Drawing.Size(300, 24)
    $txtStore.Font     = New-Object Drawing.Font("Segoe UI", 10)
    $form.Controls.Add($txtStore)
} else {
    $lblStore           = New-Object Windows.Forms.Label
    $lblStore.Text      = "Location: $storeId   |   Host: $env:COMPUTERNAME"
    $lblStore.Location  = New-Object Drawing.Point(20, 15)
    $lblStore.Size      = New-Object Drawing.Size(310, 20)
    $lblStore.ForeColor = [Drawing.Color]::DimGray
    $form.Controls.Add($lblStore)
}

$lblTag          = New-Object Windows.Forms.Label
$lblTag.Text     = "Scan or enter Asset Tag:"
$lblTag.Location = New-Object Drawing.Point(20, $yTag)
$lblTag.Size     = New-Object Drawing.Size(200, 20)
$form.Controls.Add($lblTag)

$txtTag          = New-Object Windows.Forms.TextBox
$txtTag.Location = New-Object Drawing.Point(20, $yTxtTag)
$txtTag.Size     = New-Object Drawing.Size(300, 24)
$txtTag.Font     = New-Object Drawing.Font("Segoe UI", 11)
$txtTag.Text     = $existingTag
$form.Controls.Add($txtTag)
$form.ActiveControl = $txtTag

if ($existingTag) {
    $lblExisting           = New-Object Windows.Forms.Label
    $lblExisting.Text      = "Previously registered as: $existingTag"
    $lblExisting.Location  = New-Object Drawing.Point(20, $yExist)
    $lblExisting.Size      = New-Object Drawing.Size(300, 18)
    $lblExisting.ForeColor = [Drawing.Color]::DarkOrange
    $form.Controls.Add($lblExisting)
}

$lblStatus           = New-Object Windows.Forms.Label
$lblStatus.Text      = ""
$lblStatus.Location  = New-Object Drawing.Point(20, $yStatus)
$lblStatus.Size      = New-Object Drawing.Size(310, 50)
$lblStatus.ForeColor = [Drawing.Color]::DimGray
$form.Controls.Add($lblStatus)

$btnRegister           = New-Object Windows.Forms.Button
$btnRegister.Text      = "Register && Sync"
$btnRegister.Location  = New-Object Drawing.Point(20, $yButtons)
$btnRegister.Size      = New-Object Drawing.Size(140, 34)
$btnRegister.BackColor = [Drawing.Color]::SteelBlue
$btnRegister.ForeColor = [Drawing.Color]::White
$btnRegister.FlatStyle = "Flat"
$form.Controls.Add($btnRegister)
$form.AcceptButton = $btnRegister

$btnCancel           = New-Object Windows.Forms.Button
$btnCancel.Text      = "Cancel"
$btnCancel.Location  = New-Object Drawing.Point(180, $yButtons)
$btnCancel.Size      = New-Object Drawing.Size(140, 34)
$btnCancel.FlatStyle = "Flat"
$btnCancel.Add_Click({ $form.Close() })
$form.Controls.Add($btnCancel)

# ============================================================
#  REGISTRATION & TELEMETRY LOGIC
# ============================================================
$btnRegister.Add_Click({
    $tag = $txtTag.Text.Trim().ToUpper()
    if (-not $tag) {
        $lblStatus.ForeColor = [Drawing.Color]::Crimson
        $lblStatus.Text      = "Please enter or scan an asset tag."
        return
    }

    if ($existingTag -and $tag -ne $existingTag) {
        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "This computer was already registered as:`n`n  $existingTag`n`nYou are trying to register it as:`n`n  $tag`n`nAre you sure you want to continue?",
            "Tag Change Detected",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }

    $resolvedStore  = $storeId
    $resolvedNumber = $storeNumber
    if ($needsStorePrompt) {
        $resolvedNumber = $txtStore.Text.Trim().ToUpper()
        if (-not $resolvedNumber) {
            $lblStatus.ForeColor = [Drawing.Color]::Crimson
            $lblStatus.Text      = "Please enter a location number."
            return
        }
        $resolvedStore = if ($STORE_MAP.ContainsKey($resolvedNumber)) { $STORE_MAP[$resolvedNumber] } else { $resolvedNumber }
        try {
            "STORE_ID=$resolvedNumber" | Set-Content $CONFIG -Encoding UTF8 -Force
            icacls $CONFIG /grant "Users:(R)" 2>$null | Out-Null
        } catch {}
    }

    $btnRegister.Enabled = $false
    $btnCancel.Enabled   = $false
    $lblStatus.ForeColor = [Drawing.Color]::DimGray
    $lblStatus.Text      = "Collecting hardware telemetry, please wait..."
    $form.Refresh()

    try {
        $os   = Get-CimInstance Win32_OperatingSystem
        $cs   = Get-CimInstance Win32_ComputerSystem
        $cpu  = Get-CimInstance Win32_Processor | Select-Object -First 1
        $bios = Get-CimInstance Win32_BIOS
        $disk = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='C:'"
        $net  = Get-CimInstance Win32_NetworkAdapterConfiguration | Where-Object { $_.IPEnabled -and $_.DefaultIPGateway }

        $diskTotalGB = [math]::Round($disk.Size / 1GB, 2)

        $bitlocker = "Unknown"
        try {
            $bl = manage-bde -status C: 2>$null | Select-String "Protection Status"
            $bitlocker = if ($bl) { ($bl -split ":")[1].Trim() } else { "Unknown" }
        } catch {}

        $virtualPrinters = @("microsoft print to pdf","microsoft xps document writer","onenote","fax","adobe pdf","cutepdf","dopdf","bullzip","foxit","nitro","print to pdf","send to onenote")
        $localIP = ($net.IPAddress | Where-Object { $_ -notmatch ":" } | Select-Object -First 1)

        $printers = @(Get-Printer | Where-Object {
            $name = $_.Name.ToLower()
            $isVirtual = $false
            foreach ($v in $virtualPrinters) { if ($name -like "*$v*") { $isVirtual = $true; break } }
            -not $isVirtual
        } | ForEach-Object {
            $port      = Get-PrinterPort -Name $_.PortName -ErrorAction SilentlyContinue
            $isShared  = $_.Shared
            $shareName = $_.ShareName

            $connType = "USB"
            $ipPort   = $_.PortName
            if ($port.PrinterHostAddress) {
                $connType = "Network"
                $ipPort   = $port.PrinterHostAddress
            } elseif ($isShared) {
                $connType = "USB (Shared)"
                $ipPort   = $_.PortName
            }

            [PSCustomObject]@{
                Name      = $_.Name
                Model     = $_.DriverName
                Type      = $connType
                IPPort    = $ipPort
                Shared    = $isShared
                ShareName = $shareName
                HostIP    = if ($connType -like "USB*") { $localIP } else { "" }
            }
        })

        $lblStatus.Text = "Synchronizing with inventory database..."
        $form.Refresh()

        $payload = @{
            Token          = $SECRET
            AssetTagID     = $tag
            ComputerName   = $env:COMPUTERNAME
            Store          = $resolvedStore
            Timestamp      = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
            Manufacturer   = $cs.Manufacturer
            Model          = $cs.Model
            SerialNumber   = $bios.SerialNumber
            BIOSVersion    = $bios.SMBIOSBIOSVersion
            OSName         = $os.Caption
            ProcessorName  = $cpu.Name.Trim()
            DiskTotalGB    = $diskTotalGB
            IPAddress      = ($net.IPAddress | Where-Object { $_ -notmatch ":" } | Select-Object -First 1)
            MACAddress     = ($net.MACAddress | Select-Object -First 1)
            DefaultGateway = ($net.DefaultIPGateway | Select-Object -First 1)
            DNSServers     = ($net.DNSServerSearchOrder -join ", ")
            BitLockerStatus = $bitlocker
            PrinterData    = $printers
        }

        $response = Invoke-RestMethod -Uri $GAS_URL -Method Post -Body ($payload | ConvertTo-Json -Depth 5 -Compress) -ContentType "application/json" -TimeoutSec 30

        if (-not (Test-Path $REG_PATH)) { New-Item $REG_PATH -Force | Out-Null }
        New-ItemProperty -Path $REG_PATH -Name "AssetTagID" -Value $tag -PropertyType String -Force | Out-Null

        $lblStatus.ForeColor = [Drawing.Color]::DarkGreen
        $lblStatus.Text      = "Success! Registered as $tag."

    } catch {
        $lblStatus.ForeColor = [Drawing.Color]::Crimson
        $lblStatus.Text      = "Error: $($_.Exception.Message)"
    }

    $btnRegister.Enabled = $true
    $btnCancel.Enabled   = $true
})

$form.ShowDialog() | Out-Null