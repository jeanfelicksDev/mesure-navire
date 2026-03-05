# ============================================================
#  outlook_to_excel.ps1
#  Recupere les dates d'envoi Outlook et met a jour Excel
#  Format objet : TOP IMPORT EA CETUS 012E ETA: 12-02-2026
# ============================================================

Add-Type -AssemblyName System.Windows.Forms

# ─── Configuration ────────────────────────────────────────────
$SHEET_NAME = "MESURE"
$DATA_START = 3      # Premiere ligne de donnees

# (TYPE_DIRECTION) → colonne Excel (1-base)
$COLUMN_MAP = @{
    "TOP_IMPORT"       = 5    # E
    "ZIP_IMPORT"       = 6    # F
    "MANIFESTE_IMPORT" = 7    # G
    "TOP_EXPORT"       = 8    # H
    "ZIP_EXPORT"       = 9    # I
    "MANIFESTE_EXPORT" = 10   # J
}

$SUBJECT_REGEX = "^(TOP|ZIP|MANIFESTE)\s+(IMPORT|EXPORT)\s+(.+?)\s+([A-Z0-9]+[A-Z])\s+ETA[:\s]"
# ──────────────────────────────────────────────────────────────

function Show-Info($titre, $message) {
    [System.Windows.Forms.MessageBox]::Show(
        $message, $titre,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
}

function Show-Warning($titre, $message) {
    [System.Windows.Forms.MessageBox]::Show(
        $message, $titre,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Warning
    ) | Out-Null
}

function Get-AllFolders($folder, $depth = 0) {
    $result = @($folder)
    if ($depth -lt 4) {
        try {
            foreach ($sub in $folder.Folders) {
                $result += Get-AllFolders $sub ($depth + 1)
            }
        }
        catch {}
    }
    return $result
}

# ── Banniere console ──────────────────────────────────────────
Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "   MISE A JOUR EXCEL DEPUIS OUTLOOK" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# ── Choix du fichier Excel ────────────────────────────────────
Show-Info "Selection du fichier Excel" "Veuillez selectionner le fichier Excel MESURE du mois concerne."

$dialog = New-Object System.Windows.Forms.OpenFileDialog
$dialog.Title = "Ouvrir le fichier MESURE du mois"
$dialog.InitialDirectory = "C:\Users\HP\AntiGravity\mesure_navire"
$dialog.Filter = "Fichiers Excel (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|Tous les fichiers (*.*)|*.*"

if ($dialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
    Write-Host "Operation annulee." -ForegroundColor Yellow
    exit
}

$excelPath = $dialog.FileName
Write-Host "Fichier : $excelPath" -ForegroundColor Green

# ── Ouverture Excel via COM ───────────────────────────────────
Write-Host "Ouverture du fichier Excel..." -ForegroundColor Gray

try {
    $xlApp = New-Object -ComObject Excel.Application
}
catch {
    Show-Warning "Erreur" "Impossible d'ouvrir Excel. Verifiez qu'Excel est installe."
    exit
}

$xlApp.Visible = $false
$xlApp.DisplayAlerts = $false

$wb = $xlApp.Workbooks.Open($excelPath)

# Recherche de la feuille "MESURE"
$ws = $null
foreach ($sheet in $wb.Worksheets) {
    if ($sheet.Name -eq $SHEET_NAME) { $ws = $sheet; break }
}

if ($null -eq $ws) {
    $noms = ($wb.Worksheets | ForEach-Object { $_.Name }) -join ", "
    Show-Warning "Feuille introuvable" "La feuille '$SHEET_NAME' est introuvable.`nFeuilles disponibles : $noms"
    $wb.Close($false); $xlApp.Quit(); exit
}

# ── Construction du dictionnaire NAVIRE/VOY → ligne ──────────
$navireMap = @{}
$r = $DATA_START
while ($null -ne $ws.Cells($r, 1).Value2 -and $ws.Cells($r, 1).Value2 -ne "") {
    $nav = $ws.Cells($r, 1).Value2.ToString().Trim().ToUpper()
    $voy = $ws.Cells($r, 2).Value2.ToString().Trim().ToUpper()
    $navireMap["${nav}|${voy}"] = $r
    $r++
}

Write-Host "$($navireMap.Count) navire(s) dans Excel :" -ForegroundColor White
$navireMap.Keys | ForEach-Object { Write-Host "  - $_" -ForegroundColor Gray }

# ── Connexion Outlook ─────────────────────────────────────────
Write-Host "`nConnexion a Outlook..." -ForegroundColor Gray
try {
    $outlook = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
    Write-Host "  Outlook deja ouvert - OK" -ForegroundColor Green
}
catch {
    try {
        $outlook = New-Object -ComObject Outlook.Application
        Write-Host "  Outlook lance - OK" -ForegroundColor Green
    }
    catch {
        Show-Warning "Erreur Outlook" "Impossible de se connecter a Outlook.`nVerifiez qu'Outlook est installe et ouvert."
        $wb.Close($false); $xlApp.Quit(); exit
    }
}

$ns = $outlook.GetNamespace("MAPI")

# Parcours de tous les dossiers
$allFolders = @()
for ($i = 1; $i -le $ns.Stores.Count; $i++) {
    try {
        $root = $ns.Stores.Item($i).GetRootFolder()
        $allFolders += Get-AllFolders $root
    }
    catch {}
}

if ($allFolders.Count -eq 0) {
    try { $allFolders += $ns.GetDefaultFolder(6) } catch {}  # Boite de reception
    try { $allFolders += $ns.GetDefaultFolder(5) } catch {}  # Elements envoyes
}

Write-Host "  $($allFolders.Count) dossier(s) a analyser..." -ForegroundColor Gray

# ── Recherche des mails correspondants ───────────────────────
Write-Host "`nRecherche des mails..." -ForegroundColor White
$matchedEmails = @()

foreach ($folder in $allFolders) {
    try {
        foreach ($item in $folder.Items) {
            try {
                $subject = $item.Subject
                if ($subject -match $SUBJECT_REGEX) {
                    $matchedEmails += @{
                        Type      = $Matches[1].ToUpper()
                        Direction = $Matches[2].ToUpper()
                        Navire    = $Matches[3].Trim().ToUpper()
                        Voy       = $Matches[4].Trim().ToUpper()
                        Date      = $item.SentOn
                        Subject   = $subject
                    }
                }
            }
            catch {}
        }
    }
    catch {}
}

Write-Host "  $($matchedEmails.Count) mail(s) correspondant(s) trouve(s)" -ForegroundColor $(if ($matchedEmails.Count -gt 0) { "Green" } else { "Yellow" })

if ($matchedEmails.Count -eq 0) {
    $wb.Close($false); $xlApp.Quit()
    Show-Warning "Aucun mail trouve" "Aucun mail correspondant trouve dans Outlook.`n`nVerifiez que :`n- Outlook est ouvert`n- Les objets suivent le format :`n  TOP IMPORT <NAVIRE> <VOY> ETA: ..."
    exit
}

# ── Mise a jour des cellules Excel ────────────────────────────
Write-Host "`nMise a jour des cellules :" -ForegroundColor White
$updated = 0
$skipped = @()

foreach ($email in $matchedEmails) {
    $navKey = "$($email.Navire)|$($email.Voy)"
    $colKey = "$($email.Type)_$($email.Direction)"

    if (-not $navireMap.ContainsKey($navKey)) {
        $skipped += "Navire introuvable : $($email.Navire) $($email.Voy)"
        continue
    }
    if (-not $COLUMN_MAP.ContainsKey($colKey)) {
        $skipped += "Type/Direction inconnu : $($email.Type) $($email.Direction)"
        continue
    }

    $row = $navireMap[$navKey]
    $col = $COLUMN_MAP[$colKey]
    $dateVal = $email.Date
    $dateStr = $dateVal.ToString("dd/MM/yyyy")

    $cell = $ws.Cells($row, $col)
    $cell.Value2 = $dateVal
    $cell.NumberFormat = "DD/MM/YYYY"

    Write-Host ("  [OK] [{0} {1}] {2} {3}  ->  Ligne {4}, Col {5} = {6}" -f `
            $email.Type, $email.Direction, $email.Navire, $email.Voy, $row, $col, $dateStr) -ForegroundColor Green
    $updated++
}

# Rapport des elements non traites
if ($skipped.Count -gt 0) {
    Write-Host "`nElements non traites :" -ForegroundColor Yellow
    $skipped | ForEach-Object { Write-Host "  $_" -ForegroundColor Yellow }
}

# ── Sauvegarde et fermeture ───────────────────────────────────
if ($updated -gt 0) {
    $wb.Save()
    Write-Host "`n$updated cellule(s) mise(s) a jour. Fichier sauvegarde." -ForegroundColor Green
    Show-Info "Mise a jour terminee" "$updated cellule(s) mise(s) a jour avec succes !`n`nFichier sauvegarde :`n$(Split-Path $excelPath -Leaf)"
}
else {
    Write-Host "`nAucune cellule mise a jour." -ForegroundColor Yellow
    Show-Warning "Aucune mise a jour" "Aucun navire correspondant n'a ete trouve dans Excel."
}

$wb.Close($false)
$xlApp.Quit()

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws)   | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)   | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xlApp) | Out-Null

Write-Host "`nTermine." -ForegroundColor Cyan
Start-Sleep -Seconds 2
