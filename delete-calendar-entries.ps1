#region Description
<#
       .NOTES
       ==============================================================================
       Created on:         2026/03/11
       Created by:         Drago Petrovic
       Organization:       dotCLOUD Solutions
       Filename:           delete-calendar-entries.ps1
       Current version:    V1.0

       Find us on:
             * Website:         https://www.msb365.net
             * Technet:         https://social.technet.microsoft.com/Profile/MSB365
             * LinkedIn:        https://www.linkedin.com/in/drago-petrovic/
             * MVP Profile:     https://mvp.microsoft.com/de-de/PublicProfile/5003446
       ==============================================================================

       .DESCRIPTION
       Automate Microsoft 365 User Offboarding with PowerShell


       .NOTES
       If the original mailbox no longer exists, we must use the global Compliance Search via PowerShell.
       This searches the entire tenant (the so-called "sledgehammer approach"). It is technically not possible to select individual user calendars and filter them via checkboxes using this method.
       The subsequent delete command ("Purge") always removes the found meetings globally from all calendars.

       .EXAMPLE
       .\delete-calendar-entries.ps1

       .COPYRIGHT
       Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"),
       to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense,
       and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

       The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

       THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
       FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY,
       WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.
       ===========================================================================
       .CHANGE LOG
             V1.00, 2026/03/11 - DrPe - Initial version
             V1.01, 2026/03/11 - DrPe - Fixed: $Search.Items (was .ItemCount), DialogResult enum comparison, DoEvents() order in polling loops

--- keep it simple, but significant ---

--- by MSB365 Blog ---

#>
#endregion
##############################################################################################################
[cmdletbinding()]
param(
[switch]$accepteula,
[switch]$v)

###############################################################################
#Script Name variable
$Scriptname = "Delete Calendar entries"
$RKEY = "MSB365_DeleteCalendarEntries"
###############################################################################

[void][System.Reflection.Assembly]::Load('System.Drawing, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a')
[void][System.Reflection.Assembly]::Load('System.Windows.Forms, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089')

function ShowEULAPopup($mode)
{
    $EULA = New-Object -TypeName System.Windows.Forms.Form
    $richTextBox1 = New-Object System.Windows.Forms.RichTextBox
    $btnAcknowledge = New-Object System.Windows.Forms.Button
    $btnCancel = New-Object System.Windows.Forms.Button

    $EULA.SuspendLayout()
    $EULA.Name = "MIT"
    $EULA.Text = "$Scriptname - License Agreement"

    $richTextBox1.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right
    $richTextBox1.Location = New-Object System.Drawing.Point(12,12)
    $richTextBox1.Name = "richTextBox1"
    $richTextBox1.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Vertical
    $richTextBox1.Size = New-Object System.Drawing.Size(776, 397)
    $richTextBox1.TabIndex = 0
    $richTextBox1.ReadOnly=$True
    $richTextBox1.Add_LinkClicked({Start-Process -FilePath $_.LinkText})
    $richTextBox1.Rtf = @"
{\rtf1\ansi\ansicpg1252\deff0\nouicompat{\fonttbl{\f0\fswiss\fprq2\fcharset0 Segoe UI;}{\f1\fnil\fcharset0 Calibri;}{\f2\fnil\fcharset0 Microsoft Sans Serif;}}
{\colortbl ;\red0\green0\blue255;}
{\*\generator Riched20 10.0.19041}{\*\mmathPr\mdispDef1\mwrapIndent1440 }\viewkind4\uc1
\pard\widctlpar\f0\fs19\lang1033 MSB365 SOFTWARE MIT LICENSE\par
Copyright (c) 2026 Drago Petrovic\par
$Scriptname \par
\par
{\pict{\*\picprop}\wmetafile8\picw26\pich26\picwgoal32000\pichgoal15
0100090000035000000000002700000000000400000003010800050000000b0200000000050000
000c0202000200030000001e000400000007010400040000000701040027000000410b2000cc00
010001000000000001000100000000002800000001000000010000000100010000000000000000
000000000000000000000000000000000000000000ffffff00000000ff040000002701ffff0300
00000000
}These license terms are an agreement between you and MSB365 (or one of its affiliates). IF YOU COMPLY WITH THESE LICENSE TERMS, YOU HAVE THE RIGHTS BELOW. BY USING THE SOFTWARE, YOU ACCEPT THESE TERMS.\par
\par
MIT License\par
{\pict{\*\picprop}\wmetafile8\picw26\pich26\picwgoal32000\pichgoal15
0100090000035000000000002700000000000400000003010800050000000b0200000000050000
000c0202000200030000001e000400000007010400040000000701040027000000410b2000cc00
010001000000000001000100000000002800000001000000010000000100010000000000000000
000000000000000000000000000000000000000000ffffff00000000ff040000002701ffff0300
00000000
}\par
\pard
{\pntext\f0 1.\tab}{\*\pn\pnlvlbody\pnf0\pnindent0\pnstart1\pndec{\pntxta.}}
\fi-360\li360 Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions: \par
\pard\widctlpar\par
\pard\widctlpar\li360 The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.\par
\par
\pard\widctlpar\fi-360\li360 2.\tab THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. \par
\pard\widctlpar\par
\pard\widctlpar\fi-360\li360 3.\tab IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE. \par
\pard\widctlpar\par
\pard\widctlpar\fi-360\li360 4.\tab DISCLAIMER OF WARRANTY. THE SOFTWARE IS PROVIDED \ldblquote AS IS,\rdblquote  WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL MSB365 OR ITS LICENSORS BE LIABLE FOR ANY DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THE SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.\par
\pard\widctlpar\par
\pard\widctlpar\fi-360\li360\qj 5.\tab LIMITATION ON AND EXCLUSION OF DAMAGES. IF YOU HAVE ANY BASIS FOR RECOVERING DAMAGES DESPITE THE PRECEDING DISCLAIMER OF WARRANTY, YOU CAN RECOVER FROM MICROSOFT AND ITS SUPPLIERS ONLY DIRECT DAMAGES UP TO U.S. $1.00. YOU CANNOT RECOVER ANY OTHER DAMAGES, INCLUDING CONSEQUENTIAL, LOST PROFITS, SPECIAL, INDIRECT, OR INCIDENTAL DAMAGES. This limitation applies to (i) anything related to the Software, services, content (including code) on third party Internet sites, or third party applications; and (ii) claims for breach of contract, warranty, guarantee, or condition; strict liability, negligence, or other tort; or any other claim; in each case to the extent permitted by applicable law. It also applies even if MSB365 knew or should have known about the possibility of the damages. The above limitation or exclusion may not apply to you because your state, province, or country may not allow the exclusion or limitation of incidental, consequential, or other damages.\par
\pard\widctlpar\par
\pard\widctlpar\fi-360\li360\qj 6.\tab ENTIRE AGREEMENT. This agreement, and any other terms MSB365 may provide for supplements, updates, or third-party applications, is the entire agreement for the software.\par
\pard\widctlpar\qj\par
\pard\widctlpar\fi-360\li360\qj 7.\tab A complete script documentation can be found on the website https://www.msb365.net.\par
\pard\widctlpar\par
\pard\sa200\sl276\slmult1\f1\fs22\lang9\par
\pard\f2\fs17\lang2057\par
}
"@
    $richTextBox1.BackColor = [System.Drawing.Color]::White
    $btnAcknowledge.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnAcknowledge.Location = New-Object System.Drawing.Point(544, 415)
    $btnAcknowledge.Name = "btnAcknowledge";
    $btnAcknowledge.Size = New-Object System.Drawing.Size(119, 23)
    $btnAcknowledge.TabIndex = 1
    $btnAcknowledge.Text = "Accept"
    $btnAcknowledge.UseVisualStyleBackColor = $True
    $btnAcknowledge.Add_Click({$EULA.DialogResult=[System.Windows.Forms.DialogResult]::Yes})

    $btnCancel.Anchor = [System.Windows.Forms.AnchorStyles]::Bottom -bor [System.Windows.Forms.AnchorStyles]::Right
    $btnCancel.Location = New-Object System.Drawing.Point(669, 415)
    $btnCancel.Name = "btnCancel"
    $btnCancel.Size = New-Object System.Drawing.Size(119, 23)
    $btnCancel.TabIndex = 2
    if($mode -ne 0)
    {
   $btnCancel.Text = "Close"
    }
    else
    {
   $btnCancel.Text = "Decline"
    }
    $btnCancel.UseVisualStyleBackColor = $True
    $btnCancel.Add_Click({$EULA.DialogResult=[System.Windows.Forms.DialogResult]::No})

    $EULA.AutoScaleDimensions = New-Object System.Drawing.SizeF(6.0, 13.0)
    $EULA.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $EULA.ClientSize = New-Object System.Drawing.Size(800, 450)
    $EULA.Controls.Add($btnCancel)
    $EULA.Controls.Add($richTextBox1)
    if($mode -ne 0)
    {
   $EULA.AcceptButton=$btnCancel
    }
    else
    {
        $EULA.Controls.Add($btnAcknowledge)
   $EULA.AcceptButton=$btnAcknowledge
        $EULA.CancelButton=$btnCancel
    }
    $EULA.ResumeLayout($false)
    $EULA.Size = New-Object System.Drawing.Size(800, 650)

    Return ($EULA.ShowDialog())
}

function ShowEULAIfNeeded($toolName, $mode)
{
$eulaRegPath = "HKCU:Software\Microsoft\$RKEY"
$eulaAccepted = "No"
$eulaValue = $toolName + " EULA Accepted"
if(Test-Path $eulaRegPath)
{
$eulaRegKey = Get-Item $eulaRegPath
$eulaAccepted = $eulaRegKey.GetValue($eulaValue, "No")
}
else
{
$eulaRegKey = New-Item $eulaRegPath
}
if($mode -eq 2) # silent accept
{
$eulaAccepted = "Yes"
        $ignore = New-ItemProperty -Path $eulaRegPath -Name $eulaValue -Value $eulaAccepted -PropertyType String -Force
}
else
{
if($eulaAccepted -eq "No")
{
$eulaAccepted = ShowEULAPopup($mode)
if($eulaAccepted -eq [System.Windows.Forms.DialogResult]::Yes)
{
        $eulaAccepted = "Yes"
        $ignore = New-ItemProperty -Path $eulaRegPath -Name $eulaValue -Value $eulaAccepted -PropertyType String -Force
}
}
}
return $eulaAccepted
}

if ($accepteula)
    {
         ShowEULAIfNeeded "DS Authentication Scripts:" 2
         "EULA Accepted"
    }
else
    {
        $eulaAccepted = ShowEULAIfNeeded "DS Authentication Scripts:" 0
        if($eulaAccepted -ne "Yes")
            {
                "EULA Declined"
                exit
            }
         "EULA Accepted"
    }

#-------------------

# --- 0. STA-Wachhund (Verhindert Abstürze beim Login) ---
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    if ($MyInvocation.MyCommand.Path) {
        powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File $MyInvocation.MyCommand.Path
        exit
    } else {
        Write-Host "Bitte führen Sie dieses Skript als .ps1 Datei aus (Rechtsklick -> Mit PowerShell ausführen)." -ForegroundColor Red
        exit
    }
}

# --- 1. Erforderliche Module & Versions-Check ---
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Prüfen, ob das Modul in der korrekten Version (>= 3.9.0) vorliegt, da Microsoft sonst den Search-Login blockiert
$minVersion = [version]"3.9.0"
$exoModule = Get-Module -ListAvailable ExchangeOnlineManagement | Sort-Object Version -Descending | Select-Object -First 1

if (-not $exoModule -or $exoModule.Version -lt $minVersion) {
    $msg = "The 'ExchangeOnlineManagement' module is missing or outdated (v3.9.0+ required).`n`n" +
           "Please open PowerShell as Administrator and run:`n" +
           "Install-Module ExchangeOnlineManagement -Force -AllowClobber"
    [System.Windows.Forms.MessageBox]::Show($msg, "Module Update Required", 0, 16)
    exit
}

# --- 2. Globale Variablen & Logo laden ---
$global:Connected = $false
$global:SearchName = ""
$global:ItemCount = 0

$logoImage = $null
try {
    $logoUrl = "https://source.dotcloud.expert/wp-content/uploads/2025/11/logo.png"
    $webClient = New-Object System.Net.WebClient
    $imageBytes = $webClient.DownloadData($logoUrl)
    $imageStream = New-Object System.IO.MemoryStream($imageBytes, 0, $imageBytes.Length)
    $logoImage = [System.Drawing.Image]::FromStream($imageStream)
} catch {}

# --- 3. GUI Generator Funktion ---
function Show-CleanupGUI {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = "Exchange Online - Orphaned Meeting Cleanup"
    $form.Size = New-Object System.Drawing.Size(500,600)
    $form.StartPosition = "CenterScreen"
    $form.BackColor = [System.Drawing.Color]::White
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 10)

    # Logo
    $pictureBox = New-Object System.Windows.Forms.PictureBox
    $pictureBox.Location = New-Object System.Drawing.Point(20, 20)
    $pictureBox.Size = New-Object System.Drawing.Size(440, 100)
    $pictureBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    if ($logoImage) { $pictureBox.Image = $logoImage } else { $pictureBox.BackColor = [System.Drawing.Color]::LightGray }
    $form.Controls.Add($pictureBox)

    # Status Label
    $global:statusLabel = New-Object System.Windows.Forms.Label
    $global:statusLabel.Location = New-Object System.Drawing.Point(20, 140)
    $global:statusLabel.Size = New-Object System.Drawing.Size(440, 40)
    if ($global:Connected) {
        $global:statusLabel.Text = "Status: Connected! Please enter subject."
        $global:statusLabel.ForeColor = [System.Drawing.Color]::Green
    } else {
        $global:statusLabel.Text = "Status: Please connect to Exchange Online."
        $global:statusLabel.ForeColor = [System.Drawing.Color]::DarkBlue
    }
    $form.Controls.Add($global:statusLabel)

    # Connect Button
    $btnConnect = New-Object System.Windows.Forms.Button
    $btnConnect.Location = New-Object System.Drawing.Point(20, 190)
    $btnConnect.Size = New-Object System.Drawing.Size(440, 40)
    if ($global:Connected) {
        $btnConnect.Text = "1. Connected"
        $btnConnect.BackColor = [System.Drawing.Color]::Green
        $btnConnect.Enabled = $false
    } else {
        $btnConnect.Text = "1. Connect (Modern Auth)"
        $btnConnect.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 212)
    }
    $btnConnect.ForeColor = [System.Drawing.Color]::White
    $btnConnect.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $form.Controls.Add($btnConnect)

    # Subject Input
    $lblSubject = New-Object System.Windows.Forms.Label
    $lblSubject.Location = New-Object System.Drawing.Point(20, 250)
    $lblSubject.Size = New-Object System.Drawing.Size(440, 20)
    $lblSubject.Text = "Subject of the recurring meeting (Exact):"
    $form.Controls.Add($lblSubject)

    $global:txtSubject = New-Object System.Windows.Forms.TextBox
    $global:txtSubject.Location = New-Object System.Drawing.Point(20, 275)
    $global:txtSubject.Size = New-Object System.Drawing.Size(440, 30)
    $global:txtSubject.Enabled = $global:Connected
    $form.Controls.Add($global:txtSubject)

    # Search Button
    $global:btnSearch = New-Object System.Windows.Forms.Button
    $global:btnSearch.Location = New-Object System.Drawing.Point(20, 315)
    $global:btnSearch.Size = New-Object System.Drawing.Size(440, 40)
    $global:btnSearch.Text = "2. Search Meetings"
    if ($global:Connected) {
        $global:btnSearch.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 212)
        $global:btnSearch.ForeColor = [System.Drawing.Color]::White
    } else {
        $global:btnSearch.BackColor = [System.Drawing.Color]::LightGray
    }
    $global:btnSearch.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $global:btnSearch.Enabled = $global:Connected
    $form.Controls.Add($global:btnSearch)

    # Delete Button
    $global:btnDelete = New-Object System.Windows.Forms.Button
    $global:btnDelete.Location = New-Object System.Drawing.Point(20, 370)
    $global:btnDelete.Size = New-Object System.Drawing.Size(440, 40)
    $global:btnDelete.Text = "3. Globally delete all found meetings"
    $global:btnDelete.BackColor = [System.Drawing.Color]::LightGray
    $global:btnDelete.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $global:btnDelete.Enabled = $false
    $form.Controls.Add($global:btnDelete)

    # --- Event Handler ---

    $btnConnect.Add_Click({
        # Schließt das GUI kurzzeitig, um den Login durchzuführen
        $form.DialogResult = [System.Windows.Forms.DialogResult]::Retry
        $form.Close()
    })

    $global:btnSearch.Add_Click({
        $inputSubject = $global:txtSubject.Text.Trim()

        if ([string]::IsNullOrWhiteSpace($inputSubject)) {
            [System.Windows.Forms.MessageBox]::Show("Please enter a subject before searching.", "Input Missing")
            return
        }

        $global:SearchName = "GUI_Cleanup_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
        $global:statusLabel.Text = "Status: Searching... please wait."
        $global:statusLabel.ForeColor = [System.Drawing.Color]::DarkOrange
        $global:btnSearch.Enabled = $false
        $global:txtSubject.Enabled = $false
        [System.Windows.Forms.Application]::DoEvents()

        try {
            New-ComplianceSearch -Name $global:SearchName -ExchangeLocation All -ContentMatchQuery "kind:meetings AND subject:`"$inputSubject`"" | Out-Null
            Start-ComplianceSearch -Identity $global:SearchName | Out-Null

            do {
                # FIX #3: Sleep first, then query, then refresh UI
                Start-Sleep -Seconds 3
                $Search = Get-ComplianceSearch -Identity $global:SearchName
                [System.Windows.Forms.Application]::DoEvents()
            } while ($Search.Status -ne "Completed" -and $Search.Status -ne "Failed")

            if ($Search.Status -eq "Completed") {
                # FIX #1: Correct property name is .Items, not .ItemCount
                $global:ItemCount = $Search.Items
                $global:statusLabel.Text = "Status: Search finished. $($global:ItemCount) items found."
                $global:statusLabel.ForeColor = [System.Drawing.Color]::Green
                if ($global:ItemCount -gt 0) {
                    $global:btnDelete.Enabled = $true
                    $global:btnDelete.BackColor = [System.Drawing.Color]::DarkRed
                    $global:btnDelete.ForeColor = [System.Drawing.Color]::White
                } else {
                    $global:btnSearch.Enabled = $true
                    $global:txtSubject.Enabled = $true
                }
            } else {
                $global:statusLabel.Text = "Status: Search failed."
                $global:statusLabel.ForeColor = [System.Drawing.Color]::Red
                $global:btnSearch.Enabled = $true
                $global:txtSubject.Enabled = $true
            }
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Search failed: " + $_.Exception.Message, "Error", 0, 16)
            $global:btnSearch.Enabled = $true
            $global:txtSubject.Enabled = $true
        }
    })

    $global:btnDelete.Add_Click({
        $confirm = [System.Windows.Forms.MessageBox]::Show("Permanently delete $($global:ItemCount) items?", "Confirmation", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)

        # FIX #2: Compare with enum value, not string "Yes"
        if ($confirm -eq [System.Windows.Forms.DialogResult]::Yes) {
            $global:statusLabel.Text = "Status: Purging... this can take a while."
            $global:statusLabel.ForeColor = [System.Drawing.Color]::DarkOrange
            $global:btnDelete.Enabled = $false
            [System.Windows.Forms.Application]::DoEvents()

            try {
                New-ComplianceSearchAction -SearchName $global:SearchName -Purge -PurgeType HardDelete | Out-Null
                $ActionName = "${global:SearchName}_Purge"
                do {
                    # FIX #3: Sleep first, then query, then refresh UI
                    Start-Sleep -Seconds 3
                    $Action = Get-ComplianceSearchAction -Identity $ActionName
                    [System.Windows.Forms.Application]::DoEvents()
                } while ($Action.Status -ne "Completed" -and $Action.Status -ne "Failed")

                # HTML Report generieren
                $adminName = $env:USERNAME
                $dateString = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

                $htmlLog = @"
<!DOCTYPE html>
<html>
<head>
<style>
    body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f4f4; color: #333; }
    .container { width: 80%; margin: 40px auto; background: #fff; padding: 20px; box-shadow: 0 0 10px rgba(0,0,0,0.1); border-radius: 8px; }
    h2 { color: #0078D4; }
    table { width: 100%; border-collapse: collapse; margin-top: 20px; }
    th, td { padding: 12px; border: 1px solid #ddd; text-align: left; }
    th { background-color: #0078D4; color: white; }
</style>
</head>
<body>
<div class="container">
    <h2>Meeting Cleanup Report</h2>
    <p>This report was generated automatically.</p>
    <table>
        <tr><th>Executed by (Local User)</th><td>$adminName</td></tr>
        <tr><th>Date / Time</th><td>$dateString</td></tr>
        <tr><th>Searched Subject</th><td>$($global:txtSubject.Text)</td></tr>
        <tr><th>Number of deleted items (Global)</th><td>$($global:ItemCount)</td></tr>
        <tr><th>Action</th><td>Hard Delete (Purge)</td></tr>
        <tr><th>Compliance Search Name</th><td>$global:SearchName</td></tr>
    </table>
</div>
</body>
</html>
"@
                $timestampFile = Get-Date -Format "yyyyMMdd_HHmm"
                $fileName = "CleanupReport_$timestampFile.html"
                $savePath = [System.IO.Path]::Combine([Environment]::GetFolderPath("Desktop"), $fileName)

                $htmlLog | Out-File -FilePath $savePath -Encoding UTF8

                [System.Windows.Forms.MessageBox]::Show("Success! Report saved to Desktop: $savePath", "Done", 0, 64)

                # Aufräumen der Jobs bei Microsoft
                Remove-ComplianceSearchAction -Identity $ActionName -Confirm:$false -ErrorAction SilentlyContinue
                Remove-ComplianceSearch -Identity $global:SearchName -Confirm:$false -ErrorAction SilentlyContinue

                $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
                $form.Close()
            } catch {
                [System.Windows.Forms.MessageBox]::Show("Error: " + $_.Exception.Message, "Error", 0, 16)
            }
        }
    })

    return $form
}

# --- 4. Main Controller Loop ---
while ($true) {
    $form = Show-CleanupGUI
    $result = $form.ShowDialog()

    if ($result -eq [System.Windows.Forms.DialogResult]::Retry) {

        # Zerstört den WinForms-Ghost, damit der MFA Login funktioniert
        [System.Threading.SynchronizationContext]::SetSynchronizationContext($null)

        Write-Host "Opening Login..." -ForegroundColor Cyan
        try {
            Import-Module ExchangeOnlineManagement

            # Login mit dem zwingend erforderlichen Parameter für die Purview/Compliance-Suche
            Connect-IPPSSession -EnableSearchOnlySession -ErrorAction Stop

            $global:Connected = $true
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Login failed: " + $_.Exception.Message, "Error", 0, 16)
        }
        $form.Dispose()
    } else {
        $form.Dispose()
        break
    }
}

