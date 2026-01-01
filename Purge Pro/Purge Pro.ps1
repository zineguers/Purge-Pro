Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, System.Drawing

function Pump-UI { [System.Windows.Forms.Application]::DoEvents() }

$ConfigFile = Join-Path $env:APPDATA "O365SearchTool_Config.xml"
function Save-Config { param($Data) try { $Data | Export-Clixml $ConfigFile } catch {} }
function Get-Config { if (Test-Path $ConfigFile) { try { return Import-Clixml $ConfigFile } catch { return $null } } }

$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="[Purge Pro]" Height="750" Width="550" 
        AllowsTransparency="True" WindowStyle="None" Background="Transparent" WindowStartupLocation="CenterScreen">
    <Border CornerRadius="20" Background="#1C1C1E" BorderBrush="#3A3A3C" BorderThickness="1">
        <Border.Effect><DropShadowEffect BlurRadius="15" Color="#000000" Opacity="0.1" ShadowDepth="5"/></Border.Effect>
        <Grid>
            <Grid VerticalAlignment="Top" Margin="30,25,30,0">
                <StackPanel>
                    <TextBlock Text="[Purge Pro]" FontSize="26" FontWeight="Bold" Foreground="#FFFFFF"/>
                    <TextBlock Name="StatusTxt" Text="System Ready" FontSize="11" Foreground="#AEAEB2" Margin="2,0,0,0"/>
                </StackPanel>
                <Button Name="BtnClose" Content="Exit" HorizontalAlignment="Right" VerticalAlignment="Top" Background="Transparent" BorderThickness="0" Foreground="#AEAEB2" Cursor="Hand" FontSize="12">
                    <Button.Style>
                        <Style TargetType="Button">
                            <Setter Property="Foreground" Value="#FF0000"/>
                            <Style.Triggers>
                                <Trigger Property="IsMouseOver" Value="True">
                                    <Setter Property="Foreground" Value="#FFFFFF"/>
                                </Trigger>
                            </Style.Triggers>
                        </Style>
                    </Button.Style>
                </Button>
            </Grid>

            <StackPanel Margin="30,85,30,0">
                <TextBlock Text="TENANT ID" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2" Margin="5,0,0,3"/>
                <TextBox Name="TxtTenant" Height="32" Background="#2C2C2E" BorderBrush="#3A3A3C" VerticalContentAlignment="Center" Margin="0,0,0,8" Foreground="#FFFFFF"/>
                <TextBlock Text="CLIENT ID" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2" Margin="5,0,0,3"/>
                <TextBox Name="TxtClient" Height="32" Background="#2C2C2E" BorderBrush="#3A3A3C" VerticalContentAlignment="Center" Margin="0,0,0,8" Foreground="#FFFFFF"/>
                <TextBlock Text="CLIENT SECRET" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2" Margin="5,0,0,3"/>
                <PasswordBox Name="TxtSecret" Height="32" Background="#2C2C2E" BorderBrush="#3A3A3C" VerticalContentAlignment="Center" Margin="0,0,0,10" Foreground="#FFFFFF"/>

                <Grid Margin="0,0,0,15">
                    <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
                    <Button Name="BtnClear" Grid.Column="0" Content="Clear" Height="25" BorderThickness="0" Margin="0,0,5,0" Cursor="Hand" Foreground="#FFFFFF">
                        <Button.Style>
                            <Style TargetType="Button">
                                <Setter Property="Background" Value="#3A3A3C"/>
                                <Setter Property="Foreground" Value="#FFFFFF"/>
                                <Style.Triggers>
                                    <Trigger Property="IsMouseOver" Value="True">
                                        <Setter Property="Background" Value="#333333"/>
                                        <Setter Property="Foreground" Value="#FFFFFF"/>
                                    </Trigger>
                                </Style.Triggers>
                            </Style>
                        </Button.Style>
                    </Button>
                    <Button Name="BtnTest" Grid.Column="1" Content="Verify Connection" Height="25" BorderThickness="0" Margin="5,0,0,0" Cursor="Hand" Foreground="White">
                        <Button.Style>
                            <Style TargetType="Button">
                                <Setter Property="Background" Value="#5e5cff"/>
                                <Setter Property="Foreground" Value="#FFFFFF"/>
                                <Style.Triggers>
                                    <Trigger Property="IsMouseOver" Value="True">
                                        <Setter Property="Background" Value="#5e5cff"/>
                                        <Setter Property="Foreground" Value="#ffffff"/>
                                    </Trigger>
                                </Style.Triggers>
                            </Style>
                        </Button.Style>
                    </Button>
                </Grid>

                <Rectangle Height="1" Fill="#3A3A3C" Margin="0,5,0,15"/>

                <TextBlock Text="TARGET MAILBOXES (Leave empty for all)" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2" Margin="5,0,0,3"/>
                <TextBox Name="TxtMailbox" Height="32" Background="#2C2C2E" BorderBrush="#3A3A3C" VerticalContentAlignment="Center" Margin="0,0,0,10" Foreground="#FFFFFF"/>

                <Grid Margin="0,0,0,10">
                    <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition/></Grid.ColumnDefinitions>
                    <StackPanel Grid.Column="0" Margin="0,0,8,0">
                        <TextBlock Text="SUBJECT" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2" Margin="5,0,0,3"/>
                        <TextBox Name="TxtSubject" Height="32" Background="#2C2C2E" BorderBrush="#3A3A3C" VerticalContentAlignment="Center" Foreground="#FFFFFF"/>
                    </StackPanel>
                    <StackPanel Grid.Column="1" Margin="8,0,0,0">
                        <TextBlock Text="SENDER" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2" Margin="5,0,0,3"/>
                        <TextBox Name="TxtSender" Height="32" Background="#2C2C2E" BorderBrush="#3A3A3C" VerticalContentAlignment="Center" Foreground="#FFFFFF"/>
                    </StackPanel>
                </Grid>

                <TextBlock Text="FOLDER SCOPE" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2" Margin="5,0,0,3"/>
                <ComboBox Name="CbScope" Height="32" Margin="0,0,0,10" Background="White" Foreground="Black" VerticalContentAlignment="Center" HorizontalContentAlignment="Left">
                    <ComboBox.ItemContainerStyle>
                        <Style TargetType="ComboBoxItem">
                            <Setter Property="VerticalContentAlignment" Value="Center"/>
                            <Setter Property="HorizontalContentAlignment" Value="Left"/>
                            <Setter Property="Foreground" Value="Black"/>
                            <Setter Property="Background" Value="White"/>
                        </Style>
                    </ComboBox.ItemContainerStyle>
                    <ComboBoxItem Content="Inbox" IsSelected="True"/>
                    <ComboBoxItem Content="All folders"/>
                    <ComboBoxItem Content="Sent Items"/>
                    <ComboBoxItem Content="Junk Email"/>
                    <ComboBoxItem Content="Deleted Items"/>
                </ComboBox>

                <Border Background="#2C2C2E" CornerRadius="10" Padding="12,8" Margin="0,5,0,15">
                    <StackPanel>
                        <Grid><TextBlock Text="DATE RANGE" FontSize="9" FontWeight="Bold" Foreground="#AEAEB2"/><CheckBox Name="ChkDates" HorizontalAlignment="Right"/></Grid>
                        <StackPanel Name="DatePanel" IsEnabled="False" Orientation="Horizontal" Margin="0,8,0,0" HorizontalAlignment="Center">
                            <DatePicker Name="DtStart" Width="115"/><TextBlock Text="→" VerticalAlignment="Center" Margin="12,0" Foreground="#AEAEB2"/><DatePicker Name="DtEnd" Width="115"/>
                        </StackPanel>
                    </StackPanel>
                </Border>
                <ProgressBar Name="ProgBar" Height="3" Foreground="#0A84FF" Background="#3A3A3C" BorderThickness="0"/>
            </StackPanel>

            <Grid VerticalAlignment="Bottom" Margin="30">
                <Grid.ColumnDefinitions><ColumnDefinition Width="2*"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
                <Button Name="BtnRun" Grid.Column="0" Height="50" Cursor="Hand" Margin="0,0,5,0">
                    <Button.Template>
                        <ControlTemplate TargetType="Button">
                            <Border x:Name="border" Background="#0A84FF" CornerRadius="12">
                                <TextBlock x:Name="textBlock" Text="START SEARCH" Foreground="White" FontWeight="Bold" VerticalAlignment="Center" HorizontalAlignment="Center"/>
                            </Border>
                            <ControlTemplate.Triggers>
                                <Trigger Property="IsMouseOver" Value="True">
                                    <Setter TargetName="border" Property="Background" Value="#4c49ff"/>
                                    <Setter TargetName="textBlock" Property="Foreground" Value="#ffffff"/>
                                </Trigger>
                            </ControlTemplate.Triggers>
                        </ControlTemplate>
                    </Button.Template>
                </Button>
                <Button Name="BtnStop" Grid.Column="1" Height="50" Cursor="Hand" Margin="5,0,0,0" IsEnabled="False">
                    <Button.Template>
                        <ControlTemplate TargetType="Button">
                            <Border x:Name="border" Background="#ffada9" CornerRadius="12">
                                <TextBlock x:Name="textBlock" Text="STOP" Foreground="White" FontWeight="Bold" VerticalAlignment="Center" HorizontalAlignment="Center"/>
                            </Border>
                            <ControlTemplate.Triggers>
                                <Trigger Property="IsMouseOver" Value="True">
                                    <Setter TargetName="border" Property="Background" Value="#FF6961"/>
                                    <Setter TargetName="textBlock" Property="Foreground" Value="#000000"/>
                                </Trigger>
                            </ControlTemplate.Triggers>
                        </ControlTemplate>
                    </Button.Template>
                </Button>
            </Grid>
        </Grid>
    </Border>
</Window>
"@

try {
    $reader = New-Object System.Xml.XmlNodeReader ([xml]$xaml)
    $window = [Windows.Markup.XamlReader]::Load($reader)
} catch {
    [System.Windows.Forms.MessageBox]::Show("XAML Load Error: $($_.Exception.Message)")
    exit
}

$status = $window.FindName("StatusTxt")
$prog   = $window.FindName("ProgBar")
$chkDates = $window.FindName("ChkDates")
$dtStart  = $window.FindName("DtStart")
$dtEnd    = $window.FindName("DtEnd")
$datePanel = $window.FindName("DatePanel")
$btnRun = $window.FindName("BtnRun")
$btnStop = $window.FindName("BtnStop")

# Config
$conf = Get-Config

# Events
$window.FindName("BtnClose").Add_Click({ $window.Close() })
$window.Add_MouseLeftButtonDown({ $window.DragMove() })

# Date Range
$chkDates.Add_Checked({
    $datePanel.IsEnabled = $true
    $today = [DateTime]::Today
    $dtStart.SelectedDate = $today
    $dtStart.DisplayDate = $today
    $dtEnd.SelectedDate = $today
    $dtEnd.DisplayDate = $today
    $dtStart.Focus()
})
$chkDates.Add_Unchecked({
    $datePanel.IsEnabled = $false
    $dtStart.SelectedDate = $null
    $dtEnd.SelectedDate = $null
})

$window.FindName("BtnClear").Add_Click({
    $window.FindName("TxtTenant").Text = ""
    $window.FindName("TxtClient").Text = ""
    $window.FindName("TxtSecret").Password = ""
    $status.Text = "Form reset."
})

$window.FindName("BtnTest").Add_Click({
    $tid = $window.FindName("TxtTenant").Text.Trim()
    $cid = $window.FindName("TxtClient").Text.Trim()
    $sec = $window.FindName("TxtSecret").Password.Trim()
    if (!$tid -or !$cid -or !$sec) { [System.Windows.Forms.MessageBox]::Show("Credentials required."); return }
    
    $status.Text = "Testing Connection..."
    Pump-UI
    try {
        $body = @{ grant_type="client_credentials"; scope="https://graph.microsoft.com/.default"; client_id=$cid; client_secret=$sec }
        $auth = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$tid/oauth2/v2.0/token" -Body $body
        $tk = $auth.access_token
        Invoke-RestMethod -Headers @{Authorization="Bearer $tk"} -Uri "https://graph.microsoft.com/v1.0/users?`$top=1" | Out-Null
        $status.Text = "Connection Successful!"
        [System.Windows.Forms.MessageBox]::Show("Connection Successful!", "Success")
    } catch {
        $status.Text = "Connection Failed."
        [System.Windows.Forms.MessageBox]::Show("Error: $($_.Exception.Message)", "Failed")
    }
})

# FULL RESULTS WINDOW - PREVIEW FIXED WITH YOUR OLD CODE
function Show-ResultsWindow {
    param($Results, $AccessToken)

    $resForm = New-Object Windows.Forms.Form
    $resForm.Text = "Search Results - $($Results.Count) items"
    $resForm.Size = New-Object Drawing.Size(1200, 750)
    $resForm.StartPosition = "CenterParent"
    $resForm.Font = New-Object Drawing.Font("Segoe UI", 10)

    $initialResults = $Results | Select-Object *

    function Refresh-ListView($listView, $data) {
        $listView.Items.Clear()
        $data | ForEach-Object {
            try { $displayDate = ([datetime]$_.Date).ToString("yyyy-MM-dd HH:mm:ss") } catch { $displayDate = [string]$_.Date }
            $lvi = New-Object System.Windows.Forms.ListViewItem($displayDate)
            $lvi.SubItems.Add([string]$_.User) | Out-Null
            $lvi.SubItems.Add([string]$_.Sender) | Out-Null
            $lvi.SubItems.Add([string]$_.Subject) | Out-Null
            $attText = if ($_.Attachments) { "Yes" } else { "No" }
            $lvi.SubItems.Add($attText) | Out-Null
            $readText = if ($_.ReadStatus) { "Read" } else { "Unread" }
            $lvi.SubItems.Add($readText) | Out-Null
            $lvi.Tag = $_
            $listView.Items.Add($lvi) | Out-Null
        }
    }

    # Your old hardened Add-HeaderField
    function Add-HeaderField {
        param(
            [System.Windows.Forms.Panel]$panel,
            [string]$label,
            [string]$value,
            [ref]$yPosition
        )
       
        $currentY = [int]$yPosition.Value
       
        $lbl = New-Object Windows.Forms.Label
        $lbl.Text = $label
        $lbl.Location = New-Object Drawing.Point(10, $currentY)
        $lbl.AutoSize = $true
        $lbl.Font = New-Object Drawing.Font("Segoe UI", 11, [System.Drawing.FontStyle]::Bold)
        $panel.Controls.Add($lbl)
       
        $txt = New-Object Windows.Forms.TextBox
        $txt.Text = $value
       
        $txtTop = $currentY - 3
        $txt.Location = New-Object Drawing.Point(100, $txtTop)
       
        $txtWidth = $panel.Width - 115
        $txt.Width = $txtWidth
       
        $txt.ReadOnly = $true
        $txt.BorderStyle = "None"
        $txt.BackColor = $panel.BackColor
        $txt.Anchor = "Top, Left, Right"
        $txt.Font = New-Object Drawing.Font("Segoe UI", 11)
        $panel.Controls.Add($txt)
       
        $yPosition.Value = [int]($currentY + 35)
    }

    $menuBar = New-Object System.Windows.Forms.MenuStrip
    $resForm.Controls.Add($menuBar)

    $fileMenu = New-Object System.Windows.Forms.ToolStripMenuItem("&File")
    $closeItem = New-Object System.Windows.Forms.ToolStripMenuItem("&Close")
    $closeItem.Add_Click({ $resForm.Close() })
    $fileMenu.DropDownItems.Add($closeItem) | Out-Null
    $menuBar.Items.Add($fileMenu) | Out-Null

    $selectItem = New-Object System.Windows.Forms.ToolStripMenuItem("&Select All")
    $selectItem.Add_Click({ foreach($i in $resList.Items){$i.Checked=$true} })
    $menuBar.Items.Add($selectItem) | Out-Null

    $deselectItem = New-Object System.Windows.Forms.ToolStripMenuItem("&Deselect All")
    $deselectItem.Add_Click({ foreach($i in $resList.Items){$i.Checked=$false} })
    $menuBar.Items.Add($deselectItem) | Out-Null

    $viewMenu = New-Object System.Windows.Forms.ToolStripMenuItem("&View")
    $sortItem = New-Object System.Windows.Forms.ToolStripMenuItem("Sort by Date: Recent to Oldest")
    $sortItem.Add_Click({ 
        $sorted = $Results | Sort-Object { try { [datetime]$_.Date } catch { [datetime]::MinValue } } -Descending
        Refresh-ListView $resList $sorted 
    })
    $viewMenu.DropDownItems.Add($sortItem) | Out-Null
    $resetItem = New-Object System.Windows.Forms.ToolStripMenuItem("Reset View")
    $resetItem.Add_Click({ Refresh-ListView $resList $initialResults })
    $viewMenu.DropDownItems.Add($resetItem) | Out-Null
    $menuBar.Items.Add($viewMenu) | Out-Null

    $resList = New-Object System.Windows.Forms.ListView
    $resList.View = "Details"
    $resList.FullRowSelect = $true
    $resList.GridLines = $true
    $resList.CheckBoxes = $true
    $resList.MultiSelect = $true
    $resList.Location = New-Object Drawing.Point(0, 25)
    $resList.Size = New-Object Drawing.Size(1180, 580)
    $resList.Anchor = "Top, Bottom, Left, Right"
    $resList.Columns.Add("Date", 160) | Out-Null
    $resList.Columns.Add("Mailbox", 250) | Out-Null
    $resList.Columns.Add("Sender", 250) | Out-Null
    $resList.Columns.Add("Subject", 400) | Out-Null
    $resList.Columns.Add("Att.", 60) | Out-Null
    $resList.Columns.Add("Status", 80) | Out-Null
    Refresh-ListView $resList $Results
    $resForm.Controls.Add($resList)

    $pnlBottom = New-Object Windows.Forms.Panel
    $pnlBottom.Height = 80
    $pnlBottom.Dock = "Bottom"
    $pnlBottom.BackColor = [System.Drawing.Color]::FromArgb(245, 245, 247)
    $resForm.Controls.Add($pnlBottom)

    # Left buttons
    $btnCsv = New-Object Windows.Forms.Button
    $btnCsv.Text = "Export All to CSV"
    $btnCsv.Location = New-Object Drawing.Point(20, 20)
    $btnCsv.Size = New-Object Drawing.Size(200, 45)
    $btnCsv.Font = New-Object Drawing.Font("Segoe UI", 10)
    $btnCsv.BackColor = [System.Drawing.Color]::LightGray
    $btnCsv.ForeColor = "Black"
    $btnCsv.Add_Click({
        $sfd = New-Object Windows.Forms.SaveFileDialog
        $sfd.Filter = "CSV Files (*.csv)|*.csv"
        $sfd.FileName = "PurgePro_Results.csv"
        if ($sfd.ShowDialog() -eq "OK") {
            $Results | Export-Csv -Path $sfd.FileName -NoTypeInformation
            [System.Windows.Forms.MessageBox]::Show("Exported successfully!", "Success")
        }
    })
    $pnlBottom.Controls.Add($btnCsv)

    $btnDownload = New-Object Windows.Forms.Button
    $btnDownload.Text = "Download Selected"
    $btnDownload.Location = New-Object Drawing.Point(240, 20)
    $btnDownload.Size = New-Object Drawing.Size(200, 45)
    $btnDownload.Font = New-Object Drawing.Font("Segoe UI", 10)
    $btnDownload.BackColor = [System.Drawing.Color]::LightGray
    $btnDownload.ForeColor = "Black"
    $btnDownload.Add_Click({
        if ($resList.CheckedItems.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show("Select items first."); return }
        $fbd = New-Object Windows.Forms.FolderBrowserDialog
        if ($fbd.ShowDialog() -ne "OK") { return }
        $count = 0
        $counter = 1
        foreach ($item in $resList.CheckedItems) {
            $m = $item.Tag
            try {
                $baseName = "{0}_{1}" -f ($m.User -split "@")[0], $m.MsgID.Substring(0,8)
                $fName = $baseName + ".eml"
                $fPath = Join-Path $fbd.SelectedPath $fName
                while (Test-Path $fPath) {
                    $fName = "{0}_{1}.eml" -f $baseName, $counter
                    $fPath = Join-Path $fbd.SelectedPath $fName
                    $counter++
                }
                Invoke-WebRequest -Uri "https://graph.microsoft.com/v1.0/users/$($m.User)/messages/$($m.MsgID)/`$value" -Headers @{Authorization="Bearer $AccessToken"} -OutFile $fPath
                $count++
            } catch {}
        }
        [System.Windows.Forms.MessageBox]::Show("Downloaded $count messages.")
    })
    $pnlBottom.Controls.Add($btnDownload)

    $btnPreview = New-Object Windows.Forms.Button
    $btnPreview.Text = "Preview"
    $btnPreview.Location = New-Object Drawing.Point(460, 20)
    $btnPreview.Size = New-Object Drawing.Size(200, 45)
    $btnPreview.Font = New-Object Drawing.Font("Segoe UI", 10)
    $btnPreview.BackColor = [System.Drawing.Color]::LightGray
    $btnPreview.ForeColor = "Black"
    $btnPreview.Add_Click({
        if ($resList.SelectedItems.Count -ne 1) {
            [System.Windows.Forms.MessageBox]::Show("Please select exactly one message to preview.", "Selection Error", "OK", "Warning")
            return
        }
        $item = $resList.SelectedItems[0]
        $msgData = $item.Tag
       
        try {
            $uri = "https://graph.microsoft.com/v1.0/users/$($msgData.User)/messages/$($msgData.MsgID)?`$select=subject,receivedDateTime,from,toRecipients,body"
            $msg = Invoke-RestMethod -Headers @{ Authorization = "Bearer $AccessToken" } -Uri $uri -ErrorAction Stop

            $prevForm = New-Object Windows.Forms.Form
            $prevForm.Text = "Message Preview"
            if ($msg.subject) { $prevForm.Text += " - $($msg.subject)" }
            $prevForm.Size = New-Object Drawing.Size(1000, 800)
            $prevForm.StartPosition = "CenterParent"
            $prevForm.MinimizeBox = $false
            $prevForm.MaximizeBox = $false
            $prevForm.Font = New-Object Drawing.Font("Segoe UI", 11)

            $pnlHeader = New-Object Windows.Forms.Panel
            $pnlHeader.Dock = "Top"
            $pnlHeader.Height = 180
            $pnlHeader.BackColor = [System.Drawing.Color]::WhiteSmoke
            $pnlHeader.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
            $prevForm.Controls.Add($pnlHeader)

            $toAddresses = ""
            if ($msg.toRecipients) {
                $toAddresses = ($msg.toRecipients | ForEach-Object {
                    if ([string]::IsNullOrWhiteSpace($_.emailAddress.address)) { $_.emailAddress.name } else { $_.emailAddress.address }
                }) -join "; "
            }
           
            $fromVal = $msg.from.emailAddress.address
            if ($fromVal -and $fromVal.StartsWith("/")) { $fromVal = $msg.from.emailAddress.name }

            $yPos = 15
            Add-HeaderField -panel $pnlHeader -label "Subject:" -value "$($msg.subject)" -yPosition ([ref]$yPos)
            Add-HeaderField -panel $pnlHeader -label "From:" -value "$fromVal" -yPosition ([ref]$yPos)
            Add-HeaderField -panel $pnlHeader -label "To:" -value "$toAddresses" -yPosition ([ref]$yPos)
           
            $dateStr = ""
            try { $dateStr = ([datetime]$msg.receivedDateTime).ToString("yyyy-MM-dd HH:mm:ss") } catch { $dateStr = "$($msg.receivedDateTime)" }
            Add-HeaderField -panel $pnlHeader -label "Date:" -value $dateStr -yPosition ([ref]$yPos)

            $pnlBody = New-Object Windows.Forms.Panel
            $pnlBody.Dock = "Fill"
            $pnlBody.Padding = New-Object System.Windows.Forms.Padding(5)
            $prevForm.Controls.Add($pnlBody)
            $pnlBody.BringToFront()

            if ($msg.body.contentType -eq "html") {
                $web = New-Object System.Windows.Forms.WebBrowser
                $web.Dock = "Fill"
                $htmlContent = "<!DOCTYPE html><html><head><style>body { font-family: 'Segoe UI', Arial, sans-serif; font-size: 14pt; }</style></head><body>" + $msg.body.content + "</body></html>"
                $web.DocumentText = $htmlContent
                $pnlBody.Controls.Add($web)
            } else {
                $txtPrev = New-Object Windows.Forms.TextBox
                $txtPrev.Multiline = $true
                $txtPrev.Dock = "Fill"
                $txtPrev.ScrollBars = "Vertical"
                $txtPrev.ReadOnly = $true
                $txtPrev.Text = $msg.body.content
                $txtPrev.Font = New-Object Drawing.Font("Consolas", 12)
                $pnlBody.Controls.Add($txtPrev)
            }
           
            [void]$prevForm.ShowDialog()
           
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Failed to fetch message details for preview:`r`n$($_.Exception.Message)", "Error", "OK", "Error")
        }
    })
    $pnlBottom.Controls.Add($btnPreview)

    # DELETE Selected - solo on the right
    $btnDel = New-Object Windows.Forms.Button
    $btnDel.Text = "DELETE Selected"
    $btnDel.Location = New-Object Drawing.Point(920, 20)
    $btnDel.Size = New-Object Drawing.Size(220, 45)
    $btnDel.Font = New-Object Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    $btnDel.BackColor = [System.Drawing.Color]::LightGray
    $btnDel.ForeColor = "Red"
    $btnDel.Add_Click({
        if ($resList.CheckedItems.Count -eq 0) { return }
        if ([System.Windows.Forms.MessageBox]::Show("Permanently delete $($resList.CheckedItems.Count) emails?", "Confirm", "YesNo") -eq "Yes") {
            $deleted = 0
            $itemsToRemove = $resList.CheckedItems | ForEach-Object { $_ }
            foreach ($row in $itemsToRemove) {
                $m = $row.Tag
                try {
                    Invoke-RestMethod -Method Delete -Headers @{Authorization="Bearer $AccessToken"} -Uri "https://graph.microsoft.com/v1.0/users/$($m.User)/messages/$($m.MsgID)"
                    $resList.Items.Remove($row)
                    $deleted++
                } catch {}
            }
            [System.Windows.Forms.MessageBox]::Show("Deleted $deleted messages.")
        }
    })
    $pnlBottom.Controls.Add($btnDel)

    $resForm.ShowDialog() | Out-Null
}

# START SEARCH - FULL WORKING VERSION
$window.FindName("BtnRun").Add_Click({
    $txtTenant = $window.FindName("TxtTenant")
    $txtClient = $window.FindName("TxtClient")
    $txtSecret = $window.FindName("TxtSecret")
    $chkDates  = $window.FindName("ChkDates")
    $dtStart   = $window.FindName("DtStart")
    $dtEnd     = $window.FindName("DtEnd")
    $cbScope   = $window.FindName("CbScope")
    $txtMailbox = $window.FindName("TxtMailbox")
    $txtSubject = $window.FindName("TxtSubject")
    $txtSender  = $window.FindName("TxtSender")

    $tid = $txtTenant.Text.Trim(); $cid = $txtClient.Text.Trim(); $sec = $txtSecret.Password.Trim()
    if (!$tid -or !$cid -or !$sec) { [System.Windows.Forms.MessageBox]::Show("Credentials required."); return }
    
    $status.Text = "Authenticating..."; Pump-UI

    try {
        $body = @{ grant_type="client_credentials"; scope="https://graph.microsoft.com/.default"; client_id=$cid; client_secret=$sec }
        $auth = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$tid/oauth2/v2.0/token" -Body $body
        $tk = $auth.access_token

        $users = @()
        $mbxInput = $txtMailbox.Text.Trim()
        if ($mbxInput) {
            $users = $mbxInput -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | ForEach-Object { [PSCustomObject]@{userPrincipalName=$_} }
        } else {
            $url = "https://graph.microsoft.com/v1.0/users?`$select=userPrincipalName"
            do {
                $r = Invoke-RestMethod -Headers @{Authorization="Bearer $tk"} -Uri $url
                $users += $r.value
                $url = $r.'@odata.nextLink'
            } while ($url)
        }

        if ($users.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("No mailboxes found to scan.")
            $status.Text = "Ready"; $prog.Value = 0
            return
        }

        $filterParts = @()
        if ($txtSubject.Text.Trim()) {
            $s = $txtSubject.Text.Trim() -replace "'","''"
            $filterParts += "contains(subject,'$s')"
        }

        $senders = $txtSender.Text -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
        if ($senders.Count -gt 0) {
            $senderClauses = $senders | ForEach-Object { "(from/emailAddress/address eq '$($_ -replace "'","''")')" }
            $filterParts += "(" + ($senderClauses -join " or ") + ")"
        }

        if ($chkDates.IsChecked -eq $true) {
            $startDate = if ($dtStart.SelectedDate) { $dtStart.SelectedDate.Date } else { [DateTime]::Today }
            $endDate = if ($dtEnd.SelectedDate) { $dtEnd.SelectedDate.Date } else { [DateTime]::Today }

            if ($startDate -gt $endDate) {
                [System.Windows.Forms.MessageBox]::Show("Start Date cannot be after End Date.", "Invalid Dates", "OK", "Warning")
                return
            }

            $dStart = $startDate.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
            $dEnd = $endDate.AddDays(1).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
            $filterParts += "receivedDateTime ge $dStart and receivedDateTime lt $dEnd"
        }

        $filterQuery = $filterParts -join " and "
        $select = "id,subject,receivedDateTime,from,hasAttachments,isRead"

        $all = New-Object System.Collections.Generic.List[PSObject]
        $c = 0
        $btnRun.IsEnabled = $false
        $btnStop.IsEnabled = $true
        $script:stopSearch = $false

        $btnStop.Add_Click({
            $script:stopSearch = $true
            $status.Text = "Stopping search..."
        })

        foreach ($u in $users) {
            if ($script:stopSearch) { break }
            $c++
            if ($users.Count -gt 0) { $prog.Value = ($c / $users.Count) * 100 }
            $status.Text = "Scanning: $($u.userPrincipalName)"; Pump-UI

            $scope = $cbScope.SelectedItem.Content
            $base = switch($scope){
                "All folders"   {"messages"}
                "Sent Items"    {"mailFolders/SentItems/messages"}
                "Junk Email"    {"mailFolders/JunkEmail/messages"}
                "Deleted Items" {"mailFolders/DeletedItems/messages"}
                default         {"mailFolders/Inbox/messages"}
            }

            $uriBuilder = [System.UriBuilder]"https://graph.microsoft.com/v1.0/users/$($u.userPrincipalName)/$base"
            if ($filterQuery) {
                $uriBuilder.Query = "`$filter=" + [System.Uri]::EscapeDataString($filterQuery) + "&`$select=$select"
            } else {
                $uriBuilder.Query = "`$select=$select"
            }
            $uri = $uriBuilder.Uri.AbsoluteUri

            do {
                if ($script:stopSearch) { break }
                try {
                    $data = Invoke-RestMethod -Headers @{Authorization="Bearer $tk"} -Uri $uri
                    foreach ($m in $data.value) {
                        $sAddr = if ($m.from.emailAddress.address -and $m.from.emailAddress.address.StartsWith("/")) { $m.from.emailAddress.name } else { $m.from.emailAddress.address }
                        $all.Add([PSCustomObject]@{
                            User        = $u.userPrincipalName
                            Subject     = $m.subject
                            Sender      = $sAddr
                            Date        = $m.receivedDateTime
                            MsgID       = $m.id
                            Attachments = $m.hasAttachments
                            ReadStatus  = $m.isRead
                        })
                        Pump-UI
                    }
                    $uri = $data.'@odata.nextLink'
                } catch { break }
            } while ($uri)
        }

        if ($all.Count -gt 0 -and -not $script:stopSearch) {
            Show-ResultsWindow -Results $all -AccessToken $tk
        } elseif ($script:stopSearch) {
            [System.Windows.Forms.MessageBox]::Show("Search stopped.")
        } else {
            [System.Windows.Forms.MessageBox]::Show("No results found.")
        }

    } catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message)
    }
    $status.Text = "Ready"; $prog.Value = 0
    $btnRun.IsEnabled = $true
    $btnStop.IsEnabled = $false
    $script:stopSearch = $false
})

$window.ShowDialog() | Out-Null