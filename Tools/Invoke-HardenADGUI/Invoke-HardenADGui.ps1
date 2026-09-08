<#
    FUNCTION: FORMAT-XML
    This function out an XML with a TAB indentation - requiered when you modify an XML.
#>
Function Format-XML
{
    Param(
        # The XML data to be formatted
        [Parameter(mandatory,Position=0)]
        [XML]
        $XML
    )  
    # Prepare the XML handler object
    $StringWriter = New-Object System.IO.StringWriter
    $XmlWriter    = New-Object System.XMl.XmlTextWriter $StringWriter

    # Configure the XML handler with our specific formatting expectation
    $xmlWriter.Formatting  = 'indented'
    $xmlWriter.Indentation = 1
    $xmlWriter.IndentChar  = "`t"

    # Reformatting the XML...
    $xml.WriteContentTo($XmlWriter)
    $XmlWriter.Flush()
    $StringWriter.Flush()

    # Returning result.
    return $StringWriter.ToString()
}

# get root path of the solution
$scriptRootPath = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent

$configXMLFilePath = Join-Path -Path $scriptRootPath -ChildPath "Configs\TasksSequence_HardenAD.xml"

$configXMLFileName = $configXMLFilePath | Split-Path -Leaf

#.Loading modules
gci .\Modules\*.psm1 | % { Import-Module $_.fullname }

$TasksSeqConfig = [xml](Get-Content $configXMLfilePath -Encoding utf8)

$Tasks = $TasksSeqConfig.Settings.Sequence.ID | Sort-Object Number

[System.Collections.Generic.List[PSObject]]$rowArray = @()
[System.Collections.Generic.List[PSObject]]$checkboxesArray = @()

for ($i = 0; $i -lt $Tasks.Count; $i++) {
    $task = $Tasks[$i]
    # Add a new row definition every 2 tasks because we have 2 columns
    if ($i % 2 -eq 0) {
        $rowArray.Add("<RowDefinition Height='*'></RowDefinition>")
    }
    # Calculate the row and column for the current task
    $row = [Math]::Floor($i / 2)
    # If the task is on an even index, it will be on the first column, otherwise it will be on the second column
    $column = $i % 2

    # Check if the task is enabled. If it is, the checkbox will be checked, otherwise it will be unchecked
    $taskEnabled = $task.TaskEnabled -eq 'Yes'
    $taskDescription = $task.TaskDescription.Replace("'", "").Replace("`(", '')

    $checkboxesArray.Add("<CheckBox x:Name='ID_$($task.Number)' Content='$($task.Number) - $($task.Name)' IsChecked='$taskEnabled' Grid.Row='$row' Grid.Column='$column' HorizontalAlignment='Left' VerticalAlignment='Center' Margin='5' ToolTip='$taskDescription' />")
}

# Load required assemblies
try {
    Add-Type -AssemblyName PresentationFramework -ErrorAction Stop
    Add-Type -AssemblyName PresentationCore -ErrorAction Stop
    Add-Type -AssemblyName WindowsBase -ErrorAction Stop
    Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
    Add-Type -AssemblyName System.Drawing -ErrorAction Stop
    Add-Type -AssemblyName WindowsFormsIntegration -ErrorAction Stop
}
catch {
    Write-Error "Failed to load required WPF assemblies: $($_.Exception.Message)"
    return
}

$labelText1 = "To prevent accidental changes, all the tasks are disabled by default in the XML configuration file."
$labelText2 = "Select the tasks you want to enable/disable and click Save."
$labelText3 = "The only purpose of the GUI is to configure HardenAD config file, it does not perform any actions!"

$icon = "$PSScriptRoot\hardenAD.ico"

# Generate checkboxes for tasks
[System.Collections.Generic.List[PSObject]]$rowArray = @()
[System.Collections.Generic.List[PSObject]]$checkboxesArray = @()

# Generate checkboxes for GPOs
[System.Collections.Generic.List[PSObject]]$gpoRowArray = @()
[System.Collections.Generic.List[PSObject]]$gpoCheckboxesArray = @()
$gpoCheckboxesID = @{}

for ($i = 0; $i -lt $Tasks.Count; $i++) {
    $task = $Tasks[$i]
    # Add a new row definition every 3 tasks for better layout with 3 columns
    if ($i % 3 -eq 0) {
        $rowArray.Add("<RowDefinition Height='Auto' MinHeight='35'/>")
    }
    # Calculate the row and column for the current task
    $row = [Math]::Floor($i / 3)
    $column = $i % 3

    # Check if the task is enabled
    $taskEnabled = $task.TaskEnabled -eq 'Yes'
    $taskDescription = $task.TaskDescription.Replace("'", "").Replace('"', '').Replace('`(', '').Replace('`)', '')

    $checkboxesArray.Add(@"
<StackPanel Grid.Row='$row' Grid.Column='$column' Orientation='Vertical' HorizontalAlignment='Stretch' VerticalAlignment='Top' Margin='6,3'>
    <CheckBox x:Name='ID_$($task.Number)' Content='$($task.Number) - $($task.Name)' IsChecked='$taskEnabled' ToolTip='$taskDescription' FontSize='12' FontWeight='Normal'/>
    <TextBlock x:Name='Desc_$($task.Number)' Text='$taskDescription' FontSize='10' Foreground='#666666' TextWrapping='Wrap' Margin='18,2,6,4' Visibility='Collapsed'/>
</StackPanel>
"@)
}

# Generate GPO checkboxes
$GPOnodes = Select-Xml $TasksSeqConfig -XPath "//*/GroupPolicies/GPO" | Select-Object -ExpandProperty Node

for ($i = 0; $i -lt $GPOnodes.Count; $i++) {
    $GpoNode = $GPOnodes[$i]
    
    # Add a new row definition every 3 GPOs for 3 columns layout
    if ($i % 3 -eq 0) {
        $gpoRowArray.Add("<RowDefinition Height='Auto' MinHeight='35'/>")
    }
    
    # Calculate the row and column for the current GPO
    $row = [Math]::Floor($i / 3)
    $column = $i % 3
    
    # Check if the GPO is enabled
    $GpoEnabled = $GpoNode.Validation -eq 'Yes'
    $GpobackpID = "GPO_$(($GpoNode.BackupID -split "-")[0] -replace "{",$null)"
    $gpoCheckboxesID.add($GpobackpID, $GpoNode.BackupID)
    
    # Clean GPO name for display
    $gpoName = $GpoNode.Name
    $gpoDescription = "GPO: $gpoName - BackupID: $($GpoNode.BackupID)"
    
    # Clean BackupID for XAML name (remove invalid characters)
    $cleanBackupID = ($GpoNode.BackupID -replace "[{}\\-]", "")
    
    $gpoCheckboxesArray.Add(@"
<CheckBox x:Name='$GpobackpID' Content='$gpoName' IsChecked='$GpoEnabled' ToolTip='$gpoDescription' FontSize='12' FontWeight='Normal' Grid.Row='$row' Grid.Column='$column' HorizontalAlignment='Stretch' VerticalAlignment='Top' Margin='6,3'/>
"@)
}

[xml]$XAML = @"
<Window x:Class="MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:d="http://schemas.microsoft.com/expression/blend/2008"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        mc:Ignorable="d"
        Title="Harden AD Configuration" 
        Width="1300" Height="850" 
        MinWidth="1000" MinHeight="700"
        MaxWidth="1600" MaxHeight="1000"
        WindowStartupLocation="CenterScreen"
        ResizeMode="CanResize"
        Icon="$icon">
    
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Padding" Value="12,6"/>
            <Setter Property="Margin" Value="5"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Cursor" Value="Hand"/>
        </Style>
        
        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="#2C3E50"/>
            <Setter Property="FontWeight" Value="Normal"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="CheckBox">
                        <StackPanel Orientation="Horizontal">
                            <Border x:Name="CheckBoxBorder" 
                                   Width="18" Height="18" 
                                   CornerRadius="4"
                                   BorderThickness="2"
                                   BorderBrush="#CCCCCC"
                                   Background="White"
                                   VerticalAlignment="Center">
                                <Path x:Name="CheckMark"
                                     Data="M 2,6 L 6,10 L 14,2"
                                     Stroke="White"
                                     StrokeThickness="2"
                                     Visibility="Collapsed"/>
                            </Border>
                            <ContentPresenter Margin="8,0,0,0" VerticalAlignment="Center"/>
                        </StackPanel>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsChecked" Value="True">
                                <Setter TargetName="CheckBoxBorder" Property="Background" Value="#007ACC"/>
                                <Setter TargetName="CheckBoxBorder" Property="BorderBrush" Value="#007ACC"/>
                                <Setter TargetName="CheckMark" Property="Visibility" Value="Visible"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="CheckBoxBorder" Property="BorderBrush" Value="#007ACC"/>
                            </Trigger>
                            <MultiTrigger>
                                <MultiTrigger.Conditions>
                                    <Condition Property="IsMouseOver" Value="True"/>
                                    <Condition Property="IsChecked" Value="False"/>
                                </MultiTrigger.Conditions>
                                <Setter TargetName="CheckBoxBorder" Property="Background" Value="#F8FCFF"/>
                            </MultiTrigger>
                            <Trigger Property="IsPressed" Value="True">
                                <Setter TargetName="CheckBoxBorder" Property="Background" Value="#E6F3FF"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        
        <Style TargetType="TabItem">
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="TabItem">
                        <Border Name="Border" BorderThickness="1" BorderBrush="#CCCCCC" 
                               Background="#F8F9FA" CornerRadius="4,4,0,0" Margin="0,0,2,0">
                            <ContentPresenter x:Name="ContentSite" VerticalAlignment="Center" 
                                            HorizontalAlignment="Center" ContentSource="Header" 
                                            Margin="10,8"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsSelected" Value="True">
                                <Setter TargetName="Border" Property="Background" Value="White"/>
                                <Setter TargetName="Border" Property="BorderBrush" Value="#007ACC"/>
                                <Setter TargetName="Border" Property="BorderThickness" Value="1,1,1,0"/>
                            </Trigger>
                            <Trigger Property="IsMouseOver" Value="True">
                                <Setter TargetName="Border" Property="Background" Value="#E3F2FD"/>
                            </Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>

    <Grid>
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>

        <!-- Modern header -->
        <Border Grid.Row="0">
            <Border.Background>
                <LinearGradientBrush StartPoint="0,0" EndPoint="1,1">
                    <GradientStop Color="#007ACC" Offset="0"/>
                    <GradientStop Color="#005A9E" Offset="1"/>
                </LinearGradientBrush>
            </Border.Background>
            <StackPanel Margin="20,15">
                <TextBlock Text="HardenAD Configuration Manager" 
                          FontSize="24" FontWeight="Bold" Foreground="White" 
                          HorizontalAlignment="Center"/>
                <TextBlock Text="$labelText1" 
                          FontSize="12" Foreground="#E8F4FD" 
                          HorizontalAlignment="Center" TextWrapping="Wrap" 
                          TextAlignment="Center" Margin="0,8,0,0"/>
                <TextBlock Text="$labelText2" 
                          FontSize="12" Foreground="#E8F4FD" 
                          HorizontalAlignment="Center" TextWrapping="Wrap" 
                          TextAlignment="Center" Margin="0,4,0,0"/>
            </StackPanel>
        </Border>

        <!-- Warning -->
        <Border Grid.Row="1" Margin="20,10,20,0">
            <Border.Style>
                <Style TargetType="Border">
                    <Setter Property="Visibility" Value="Visible"/>
                </Style>
            </Border.Style>
            <Grid>
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="*"/>
                </Grid.RowDefinitions>
                
                <Border Grid.Row="0" Background="#FFF3CD" BorderBrush="#FFC107" 
                       BorderThickness="1" CornerRadius="5" Padding="10" Margin="0,0,0,10">
                    <StackPanel Orientation="Horizontal">
                        <TextBlock Text="!" FontSize="16" FontWeight="Bold" Foreground="#856404" VerticalAlignment="Center" Margin="0,0,10,0"/>
                        <TextBlock Text="$labelText3" FontWeight="SemiBold" 
                                  Foreground="#856404" TextWrapping="Wrap" VerticalAlignment="Center"/>
                    </StackPanel>
                </Border>

                <!-- Tab Control -->
                <TabControl Grid.Row="1" x:Name="MainTabControl" Background="White" BorderThickness="1" BorderBrush="#CCCCCC">
                    <!-- Tasks Tab -->
                    <TabItem Header="Security Tasks" Margin="2,0">
                        <Grid Margin="15">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                                <RowDefinition Height="Auto"/>
                            </Grid.RowDefinitions>
                            
                            <!-- Instructions -->
                            <Border Grid.Row="0" Background="#E8F4FD" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                <StackPanel Orientation="Horizontal">
                                    <TextBlock Text="Tasks:" FontSize="14" FontWeight="Bold" Foreground="#2E5984" VerticalAlignment="Center" Margin="0,0,10,0"/>
                                    <TextBlock Text="Select the security hardening tasks you want to enable. Hover over each task for detailed descriptions." 
                                              FontStyle="Italic" Foreground="#2E5984" TextWrapping="Wrap" VerticalAlignment="Center"/>
                                </StackPanel>
                            </Border>
                            
                            <!-- ScrollViewer for all tasks -->
                            <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto">
                                <Grid x:Name="MainTaskGrid" Margin="10">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*" MinWidth="400"/>
                                        <ColumnDefinition Width="*" MinWidth="400"/>
                                        <ColumnDefinition Width="*" MinWidth="400"/>
                                    </Grid.ColumnDefinitions>
                                    <Grid.RowDefinitions>
                                        $($rowArray -join "`n                                        ")
                                    </Grid.RowDefinitions>
                                    $($checkboxesArray -join "`n                                    ")
                                </Grid>
                            </ScrollViewer>
                            
                            <!-- Action buttons -->
                            <Border Grid.Row="2" Background="#F8F9FA" CornerRadius="5" Padding="15" Margin="0,15,0,0">
                                <StackPanel Orientation="Horizontal" HorizontalAlignment="Center">
                                    <Button x:Name="MainCheckUncheckButton" Content="Check All" 
                                           Background="#007ACC" Foreground="White" BorderBrush="#005A9E"
                                           ToolTip="Check or uncheck all security hardening tasks at once"/>
                                    <Button x:Name="MainToggleDescButton" Content="Show Descriptions" 
                                           Background="#6F42C1" Foreground="White" BorderBrush="#5A32A3"
                                           ToolTip="Show or hide task descriptions below each item"/>
                                </StackPanel>
                            </Border>
                        </Grid>
                    </TabItem>
                    
                    <!-- GPO Tab -->
                    <TabItem Header="Group Policies" Margin="2,0">
                        <Grid Margin="15">
                            <Grid.RowDefinitions>
                                <RowDefinition Height="Auto"/>
                                <RowDefinition Height="*"/>
                                <RowDefinition Height="Auto"/>
                            </Grid.RowDefinitions>
                            
                            <!-- Instructions -->
                            <Border Grid.Row="0" Background="#FFF3E0" CornerRadius="5" Padding="15" Margin="0,0,0,15">
                                <StackPanel Orientation="Horizontal">
                                    <TextBlock Text="GPOs:" FontSize="14" FontWeight="Bold" Foreground="#E65100" VerticalAlignment="Center" Margin="0,0,10,0"/>
                                    <TextBlock Text="Select the Group Policy Objects you want to import. Each GPO applies a set of security configurations." 
                                              FontStyle="Italic" Foreground="#E65100" TextWrapping="Wrap" VerticalAlignment="Center"/>
                                </StackPanel>
                            </Border>
                            
                            <!-- ScrollViewer for all GPOs -->
                            <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto">
                                <Grid x:Name="MainGpoGrid" Margin="10">
                                    <Grid.ColumnDefinitions>
                                        <ColumnDefinition Width="*" MinWidth="400"/>
                                        <ColumnDefinition Width="*" MinWidth="400"/>
                                        <ColumnDefinition Width="*" MinWidth="400"/>
                                    </Grid.ColumnDefinitions>
                                    <Grid.RowDefinitions>
                                        $($gpoRowArray -join "`n                                        ")
                                    </Grid.RowDefinitions>
                                    $($gpoCheckboxesArray -join "`n                                    ")
                                </Grid>
                            </ScrollViewer>
                            
                            <!-- Action buttons -->
                            <Border Grid.Row="2" Background="#F8F9FA" CornerRadius="5" Padding="15" Margin="0,15,0,0">
                                <StackPanel Orientation="Horizontal" HorizontalAlignment="Center">
                                    <Button x:Name="GpoCheckUncheckButton" Content="Check All GPOs" 
                                           Background="#007ACC" Foreground="White" BorderBrush="#005A9E"
                                           ToolTip="Check or uncheck all Group Policy Objects at once"/>
                                </StackPanel>
                            </Border>
                        </Grid>
                    </TabItem>
                </TabControl>
                
                <!-- Main Action Buttons -->
                <StackPanel Grid.Row="1" Orientation="Horizontal" HorizontalAlignment="Center" 
                           Background="#F8F9FA" Margin="20,10,20,0" VerticalAlignment="Bottom">
                    <Button x:Name="MainSaveButton" Content="Save Configuration" 
                           Background="#28A745" Foreground="White" BorderBrush="#1E7E34"/>
                    <Button x:Name="MainResetButton" Content="Reset All" 
                           Background="#DC3545" Foreground="White" BorderBrush="#C82333"/>
                    <Button x:Name="MainExitButton" Content="Exit" 
                           Background="#6C757D" Foreground="White" BorderBrush="#545B62"/>
                </StackPanel>
            </Grid>
        </Border>

        <!-- Status bar -->
        <Border Grid.Row="2" Background="#F8F9FA" BorderBrush="#DEE2E6" BorderThickness="0,1,0,0">
            <Grid Margin="20,10">
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                </Grid.ColumnDefinitions>
                <TextBlock x:Name="MainSaveLabel" Grid.Column="0" Text="" 
                          VerticalAlignment="Center" FontStyle="Italic" 
                          Foreground="#6C757D" FontWeight="Normal"/>
                <TextBlock x:Name="VersionLabel" Grid.Column="1" Text="" 
                          VerticalAlignment="Center" FontStyle="Normal" 
                          Foreground="#495057" FontWeight="SemiBold"/>
            </Grid>
        </Border>
    </Grid>
</Window>
"@ -replace 'mc:Ignorable="d"', '' -replace "x:N", 'N' -replace '^<Win.*', '<Window' -replace 'x:Class="\S+"', ''

#Read XAML
try {
    $reader = (New-Object System.Xml.XmlNodeReader $XAML)
    $Form = [Windows.Markup.XamlReader]::Load($reader)
}
catch {
    Write-Error "Failed to load XAML: $($_.Exception.Message)"
    Write-Host "XAML Content (first 500 chars):" -ForegroundColor Yellow
    Write-Host $XAML.OuterXml.Substring(0, [Math]::Min(500, $XAML.OuterXml.Length))
    return
}

$XAML.SelectNodes("//*[@Name]") | ForEach-Object { Set-Variable -Name ($_.Name) -Value $Form.FindName($_.Name) }

# Get and display version
try {
    $Version = "$($TasksSeqConfig.Settings.Version.Release.Major).$($TasksSeqConfig.Settings.Version.Release.Minor).$($TasksSeqConfig.Settings.Version.Release.BugFix)"
    $VersionLabel.Text = "HardenAD v$Version"
} catch {
    $VersionLabel.Text = "HardenAD"
}

# Function to get all task checkboxes
function Get-AllCheckBoxes {
    $grid = $Form.FindName("MainTaskGrid")
    if ($grid) {
        $allCheckboxes = @()
        foreach ($child in $grid.Children) {
            if ($child -is [System.Windows.Controls.StackPanel]) {
                $checkbox = $child.Children | Where-Object { $_ -is [System.Windows.Controls.CheckBox] }
                if ($checkbox) {
                    $allCheckboxes += $checkbox
                }
            }
        }
        return $allCheckboxes
    }
    return @()
}

# Function to get all GPO checkboxes
function Get-AllGpoCheckBoxes {
    $grid = $Form.FindName("MainGpoGrid")
    if ($grid) {
        $allCheckboxes = @()
        foreach ($child in $grid.Children) {
            if ($child -is [System.Windows.Controls.StackPanel]) {
                $checkbox = $child.Children | Where-Object { $_ -is [System.Windows.Controls.CheckBox] }
                if ($checkbox) {
                    $allCheckboxes += $checkbox
                }
            }
        }
        return $allCheckboxes
    }
    return @()
}

# Function to toggle descriptions visibility
function Toggle-Descriptions {
    $grid = $Form.FindName("MainTaskGrid")
    $toggleButton = $Form.FindName("MainToggleDescButton")
    
    if ($grid -and $toggleButton) {
        $firstDesc = $null
        # Find first description to check current state
        foreach ($child in $grid.Children) {
            if ($child -is [System.Windows.Controls.StackPanel]) {
                $desc = $child.Children | Where-Object { $_.Name -like 'Desc_*' }
                if ($desc) {
                    $firstDesc = $desc
                    break
                }
            }
        }
        
        if ($firstDesc) {
            $isVisible = $firstDesc.Visibility -eq [System.Windows.Visibility]::Visible
            $newVisibility = if ($isVisible) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible }
            
            # Toggle all descriptions
            foreach ($child in $grid.Children) {
                if ($child -is [System.Windows.Controls.StackPanel]) {
                    $desc = $child.Children | Where-Object { $_.Name -like 'Desc_*' }
                    $checkbox = $child.Children | Where-Object { $_ -is [System.Windows.Controls.CheckBox] }
                    
                    if ($desc) {
                        $desc.Visibility = $newVisibility
                    }
                    
                    # Toggle tooltip based on description visibility
                    if ($checkbox) {
                        if ($newVisibility -eq [System.Windows.Visibility]::Visible) {
                            $checkbox.ToolTip = $null
                        } else {
                            # Restore tooltip from description text
                            if ($desc) {
                                $checkbox.ToolTip = $desc.Text
                            }
                        }
                    }
                }
            }
            
            # Update button text
            if ($newVisibility -eq [System.Windows.Visibility]::Visible) {
                $toggleButton.Content = "Hide Descriptions"
            } else {
                $toggleButton.Content = "Show Descriptions"
            }
        }
    }
}

# Function to update toggle button text
function Update-ToggleButtonText {
    $checkBoxes = Get-AllCheckBoxes
    $toggleButton = $Form.FindName("MainCheckUncheckButton")
    
    if ($checkBoxes.Count -gt 0 -and $toggleButton) {
        $checkedCount = ($checkBoxes | Where-Object { $_.IsChecked -eq $true }).Count
        $totalCount = $checkBoxes.Count
        
        if ($checkedCount -eq 0) {
            $toggleButton.Content = "Check All"
        } elseif ($checkedCount -eq $totalCount) {
            $toggleButton.Content = "Uncheck All"
        } else {
            $toggleButton.Content = "Check All"
        }
    }
}

# Initialize toggle button text
Update-ToggleButtonText

# Event handler for main Check/Uncheck button
$MainCheckUncheckButton.Add_Click({
    $checkBoxes = Get-AllCheckBoxes
    $allChecked = ($checkBoxes | ForEach-Object { $_.IsChecked }) -notcontains $false
    $checkBoxes | ForEach-Object { $_.IsChecked = -not $allChecked }
    
    # Update button text after toggling
    Update-ToggleButtonText
})

# Event handler for toggle descriptions button
$MainToggleDescButton.Add_Click({
    Toggle-Descriptions
})

# Event handlers for GPO tab
$GpoCheckUncheckButton.Add_Click({
    $checkBoxes = Get-AllGpoCheckBoxes
    $allChecked = ($checkBoxes | ForEach-Object { $_.IsChecked }) -notcontains $false
    $checkBoxes | ForEach-Object { $_.IsChecked = -not $allChecked }
    
    # Update button text
    if ($allChecked) {
        $GpoCheckUncheckButton.Content = "Check All GPOs"
    } else {
        $GpoCheckUncheckButton.Content = "Uncheck All GPOs"
    }
})

# Handler for Exit button
$MainExitButton.Add_Click({ $Form.Close() })

# Handler for Reset button
$MainResetButton.Add_Click({
    $result = [System.Windows.MessageBox]::Show(
        "Are you sure you want to reset all tasks to their default state (unchecked)?", 
        "Reset Confirmation", 
        [System.Windows.MessageBoxButton]::YesNo, 
        [System.Windows.MessageBoxImage]::Question
    )
    
    if ($result -eq [System.Windows.MessageBoxResult]::Yes) {
        $allCheckboxes = Get-AllCheckBoxes
        $allCheckboxes | ForEach-Object { $_.IsChecked = $false }
        $MainSaveLabel.Text = "$([System.DateTime]::Now.ToString('HH:mm:ss')) - All tasks reset to default state"
        $MainSaveLabel.Foreground = "#FFC107"
    }
})

# Handler for Save button
$MainSaveButton.Add_Click({
    try {
        # Get all checkboxes from all tabs
        $allCheckboxes = Get-AllCheckBoxes
        
        foreach ($checkBox in $allCheckboxes) {
            # Extract task number from checkbox name
            if ($checkBox.Name -like 'ID_*') {
                $number = $checkBox.Name -replace 'ID_', ''
                $taskNode = Select-Xml $TasksSeqConfig -XPath "//Sequence/Id[@Number='$number']" | Select-Object -ExpandProperty "Node"
                
                if ($taskNode) {
                    if ($checkBox.IsChecked -eq $true) {
                        $taskNode.TaskEnabled = "Yes"
                    }
                    else {
                        $taskNode.TaskEnabled = "No"
                    }
                }
            }
        }
        
        # Get and save GPO checkboxes
        $allGpoCheckboxes = Get-AllGpoCheckBoxes
        foreach ($checkBox in $allGpoCheckboxes) {
            if ($checkBox.Name -like 'GPO_*') {
                $backupID = $gpoCheckboxesID[$checkBox.Name]
                $gpoNode = Select-Xml $TasksSeqConfig -XPath "//*/GroupPolicies/GPO[@BackupID='$backupID']" | Select-Object -ExpandProperty "Node"
                
                if ($gpoNode) {
                    if ($checkBox.IsChecked -eq $true) {
                        $gpoNode.Validation = "Yes"
                    }
                    else {
                        $gpoNode.Validation = "No"
                    }
                }
            }
        }

        # Save file
        Format-XML -XML $TasksSeqConfig | Out-File $configXMLFilePath -Encoding utf8 -Force
        
        $MainSaveLabel.Text = "$([System.DateTime]::Now.ToString('HH:mm:ss')) - Configuration saved successfully! File: $configXMLFileName"
        $MainSaveLabel.Foreground = "#28A745"
        
        # Display confirmation message
        [System.Windows.MessageBox]::Show(
            "Configuration saved successfully!`n`nFile: $configXMLFileName`nTime: $([System.DateTime]::Now.ToString('yyyy-MM-dd HH:mm:ss'))", 
            "Save Successful", 
            [System.Windows.MessageBoxButton]::OK, 
            [System.Windows.MessageBoxImage]::Information
        )
    }
    catch {
        $MainSaveLabel.Text = "$([System.DateTime]::Now.ToString('HH:mm:ss')) - Error saving configuration: $($_.Exception.Message)"
        $MainSaveLabel.Foreground = "#DC3545"
        
        [System.Windows.MessageBox]::Show(
            "Error saving configuration:`n$($_.Exception.Message)", 
            "Save Error", 
            [System.Windows.MessageBoxButton]::OK, 
            [System.Windows.MessageBoxImage]::Error
        )
    }
})

$dialogResult = $Form.ShowDialog()