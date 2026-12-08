<#  
    This file is part of AutoMate.  

    AutoMate is free software: you can redistribute it and/or modify  
    it under the terms of the GNU General Public License as published by  
    the Free Software Foundation, either version 3 of the License, or  
    (at your option) any later version.  

    This program is distributed in the hope that it will be useful,  
    but WITHOUT ANY WARRANTY; without even the implied warranty of  
    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the  
    GNU General Public License for more details.  

    You should have received a copy of the GNU General Public License  
    along with this program. If not, see <https://www.gnu.org/licenses/>.  
#>

function Show-Message {
    param(
        [string]$Message,
        [string]$Title = "Hiba",
        [System.Windows.MessageBoxImage]$Icon = [System.Windows.MessageBoxImage]::Error
    )

    $owner = New-Object System.Windows.Window
    $owner.Topmost = $true
    $owner.WindowStyle = 'None'
    $owner.ShowInTaskbar = $true
    $owner.Width = 0
    $owner.Height = 0
    $owner.Show()
    $owner.Hide()

    [System.Windows.MessageBox]::Show(
        $owner,
        $Message,
        $Title,
        [System.Windows.MessageBoxButton]::OK,
        $Icon
    ) | Out-Null

    $owner.Close()
}
