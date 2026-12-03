Attribute VB_Name = "SoodenCorelDrag"
Option Explicit

Public Sub DragSelectionToSooden()
    Dim files As Object, shell As Object, exporter As ExportFilter
    Dim folder As String, svgPath As String, runner As String, ps As String
    Dim failure As String

    If Application.Documents.Count = 0 Then
        MsgBox "Open a CorelDRAW document first.", vbInformation, "Sooden"
        Exit Sub
    End If
    If ActiveSelectionRange.Count = 0 Then
        MsgBox "Select one complete panel first.", vbInformation, "Sooden"
        Exit Sub
    End If

    On Error GoTo Failed
    Set files = CreateObject("Scripting.FileSystemObject")
    Set shell = CreateObject("WScript.Shell")
    folder = files.BuildPath(files.GetSpecialFolder(2).Path, "SoodenDrag-" & files.GetTempName)
    files.CreateFolder folder
    svgPath = files.BuildPath(folder, "Sooden-Panel.svg")
    Set exporter = ActiveDocument.ExportEx(svgPath, cdrSVG, cdrSelection)
    exporter.Finish
    If Not files.FileExists(svgPath) Then Err.Raise vbObjectError + 501, , "CorelDRAW did not create an SVG."

    ps = "$ErrorActionPreference='Stop'; $p=" & PSQuote(svgPath) & "; $folder=" & PSQuote(folder) & ";"
    ps = ps & "try { Add-Type -AssemblyName System.Windows.Forms,System.Drawing;"
    ps = ps & "$f=New-Object Windows.Forms.Form; $f.Text='CorelDRAW to Sooden'; $f.TopMost=$true;"
    ps = ps & "$f.StartPosition='CenterScreen'; $f.FormBorderStyle='FixedToolWindow';"
    ps = ps & "$f.ClientSize=[Drawing.Size]::new(340,94);"
    ps = ps & "$b=New-Object Windows.Forms.Button; $b.Text='Drag panel into the Sooden row';"
    ps = ps & "$b.Dock='Fill'; $b.Cursor=[Windows.Forms.Cursors]::Hand; $f.Controls.Add($b);"
    ps = ps & "$script:dropped=$false;"
    ps = ps & "$b.Add_MouseDown({ param($sender,$event) if($event.Button -ne 'Left'){return};"
    ps = ps & "$data=New-Object Windows.Forms.DataObject;"
    ps = ps & "$files=New-Object Collections.Specialized.StringCollection; [void]$files.Add($p);"
    ps = ps & "$data.SetFileDropList($files);"
    ps = ps & "$result=$sender.DoDragDrop($data,[Windows.Forms.DragDropEffects]::Copy);"
    ps = ps & "if($result -eq [Windows.Forms.DragDropEffects]::Copy){$script:dropped=$true;$f.Close()} });"
    ps = ps & "[void]$f.ShowDialog(); $f.Dispose(); if($script:dropped){Start-Sleep -Seconds 20};"
    ps = ps & "} catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'Sooden'); }"
    ps = ps & " finally { [IO.File]::Delete($p); if([IO.Directory]::Exists($folder)){[IO.Directory]::Delete($folder)} }"

    runner = shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\WindowsPowerShell\v1.0\powershell.exe"
    shell.Run Chr$(34) & runner & Chr$(34) & " -NoProfile -STA -Command " & Chr$(34) & ps & Chr$(34), 0, False
    Exit Sub

Failed:
    failure = Err.Description
    On Error Resume Next
    If Len(svgPath) > 0 Then
        If files.FileExists(svgPath) Then files.DeleteFile svgPath
    End If
    If Len(folder) > 0 Then
        If files.FolderExists(folder) Then files.DeleteFolder folder
    End If
    MsgBox failure, vbExclamation, "Sooden"
End Sub

Private Function PSQuote(ByVal value As String) As String
    PSQuote = "'" & Replace(value, "'", "''") & "'"
End Function
