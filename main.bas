Option Explicit

' ===============================
' Entry point
' ===============================
Public Sub RebuildActiveWorkbook()
    Dim target As Workbook
    Set target = Application.ActiveWorkbook

    If target Is Nothing Then
        MsgBox "No active workbook.", vbCritical
        Exit Sub
    End If

    If target.Name = "PERSONAL.XLSB" Then
        MsgBox "Cannot rebuild PERSONAL.XLSB.", vbCritical
        Exit Sub
    End If

    Dim srcPath As String
     srcPath = "c:\Users\user4\Documents\vba code"

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ClearProject target
    ImportModules target, srcPath

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "VBA project rebuilt successfully.", vbInformation
End Sub

' ===============================
' Select source folder
' ===============================
Private Function PickSourceFolder() As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Select vba-src folder"
        If .Show <> -1 Then Exit Function
        PickSourceFolder = .SelectedItems(1)
    End With
End Function

' ===============================
' Remove all non-core modules
' ===============================
Private Sub ClearProject(ByVal wb As Workbook)
    Dim vbComp As Object
    Dim compsToRemove As Collection
    Set compsToRemove = New Collection

    For Each vbComp In wb.VBProject.VBComponents
        Select Case vbComp.Type
            Case vbext_ct_StdModule, vbext_ct_ClassModule, vbext_ct_MSForm
                If vbComp.Name <> "Bootstrap" Then
                    compsToRemove.Add vbComp
                End If
        End Select
    Next vbComp

    Dim item As Variant
    For Each item In compsToRemove
        wb.VBProject.VBComponents.Remove item
    Next item
End Sub



' ===============================
' Import modules from filesystem
' ===============================
Private Sub ImportModules(ByVal wb As Workbook, ByVal srcPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim file As Object
    Dim folder As Object
    Set folder = fso.GetFolder(srcPath)

    For Each file In folder.Files
        Select Case LCase(fso.GetExtensionName(file.Name))
            Case "bas", "cls", "frm"
                wb.VBProject.VBComponents.Import file.Path
        End Select
    Next file
End Sub

