Attribute VB_Name = "HighResExport"
' ==========================================================================
' 高保真 PPTX 导出器 - PowerPoint Ribbon 加载项
' 为自定义“高保真导出”菜单提供回调，并启动配套 Python GUI。
' ==========================================================================
Option Explicit

Private Const EXE_NAME As String = "export_gui.exe"

' ---------------------------------------------------------------------------
' Ribbon lifecycle
' ---------------------------------------------------------------------------
Public Sub OnRibbonLoad(ribbon As Object)
    ' Ribbon 已加载，无需额外处理。
End Sub

' ---------------------------------------------------------------------------
' Ribbon button callbacks
' ---------------------------------------------------------------------------
Public Sub OnExportHybrid(control As Object)
    LaunchGUI "--mode=hybrid"
End Sub

Public Sub OnExportVector(control As Object)
    LaunchGUI "--mode=vector"
End Sub

Public Sub OnExportRaster(control As Object)
    LaunchGUI "--mode=raster"
End Sub

Public Sub OnOpenGUI(control As Object)
    LaunchGUI ""
End Sub

' ---------------------------------------------------------------------------
' Launch helper
' ---------------------------------------------------------------------------
Private Sub LaunchGUI(modeArg As String)
    On Error GoTo ErrHandler

    Dim presPath As String
    If Application.Presentations.Count = 0 Then
        MsgBox "当前没有打开的演示文稿。", vbExclamation, "高保真导出"
        Exit Sub
    End If

    presPath = ActivePresentation.FullName
    If presPath = "" Then
        MsgBox "请先保存当前演示文稿。", vbExclamation, "高保真导出"
        Exit Sub
    End If

    If ActivePresentation.Saved = msoFalse Then
        MsgBox "当前演示文稿还有未保存的修改。请先保存，再执行导出。", _
               vbExclamation, "高保真导出"
        Exit Sub
    End If

    Dim exePath As String
    exePath = GetExePath()
    If Dir(exePath) = "" Then
        MsgBox "找不到导出工具：" & vbCrLf & exePath & vbCrLf & vbCrLf & _
               "请重新安装高保真 PPTX 导出器。", _
               vbCritical, "高保真导出"
        Exit Sub
    End If

    Dim args As String
    args = "--pptx=""" & presPath & """"
    If modeArg <> "" Then
        args = args & " " & modeArg
    End If

    Shell """" & exePath & """ " & args, vbNormalFocus
    Exit Sub

ErrHandler:
    MsgBox "启动导出工具失败：" & vbCrLf & Err.Description, _
           vbCritical, "高保真导出"
End Sub

' ---------------------------------------------------------------------------
' 定位配套 exe
' ---------------------------------------------------------------------------
Private Function GetExePath() As String
    Dim addinDir As String
    addinDir = Environ("APPDATA") & "\Microsoft\AddIns\"
    GetExePath = addinDir & EXE_NAME
    If Dir(GetExePath) <> "" Then Exit Function

    Dim addinPath As String
    addinPath = ""
    On Error Resume Next
    Dim ai As AddIn
    For Each ai In Application.AddIns
        If InStr(1, ai.FullName, "HighResExport", vbTextCompare) > 0 Then
            addinPath = ai.FullName
            Exit For
        End If
    Next ai
    On Error GoTo 0

    If addinPath <> "" Then
        Dim addinFolder As String
        addinFolder = Left(addinPath, InStrRev(addinPath, "\"))
        GetExePath = addinFolder & EXE_NAME
        If Dir(GetExePath) <> "" Then Exit Function
    End If

    GetExePath = addinDir & EXE_NAME
End Function
