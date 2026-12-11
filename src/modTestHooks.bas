Attribute VB_Name = "modTestHooks"

Option Explicit

'==============================================================================
' Module: modTestHooks
' Entry points only the tests and screenshot scripts call.
'==============================================================================


'------------------------------------------------------------------------------
' Test hook - drive the Settings window without showing it ("" = all passed)
'------------------------------------------------------------------------------
Public Function SettingsUiSelfTest() As String
    Dim f As frmSettings
    EnsureSettings
    Set f = New frmSettings                         ' builds every page; nothing is shown
    SettingsUiSelfTest = f.SelfTest()
    Unload f
End Function

' Test hook - folder import without any dialog. Returns "count|skipped report"
Public Function ImportFolderTest(ByVal folder As String, ByVal replaceSame As Boolean) As String
    Dim rep As String, n As Long
    n = ImportPresetsFromFolder(folder, replaceSame, rep)
    ImportFolderTest = n & "|" & rep
End Function

' Test hook - open the window on one page without blocking (for screenshots)
Public Sub DemoSettings(ByVal page As String)
    Dim f As Object
    EnsureSettings
    For Each f In VBA.UserForms: Unload f: Next f
    If page = "__close" Then Exit Sub
    Set f = New frmSettings
    f.GoToPage page
    f.Show vbModeless
End Sub
