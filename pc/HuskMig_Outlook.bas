Attribute VB_Name = "HuskMig"
Option Explicit
' =====================================================================
'  Husk Mig - knap i Outlook (valgfri)
'  Sender den markerede mail/aftale til Husk Mig-appen, som så åbner
'  vinduet "ny påmindelse". Kræver at Husk Mig kører ved uret.
'  Lægges ind via Alt+F11 > Filer > Importer fil...  (se LÆS MIG)
' =====================================================================

Public Sub HuskMig()
    On Error GoTo Fejl
    Dim itm As Object
    If TypeName(Application.ActiveWindow) = "Inspector" Then
        Set itm = Application.ActiveInspector.CurrentItem
    ElseIf Application.ActiveExplorer.Selection.Count > 0 Then
        Set itm = Application.ActiveExplorer.Selection.Item(1)
    End If
    If itm Is Nothing Then
        MsgBox "Marker en mail eller en aftale først.", vbInformation, "Husk Mig"
        Exit Sub
    End If

    Dim mappe As String, navn As String, f As Integer
    mappe = CreateObject("WScript.Shell").SpecialFolders("MyDocuments") & "\HuskMig\indbakke\"
    If Dir(mappe, vbDirectory) = "" Then
        MsgBox "Husk Mig-appen er ikke startet endnu." & vbCrLf & _
               "Start den med 'Start Husk Mig.cmd' og prøv igen.", vbExclamation, "Husk Mig"
        Exit Sub
    End If

    Randomize
    navn = mappe & Format(Now, "yyyymmdd_hhnnss") & "_" & CStr(Int(Rnd * 100000))
    f = FreeFile
    Open navn & ".tmp" For Output As #f
    Print #f, "entryId=" & itm.EntryID
    Print #f, "storeId=" & itm.Parent.StoreID
    Close #f
    Name navn & ".tmp" As navn & ".txt"
    Exit Sub
Fejl:
    MsgBox "Kunne ikke sende til Husk Mig: " & Err.Description, vbExclamation, "Husk Mig"
End Sub
