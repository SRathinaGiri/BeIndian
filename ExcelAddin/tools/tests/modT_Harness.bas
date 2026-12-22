Attribute VB_Name = "modT_Harness"
' Test-only helpers imported into a throwaway copy of the built workbook by run_tests.ps1.
' Never part of a release.
Option Explicit

Private Function T_IsRangeField(ByVal nm As String) As Boolean
    Select Case nm
        Case "txtOutput", "txtRange", "txtHolidays", "txtCashFlows", "txtData", "txtCurrent"
            T_IsRangeField = True
        Case Else
            T_IsRangeField = (nm Like "txtArg#" Or nm Like "txtArg##")
    End Select
End Function

Public Function T_CheckAllForms() As String
    Dim comp As Object, frm As Object, ctl As Object
    Dim bad As String, n As Long, visibleRe As Long, totalRe As Long
    For Each comp In ThisWorkbook.VBProject.VBComponents
        If comp.Type = 3 Then
            Set frm = VBA.UserForms.Add(comp.Name)
            n = n + 1
            For Each ctl In frm.Controls
                If T_IsRangeField(ctl.Name) Then
                    If TypeName(ctl) <> "RefEdit" Then
                        If Not (comp.Name = "frmBI_FunctionLauncher" And ctl.Name <> "txtOutput") Then _
                            bad = bad & comp.Name & "." & ctl.Name & "=" & TypeName(ctl) & "; "
                    Else
                        totalRe = totalRe + 1
                        If ctl.Visible Then
                            visibleRe = visibleRe + 1
                            ' Fields end at the form's outer margin, about 1pt past InsideWidth (as the old "..." buttons did).
                            If ctl.Left + ctl.Width > frm.InsideWidth + 1.5 Then _
                                bad = bad & comp.Name & "." & ctl.Name & " overflows (" & (ctl.Left + ctl.Width) & ">" & frm.InsideWidth & "); "
                            If ctl.Width < 150 Then bad = bad & comp.Name & "." & ctl.Name & " narrow " & ctl.Width & "; "
                        End If
                    End If
                End If
                If ctl.Name Like "cmdArg*" Or ctl.Name = "cmdOutput" Or (ctl.Name Like "cmdPick*" And ctl.Name <> "cmdPickRange") Then
                    bad = bad & comp.Name & " stray " & ctl.Name & "; "
                End If
            Next ctl
            Unload frm
        End If
    Next comp
    T_CheckAllForms = "forms=" & n & " refedits=" & totalRe & " visible=" & visibleRe & " issues=[" & bad & "]"
End Function

Public Function T_Prefill(ByVal formName As String) As String
    Dim frm As Object
    Set frm = VBA.UserForms.Add(formName)
    T_Prefill = TypeName(frm.Controls("txtArg1")) & "|" & frm.Controls("txtArg1").Text & "|" & frm.Controls("txtOutput").Text
    Unload frm
End Function

Public Function T_RunForm(ByVal formName As String, ByVal argList As String, ByVal outAddr As String) As String
    Dim frm As Object, parts() As String, i As Long
    Set frm = VBA.UserForms.Add(formName)
    If Len(argList) > 0 Then
        parts = Split(argList, "~")
        For i = 0 To UBound(parts)
            frm.Controls("txtArg" & CStr(i + 1)).Text = parts(i)
        Next i
    End If
    frm.Controls("txtOutput").Text = outAddr
    frm.Controls("cmdRun").Value = True
    T_RunForm = "ran"
End Function

Public Function T_RunNamed(ByVal formName As String, ByVal fieldList As String) As String
    ' fieldList: name=value~name=value; fires cmdRun.
    Dim frm As Object, parts() As String, kv() As String, i As Long
    Set frm = VBA.UserForms.Add(formName)
    parts = Split(fieldList, "~")
    For i = 0 To UBound(parts)
        kv = Split(parts(i), "=", 2)
        frm.Controls(kv(0)).Text = kv(1)
    Next i
    frm.Controls("cmdRun").Value = True
    T_RunNamed = "ran"
End Function

Public Function T_HelpCheck() As String
    Dim comp As Object, frm As Object, bad As String, n As Long, lbl As Object, i As Long, pc As Long
    For Each comp In ThisWorkbook.VBProject.VBComponents
        If comp.Type = 3 And comp.Name Like "frmBI_F###" Then
            Set frm = VBA.UserForms.Add(comp.Name)
            n = n + 1
            Set lbl = Nothing
            On Error Resume Next
            Set lbl = frm.Controls("lblBIArgHelp")
            On Error GoTo 0
            If lbl Is Nothing Then
                bad = bad & comp.Name & " no panel; "
            Else
                If Len(lbl.Caption) < 10 Then bad = bad & comp.Name & " empty panel; "
                If lbl.Top + lbl.Height > frm.InsideHeight Then bad = bad & comp.Name & " panel clipped " & (lbl.Top + lbl.Height) & ">" & frm.InsideHeight & "; "
                If InStr(lbl.Caption, "Example:") = 0 Then bad = bad & comp.Name & " no example; "
            End If
            If Len(frm.Controls("txtOutput").ControlTipText) = 0 Then bad = bad & comp.Name & " no output tip; "
            Unload frm
        End If
    Next comp
    T_HelpCheck = "forms=" & n & " issues=[" & bad & "]"
End Function
