' Code of the LabToolsAsk form: a wide pop-up with a message and two buttons named after what they do.
' Excel's MsgBox only offers Yes/No/Cancel and wraps text at a narrow width, so the add-in uses this instead.
' build_addin.py creates the form, adds the controls lblMessage, btnFirst, btnSecond and btnCancel, and pastes this code.
Option Explicit

Public Choice As Long   ' 1 = first button, 2 = second button, 0 = Cancel, Esc or the window's X

Private Const FORM_WIDTH As Single = 560
Private Const MARGIN As Single = 14
Private Const GAP As Single = 8
Private Const BUTTON_HEIGHT As Single = 30
Private Const CANCEL_WIDTH As Single = 80

' secondCaption = "" shows a single button (firstCaption, e.g. "OK") on the right, for messages;
' withCancel adds Cancel next to it (one action to confirm).
Public Sub Setup(title As String, message As String, firstCaption As String, Optional secondCaption As String = "", _
                 Optional withCancel As Boolean = False)
    Me.Caption = title
    Me.Width = FORM_WIDTH
    Dim inner As Single
    inner = Me.InsideWidth - 2 * MARGIN

    With lblMessage
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .WordWrap = True
        .AutoSize = False
        .Left = MARGIN
        .Top = MARGIN
        .Width = inner
        .Caption = message
        .AutoSize = True   ' grows downwards to fit the text at this width
    End With

    Dim top As Single, wide As Single
    top = lblMessage.Top + lblMessage.Height + MARGIN
    If secondCaption = "" And withCancel Then
        PlaceButton btnFirst, firstCaption, MARGIN + inner - 3 * CANCEL_WIDTH - GAP, 2 * CANCEL_WIDTH, top
        PlaceButton btnCancel, "Cancel", MARGIN + inner - CANCEL_WIDTH, CANCEL_WIDTH, top
        btnSecond.Visible = False
        btnCancel.Cancel = True    ' Esc cancels
    ElseIf secondCaption = "" Then
        PlaceButton btnFirst, firstCaption, MARGIN + inner - 2 * CANCEL_WIDTH, 2 * CANCEL_WIDTH, top
        btnSecond.Visible = False
        btnCancel.Visible = False
        btnFirst.Cancel = True     ' Esc closes the message too
    Else
        wide = (inner - CANCEL_WIDTH - 2 * GAP) / 2
        PlaceButton btnFirst, firstCaption, MARGIN, wide, top
        PlaceButton btnSecond, secondCaption, MARGIN + wide + GAP, wide, top
        PlaceButton btnCancel, "Cancel", MARGIN + 2 * (wide + GAP), CANCEL_WIDTH, top
        btnCancel.Cancel = True    ' Esc cancels
    End If
    btnFirst.Default = True        ' Enter picks the first (recommended) button

    Me.Height = top + BUTTON_HEIGHT + MARGIN + (Me.Height - Me.InsideHeight)
    Choice = 0
End Sub

Private Sub PlaceButton(button As MSForms.CommandButton, text As String, x As Single, w As Single, y As Single)
    With button
        .Caption = text
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .Left = x
        .Top = y
        .Width = w
        .Height = BUTTON_HEIGHT
    End With
End Sub

Private Sub btnFirst_Click()
    Choice = 1
    Me.Hide
End Sub

Private Sub btnSecond_Click()
    Choice = 2
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Choice = 0
    Me.Hide
End Sub

' The window's X works like Cancel (hide instead of unloading, so the caller can still read Choice).
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Choice = 0
        Me.Hide
    End If
End Sub
