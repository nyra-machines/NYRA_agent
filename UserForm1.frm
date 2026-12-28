VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "UserForm1"
   ClientHeight    =   3036
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4584
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "NYRA machines® AI"
    Me.Width = 420
    Me.Height = 395
    Me.PictureSizeMode = fmPictureSizeModeStretch
    
    ' --- 1. Πάνω οθόνη (Ιστορικό Chat - δεξιά από τη φιγούρα) ---
    With Me.txtHistory
        .Left = 165
        .Top = 44
        .Width = 148
        .Height = 122
        .BackColor = RGB(0, 230, 0)
        .ForeColor = RGB(15, 30, 15)
        .Font.Name = "Consolas"
        .Font.Size = 8.5
        .Font.Bold = True
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
    End With
    
    ' --- 2. Κάτω οθόνη (Εισαγωγή Prompt) ---
    With Me.txtPrompt
        .Left = 112
        .Top = 212
        .Width = 192
        .Height = 82
        .BackColor = RGB(0, 230, 0)
        .ForeColor = RGB(10, 25, 10)
        .Font.Name = "Consolas"
        .Font.Size = 9
        .Font.Bold = True
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .EnterKeyBehavior = False
    End With
    
    ' --- 3. Πάνω κρεμ κουμπί (Send) ---
    With Me.btnSend
        .Caption = "SEND"
        .Left = 324
        .Top = 212
        .Width = 58
        .Height = 28
        .BackColor = RGB(255, 250, 205)
        .ForeColor = RGB(40, 20, 30)
        .Font.Name = "Consolas"
        .Font.Size = 9
        .Font.Bold = True
    End With
    
    ' --- 4. Κάτω κρεμ κουμπί (Undo) ---
    With Me.btnUndo
        .Caption = "UNDO"
        .Left = 324
        .Top = 256
        .Width = 58
        .Height = 28
        .BackColor = RGB(255, 250, 205)
        .ForeColor = RGB(40, 20, 30)
        .Font.Name = "Consolas"
        .Font.Size = 9
        .Font.Bold = True
    End With
End Sub

Private Sub btnSend_Click()
    Dim msg As String
    msg = Trim(Me.txtPrompt.Text)
    If msg = "" Then Exit Sub
    
    Me.txtPrompt.Text = ""
    AddToHistory "You: " & msg
    DoEvents
    
    Dim res As String
    res = AskAI_FromChat(msg)
    AddToHistory "AI: " & res
End Sub

Private Sub btnUndo_Click()
    Undo_AI
    AddToHistory "AI: Last action undone."
End Sub

Private Sub txtPrompt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn And Shift = 0 Then
        KeyCode = 0
        btnSend_Click
    End If
End Sub

Private Sub AddToHistory(ByVal lineText As String)
    If Me.txtHistory.Text = "" Then
        Me.txtHistory.Text = lineText
    Else
        Me.txtHistory.Text = Me.txtHistory.Text & vbCrLf & "----------------" & vbCrLf & lineText
    End If
    Me.txtHistory.SelStart = Len(Me.txtHistory.Text)
End Sub
