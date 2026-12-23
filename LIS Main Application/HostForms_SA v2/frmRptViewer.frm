VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmRptViewer 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Report Viewer"
   ClientHeight    =   5670
   ClientLeft      =   4365
   ClientTop       =   3435
   ClientWidth     =   6960
   Icon            =   "frmRptViewer.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   5670
   ScaleWidth      =   6960
   ShowInTaskbar   =   0   'False
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   3780
      TabIndex        =   2
      Top             =   4860
      Visible         =   0   'False
      Width           =   2355
   End
   Begin VB.CommandButton cmdApprove 
      Caption         =   "Approve Result"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   780
      TabIndex        =   1
      Top             =   4890
      Visible         =   0   'False
      Width           =   2355
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   5055
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   60
      Width           =   6915
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   0   'False
      EnableProgressControl=   -1  'True
      EnableSearchControl=   0   'False
      EnableRefreshButton=   0   'False
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   0   'False
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   0   'False
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuPrint 
         Caption         =   "&Print"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnusep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
         Shortcut        =   ^X
      End
   End
End
Attribute VB_Name = "frmRptViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private yRefNum As String
Private yTag As String
Private yShowPrintButton As Boolean
Private yShowApprove As Boolean
Dim blnDirectPrint As Boolean

Private Sub cmdApprove_Click()
    ApproveSent = True
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub CRViewer1_CloseButtonClicked(useDefault As Boolean)
    Unload Me
End Sub

Private Sub CRViewer1_PrintButtonClicked(useDefault As Boolean)
    CRViewer1.PrintReport
    If Me.Caption = "Result Print Preview" Then
'        myConnection.Execute "Update tbLabInstrumentResults set Printed = 1, Status = '2' where refnum ='" & yRefNum & "'"
'        myConnection.Execute "Update tbPatientMaster set Printed = 1, PrintDate = '" & Format(Now, "mm/dd/yyyy HH:mm") & "' where refnum ='" & yRefNum & "'"
    End If
    Unload Me
End Sub

Private Sub Form_Load()
    CRViewer1.ReportSource = Report
    If blnDirectPrint Then
       CRViewer1.PrintReport
    Else
        CRViewer1.EnablePrintButton = yShowPrintButton
        CRViewer1.EnableExportButton = yShowPrintButton
        mnuFile.enabled = yShowPrintButton
       CRViewer1.ViewReport
    End If
End Sub

Private Sub Form_Resize()
    CRViewer1.Left = 0
    If yShowApprove Then
        CRViewer1.height = ScaleHeight - cmdApprove.height
        CRViewer1.Width = ScaleWidth
        cmdCancel.Visible = True
        cmdApprove.Visible = True
        cmdCancel.Width = ScaleWidth / 2
        cmdApprove.Width = ScaleWidth / 2
        cmdCancel.Left = 0
        cmdApprove.Left = cmdCancel.Width
        cmdApprove.Top = CRViewer1.height
        cmdCancel.Top = cmdApprove.Top
    Else
        CRViewer1.height = ScaleHeight
        CRViewer1.Width = ScaleWidth
        cmdApprove.Visible = False
        cmdCancel = False
    End If
    DoEvents
    Do While CRViewer1.IsBusy
    Me.MousePointer = 11
    Loop
    Me.MousePointer = 0
    CRViewer1.Zoom 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set Report = Nothing
End Sub

Public Property Let directPrint(ByVal blnNewValue As Boolean)
   blnDirectPrint = blnNewValue
End Property

Public Property Let wRefNum(ByVal strNewValue As String)
   yRefNum = strNewValue
End Property

Public Property Let wShowApprove(ByVal strNewValue As Boolean)
   yShowApprove = strNewValue
End Property

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuPrint_Click()
    CRViewer1.PrintReport
    Unload Me
End Sub

Public Property Let wTag(ByVal vNewValue As String)
    yTag = vNewValue
End Property

Public Property Let wShowPrintButton(ByVal vNewValue As Boolean)
    yShowPrintButton = vNewValue
    mnuFile.enabled = yShowPrintButton
    CRViewer1.EnablePrintButton = yShowPrintButton
End Property
