VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClassForms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Obj_Receiver As Object
Private Obj_Name As String
Public Function ShowSettings(Optional mExamCode As String = "248", Optional mSettings As String = "") As String
With frmSettings
    .frmSettingsExamCode = mExamCode
      frmAntibioticList.frmAntibioticListExamCode = mExamCode
    .Show 1
    ShowSettings = ReturnValue
    
End With


  


End Function

Public Function ShowFormBuilder(mExamCode As String, Optional mInstrumentResult As String = "", Optional mData As String = "", Optional mSettings As String = "", Optional mLISProfileID As String = "") As String
With frmFormBuilder
    .wExamCode = mExamCode
    .wData = mData
    .wLISProfileID = mLISProfileID
    .Show 1
    ShowFormBuilder = ReturnValue
End With
End Function


Private Sub Class_Initialize()
'MyConect.StrConect
End Sub
Public Property Let SetConnString(ByVal vNewValue As String)
    myConString = vNewValue
End Property
Public Property Get SetConnString() As String
    SetConnString = "SUPPORTED"
End Property

Public Property Get OBJName() As String
    OBJName = Obj_Name
End Property

Public Property Let OBJName(ByVal vNewValue As String)
    Obj_Name = vNewValue
End Property

Public Property Get Receiver() As Object
    Set Receiver = Obj_Receiver
End Property

Public Property Let Receiver(ByVal vNewValue As Object)
    Set Obj_Receiver = vNewValue
End Property
