VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CustomEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WithEvents ButtonPlusMinus As MSForms.CommandButton
Attribute ButtonPlusMinus.VB_VarHelpID = -1
Public WithEvents ButtonDeleteRow As MSForms.CommandButton
Attribute ButtonDeleteRow.VB_VarHelpID = -1

Private Sub ButtonPlusMinus_Click()
    ItemAdderForm.AddQuantity ButtonPlusMinus.Name, ButtonPlusMinus.Caption
End Sub

Private Sub ButtonDeleteRow_Click()
    ItemAdderForm.DeleteControlRow ButtonDeleteRow.Name
End Sub
