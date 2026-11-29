VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ItemAdderForm 
   Caption         =   "Add New Items"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4920
   OleObjectBlob   =   "ItemAdderForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ItemAdderForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Spreadsheet configuration:
Const WORKSHEET_INDEX = 1
Const LETTER_FOR_COLUMN_WITH_NAMES = "A"
Const LETTER_FOR_COLUMN_WITH_QUANTITIES = "B"
Const STARTING_ROW_FOR_COLUMN_WITH_NAMES = 2

' Form configuration:
Const HORIZONTAL_MARGIN = 10
Const VERTICAL_MARGIN = 10
Const HORIZONTAL_SPACE = 10
Const VERTICAL_SPACE = 10
Const ROW_COMBOBOX_WIDTH = 100
Const ROW_INPUTBOX_WIDTH = 50
Const ROW_BUTTON_WIDTH = 20
Const ROW_CONTROL_HEIGHT = 20
Const ROW_FONT_SIZE = 12
Const BUTTON_WIDTH = 90
Const BUTTON_HEIGHT = 24

' Names for dynamically created controls:
Const ROW_COMBOBOX_NAME  As String = "ItemNameSelection_Row"
Const ROW_INPUT_NAME  As String = "QuantityInput_Row"
Const ROW_BUTTONPLUS_NAME  As String = "AddButtton_Row"
Const ROW_BUTTONMINUS_NAME As String = "SubButton_Row"
Const ROW_BUTTONDELETE_NAME  As String = "DelButton_Row"

' Global variables:
Dim global_item_names_list As Collection
Dim global_row_events As Collection
Dim global_row_id_list As Collection
Dim global_row_id_counter As Long

' Using WinApi functions to get screen dimensions without the taskbar
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Const SPI_GETWORKAREA = 48
Private Declare PtrSafe Function SystemParametersInfo& Lib "user32" Alias "SystemParametersInfoA" (ByVal uiAction As Long, ByVal uiParam As Long, pvParam As Any, ByVal fWinIni As Long)
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hDC As Long) As Long

Private Sub UserForm_Initialize()
    ' Read item names from spreadsheet
    Set global_item_names_list = New Collection
    
    Dim column_index_item_names As Long
    Dim row_last_index_last As Long
    
    column_index_item_names = Columns(LETTER_FOR_COLUMN_WITH_NAMES).Column
    row_last_index_last = ThisWorkbook.Worksheets(WORKSHEET_INDEX).UsedRange.Rows.Count
    
    Dim current_row As Long
    For current_row = STARTING_ROW_FOR_COLUMN_WITH_NAMES To row_last_index_last
        global_item_names_list.Add Cells(current_row, column_index_item_names).value, Cells(current_row, column_index_item_names).value
    Next current_row
    
    ResetForm
    LoadConfig
End Sub

Private Sub ResetForm()
    Set global_row_events = New Collection
    Set global_row_id_list = New Collection
        
    ' Calculate form dimensions
    Dim form_outside_width As Long
    Dim form_outside_height As Long
    Dim form_inside_width As Long
    Dim form_inside_height As Long
    
    form_outside_width = Me.Width - Me.InsideWidth
    form_inside_width = HORIZONTAL_MARGIN * 2 + HORIZONTAL_SPACE * 2 + ROW_COMBOBOX_WIDTH + ROW_INPUTBOX_WIDTH + ROW_BUTTON_WIDTH * 3
    
    form_outside_height = Me.Height - Me.InsideHeight
    form_inside_height = VERTICAL_MARGIN * 2 + BUTTON_HEIGHT * 2 + VERTICAL_SPACE
    
    Me.Width = form_outside_width + form_inside_width
    Me.Height = form_outside_height + form_inside_height
    
    SumItemsButton.Left = (form_inside_width - HORIZONTAL_SPACE - BUTTON_WIDTH * 2) / 2
    InsertRowButton.Left = SumItemsButton.Left + SumItemsButton.Width + HORIZONTAL_SPACE
    DeleteAllButton.Left = (form_inside_width - BUTTON_WIDTH) / 2
    
    SumItemsButton.Top = VERTICAL_MARGIN
    InsertRowButton.Top = SumItemsButton.Top
    DeleteAllButton.Top = SumItemsButton.Top + SumItemsButton.Height + VERTICAL_SPACE
    
    SumItemsButton.Enabled = False
    InsertRowButton.Enabled = True
    DeleteAllButton.Enabled = False
End Sub

Private Sub LoadConfig()
    On Error GoTo quit
    Dim FSO As Object
    Set FSO = CreateObject("Scripting.FileSystemObject")
    Dim oFile As Object
    Set oFile = FSO.OpenTextFile(GetConfigPath(), 1, False)
    
    Dim line As String
    Dim separator_pos As Long
    Dim loaded_item_name As String
    Dim loaded_quantity As String
    Dim current_item As Variant
    Dim found_item As Boolean
    
    Do While Not oFile.AtEndOfStream
        line = oFile.ReadLine
        separator_pos = InStrRev(line, "=")
        
        If Not IsNull(separator_pos) Then
            loaded_item_name = Left(line, separator_pos - 1)
            loaded_quantity = Mid(line, separator_pos + 1)
            
            If IsNumeric(loaded_quantity) Then
                found_item = False
                
                For Each current_item In global_item_names_list
                    found_item = True
                    If current_item = loaded_item_name Then
                        AddNewControlRow loaded_item_name, loaded_quantity
                        Exit For
                    End If
                Next current_item
            End If
            
        End If
    Loop
    oFile.Close
    
quit:
    Set FSO = Nothing
    Set oFile = Nothing
End Sub

Private Sub InsertRowButton_Click()
    AddNewControlRow
End Sub

Private Sub AddNewControlRow(Optional input_name As String = "", Optional input_quantity As String = "1")
    If global_row_id_list.Count >= global_item_names_list.Count Then
        Exit Sub
    End If
    
    ' Remember which item names were already picked
    Dim list_of_used_names As Collection
    Set list_of_used_names = New Collection
    Dim current_control As Control
    
    For Each current_control In Me.Controls
        If TypeName(current_control) = "ComboBox" Then
            list_of_used_names.Add current_control.value, current_control.value
        End If
    Next current_control
    
    global_row_id_counter = global_row_id_counter + 1
    Dim new_row_id
    new_row_id = CStr(global_row_id_counter)
    global_row_id_list.Add new_row_id, new_row_id
    
    ' Insert new drop-down list
    Dim current_y As Long
    current_y = InsertRowButton.Top

    Dim new_list As MSForms.ComboBox
    Set new_list = Me.Controls.Add("Forms.Combobox.1", ROW_COMBOBOX_NAME & new_row_id)
    With new_list
        .Top = current_y
        .Left = HORIZONTAL_MARGIN
        .Width = ROW_COMBOBOX_WIDTH
        .Height = ROW_CONTROL_HEIGHT
        .ListRows = (Application.UsableHeight - new_list.Top) / (new_list.Height)
        .Font.Size = ROW_FONT_SIZE
        .ControlTipText = "Select item name from the list"
    End With
    
    Dim current_item As Variant
    For Each current_item In global_item_names_list
        new_list.AddItem current_item
    Next current_item
    
    ' Fill the list and pick an item that wasn't selected before
    Dim item_index As Long
    
    For Each current_item In global_item_names_list
        If input_name <> "" Then
            If current_item = input_name Then
                new_list.ListIndex = item_index
                Exit For
            End If
        Else
            If Not InCollection(list_of_used_names, CStr(current_item)) Then
                new_list.ListIndex = item_index
                Exit For
            End If
        End If
        
        item_index = item_index + 1
    Next current_item
    
    ' Add input field
    Dim new_input As MSForms.TextBox
    Set new_input = Me.Controls.Add("Forms.TextBox.1", ROW_INPUT_NAME & new_row_id)
    With new_input
        .Top = current_y
        .Left = new_list.Left + new_list.Width + HORIZONTAL_SPACE
        .Width = ROW_INPUTBOX_WIDTH
        .Height = ROW_CONTROL_HEIGHT
        .value = input_quantity
        .SetFocus
        .SelStart = 0
        .SelLength = Len(.value)
        .Font.Size = ROW_FONT_SIZE
        .ControlTipText = "Type a number that will be added to the current item quantity"
    End With
    
    ' Add new buttons
    Dim new_button_plus As MSForms.CommandButton
    Set new_button_plus = Me.Controls.Add("Forms.CommandButton.1", ROW_BUTTONPLUS_NAME & new_row_id)
    With new_button_plus
        .Top = current_y
        .Left = new_input.Left + new_input.Width
        .Width = ROW_BUTTON_WIDTH
        .Height = ROW_CONTROL_HEIGHT
        .Caption = "+1"
        .ControlTipText = "Click to increase typed number"
    End With
    
    global_row_events.Add New Collection, new_row_id
    
    Dim attached_event As CustomEvents
    Set attached_event = New CustomEvents
    Set attached_event.ButtonPlusMinus = new_button_plus
    global_row_events(new_row_id).Add attached_event
    
    Dim new_button_minus As MSForms.CommandButton
    Set new_button_minus = Me.Controls.Add("Forms.CommandButton.1", ROW_BUTTONMINUS_NAME & new_row_id)
    With new_button_minus
        .Top = current_y
        .Left = new_button_plus.Left + new_button_plus.Width
        .Width = ROW_BUTTON_WIDTH
        .Height = ROW_CONTROL_HEIGHT
        .Caption = "-1"
        .ControlTipText = "Click to decrease typed number"
    End With
    
    Set attached_event = New CustomEvents
    Set attached_event.ButtonPlusMinus = new_button_minus
    global_row_events(new_row_id).Add attached_event
    
    Dim new_button_del As MSForms.CommandButton
    Set new_button_del = Me.Controls.Add("Forms.CommandButton.1", ROW_BUTTONDELETE_NAME & new_row_id)
    With new_button_del
        .Top = current_y
        .Left = new_button_minus.Left + new_button_minus.Width + HORIZONTAL_SPACE
        .Width = ROW_BUTTON_WIDTH
        .Height = ROW_CONTROL_HEIGHT
        .Caption = "Del"
        .ControlTipText = "Click to remove this row"
    End With
    
    Set attached_event = New CustomEvents
    Set attached_event.ButtonDeleteRow = new_button_del
    global_row_events(new_row_id).Add attached_event
    
    ' Move existing buttons down and (un)lock them
    Dim shift_down As Long
    shift_down = ROW_CONTROL_HEIGHT + VERTICAL_SPACE
    InsertRowButton.Top = InsertRowButton.Top + shift_down
    SumItemsButton.Top = SumItemsButton.Top + shift_down
    DeleteAllButton.Top = DeleteAllButton.Top + shift_down
    
    ' Resize the window to fit all the controls
    Dim new_form_height As Long
    Dim available_height As Long
    new_form_height = Me.Height + shift_down
    
    If (Me.Top + new_form_height) > ScreenUsableHeight() Then
        Dim new_form_top As Long
        new_form_top = Me.Top - (new_form_height - Me.Height)
        
        If new_form_top >= 0 Then
            Me.Top = new_form_top
            Me.Height = new_form_height
        Else
            Me.ScrollBars = fmScrollBarsVertical
            Me.ScrollHeight = Me.InsideHeight
        End If
    Else
        Me.Height = new_form_height
    End If
    
    EnableButtons
End Sub

Private Sub EnableButtons()
    InsertRowButton.Enabled = global_row_id_list.Count < global_item_names_list.Count
    SumItemsButton.Enabled = global_row_id_list.Count > 0
    DeleteAllButton.Enabled = global_row_id_list.Count > 0
End Sub

Private Function InCollection(col As Collection, key As String) As Boolean
    ' https://stackoverflow.com/questions/137845/determining-whether-an-object-is-a-member-of-a-collection-in-vba
    Dim var As Variant
    Dim errNumber As Long
    
    InCollection = False
    Set var = Nothing
    
    Err.Clear
    On Error Resume Next
    var = col.Item(key)
    errNumber = CLng(Err.Number)
    On Error GoTo 0
    
    If errNumber = 5 Then
        InCollection = False
    Else
        InCollection = True
    End If
    
End Function

Private Function ScreenUsableHeight() As Long
    ' https://officeoneonline.com/vba/positioning_using_pixels.html
    Dim hDC As Long, ret_val As Long, pixels_per_inch_Y As Long, PointsPerPixel As Long
    Const LOGPIXELSX = 88
    Const LOGPIXELSY = 90
    Const POINTS_PER_INCH As Long = 72
    Const TWIPS_PER_INCH = 1440
    Const TWIPS_PER_POINT = 20
    
    hDC = GetDC(0)
    pixels_per_inch_Y = GetDeviceCaps(hDC, LOGPIXELSY)
    ret_val = ReleaseDC(0, hDC)
    
    Dim DesktopArea As RECT
    Call SystemParametersInfo(SPI_GETWORKAREA, 0, DesktopArea, 0)
    
    ScreenUsableHeight = (DesktopArea.Bottom - DesktopArea.Top) * (TWIPS_PER_INCH / TWIPS_PER_POINT / pixels_per_inch_Y)
End Function

Public Sub AddQuantity(button_name As String, button_caption As String)
    Dim control_id As String
    control_id = GetControlID(button_name)
    
    If IsNumeric(Me.Controls(ROW_INPUT_NAME & control_id).value) And IsNumeric(button_caption) Then
        Me.Controls(ROW_INPUT_NAME & control_id).value = CStr( _
            CLng(Me.Controls(ROW_INPUT_NAME & control_id).value) + CLng(button_caption) _
        )
    End If
End Sub

Public Sub DeleteControlRow(button_name As String)
    Dim todelete_control_id As String
    todelete_control_id = GetControlID(button_name)
    
    If Not InCollection(global_row_id_list, todelete_control_id) Then
        Exit Sub
    End If
    
    Dim deleted_row_y_pos As Long
    deleted_row_y_pos = Me.Controls(ROW_COMBOBOX_NAME & todelete_control_id).Top

    global_row_events.Remove todelete_control_id
    global_row_id_list.Remove todelete_control_id
    
    ' This has to be "Variant" because it doesn't work with "String"
    Dim row_control_names() As Variant
    row_control_names = Array( _
        ROW_COMBOBOX_NAME, _
        ROW_INPUT_NAME, _
        ROW_BUTTONPLUS_NAME, _
        ROW_BUTTONMINUS_NAME, _
        ROW_BUTTONDELETE_NAME _
    )

    Dim i As Long
    For i = LBound(row_control_names) To UBound(row_control_names)
        Me.Controls.Remove row_control_names(i) & todelete_control_id
    Next i
        
    Dim shift_up As Long
    shift_up = -ROW_CONTROL_HEIGHT - VERTICAL_SPACE
    
    ' Shift up controls that are below the deleted row
    Dim current_id As Variant
    For Each current_id In global_row_id_list
        If Me.Controls(ROW_COMBOBOX_NAME & current_id).Top > deleted_row_y_pos Then
            For i = LBound(row_control_names) To UBound(row_control_names)
                Me.Controls(row_control_names(i) & current_id).Top = Me.Controls(row_control_names(i) & current_id).Top + shift_up
            Next i
        End If
    Next current_id
    
    SumItemsButton.Top = SumItemsButton.Top + shift_up
    InsertRowButton.Top = InsertRowButton.Top + shift_up
    DeleteAllButton.Top = DeleteAllButton.Top + shift_up
    Me.Height = Me.Height + shift_up
    
    EnableButtons
End Sub

Public Function GetControlID(button_name As String) As String
    Dim i As Long
    For i = 1 To Len(button_name)
        If IsNumeric(Mid(button_name, i, 1)) Then
            GetControlID = GetControlID & Mid(button_name, i, 1)
        End If
    Next i
End Function

Private Sub SumItemsButton_Click()
    Dim column_index_source As Long
    Dim column_index_destination As Long
    Dim row_last_index_last As Long
    
    column_index_source = Columns(LETTER_FOR_COLUMN_WITH_NAMES).Column
    column_index_destination = Columns(LETTER_FOR_COLUMN_WITH_QUANTITIES).Column
    row_last_index_last = ThisWorkbook.Worksheets(WORKSHEET_INDEX).UsedRange.Rows.Count
    
    Dim item_name As String
    Dim quantity_str As String
    Dim quantity As Long
    Dim current_id As Variant

    For Each current_id In global_row_id_list
        ' Verify typed value
        If IsNumeric(Me.Controls(ROW_INPUT_NAME & current_id).value) Then
            quantity = CLng(Me.Controls(ROW_INPUT_NAME & current_id).value)
            
            If quantity <> 0 Then
                ' Find apropriate row in the spreadsheet and add number
                Dim current_row As Long
                For current_row = STARTING_ROW_FOR_COLUMN_WITH_NAMES To row_last_index_last
                    If Me.Controls(ROW_COMBOBOX_NAME & current_id).value = Cells(current_row, column_index_source).value Then
                        Cells(current_row, column_index_destination).value = Cells(current_row, column_index_destination).value + quantity
                        Exit For
                    End If
                Next current_row
            End If
            
        End If
    Next current_id
    
    SaveConfig
    Me.Hide
End Sub

Private Function GetConfigPath()
    GetConfigPath = ThisWorkbook.Path & "\"
    Dim dot_pos As Long
    dot_pos = InStrRev(ThisWorkbook.Name, ".")
    
    If IsNull(dot_pos) Then
        GetConfigPath = GetConfigPath & ThisWorkbook.Name
    Else
        GetConfigPath = GetConfigPath & Left(ThisWorkbook.Name, dot_pos - 1)
    End If
    
    GetConfigPath = GetConfigPath & ".txt"
End Function

Private Sub SaveConfig()
    Dim FSO As Object
    Set FSO = CreateObject("Scripting.FileSystemObject")
    Dim oFile As Object
    On Error GoTo quit
    Set oFile = FSO.CreateTextFile(GetConfigPath())
    
    Dim current_id As Variant
    For Each current_id In global_row_id_list
        oFile.Write Me.Controls(ROW_COMBOBOX_NAME & current_id).value & "=" & Me.Controls(ROW_INPUT_NAME & current_id).value & vbNewLine
    Next current_id
    
    oFile.Close
    
quit:
    Set FSO = Nothing
    Set oFile = Nothing
End Sub

Private Sub DeleteAllButton_Click()
    Dim current_control As Control
    For Each current_control In Me.Controls
        If GetControlID(current_control.Name) <> "" Then
            Me.Controls.Remove current_control.Name
        End If
    Next current_control
    
    ResetForm
End Sub
