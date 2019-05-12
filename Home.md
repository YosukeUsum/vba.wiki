Sub connect_excel_test()

    Dim wdApp As Excel.Application
    Set wdApp = CreateObject("Excel.Application")
    wdApp.Visible = True
     
    MsgBox "Word???????オ??????"
     
    wdApp.Visible = False
    Set wdApp = Nothing

End Sub


Sub open_excel()

    '?f?????I?u?W?F?N?g??????????
    Dim SelectedFile As String
    Dim fileName As String
    
    fileName = "?????.xlsx"
    SelectedFile = CurDir() & "\" & fileName
    
    
    Dim objXlapp As Object: Set objXlapp = CreateObject("Excel.Application")
    Dim objXlbook As Object: Set objXlbook = objXlapp.Workbooks.Open(SelectedFile)
    Dim a As String
    a = objXlbook.Worksheets("test1").Range("A1")

    objXlbook.Worksheets("test1").Range("A2") = "???to??"
    
     Dim lngSheetsuu As Long
    lngSheetsuu = objXlbook.Worksheets.Count
    
    MsgBox a
    
    objXlbook.Save
    Set objXlbook = Nothing
    objXlapp.Quit
    Set objXlapp = Nothing

End Sub

Sub hu()
    
    
    Dim testArr As Variant
    
    testArr = Array(2, 4, 6)
    
    testArr = ReverseArray(testArr)
    
    For Each i In testArr
        ActivePresentation.Slides.Item(i).Delete '1?X?^?[?g
    Next
End Sub

Function ReverseArray(arr As Variant) As Variant
    Dim val As Variant

    With CreateObject("System.Collections.ArrayList") '<-- create a "temporary" array list with late binding
        For Each val In arr '<--| fill arraylist
            .Add val
        Next val
        .Reverse '<--| reverse it
        ReverseArray = .Toarray '<--| write it into an array
    End With
End Function
Private Sub close_ppt()

    ActivePresentation.Close
    
End Sub

Public Sub open_pdf_IE()
    Dim openFilePath As String: openFilePath = "C:\Users\kokokara\Documents\???.pdf"
    Call Shell("explorer.exe " & openFilePath)
End Sub
'???PPT?t?@?C????PDF????????i???f?B???N?g???j
Public Sub save_as_PDF()

  Dim full_path As String
  Dim file_name As String
  
  With ActivePresentation
    full_path = .Path
    file_name = fileNameWithoutExtension(.Name)
    
    '??}??????????h?~
    If Dir(full_path & "\" & file_name & ".pdf") <> "" Then
        Dim errMsg As String
        errMsg = "?????????t?@?C?????????????B?????????????????" & vbCrLf & _
                    "?L?????Z???????t?@?C????J??????????????s??????????B"
                    
        If MsgBox(errMsg, vbOKCancel, "?t?@?C?????G???[") = 1 Then
            .SaveAs _
            fileName:=full_path & "\" & file_name & ".pdf", _
            FileFormat:=ppSaveAsPDF
        Else
            End
        End If
    Else
        .SaveAs _
          fileName:=full_path & "\" & file_name & ".pdf", _
          FileFormat:=ppSaveAsPDF
    End If
  End With
End Sub
'?u.?v??~??
Function fileNameWithoutExtension(ByVal fileName As String) As String
  Dim pos_dot As Long
  ''?g???q???菜??????u.?v???u??ォ??T??
  pos_dot = InStrRev(fileName, ".")
  ''?g???q???菜?????t?@?C????????
  fileNameWithoutExtension = Left(fileName, pos_dot - 1)
End Function

'ActivePresentation.Slides(1).Shapes(7).TextFrame.TextRange.Text'?????e?L?X?g?擾

