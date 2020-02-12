### 컬럼이름 반환
~~~vba
For i = 0 To rs.Fields.Count - 1
    Cells(1, 1).Offset(0, i).Value = rs.Fields(i).Name
Next i
~~~
***
### 레코드 반환
* 방법1) Range.CopyFromRecordset Method 사용  
`Cells(2,1).CopyFromRecordset rs`  
* 방법2) RecordSet.GetRows Method 사용  
`Cells(2, 1).Resize(rs.RecordCount, rs.Fields.Count) = Application.WorksheetFunction.Transpose(rs.GetRows)`  
  * GetRows: 레코드 집합 개체의 여러 레코드를 2차원 배열로 반환(Variant)
  * 이때, GetRows 배열은 열 X 행으로 되어 있어서 엑셀에서 받을 때 Tranpose해서 받아야 함
***
### UserForm의 ListBox에 반환
~~~vba
With Me.lst1
    .ColumnCount = rs.Fields.Count
    .ColumnHeads = True
    .ColumnWidths = "0,100,50,100,50,70,100,0,50"
    .Width = 530
    .TextAlign = fmTextAlignLeft
    .Font = "맑은 고딕"
    .Column = rs.GetRows
End With