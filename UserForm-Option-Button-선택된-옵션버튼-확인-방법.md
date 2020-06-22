### 동일한 프레임 안에 옵션 버튼 배치
### 어떤 옵션 버튼이 선택되었는지 i 값에 반환
~~~vba
Dim ctrl As MSForms.controls
Dim i As Integer '옵션 선택 반환

For Each ctrl In fra7.Controls
    If ctrl.Value = True Then
        i = Right(ctrl.Name, 1)
    End If
Next ctrl
~~~