### UserForm에서 컨트롤 동적 추가 방법
~~~vba
Private Sub UserForm_Initialize()
    Dim 가로줄 As Integer
    Dim 세로줄 As Integer
    Dim 라벨객체 As msforms.Label
	
    For 세로줄 = 1 To 31
        For 가로줄 = 1 To 48
        Set 라벨객체 = Me.Controls.Add("Forms.Label.1")
        With 라벨객체
            .Visible = True
            .Width = 12
            .Height = 12
            .Left = 42 + (12 * (가로줄 - 1))
            .Top = 500 - (12 * (세로줄 - 1))
            .Name = "일" & 세로줄 & "시" & 가로줄
            .Caption = "1"
        End With
        Next
    Next
End Sub
Private Sub UserForm_Initialize()
    Dim 가로줄 As Integer
    Dim 세로줄 As Integer
    Dim 라벨객체 As msforms.Label
    
    For 세로줄 = 1 To 31
        For 가로줄 = 0 To 47
        Set 라벨객체 = Me.Controls.Add("Forms.Label.1", "일" & 세로줄 & "시" & 가로줄, True)
        With 라벨객체
            .Visible = True
            .Width = 12
            .Height = 12
            .Left = 51 + (12 * (가로줄 - 1))
            .Top = 114 + (12 * (세로줄 - 1))
            .Caption = ""
            .BorderColor = RGB(0, 0, 0)
            .BorderStyle = fmBorderStyleSingle
            .BackColor = RGB(255, 255, 255)
        End With
        Next
    Next
End Sub

'Multipage 상에 텍스트 라벨을 코드로 추가하고 싶을 수 있다.
Private Sub UserForm_Initialize()
    Dim 가로줄 As Integer
    Dim 세로줄 As Integer
    Dim 라벨객체 As MSForms.Label
	
    For 세로줄 = 1 To 31
        For 가로줄 = 1 To 48
        Set 라벨객체 = Me.MultiPage1("TestPage").Add("Forms.Label.1", "일" & 세로줄 & "시" & 가로줄, True)
        With 라벨객체
            .Visible = True
            .Width = 12
            .Height = 12
            .Left = 42 + (12 * (가로줄 - 1))
            .Top = 500 - (12 * (세로줄 - 1))
            .Caption = "1"
        End With
        Next
    Next
End Sub
~~~