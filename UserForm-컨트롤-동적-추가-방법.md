### 기본문법
~~~vba
Set ctl = me.Controls.Add(ControlClass[, Name, Visible])
~~~
* Name 생략 시  TextBox1 형태로 이름 부여됨
* Visible  생략 시 True로 설정됨
* ControlClass
  * 예: "Forms.TextBox.1"
* 샘플
~~~vba
Dim txtBox as MSForms.TextBox
Set txtBox = me.Controls.Add("Forms.TextBox1", "txt_sample")
With txtBox
  .Top = 20
  .Left = 20
  .Width = 30
End With
~~~
* 동적으로 추가된 컨트롤에 접근하는 방법
  `Me.Controls("txt_sample")`
  * Me.txt_sample 방식으로는 접근 불가
* 컨트롤 삭제 시
  `Me.Controls.Remove "txt_sample"`
* 동적으로 추가된 컨트롤에 작업 시
~~~vba
Dim obj AS Object
Dim i As Integer

i = 1
For Each obj In me.Controls
  If Left(obj.Name, 3) = "txt" Then
    obj.Text = Cells(i, 1).Value
  End If
Next obj
~~~
***

### 샘플코드
~~~vba
Dim Mycmd As Control

Private Sub CommandButton1_Click()
 
    Set Mycmd = Me.Controls.Add("Forms.commandbutton.1")
    With Mycmd
        .Left = 18
        .Top = 150
        .Width = 175
        .Height = 20
        .Name = "cmd_test"
        .Caption = "This is fun." & Mycmd.Name
    End With
 
End Sub
 
Private Sub UserForm_AddControl(ByVal Control As MSForms.Control)
    Label1.Caption = "Control was Added."
End Sub
~~~

***
### UserForm에서 컨트롤 동적 추가 샘플코드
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