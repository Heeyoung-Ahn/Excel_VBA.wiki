### Range.AdvancedFilter (Action, CriteriaRange, CopyToRange, Unique)
~~~vba
Sub AF()
    Dim rngDB As Range
    Dim rngCriteria As Range
    Dim rngCopy As Range
    
    With Sheets("data")
        Set rngDB = .Range("A1").CurrentRegion
        Set rngCriteria = .Range("K1").CurrentRegion
        Set rngCopy = .Range("N1").CurrentRegion.Resize(1)
    End With
    
    rngDB.AdvancedFilter xlFilterCopy, rngCriteria, rngCopy, False
End Sub
~~~
***
### 주의할점
* 같은 행에 작성된 조건은 And, 다른 행에 작성된 조건은 Or
* 비교연산자 사용 시: <>100, <>불합격, >=90, 와일드카드 사용 가능
* If the AutoFilter drop-down arrows are visible but no rows are currently filtered (all rows are visible), the AutoFilterMode property is True and the FilterMode property is False.
***
* [코드 샘플1](https://github.com/Heeyoung-Ahn/Excel_VBA/blob/master/sb_AdvancedFilter.bas)
* [코드 샘플2](https://github.com/Heeyoung-Ahn/Excel_VBA/blob/master/sb_AdvancedFilter2.bas)