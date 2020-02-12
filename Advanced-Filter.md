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
* [코드 샘플1](https://github.com/Heeyoung-Ahn/Excel_VBA/blob/master/sb_AdvancedFilter.bas)
* [코드 샘플2](https://github.com/Heeyoung-Ahn/Excel_VBA/blob/master/sb_AdvancedFilter2.bas)