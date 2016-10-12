```vb
'获得表格使用的行列数，n是行，m是列
Sub GetUsedRange(st As Worksheet, ByRef n As Long, ByRef m As Long)
    Dim rng As Range
    Set rng = st.UsedRange
    n = rng.Rows.Count
    m = rng.Columns.Count
End Sub
```


隐藏行列的方法
```vb
Columns(j).Hidden = True
```
