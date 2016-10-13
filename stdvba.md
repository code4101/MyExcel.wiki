```vb
'获得表格使用的行列数，n是行，m是列
Sub GetUsedRange(st As Worksheet, ByRef n As Long, ByRef m As Long)
    Dim rng As Range
    Set rng = st.UsedRange
    n = rng.Rows.Count
    m = rng.Columns.Count
End Sub

'可参考：http://blog.csdn.net/zutsoft/article/details/45727609
Sub 设置超链接(cel As Range, ByVal link As String, Optional ByVal disp As String = "")
    Dim st As Worksheet
    Set st = cel.Parent
    If disp = "" Then disp = cel.Text
    st.Hyperlinks.Add anchor:=cel, Address:= _
        link, TextToDisplay:=disp
    
End Sub
```


隐藏行列的方法
```vb
Columns(j).Hidden = True
```
