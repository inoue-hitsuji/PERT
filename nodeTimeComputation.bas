Sub 最早開始()
Dim i
Dim v
i = 0
v = 0

Range("b3:b15") = 0

Do
  v = v + 1
  Cells(2, 3).Select                        '基準点に戻る
  Selection.Offset(0, v).Select             '右向きに走査開始
  i = 0                                     '添え字をクリアする
  Do                                        '下向きに走査開始
    Selection.Offset(1, 0).Select
    If Selection <> "" And _
    Cells(3 + v, 2) < Selection.Value + Cells(Selection.Row, 2).Value _
      Then
      Cells(3 + v, 2) = Selection.Value + Cells(Selection.Row, 2).Value
    End If
    i = i + 1
  Loop While i < v
Loop While v < 12

End Sub


Sub 最遅完了()
Dim j
Dim v
j = 0
v = 0

Range("d16:n16") = 100

Cells(16, 15).Select                    '最終イベント最遅完了をセットする。
Selection = Cells(Selection.Row - 1, 2)

Do
  v = v + 1
  Cells(15, 16).Select                  '基準点に戻る
  Selection.Offset(-v, 0).Select        '上向きに走査開始
  j = 0                                 '添え字をクリアする
  Do                                    '左向きに走査開始
    Selection.Offset(0, -1).Select
    If Selection <> "" And _
    Cells(16, 15 - v) > Cells(16, Selection.Column).Value - Selection.Value _
      Then
      Cells(16, 15 - v) = Cells(16, Selection.Column).Value - Selection.Value
    End If
    j = j + 1
  Loop While j < v
Loop While v < 12

End Sub

