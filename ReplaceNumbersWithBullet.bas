' ==================================================
' マクロ名: ReplaceNumbersWithBullet
' 用途:
'   Wordで作成した文書（名簿・成績表・医療記録・報告書など）に
'   含まれる半角数字（0〜9）を、すべて「●」に一括置換するマクロ。
'   書類を他者へ共有・印刷・配布する前に数値情報をマスキング（匿名化）
'   したいときに使用する。手作業で1つずつ探す手間を省き、
'   ワンクリックで全数字をまとめて変換できる。
'
' 注意:
'   ・対象は半角数字（0〜9）のみ。
'   ・全角数字（１２３など）は対象外。
'   ・実行後は元に戻せないため、必ず事前にファイルを
'     保存・バックアップしてから実行すること。
'
' 使い方:
'   1. Wordを開き、Alt + F11 でVBAエディタを起動
'   2. 「挿入」→「標準モジュール」をクリック
'   3. このコードを貼り付けて、F5キーまたは「実行」ボタンで実行
' ==================================================

Sub ReplaceNumbersWithBullet()
    Dim i As Integer
    For i = 0 To 9
        With ActiveDocument.Content.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = CStr(i)
            .Replacement.Text = "●"
            .Forward = True
            .Wrap = wdFindContinue
            .MatchCase = False
            .Execute Replace:=wdReplaceAll
        End With
    Next i
    MsgBox "完了しました。"
End Sub
