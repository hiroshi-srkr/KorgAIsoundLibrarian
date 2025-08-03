Attribute VB_Name = "Module4"
 
'********************************************
'バイナリファイルの読み込みテストプログラム
'********************************************
Sub BinaryMain_test()
    
    Dim strFilePath As String
    Dim strFileName As String
    Dim strFile As String
    '//ファイル名を生成
    
    Sheets("MenuKorg").Select
    strFilePath = Cells(31, 5).Value
    strFileName = Cells(32, 5).Value

    If strFilePath = "" Then
        strFilePath = ThisWorkbook.Path
    End If
    
    If strFileName = "" Then
        MsgBox "ファイル名が指定されていません。"
        
    Else
        strFile = strFilePath & "\" & strFileName
        
        If Dir(strFile) <> "" Then
            
    '//全て(数式、文字列、書式、コメント、アウトライン)クリア
    
            Sheets("BulkData").Activate
            Cells.Select
            Selection.Clear
            Selection.Font.Name = "ＭＳ　ゴシック"
            Selection.Font.Size = 12
            Range("A1").Select
  
   
    '//バイナリファイルを読み込み（テストデータファイルを読み込み）
            Call ReadBinaryFile(strFile)
            
        Else
            MsgBox strFile & vbCrLf & _
                    "が存在しません"
        End If
    End If

End Sub
'********************************************
'テストファイルからバイナリデータを読み込み
'********************************************
Sub ReadBinaryFile(ByVal strfil As String)
    Dim buff() As Byte
    Dim fp As Long
    Dim filesize As Long, NowLoc As Long
    Dim idx As Long, gyo As Long
    Dim strBinary As String
    '//FreeFile関数で使用可能なファイル番号を割り当て
    fp = FreeFile
    '//ファイルを開く
    Open strfil For Binary As #fp
    '//ファイルサイズ分の読み込み領域を確保して読み込む場合の実装例
    'ReDim buff(FileLen(strfil))
    'Get #fp, 1, buff
    '//実装例ここまで
    '//ヘッダ情報をシートに出力
    
    Cells(1, 1) = "         00 01 02 03 04 05 06 07 08 09 0A 0B 0C 0D 0E 0F "
    Cells(2, 1) = "---------------------------------------------------------"
    '//ファイルの終端まで指定サイズ(最大16バイト)繰り返し読み込む
    gyo = 3
    Do While NowLoc < LOF(fp)
        '//最大16バイト分の領域を確保し初期化
        If (LOF(fp) - NowLoc) >= 16 Then
            '//残りのファイルサイズが16バイト以上のとき
            ReDim buff(15)
        Else
            '//最終読み込み時(497バイト～500バイト目)は残りのファイルサイズが16未満
            ReDim buff(LOF(fp) - NowLoc - 1)
        End If
        '//データを読み込み
        Get #fp, , buff
        '//表示用のアドレスを生成("00000000"とHexの戻り値を連結した文字列の右から8文字)
        strBinary = Right("00000000" & Hex(NowLoc), 8) & " "
        '//現在位置をを保持する(ループBreak判定用)
        NowLoc = Loc(fp)
        '//出力文字列を生成
        For idx = 0 To UBound(buff)
            strBinary = strBinary + Right("00" & Hex(buff(idx)), 2) + " "
        Next
        '//シートの1列目に結果を表示
        Cells(gyo, 1) = strBinary
        gyo = gyo + 1
    Loop
    '//ファイルを閉じる
    Close (fp)
End Sub

