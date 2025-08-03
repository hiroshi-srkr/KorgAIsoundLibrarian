Attribute VB_Name = "Module5"

'***************************************************
' 01/W用Sysexファイル読み込み メインプログラム
'***************************************************
Sub BinaryMainKorg01W()
    Dim strFilePath As String
    Dim strFileName As String
    Dim strFile As String
    Dim objFileSys As Object
    Dim strLibName As String
    '//ファイル名を生成
    
    Sheets("MenuKorg").Select
    strFilePath = Cells(39, 5).Value
    strFileName = Cells(40, 5).Value

    If strFilePath = "" Then
        strFilePath = ThisWorkbook.Path
    End If
    
    If strFileName = "" Then
        MsgBox "ファイル名が指定されていません。"
        
    Else
        strFile = strFilePath & "\" & strFileName
        
        If Dir(strFile) <> "" Then
  
        'ファイルシステムを扱うオブジェクトを作成
            Set objFileSys = CreateObject("Scripting.FileSystemObject")
            
        '//バイナリファイルを読み込み（Sysexファイルを読み込み）
            strLibName = objFileSys.GetBaseName(strFile)
            Call ReadSysexFileKorg01W(strFile, strLibName)
            Sheets("MenuKorg").Select
            MsgBox "Sysexデータの読み込みが完了しました。"
            Set objFileSys = Nothing
        Else
            MsgBox strFile & vbCrLf & _
                    "が存在しません"
        End If
    End If

End Sub

'********************************************
' 01/W用Sysexファイルからバイナリデータ読み込み
'********************************************
Sub ReadSysexFileKorg01W(ByVal strfil As String, Optional strLibName As String)
    Dim buff() As Byte
    Dim fp As Long
    Dim filesize As Long, NowLoc As Long
    Dim idx As Long, gyo As Long
    Dim strBinary As String
    Dim wsTALGet As String
    
    Dim VoiceName As String
        
    Dim Data_set
    Dim DType
    Dim DLength
    Dim DataStr As String
    Dim VoiceData_str() As String
    Dim VoiceData_byt() As Byte
    Dim i
    Dim c
    Dim cc
    Dim sr As Long, tr As Long, tc As Long
    Dim ssr As Long
    'Dim chksum2 As Long
        
       
    '//FreeFile関数で使用可能なファイル番号を割り当て
    fp = FreeFile
    '//ファイルを開く
    Open strfil For Binary As #fp
    '//ファイルサイズ分の読み込み領域を確保して読み込む場合の実装例
    ReDim buff(FileLen(strfil))
    Get #fp, 1, buff
    '//実装例ここまで

    '//ファイルを閉じる
    Close (fp)
    
    'シート書き込み用カウンター初期化
    tr = 8
    tc = 2
    
    If Hex(buff(0)) = "F0" Then
   
    '読み込みカウンター初期化（ヘッダーの読み飛ばし7バイト目から）
    sr = 6
   
    'Sysexデータの4バイト目を確認しX2データか05R/Wデータか01/WデータかM1データかを判別
     
        If Hex(buff(3)) = "19" And Hex(buff(4)) = "4C" Then

            MsgBox "このSysexデータはM1用です。"
        
        ElseIf Hex(buff(3)) = "19" And Hex(buff(4)) = "50" Then

            MsgBox "このSysexデータはM1用です。"
            GoTo ErrLine
        
        ElseIf Hex(buff(3)) = "35" And Hex(buff(4)) = "4C" Then

            MsgBox "このSysexデータはX2/X3用です。"
            GoTo ErrLine
    
        ElseIf Hex(buff(3)) = "36" And Hex(buff(4)) = "4C" Then
    
            MsgBox "このSysexデータは05R/W用です。"
            GoTo ErrLine
    
        ElseIf Hex(buff(3)) = "2B" And Hex(buff(4)) = "4C" Then
            
            Data_set = 200
            DType = 3
            DLength = 39315
    
        Else
    
            MsgBox "このSysexデータはProgramデータではありません。"
            GoTo ErrLine
        
        End If
    
    DataStr = "F0"
    
    For c = 0 To DLength - 8 Step 8
            
        Bit7Str = DecToBin(Hex("&H" & buff(sr + 0)), 8)
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 8, 1) & DecToBin(Hex("&H" & buff(sr + 1)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 7, 1) & DecToBin(Hex("&H" & buff(sr + 2)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 6, 1) & DecToBin(Hex("&H" & buff(sr + 3)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 5, 1) & DecToBin(Hex("&H" & buff(sr + 4)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 4, 1) & DecToBin(Hex("&H" & buff(sr + 5)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 3, 1) & DecToBin(Hex("&H" & buff(sr + 6)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 2, 1) & DecToBin(Hex("&H" & buff(sr + 7)), 7)))
        
        sr = sr + 8
            
    Next c
            
        Bit7Str = DecToBin(Hex("&H" & buff(sr + 0)), 8)
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 8, 1) & DecToBin(Hex("&H" & buff(sr + 1)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 7, 1) & DecToBin(Hex("&H" & buff(sr + 2)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 6, 1) & DecToBin(Hex("&H" & buff(sr + 3)), 7)))
        DataStr = DataStr & " " & HEX2(BinToDec(Mid(Bit7Str, 5, 1) & DecToBin(Hex("&H" & buff(sr + 4)), 7)))
            
            
            
        'Debug.Print DataStr
            
    'data_strを分割して配列VoiceData_strに入れる
    VoiceData_str = Split(DataStr, " ")
    
    '配列VoiceData_strのデータをByteデータに変換するため配列VoiceData_bytに入れる
    ReDim VoiceData_byt(UBound(VoiceData_str))

    For i = 0 To UBound(VoiceData_str)
        VoiceData_byt(i) = "&h" & VoiceData_str(i)
    Next i
    
    '01/Wデータの場合
    If DType = 3 Then
    
        ssr = 1
    
        'データ出力用シート
        wsTALGet = "01WVoiceData"
    
        Sheets(wsTALGet).Activate
        ActiveSheet.Unprotect
        Range("B8:F207").ClearContents
        Range("h8:J207").ClearContents
        Range("L8:HX207").ClearContents
        ActiveSheet.Protect
    
    
            For cc = 1 To Data_set
                   
                'VoiceNameをコードから文字列に変換
                VoiceName = Chr(Hex("&H" & VoiceData_byt(ssr + 0))) & Chr(Hex("&H" & VoiceData_byt(ssr + 1))) & Chr(Hex("&H" & VoiceData_byt(ssr + 2))) & _
                 Chr(Hex("&H" & VoiceData_byt(ssr + 3))) & Chr(Hex("&H" & VoiceData_byt(ssr + 4))) & Chr(Hex("&H" & VoiceData_byt(ssr + 5))) & _
                 Chr(Hex("&H" & VoiceData_byt(ssr + 6))) & Chr(Hex("&H" & VoiceData_byt(ssr + 7))) & Chr(Hex("&H" & VoiceData_byt(ssr + 8))) & _
                 Chr(Hex("&H" & VoiceData_byt(ssr + 9)))
            
                Cells(tr, tc).Value = VoiceName
            
                Cells(tr, tc + 1).Value = Hex("&H" & VoiceData_byt(ssr + 10))
                Cells(tr, tc + 2).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 11)), 8), 1))
                Cells(tr, tc + 3).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 11)), 8), 7, 1))
                Cells(tr, tc + 4).Value = Hex("&H" & VoiceData_byt(ssr + 12))
                'Cells(tr, tc + 5).Value = Hex("&H" & VoiceData_byt(ssr + 13))
                Cells(tr, tc + 6).Value = Hex("&H" & VoiceData_byt(ssr + 13))
                Cells(tr, tc + 7).Value = OctStr(Val(Hex("&H" & VoiceData_byt(ssr + 14))))
                Cells(tr, tc + 8).Value = Hex("&H" & VoiceData_byt(ssr + 15))
                'Cells(tr, tc + 9).Value = Hex("&H" & VoiceData_byt(ssr + 16))
                Cells(tr, tc + 10).Value = Hex("&H" & VoiceData_byt(ssr + 16))
                Cells(tr, tc + 11).Value = OctStr(Val(Hex("&H" & VoiceData_byt(ssr + 17))))
            
                Cells(tr, tc + 12).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 18)), 8))
                Cells(tr, tc + 13).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 19)), 8))
                Cells(tr, tc + 14).Value = Hex("&H" & VoiceData_byt(ssr + 20))
                Cells(tr, tc + 15).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 21)), 8))
                Cells(tr, tc + 16).Value = Hex("&H" & VoiceData_byt(ssr + 22))
                Cells(tr, tc + 17).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 23)), 8))
                Cells(tr, tc + 18).Value = Hex("&H" & VoiceData_byt(ssr + 24))
                Cells(tr, tc + 19).Value = Hex("&H" & VoiceData_byt(ssr + 25))
                Cells(tr, tc + 20).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 26)), 8))
                Cells(tr, tc + 21).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 27)), 8))
                Cells(tr, tc + 22).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 28)), 8))
                Cells(tr, tc + 23).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 29)), 8), 3))
                Cells(tr, tc + 24).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 29)), 8), 3, 1))
                Cells(tr, tc + 25).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 29)), 8), 2, 1))
                Cells(tr, tc + 26).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 29)), 8), 1))
                Cells(tr, tc + 27).Value = Hex("&H" & VoiceData_byt(ssr + 30))
                Cells(tr, tc + 28).Value = Hex("&H" & VoiceData_byt(ssr + 31))
                Cells(tr, tc + 29).Value = Hex("&H" & VoiceData_byt(ssr + 32))
                Cells(tr, tc + 30).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 33)), 8))
                Cells(tr, tc + 31).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 34)), 8))
                Cells(tr, tc + 32).Value = Hex("&H" & VoiceData_byt(ssr + 35))
                Cells(tr, tc + 33).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 36)), 8))
                Cells(tr, tc + 34).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 37)), 8))
                Cells(tr, tc + 35).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 38)), 8))
                Cells(tr, tc + 36).Value = Hex("&H" & VoiceData_byt(ssr + 39))
                Cells(tr, tc + 37).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 40)), 8))
                Cells(tr, tc + 38).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 41)), 8), 3))
                Cells(tr, tc + 39).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 41)), 8), 1))
                Cells(tr, tc + 40).Value = Hex("&H" & VoiceData_byt(ssr + 42))
                Cells(tr, tc + 41).Value = Hex("&H" & VoiceData_byt(ssr + 43))
                Cells(tr, tc + 42).Value = Hex("&H" & VoiceData_byt(ssr + 44))
                Cells(tr, tc + 43).Value = Hex("&H" & VoiceData_byt(ssr + 45))
                Cells(tr, tc + 44).Value = Hex("&H" & VoiceData_byt(ssr + 46))
                Cells(tr, tc + 45).Value = Hex("&H" & VoiceData_byt(ssr + 47))
                Cells(tr, tc + 46).Value = Hex("&H" & VoiceData_byt(ssr + 48))
                Cells(tr, tc + 47).Value = Hex("&H" & VoiceData_byt(ssr + 49))
                Cells(tr, tc + 48).Value = Hex("&H" & VoiceData_byt(ssr + 50))
                Cells(tr, tc + 49).Value = Hex("&H" & VoiceData_byt(ssr + 51))
                Cells(tr, tc + 50).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 52)), 8))
                Cells(tr, tc + 51).Value = Hex("&H" & VoiceData_byt(ssr + 53))
                Cells(tr, tc + 52).Value = Hex("&H" & VoiceData_byt(ssr + 54))
                Cells(tr, tc + 53).Value = Hex("&H" & VoiceData_byt(ssr + 55))
                Cells(tr, tc + 54).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 56)), 8))
                Cells(tr, tc + 55).Value = Hex("&H" & VoiceData_byt(ssr + 57))
                Cells(tr, tc + 56).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 58)), 8))
                Cells(tr, tc + 57).Value = Hex("&H" & VoiceData_byt(ssr + 59))
                Cells(tr, tc + 58).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 60)), 8))
                Cells(tr, tc + 59).Value = Hex("&H" & VoiceData_byt(ssr + 61))
                Cells(tr, tc + 60).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 62)), 8))
                Cells(tr, tc + 61).Value = Hex("&H" & VoiceData_byt(ssr + 63))
                Cells(tr, tc + 62).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 64)), 8))
                Cells(tr, tc + 63).Value = Hex("&H" & VoiceData_byt(ssr + 65))
                Cells(tr, tc + 64).Value = Hex("&H" & VoiceData_byt(ssr + 66))
                Cells(tr, tc + 65).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 67)), 8))
                Cells(tr, tc + 66).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 68)), 8))
                Cells(tr, tc + 67).Value = Hex("&H" & VoiceData_byt(ssr + 69))
                Cells(tr, tc + 68).Value = Hex("&H" & VoiceData_byt(ssr + 70))
                Cells(tr, tc + 69).Value = Hex("&H" & VoiceData_byt(ssr + 71))
                Cells(tr, tc + 70).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 72)), 8))
                Cells(tr, tc + 71).Value = Hex("&H" & VoiceData_byt(ssr + 73))
                Cells(tr, tc + 72).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 74)), 8))
                Cells(tr, tc + 73).Value = Hex("&H" & VoiceData_byt(ssr + 75))
                Cells(tr, tc + 74).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 76)), 8))
                Cells(tr, tc + 75).Value = Hex("&H" & VoiceData_byt(ssr + 77))
                Cells(tr, tc + 76).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 1))
                Cells(tr, tc + 77).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 7, 1))
                Cells(tr, tc + 78).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 6, 1))
                Cells(tr, tc + 79).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 5, 1))
                Cells(tr, tc + 80).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 4, 1))
                Cells(tr, tc + 81).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 3, 1))
                Cells(tr, tc + 82).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 2, 1))
                Cells(tr, tc + 83).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 78)), 8), 1))
                Cells(tr, tc + 84).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 1))
                Cells(tr, tc + 85).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 7, 1))
                Cells(tr, tc + 86).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 6, 1))
                Cells(tr, tc + 87).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 5, 1))
                Cells(tr, tc + 88).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 4, 1))
                Cells(tr, tc + 89).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 3, 1))
                Cells(tr, tc + 90).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 2, 1))
                Cells(tr, tc + 91).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 79)), 8), 1))
                Cells(tr, tc + 92).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 1))
                Cells(tr, tc + 93).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 7, 1))
                Cells(tr, tc + 94).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 6, 1))
                Cells(tr, tc + 95).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 5, 1))
                Cells(tr, tc + 96).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 4, 1))
                Cells(tr, tc + 97).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 3, 1))
                Cells(tr, tc + 98).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 2, 1))
                Cells(tr, tc + 99).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 80)), 8), 1))
                Cells(tr, tc + 100).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 1))
                Cells(tr, tc + 101).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 7, 1))
                Cells(tr, tc + 102).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 6, 1))
                Cells(tr, tc + 103).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 5, 1))
                Cells(tr, tc + 104).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 4, 1))
                Cells(tr, tc + 105).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 3, 1))
                Cells(tr, tc + 106).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 2, 1))
                Cells(tr, tc + 107).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 81)), 8), 1))
                Cells(tr, tc + 108).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 82)), 8), 4))
                Cells(tr, tc + 109).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 82)), 8), 4))
                Cells(tr, tc + 110).Value = Hex("&H" & VoiceData_byt(ssr + 83))
                Cells(tr, tc + 111).Value = Hex("&H" & VoiceData_byt(ssr + 84))
                Cells(tr, tc + 112).Value = Hex("&H" & VoiceData_byt(ssr + 85))
                Cells(tr, tc + 113).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 86)), 8))
                Cells(tr, tc + 114).Value = Hex("&H" & VoiceData_byt(ssr + 87))
                Cells(tr, tc + 115).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 88)), 8))
                Cells(tr, tc + 116).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 89)), 8), 2))
                Cells(tr, tc + 117).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 89)), 8), 3, 2))
                Cells(tr, tc + 118).Value = PanStr01W(Val(Hex("&H" & VoiceData_byt(ssr + 90))))
            
                Cells(tr, tc + 119).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 91)), 8))
                Cells(tr, tc + 120).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 92)), 8), 3))
                Cells(tr, tc + 121).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 92)), 8), 1))
                Cells(tr, tc + 122).Value = Hex("&H" & VoiceData_byt(ssr + 93))
                Cells(tr, tc + 123).Value = Hex("&H" & VoiceData_byt(ssr + 94))
                Cells(tr, tc + 124).Value = Hex("&H" & VoiceData_byt(ssr + 95))
                Cells(tr, tc + 125).Value = Hex("&H" & VoiceData_byt(ssr + 96))
                Cells(tr, tc + 126).Value = Hex("&H" & VoiceData_byt(ssr + 97))
                Cells(tr, tc + 127).Value = Hex("&H" & VoiceData_byt(ssr + 98))
                Cells(tr, tc + 128).Value = Hex("&H" & VoiceData_byt(ssr + 99))
                Cells(tr, tc + 129).Value = Hex("&H" & VoiceData_byt(ssr + 100))
                Cells(tr, tc + 130).Value = Hex("&H" & VoiceData_byt(ssr + 101))
                Cells(tr, tc + 131).Value = Hex("&H" & VoiceData_byt(ssr + 102))
                Cells(tr, tc + 132).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 103)), 8))
                Cells(tr, tc + 133).Value = Hex("&H" & VoiceData_byt(ssr + 104))
                Cells(tr, tc + 134).Value = Hex("&H" & VoiceData_byt(ssr + 105))
                Cells(tr, tc + 135).Value = Hex("&H" & VoiceData_byt(ssr + 106))
                Cells(tr, tc + 136).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 107)), 8))
                Cells(tr, tc + 137).Value = Hex("&H" & VoiceData_byt(ssr + 108))
                Cells(tr, tc + 138).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 109)), 8))
                Cells(tr, tc + 139).Value = Hex("&H" & VoiceData_byt(ssr + 110))
                Cells(tr, tc + 140).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 111)), 8))
                Cells(tr, tc + 141).Value = Hex("&H" & VoiceData_byt(ssr + 112))
                Cells(tr, tc + 142).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 113)), 8))
                Cells(tr, tc + 143).Value = Hex("&H" & VoiceData_byt(ssr + 114))
                Cells(tr, tc + 144).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 115)), 8))
                Cells(tr, tc + 145).Value = Hex("&H" & VoiceData_byt(ssr + 116))
                Cells(tr, tc + 146).Value = Hex("&H" & VoiceData_byt(ssr + 117))
                Cells(tr, tc + 147).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 118)), 8))
                Cells(tr, tc + 148).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 119)), 8))
                Cells(tr, tc + 149).Value = Hex("&H" & VoiceData_byt(ssr + 120))
                Cells(tr, tc + 150).Value = Hex("&H" & VoiceData_byt(ssr + 121))
                Cells(tr, tc + 151).Value = Hex("&H" & VoiceData_byt(ssr + 122))
                Cells(tr, tc + 152).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 123)), 8))
                Cells(tr, tc + 153).Value = Hex("&H" & VoiceData_byt(ssr + 124))
                Cells(tr, tc + 154).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 125)), 8))
                Cells(tr, tc + 155).Value = Hex("&H" & VoiceData_byt(ssr + 126))
                Cells(tr, tc + 156).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 127)), 8))
                Cells(tr, tc + 157).Value = Hex("&H" & VoiceData_byt(ssr + 128))
                Cells(tr, tc + 158).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 1))
                Cells(tr, tc + 159).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 7, 1))
                Cells(tr, tc + 160).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 6, 1))
                Cells(tr, tc + 161).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 5, 1))
                Cells(tr, tc + 162).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 4, 1))
                Cells(tr, tc + 163).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 3, 1))
                Cells(tr, tc + 164).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 2, 1))
                Cells(tr, tc + 165).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 129)), 8), 1))
                Cells(tr, tc + 166).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 1))
                Cells(tr, tc + 167).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 7, 1))
                Cells(tr, tc + 168).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 6, 1))
                Cells(tr, tc + 169).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 5, 1))
                Cells(tr, tc + 170).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 4, 1))
                Cells(tr, tc + 171).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 3, 1))
                Cells(tr, tc + 172).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 2, 1))
                Cells(tr, tc + 173).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 130)), 8), 1))
                Cells(tr, tc + 174).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 1))
                Cells(tr, tc + 175).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 7, 1))
                Cells(tr, tc + 176).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 6, 1))
                Cells(tr, tc + 177).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 5, 1))
                Cells(tr, tc + 178).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 4, 1))
                Cells(tr, tc + 179).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 3, 1))
                Cells(tr, tc + 180).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 2, 1))
                Cells(tr, tc + 181).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 131)), 8), 1))
                Cells(tr, tc + 182).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 1))
                Cells(tr, tc + 183).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 7, 1))
                Cells(tr, tc + 184).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 6, 1))
                Cells(tr, tc + 185).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 5, 1))
                Cells(tr, tc + 186).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 4, 1))
                Cells(tr, tc + 187).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 3, 1))
                Cells(tr, tc + 188).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 2, 1))
                Cells(tr, tc + 189).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 132)), 8), 1))
                Cells(tr, tc + 190).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 133)), 8), 4))
                Cells(tr, tc + 191).Value = BinToDec(Left(DecToBin(Hex("&H" & VoiceData_byt(ssr + 133)), 8), 4))
                Cells(tr, tc + 192).Value = Hex("&H" & VoiceData_byt(ssr + 134))
                Cells(tr, tc + 193).Value = Hex("&H" & VoiceData_byt(ssr + 135))
                Cells(tr, tc + 194).Value = Hex("&H" & VoiceData_byt(ssr + 136))
                Cells(tr, tc + 195).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 137)), 8))
                Cells(tr, tc + 196).Value = Hex("&H" & VoiceData_byt(ssr + 138))
                Cells(tr, tc + 197).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 139)), 8))
                Cells(tr, tc + 198).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 140)), 8), 2))
                Cells(tr, tc + 199).Value = BinToDec(Mid(DecToBin(Hex("&H" & VoiceData_byt(ssr + 140)), 8), 3, 2))
                Cells(tr, tc + 200).Value = PanStr01W(Val(Hex("&H" & VoiceData_byt(ssr + 141))))
            
                Cells(tr, tc + 201).Value = Hex("&H" & VoiceData_byt(ssr + 142))
                Cells(tr, tc + 202).Value = Hex("&H" & VoiceData_byt(ssr + 143))
                Cells(tr, tc + 203).Value = Hex("&H" & VoiceData_byt(ssr + 144))
                Cells(tr, tc + 204).Value = Hex("&H" & VoiceData_byt(ssr + 145))
                Cells(tr, tc + 205).Value = Hex("&H" & VoiceData_byt(ssr + 146))
                Cells(tr, tc + 206).Value = Hex("&H" & VoiceData_byt(ssr + 147))
                Cells(tr, tc + 207).Value = Hex("&H" & VoiceData_byt(ssr + 148))
                Cells(tr, tc + 208).Value = Hex("&H" & VoiceData_byt(ssr + 149))
                Cells(tr, tc + 209).Value = Hex("&H" & VoiceData_byt(ssr + 150))
                Cells(tr, tc + 210).Value = BinToDec(Right(DecToBin(Hex("&H" & VoiceData_byt(ssr + 151)), 8), 6))
                Cells(tr, tc + 211).Value = Hex("&H" & VoiceData_byt(ssr + 152))
                Cells(tr, tc + 212).Value = Hex("&H" & VoiceData_byt(ssr + 153))
                Cells(tr, tc + 213).Value = Hex("&H" & VoiceData_byt(ssr + 154))
                Cells(tr, tc + 214).Value = Hex("&H" & VoiceData_byt(ssr + 155))
                Cells(tr, tc + 215).Value = Hex("&H" & VoiceData_byt(ssr + 156))
                Cells(tr, tc + 216).Value = Hex("&H" & VoiceData_byt(ssr + 157))
                Cells(tr, tc + 217).Value = Hex("&H" & VoiceData_byt(ssr + 158))
                Cells(tr, tc + 218).Value = Hex("&H" & VoiceData_byt(ssr + 159))
                Cells(tr, tc + 219).Value = Hex("&H" & VoiceData_byt(ssr + 160))
                Cells(tr, tc + 220).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 161)), 8))
                Cells(tr, tc + 221).Value = Hex("&H" & VoiceData_byt(ssr + 162))
                Cells(tr, tc + 222).Value = Hex("&H" & VoiceData_byt(ssr + 163))
                Cells(tr, tc + 223).Value = Hex("&H" & VoiceData_byt(ssr + 164))
                Cells(tr, tc + 224).Value = Hex("&H" & VoiceData_byt(ssr + 165))
                Cells(tr, tc + 225).Value = Hex("&H" & VoiceData_byt(ssr + 166))
                Cells(tr, tc + 226).Value = Hex("&H" & VoiceData_byt(ssr + 167))
                Cells(tr, tc + 227).Value = Hex("&H" & VoiceData_byt(ssr + 168))
                Cells(tr, tc + 228).Value = Hex("&H" & VoiceData_byt(ssr + 169))
                Cells(tr, tc + 229).Value = Hex("&H" & VoiceData_byt(ssr + 170))
                Cells(tr, tc + 230).Value = BinToDec2(DecToBin(Hex("&H" & VoiceData_byt(ssr + 171)), 8))
            
                tr = tr + 1
                ssr = ssr + 172
        
            Next cc
        
        End If
    
        'MsgBox "Sysexファイルではありません。"

    End If

        
ErrLine:

        
End Sub


