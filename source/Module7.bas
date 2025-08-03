Attribute VB_Name = "Module7"
'********************************************
' KORG M1 All Voiceバルクデータの変換
'********************************************
Sub Conv_KORG_M1_syx()

    Dim strFilePath As String
    Dim strFileName As String
    Dim strFile As String
    Dim Msg, Style, Title, Response
    
    Style = vbOKCancel
    Title = "エラー"
    
    '//ファイル名を生成
    
    Sheets("MenuKorg").Select
    strFilePath = Cells(17, 5).Value
    strFileName = Cells(18, 5).Value

    If strFilePath = "" Then
        strFilePath = ThisWorkbook.Path
    End If
    
    If strFileName = "" Then
        MsgBox "ファイル名が指定されていません。"
        
    Else
        strFile = strFilePath & "\" & strFileName
                
        If Dir(strFile) = "" Then
        
            Call Write_KorgM1_syx(100, strFile)
            Sheets("MenuKorg").Select
            MsgBox "Sysexデータの書き出しが完了しました。"
            
        Else
        
            Msg = strFile & vbCrLf & _
                    "がすでに存在します。上書きしてもよろしいですか？"

            Response = MsgBox(Msg, Style, Title)
            
            If Response = vbOK Then
            
                Kill strFile
                Call Write_Korg_syx(200, strFile)
                Sheets("MenuKorg").Select
                MsgBox "Sysexデータの書き出しが完了しました。"
                
            ElseIf Response = vbCancel Then
            
                MsgBox "Sysexデータの書き出しをキャンセルしました。"
            
            Else
                
                MsgBox "Sysexデータの書き出しを中止しました。"
            
            End If
        End If
    End If
    
End Sub


'********************************************
' KORG T1/2/3 All Voiceバルクデータの変換
'********************************************
Sub Conv_KORG_T_syx()

    Dim strFilePath As String
    Dim strFileName As String
    Dim strFile As String
    Dim Msg, Style, Title, Response
    
    Style = vbOKCancel
    Title = "エラー"
    
    '//ファイル名を生成
    
    Sheets("MenuKorg").Select
    strFilePath = Cells(24, 5).Value
    strFileName = Cells(25, 5).Value

    If strFilePath = "" Then
        strFilePath = ThisWorkbook.Path
    End If
    
    If strFileName = "" Then
        MsgBox "ファイル名が指定されていません。"
        
    Else
        strFile = strFilePath & "\" & strFileName
                
        If Dir(strFile) = "" Then
        
            Call Write_KorgM1_syx(200, strFile)
            Sheets("MenuKorg").Select
            MsgBox "Sysexデータの書き出しが完了しました。"
            
        Else
        
            Msg = strFile & vbCrLf & _
                    "がすでに存在します。上書きしてもよろしいですか？"

            Response = MsgBox(Msg, Style, Title)
            
            If Response = vbOK Then
            
                Kill strFile
                Call Write_Korg_syx(100, strFile)
                Sheets("MenuKorg").Select
                MsgBox "Sysexデータの書き出しが完了しました。"
                
            ElseIf Response = vbCancel Then
            
                MsgBox "Sysexデータの書き出しをキャンセルしました。"
            
            Else
                
                MsgBox "Sysexデータの書き出しを中止しました。"
            
            End If
        End If
    End If
    
End Sub



Sub Write_KorgM1_syx(DataSet As Integer, filename As String)

    Dim data_str As String
    Dim V_Data_str As String
    Dim mv_hdr  As String
    Dim Data_str_end As String
    Dim Bit8data_str_end As String
    Dim Bit8str As String
    Dim Pre_Data_str() As String
    Dim Pre_Data_byt() As Byte
    Dim VoiceData_str() As String
    Dim VoiceData_byt() As Byte
    Dim wsSource As String
    Dim tr As Long
    Dim tc As Long
    Dim c As Long
    

    If DataSet = 100 Then
        mv_hdr = "F0 42 30 19 4C 00"
    ElseIf DataSet = 200 Then
        mv_hdr = "F0 42 30 26 4C 00"
    End If
    
    'data_strの初期化
    data_str = ""
    V_Data_str = ""
    V_Data_str = mv_hdr
        
    tr = 7
    tc = 2
    
    wsSource = "M1OutputData"
    Sheets(wsSource).Activate
    
    For c = 1 To DataSet
        If c = 1 Then
            data_str = Conv_Text(Cells(tr + c, tc).Value)
        Else
            data_str = data_str & " " & Conv_Text(Cells(tr + c, tc).Value)
        End If
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 1).Value)
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 3).Value, 1) & DecToBin(Cells(tr + c, tc + 2).Value, 1)))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 4).Value)
            'data_str = data_str & " " & HEX2(BinToDec(Left(DecToBin(Cells(tr + c, tc + 4).Value, 16), 8)))
            data_str = data_str & " " & HEX2(OctVal(Cells(tr + c, tc + 6).Value))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 7).Value)
            'data_str = data_str & " " & HEX2(BinToDec(Left(DecToBin(Cells(tr + c, tc + 7).Value, 16), 8)))
            data_str = data_str & " " & HEX2(OctVal(Cells(tr + c, tc + 9).Value))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 10).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 11).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 12).Value)
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 16).Value, 1) & DecToBin(Cells(tr + c, tc + 15).Value, 1) & DecToBin(Cells(tr + c, tc + 14).Value, 1) & "00" & DecToBin(Cells(tr + c, tc + 13).Value, 3)))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 17).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 18).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 19).Value)
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 23).Value, 1) & DecToBin(Cells(tr + c, tc + 22).Value, 1) & DecToBin(Cells(tr + c, tc + 21).Value, 1) & "00" & DecToBin(Cells(tr + c, tc + 20).Value, 3)))
            
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 24).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 25).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 26).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 27).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 28).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 29).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 30).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 31).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 32).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 33).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 34).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 35).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 36).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 37).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 38).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 39).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 40).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 41).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 42).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 43).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 44).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 45).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 46).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 47).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 48).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 49).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 50).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 51).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 52).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 53).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 54).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 55).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 56).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 57).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 58).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 59).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 60).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 61).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 62).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 63).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 64).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 65).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 66).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 67).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 68).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 69).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 70).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 71).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 72).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 73).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 74).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 75).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 76).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 77).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 78).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 79).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 80).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 81).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 82).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 83).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 84).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 85).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 86).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 87).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 88).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 89).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 90).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 91).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 92).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 93).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 94).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 95).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 96).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 97).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 98).Value)
            
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 106).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 105).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 104).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 103).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 102).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 101).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 100).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 99).Value, 1)))
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 114).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 113).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 112).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 111).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 110).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 109).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 108).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 107).Value, 1)))
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 122).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 121).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 120).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 119).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 118).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 117).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 116).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 115).Value, 1)))
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 130).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 129).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 128).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 127).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 126).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 125).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 124).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 123).Value, 1)))
                                            
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 131).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 132).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 133).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 134).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 135).Value)
            
            
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 107).Value, 4) & DecToBin(Cells(tr + c, tc + 106).Value, 4)))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 108).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 109).Value)
            data_str = data_str & " " & HEX2(BinToDec(DecToBin("00" & Cells(tr + c, tc + 111).Value, 2) & "00" & DecToBin(Cells(tr + c, tc + 110).Value, 2)))
            data_str = data_str & " " & HEX2(PanVal(Cells(tr + c, tc + 112).Value))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 113).Value)
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 115).Value, 1) & "0000" & DecToBin(Cells(tr + c, tc + 114).Value, 3)))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 116).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 117).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 118).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 119).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 120).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 121).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 122).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 123).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 124).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 125).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 126).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 127).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 128).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 129).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 130).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 131).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 132).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 133).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 134).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 135).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 136).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 137).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 138).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 139).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 140).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 141).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 142).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 143).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 144).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 145).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 146).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 147).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 148).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 149).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 150).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 151).Value)
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 159).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 158).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 157).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 156).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 155).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 154).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 153).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 152).Value, 1)))
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 167).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 166).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 165).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 164).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 163).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 162).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 161).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 160).Value, 1)))
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 175).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 174).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 173).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 172).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 171).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 170).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 169).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 168).Value, 1)))
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 183).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 182).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 181).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 180).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 179).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 178).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 177).Value, 1) & _
                                            DecToBin(Cells(tr + c, tc + 176).Value, 1)))
            data_str = data_str & " " & HEX2(BinToDec(DecToBin(Cells(tr + c, tc + 185).Value, 4) & DecToBin(Cells(tr + c, tc + 184).Value, 4)))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 186).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 187).Value)
            data_str = data_str & " " & HEX2(BinToDec(DecToBin("00" & Cells(tr + c, tc + 189).Value, 2) & "00" & DecToBin(Cells(tr + c, tc + 188).Value, 2)))
            data_str = data_str & " " & HEX2(PanVal(Cells(tr + c, tc + 190).Value))
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 191).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 192).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 193).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 194).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 195).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 196).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 197).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 198).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 199).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 200).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 201).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 202).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 203).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 204).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 205).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 206).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 207).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 208).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 209).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 210).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 211).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 212).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 213).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 214).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 215).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 216).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 217).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 218).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 219).Value)
            data_str = data_str & " " & HEX2(Cells(tr + c, tc + 220).Value)
    
    Next c
        
    'Debug.Print data_str
        
    'data_strを分割して配列Pre_Data_strに入れる
    Pre_Data_str = Split(data_str, " ")
    
    '配列Pre_Data_strのデータをByteデータに変換するため配列Pre_Data_bytに入れる
    ReDim Pre_Data_byt(UBound(Pre_Data_str))

    For j = 0 To UBound(Pre_Data_str)
        Pre_Data_byt(j) = "&h" & Pre_Data_str(j)
    Next j
    
    If ((UBound(Pre_Data_str) + 1) Mod 7) = 0 Then
        loop_end = UBound(Pre_Data_str)
    Else
        remd = (UBound(Pre_Data_str) Mod 7)
        loop_end = UBound(Pre_Data_str) - remd - 1
        
        Data_str_end = ""
        Bit8data_str_end = ""
        
        For k = (UBound(Pre_Data_str) - remd) To UBound(Pre_Data_str)
            Data_str_end = Data_str_end & " " & HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(k)), 8), 7)))
            Bit8data_str_end = Bit8data_str_end & Left(DecToBin(Hex("&H" & Pre_Data_byt(k)), 8), 1)
        Next k
        
        Data_str_end = HEX2(BinToDec(Bit8data_str_end)) & Data_str_end
        
    End If
        
    For c = 0 To loop_end Step 7
    
        Bit8str = "0"
        Bit8str = Left(DecToBin(Hex("&H" & Pre_Data_byt(c + 6)), 8), 1) & _
         Left(DecToBin(Hex("&H" & Pre_Data_byt(c + 5)), 8), 1) & _
         Left(DecToBin(Hex("&H" & Pre_Data_byt(c + 4)), 8), 1) & _
         Left(DecToBin(Hex("&H" & Pre_Data_byt(c + 3)), 8), 1) & _
         Left(DecToBin(Hex("&H" & Pre_Data_byt(c + 2)), 8), 1) & _
         Left(DecToBin(Hex("&H" & Pre_Data_byt(c + 1)), 8), 1) & _
         Left(DecToBin(Hex("&H" & Pre_Data_byt(c + 0)), 8), 1)
          
        V_Data_str = V_Data_str & " " & HEX2(BinToDec(Bit8str)) & " " & _
         HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(c + 0)), 8), 7))) & " " & _
         HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(c + 1)), 8), 7))) & " " & _
         HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(c + 2)), 8), 7))) & " " & _
         HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(c + 3)), 8), 7))) & " " & _
         HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(c + 4)), 8), 7))) & " " & _
         HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(c + 5)), 8), 7))) & " " & _
         HEX2(BinToDec(Right(DecToBin(Hex("&H" & Pre_Data_byt(c + 6)), 8), 7)))
    
    Next c
        
    'Sysex終了コードのF7を付加
    V_Data_str = V_Data_str & " " & Data_str_end & " " & "F7"
    
    'V_Data_strを分割して配列VoiceData_strに入れる
    VoiceData_str = Split(V_Data_str, " ")
    
    
    '配列VoiceData_strのデータをByteデータに変換するため配列VoiceData_bytに入れる
    ReDim VoiceData_byt(UBound(VoiceData_str))

    For i = 0 To UBound(VoiceData_str)
        VoiceData_byt(i) = "&h" & VoiceData_str(i)
    Next i
    
    'バイナリーファイルに書き込む
    fh = FreeFile
    Open filename For Binary Access Write As #fh
    Put #fh, , VoiceData_byt
    Close #fh

End Sub


