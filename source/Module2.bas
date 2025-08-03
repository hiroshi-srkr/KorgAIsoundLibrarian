Attribute VB_Name = "Module2"

'********************************************
' オクターブ表示（32'、16'、8'、4'）
'********************************************
Function OctStr(Number As Long) As String

Select Case Number
Case 0
    OctStr = "8'"
Case 1
    OctStr = "4'"
Case 254
    OctStr = "32'"
Case 255
    OctStr = "16'"
Case Else
    OctStr = "Err"
End Select

End Function

'********************************************
' オクターブ（32'、16'、8'、4'）変換
'********************************************
Function OctVal(str As String) As Long

Select Case str
Case "8'"
    OctVal = 0
Case "4'"
    OctVal = 1
Case "32'"
    OctVal = 254
Case "16'"
    OctVal = 255
End Select

End Function

'********************************************
' PANPOD表示（A15～CNT～B15、PRG、OFF）
'********************************************
Function PanStr(Number As Long) As String

If Number < 15 Then
    PanStr = "A" & Right(("00" & (15 - Number)), 2)
ElseIf Number = 15 Then
    PanStr = "CNT"
ElseIf Number > 15 And Number < 31 Then
    PanStr = "B" & Right(("00" & (Number - 15)), 2)
ElseIf Number = 31 Then
    PanStr = "PRG"
Else
    PanStr = "OFF"
End If

End Function

'*********************************************************
' 01/W PANPOD表示（A10,B00～A00,B10、C、C+D、D、ALL、PRG）
'*********************************************************
Function PanStr01W(Number As Long) As String

If Number <= 10 Then
    PanStr01W = "A" & Right(("00" & (10 - Number)), 2) & ",B" & Right(("00" & Number), 2)
ElseIf Number = 11 Then
    PanStr01W = "C"
ElseIf Number = 12 Then
    PanStr01W = "C+D"
ElseIf Number = 13 Then
    PanStr01W = "D"
ElseIf Number = 14 Then
    PanStr01W = "ALL"
ElseIf Number = 15 Then
    PanStr01W = "PRG"
End If

End Function

'***************************************************
' PANPOD変換（A15～CNT～B15、PRG、OFF） ⇒ 0～31,255
'***************************************************
Function PanVal(Valstr As String) As Long

Dim Fstr As String
    
    Fstr = Left(Valstr, 1)

Select Case Fstr
    Case "A"
        PanVal = Val(Mid(Valstr, 2, 2)) - 15
    Case "B"
        PanVal = Val(Mid(Valstr, 2, 2)) + 15
    Case "C"
        PanVal = 15
    Case "O"
        PanVal = 255
    Case "P"
        PanVal = 31
End Select

End Function

'********************************************
' 10進数から2進数へ変換する関数（桁数指定）
'********************************************
Function DecToBin(Number As Long, digit As Integer) As String

Dim myYard As Long
Dim myNumber As Long
Dim myExpo As Long

    myNumber = Number
    While 2 ^ myYard <= myNumber
        myYard = myYard + 1
    Wend
    
    For myExpo = myYard - 1 To 0 Step -1
        If myNumber >= 2 ^ myExpo Then
            DecToBin = DecToBin & "1"
            myNumber = myNumber - 2 ^ myExpo
        Else
            DecToBin = DecToBin & "0"
        End If
    Next
    
    DecToBin = Right("00000000" & DecToBin, digit)

End Function

'********************************************************
' 符号付10進数から8ビット2進数へ変換する関数（-128～+127）
'********************************************************
Function DecToBin2(Number As Long) As String

Dim myYard As Long
Dim myNumber As Long
Dim myExpo As Long
Dim myBin As String
Dim myDigit As String
Dim myLen As Integer
Dim i As Integer

If Number >= 0 Then
    myNumber = Number
    While 2 ^ myYard <= myNumber
        myYard = myYard + 1
    Wend
    
    For myExpo = myYard - 1 To 0 Step -1
        If myNumber >= 2 ^ myExpo Then
            myBin = myBin & "1"
            myNumber = myNumber - 2 ^ myExpo
        Else
            myBin = myBin & "0"
        End If
    Next

    DecToBin2 = Right("00000000" & myBin, 8)

Else
    myNumber = Abs(Number)
    While 2 ^ myYard <= myNumber
        myYard = myYard + 1
    Wend
    
    For myExpo = myYard - 1 To 0 Step -1
        If myNumber >= 2 ^ myExpo Then
            myBin = myBin & "0"
            myNumber = myNumber - 2 ^ myExpo
        Else
            myBin = myBin & "1"
        End If
    Next
    
    myNumber = BinToDec(myBin) + 1
    
    myBin = ""
    
    While 2 ^ myYard <= myNumber
        myYard = myYard + 1
    Wend
    
    For myExpo = myYard - 1 To 0 Step -1
        If myNumber >= 2 ^ myExpo Then
            myBin = myBin & "1"
            myNumber = myNumber - 2 ^ myExpo
        Else
            myBin = myBin & "0"
        End If
    Next
    
    myLen = Len(myBin)
    myDigit = "1"
    
    While myLen < 7
        myDigit = myDigit & "1"
        myLen = myLen + 1
    Wend
    
    DecToBin2 = myDigit & myBin
    
End If

End Function

'********************************************
' 2進数から10進数へ変換する関数
'********************************************
Function BinToDec(Binary As String) As Long

Dim myLen As Integer
Dim i As Integer

    myLen = Len(Binary)
    For i = 1 To myLen
        If Mid(Binary, i, 1) = "1" Then
            BinToDec = BinToDec + 2 ^ (myLen - i)
        End If
    Next

End Function

'*********************************************
' 8ビットの2進数から符号付10進数へ変換する関数
'*********************************************
Function BinToDec2(Binary As String) As Long

Dim myStr As String
Dim i As Integer
    
    If Left(Binary, 1) = "0" Then
        
        For i = 2 To 8
            If Mid(Binary, i, 1) = "1" Then
                BinToDec2 = BinToDec2 + 2 ^ (8 - i)
            End If
        Next
        
    ElseIf Left(Binary, 1) = "1" Then
        
        myStr = "0"
        
        For i = 2 To 8
            If Mid(Binary, i, 1) = "1" Then
                myStr = myStr & "0"
            ElseIf Mid(Binary, i, 1) = "0" Then
                myStr = myStr & "1"
            End If
        Next
        
        myStr = DecToBin((BinToDec(myStr) + 1), 8)

        For i = 2 To 8
            If Mid(myStr, i, 1) = "1" Then
                BinToDec2 = BinToDec2 + 2 ^ (8 - i)
            End If
        Next
            
        BinToDec2 = BinToDec2 * -1
        
    End If

End Function

'***************************************************
'　1Byteの16進数を2桁表示に変換（Hex関数利用）
'***************************************************
Function HEX2(n)
    HEX2 = Right("00" & Hex(n), 2)
End Function

'********************************************
' 10進数から2進数へ変換する関数サンプル
'********************************************
Function DecToBin_sample(Number) As String

Dim binCnt As Long
Dim DeciNum As Long 'Decimal Number
Dim i As Long

    DeciNum = Number
    
    '累乗確認
    binCnt = 0
    While 2 ^ binCnt <= DeciNum ' <=(以下の場合)
        binCnt = binCnt + 1
    Wend
    
    '2進数作成
    For i = binCnt - 1 To 0 Step -1
        If DeciNum >= 2 ^ i Then
            DecToBin = ConvToBin & "1"
            DeciNum = DeciNum - 2 ^ i
        Else
            DecToBin = ConvToBin & "0"
        End If
    Next

End Function

'***********************************************
' 文字列の前を指定の長さまでスペースで埋める関数
'***********************************************
Function StringLen(str, sLen) As String
    Dim c As Long
    c = sLen - Len(str)
    If c < 0 Then
        StringLen = ""
    Else
        StringLen = Space(c) & str
    End If
End Function

'***************************************************
'　テキストを16進数に変換
'***************************************************
Function Conv_Text(s)

Dim i, j As Integer
Dim char As String
Dim code As String

code = ""
' 1 文字ずつ取得する
For i = 1 To Len(s)
    char = Mid(s, i, 1)
    If i = 1 Then
        code = code & Hex2digite(Asc(char))
    Else
        code = code & " " & Hex2digite(Asc(char))
    End If
Next

'  10文字以下の場合10文字になるまでスペースで埋める
If Len(s) < 10 Then
    For i = 1 To 10 - Len(s)
        code = code & " " & Hex2digite(Asc(" "))
    Next
End If

Conv_Text = code

End Function

'***************************************************
'　16進数を2桁表示に変換（Hex関数利用）
'***************************************************
Function Hex2digite(n)
    Hex2digite = Right("00" & Hex(n), 2)
End Function

'******************************
' 指定の列の最終行を求める関数
'******************************
Function getLastRow(WS As Worksheet, Optional CheckCol As Long = 1)
 With WS
  getLastRow = 0
  
  If Not Intersect(.UsedRange, .Columns(CheckCol)) Is Nothing Then
   Dim LastRow As Long
   LastRow = .UsedRange.Row + .UsedRange.Rows.Count - 1
   
   If LastRow > 1 Then
    Dim buf As Variant
    buf = .Range(.Cells(1, CheckCol), .Cells(LastRow, CheckCol)).Value
    
    Dim c As Long
    For c = UBound(buf, 1) To 1 Step -1
     If Not IsEmpty(buf(c, 1)) Then
      getLastRow = c
      Exit Function
     End If
    Next
   
   ElseIf Not IsEmpty(.Cells(1, CheckCol).Value) Then
     getLastRow = 1
   End If
  
  End If
 End With
End Function

Sub test()
    cnt = 0
    Call SearchDir("C:\temp")
End Sub

Sub test2()
    Dim v As Variant
    v = GetFileList("C:\temp")
End Sub


Sub SearchDir(Path As String)
    Dim buf As String, f As Object
    Dim cnt As Long
    
    buf = Dir(Path & "\*.*")
    Do While buf <> ""
        cnt = cnt + 1
        Cells(cnt, 1) = buf
        buf = Dir()
    Loop
    With CreateObject("Scripting.FileSystemObject")
        For Each f In .GetFolder(Path).SubFolders
            Debug.Print f.Path
            Call SearchDir(f.Path)
        Next f
    End With
End Sub

Function GetFileList(ByVal argDir As String) As String()
  Dim i As Long
  Dim aryDir() As String
  Dim aryFile() As String
  Dim strName As String

  ReDim aryDir(i)
  aryDir(i) = argDir '引数のフォルダを配列の先頭に入れる
 
  'まずは、指定フォルダ以下の全サブフォルダを取得し、配列aryDirに入れます。
  i = 0
  Do
    strName = Dir(aryDir(i) & "\", vbDirectory)
    Do While strName <> ""
      If GetAttr(aryDir(i) & "\" & strName) And vbDirectory Then
        If strName <> "." And strName <> ".." Then
          ReDim Preserve aryDir(UBound(aryDir) + 1)
          aryDir(UBound(aryDir)) = aryDir(i) & "\" & strName
        End If
      End If
      strName = Dir()
    Loop
    i = i + 1
    If i > UBound(aryDir) Then Exit Do
  Loop
 
  '配列aryDirの全フォルダについて、ファイルを取得し、配列aryFileに入れます。
  ReDim aryFile(0)
  For i = 0 To UBound(aryDir)
    strName = Dir(aryDir(i) & "\", vbNormal + vbHidden + vbReadOnly + vbSystem)
    Do While strName <> ""
      If aryFile(0) <> "" Then
        ReDim Preserve aryFile(UBound(aryFile) + 1)
      End If
      aryFile(UBound(aryFile)) = aryDir(i) & "\" & strName
      '実行結果が分かりやすいように、テスト的にセルに書き出す場合
      'Cells(UBound(aryFile) + 1, 1) = aryFile(UBound(aryFile))
      'Debug.Print aryFile(UBound(aryFile))
      Debug.Print strName
      strName = Dir()
    Loop
  Next
 
  GetFileList = aryFile
End Function

'**********************************************************
' フォルダー選択後、そのフォルダーの全Sysexファイル読み込み
'**********************************************************
Sub AllDataReadDX7()

Dim filename    As String
Dim IsBookOpen  As Boolean
Dim OpenBook    As Workbook
Dim myFolder As Variant
Dim strFilePath As String
Dim strFileName As String
Dim strFile As String
Dim objFileSys As Object
Dim strLibName As String
    
With Application.FileDialog(msoFileDialogFolderPicker)

    If .Show <> 0 Then
    
        myFolder = .SelectedItems(1)
    

        With CreateObject("WScript.Shell")
    
            .CurrentDirectory = myFolder
    
        End With

        filename = Dir("*.syx")
     
        Do While filename <> ""
            'MsgBox Filename

            '//ファイル名を生成
    
            strFilePath = myFolder
            strFileName = filename

            If strFilePath = "" Then
                strFilePath = ThisWorkbook.Path
            End If
            
            If strFileName = "" Then
                MsgBox "ファイル名が指定されていません。"
        
            Else
                'ファイルシステムを扱うオブジェクトを作成
                Set objFileSys = CreateObject("Scripting.FileSystemObject")
                
                strFile = strFilePath & "\" & strFileName
        
                'If Dir(strFile) <> "" Then
                
                '//バイナリファイルを読み込み（Sysexファイルを読み込み）
                    strLibName = objFileSys.GetBaseName(strFile)
                    Call ReadSysexFileDX7(strFile, strLibName)
                    Sheets("SysexDX7Data").Select
                    MsgBox "Sysexデータの読み込みが完了しました。"
                    Set objFileSys = Nothing
                'Else
                    'MsgBox strFile & vbCrLf & _
                            "が存在しません"
                'End If
            End If
    
            filename = Dir()
    
        Loop
                
    Else
    
        MsgBox "Sysexファイルが見つかりません"
                
    End If

End With

End Sub

