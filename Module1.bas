Attribute VB_Name = "Module1"
Sub テキストファイルとして読み込み正規表現による置換後別のファイルに書き込む()
    'ファイルの読み込み
    Dim FSO As Object, buf As String, buf2 As String, buf3 As String
    Set FSO = CreateObject("Scripting.FileSystemObject")
    
    'テキストファイル全ての文字を読み込んで表示します
    With FSO.GetFile("C:\Users\oshika\Desktop\excel\commvaultda1-full.bat").OpenAsTextStream
        buf = .ReadAll
        .Close
    End With
    buf2 = buf
    Debug.Print SearchRegExpr(buf2, "set response=""([^""]+)""")
    Debug.Print SearchRegExpr(buf2, "qlogin\s+-u\s+""([^""]+)""\s+-ps\s+""(.+)""")
    Debug.Print SearchRegExpr(buf2, "qlogin\s+-u\s+[^ ]+\s+-ps\s+""([^""]+)""")
    Debug.Print SearchRegExpr(buf2, ":end_(\d+)")
 
    With FSO.GetFile("C:\Users\oshika\Desktop\excel\commvaultda1-full.xml").OpenAsTextStream
        buf = .ReadAll
        .Close
    End With
    buf3 = buf
    Debug.Print SearchRegExpr(buf3, "<subclientName>([^<]+)</subclientName>")
    Debug.Print SearchRegExpr(buf3, "<clientName>([^<]+)</clientName>")
    Debug.Print SearchRegExpr(buf3, "<backupLevel>([^<]+)</backupLevel>")
    Debug.Print SearchRegExpr(buf3, "<storagePolicyName>([^<]+)</storagePolicyName>")
    
     
    Set FSO = Nothing
End Sub
 
'正規置換を行うモジュール、出力＝ReplaceRegExpr(入力、検索文字列、置換文字列）
Function SearchRegExpr(InputStr As String, RegExpr As String) As String
    'Dim re As RegExp
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = RegExpr
    re.Global = True
    
    Set Matches = re.Execute(InputStr)
    If Matches.Count > 0 Then
        SearchRegExpr = Matches(0).SubMatches(0)
    Else
        SearchRegExpr = "None"
    End If
    
End Function
