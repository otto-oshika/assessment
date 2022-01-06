Attribute VB_Name = "Module4"
Public Function GetAdAccount(userName As String) As String

    Set rootDSE = GetObject("LDAP://RootDSE")
    Base = "<LDAP://" & rootDSE.Get("defaultNamingContext") & ">"

    'filter on user objects with the given account name
    'fltr = "(&(objectClass=user)(objectCategory=Person)" & _
    '        "(sAMAccountName=" & UserName & "))"
        
    fltr = "(&(objectClass=user)(objectCategory=Person)" & _
            "(name=" & userName & "))"
        
    'add other attributes according to your requirements
    attr = "distinguishedName,sAMAccountName,mail,name"
    scope = "subtree"

    Set conn = CreateObject("ADODB.Connection")
    conn.Provider = "ADsDSOObject"
    conn.Open "Active Directory Provider"

    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = conn
    cmd.CommandText = Base & ";" & fltr & ";" & attr & ";" & scope

    Set rs = cmd.Execute
    If rs.EOF Then
        GetAdAccount = "NONE"
    Else
        GetAdAccount = rs.Fields("distinguishedName").Value
        'GetAdAccount = rs.Fields("sAMAccountName").Value
        'GetAdAccount = rs.Fields("name").Value
        'GetAdAccount = rs.Fields("mail").Value
    End If
    
    　Public Function IsAdAccountExist(chkCN As String) As Boolean
　    Dim objSysInfo, objUser As Object
　    Dim DN As String

　    ' 対象ユーザのDNを作成
　    DN = "CN=" & chkCN & ",CN=Users,DC=hoge,DC=local"

　    Set objSysInfo = CreateObject("ADSystemInfo")

　    On Error GoTo ErrUserDN
　    Set objUser = GetObject("LDAP://" & DN)
　    On Error GoTo 0

　    Set objUser = Nothing
　    IsAdAccountExist = True
　    Exit Function

　ErrUserDN:
　    IsAdAccountExist = False
　End Function
    rs.Close
    conn.Close

End Function



