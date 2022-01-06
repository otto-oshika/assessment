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



Option Explicit
Const ADS_SCOPE_SUBTREE = 2
Sub LoadUserInfo()
    Dim x, objConnection, objCommand, objRecordSet, oUser, skip, disa
    Dim sht As Worksheet
   
    ' get domain
    Dim oRoot
    Set oRoot = GetObject("LDAP://rootDSE")
    Dim sDomain
    sDomain = oRoot.Get("defaultNamingContext")
    Dim strLDAP
    strLDAP = "LDAP://" & sDomain
   
    Set objConnection = CreateObject("ADODB.Connection")
    Set objCommand = CreateObject("ADODB.Command")
    objConnection.Provider = "ADsDSOObject"
    objConnection.Open "Active Directory Provider"
    Set objCommand.ActiveConnection = objConnection
    objCommand.Properties("Page Size") = 100
    objCommand.Properties("Searchscope") = ADS_SCOPE_SUBTREE
   
    objCommand.CommandText = "SELECT adsPath FROM '" & strLDAP & "' WHERE objectCategory='person'AND objectClass='user'"

    objCommand.CommandText = "SELECT adsPath FROM '" & strLDAP & "' WHERE objectCategory='person' AND objectClass='user' And department='department name here'"
    Set objRecordSet = objCommand.Execute
       
    x = 2
    Set sht = ThisWorkbook.Worksheets("Company")
    With sht
        ' Clear and set Header info
        .Cells.Clear
        .Cells.NumberFormat = "@"
        .Cells(1, 1).Value = "Login"
        .Cells(1, 2).Value = "Name"
        .Cells(1, 3).Value = "Surmane"
        .Cells(1, 4).Value = "Display Name"
        .Cells(1, 5).Value = "Departement"
        .Cells(1, 6).Value = "Title"
        .Cells(1, 7).Value = "Telephone"
        .Cells(1, 8).Value = "Mobile"
        .Cells(1, 9).Value = "Manager"
        .Cells(1, 10).Value = "Initials"
        .Cells(1, 11).Value = "Company"
        .Cells(1, 12).Value = "Address"
        .Cells(1, 13).Value = "P.O. box"
        .Cells(1, 14).Value = "Zip"
        .Cells(1, 15).Value = "Town"
        .Cells(1, 16).Value = "State"
        Do Until objRecordSet.EOF
            Set oUser = GetObject(objRecordSet.Fields("aDSPath"))
            skip = oUser.sAMAccountName
            disa = oUser.AccountDisabled
                       
            If (skip = "Administrator") Or (skip = "Guest") Or (skip = "krbtgt") Or (disa = "True") Then
                .Cells(x, 1).Value = "test"
                DoEvents
                objRecordSet.MoveNext
            Else
                .Cells(x, 1).Value = CStr(oUser.sAMAccountName) 'Replace(oUser.Name, "CN=", "")
                .Cells(x, 2).Value = oUser.givenName
                .Cells(x, 3).Value = oUser.SN
                .Cells(x, 4).Value = oUser.displayName
                .Cells(x, 5).Value = oUser.department
                .Cells(x, 6).Value = oUser.Title
                .Cells(x, 7).Value = oUser.telephoneNumber
                .Cells(x, 8).Value = oUser.mobile
                .Cells(x, 9).Value = oUser.Manager
                .Cells(x, 10).Value = oUser.initials
                .Cells(x, 11).Value = oUser.company
                .Cells(x, 12).Value = oUser.streetAddress
                .Cells(x, 13).Value = oUser.postOfficeBox
                .Cells(x, 14).Value = oUser.postalCode
                .Cells(x, 15).Value = oUser.l ' by
                .Cells(x, 16).Value = oUser.st
                DoEvents
                x = x + 1
                objRecordSet.MoveNext
            End If
           
        Loop
       
    End With
    Range("A1:D1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.AutoFilter
    Range("C12").Select

End Sub
