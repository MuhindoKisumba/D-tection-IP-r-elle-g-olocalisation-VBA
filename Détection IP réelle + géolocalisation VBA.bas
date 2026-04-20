Option Explicit

' =========================
' VARIABLES GEO
' =========================
Public userIP As String
Public userCountry As String
Public userCity As String
Public userISP As String

' =========================
' HTTP REQUEST
' =========================
Function HttpGet(url As String) As String

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    On Error GoTo err
    
    http.Open "GET", url, False
    http.Send
    
    If http.Status = 200 Then
        HttpGet = http.responseText
    Else
        HttpGet = ""
    End If
    
    Exit Function
    
err:
    HttpGet = ""
    
End Function

' =========================
' EXTRACTION JSON SIMPLE
' =========================
Function GetJSONValue(json As String, key As String) As String

    Dim startPos As Long, endPos As Long
    
    startPos = InStr(json, """" & key & """:")
    
    If startPos = 0 Then Exit Function
    
    startPos = InStr(startPos, json, ":") + 2
    endPos = InStr(startPos, json, """")
    
    GetJSONValue = Mid(json, startPos, endPos - startPos)

End Function

' =========================
' DETECTION IP PUBLIQUE
' =========================
Sub DetectPublicIP()

    userIP = HttpGet("https://api.ipify.org")
    
End Sub

' =========================
' GEOLOCALISATION IP
' =========================
Sub DetectGeo()

    Dim json As String
    
    If userIP = "" Then Call DetectPublicIP
    
    json = HttpGet("http://ip-api.com/json/" & userIP)
    
    userCountry = GetJSONValue(json, "country")
    userCity = GetJSONValue(json, "city")
    userISP = GetJSONValue(json, "isp")

End Sub

' =========================
' LOG GEO SECURITE
' =========================
Sub LogGeoSecurity(actionName As String)

    Dim sql As String
    
    sql = "INSERT INTO logistique.audit_logs (utilisateur_id, action) VALUES (" & _
          IIf(currentUserID = 0, "NULL", currentUserID) & ", '" & actionName & _
          " | IP:" & userIP & _
          " | PAYS:" & userCountry & _
          " | VILLE:" & userCity & _
          " | ISP:" & userISP & _
          " | TIME:" & Now & "')"
    
    conn.Execute sql

End Sub

' =========================
' DETECTION CONNEXION SUSPECTE
' =========================
Function IsSuspiciousLogin() As Boolean

    Dim rs As Object
    Dim lastCountry As String
    
    Set rs = CreateObject("ADODB.Recordset")
    
    rs.Open "SELECT action FROM logistique.audit_logs WHERE utilisateur_id = " & currentUserID & " ORDER BY id DESC LIMIT 1", conn
    
    If Not rs.EOF Then
        
        lastCountry = GetJSONValue(rs("action"), "PAYS")
        
        If lastCountry <> "" And lastCountry <> userCountry Then
            IsSuspiciousLogin = True
        End If
        
    End If
    
    rs.Close

End Function

' =========================
' LOGIN AVEC GEO
' =========================
Function SecureLoginWithGeo(email As String, password As String) As Boolean

    ' 1. Login normal
    If LoginUser(email, password) = False Then Exit Function
    
    ' 2. Détection IP + GEO
    Call DetectPublicIP
    Call DetectGeo
    
    ' 3. Détection suspecte
    If IsSuspiciousLogin() Then
        MsgBox " Connexion suspecte détectée (" & userCountry & ")", vbCritical
        Call LogGeoSecurity("SUSPICIOUS LOGIN")
    Else
        Call LogGeoSecurity("LOGIN GEO OK")
    End If
    
    SecureLoginWithGeo = True

End Function

' =========================
' TEST RAPIDE
' =========================
Sub TestGeo()

    Call DetectPublicIP
    Call DetectGeo
    
    MsgBox "IP: " & userIP & vbCrLf & _
           "Pays: " & userCountry & vbCrLf & _
           "Ville: " & userCity & vbCrLf & _
           "ISP: " & userISP

End Sub
