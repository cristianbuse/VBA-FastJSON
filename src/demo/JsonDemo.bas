Attribute VB_Name = "JsonDemo"
Option Explicit

'===============================================================================
' Interactive Demo Entry Point & Sample Payloads for CustomJsonEditor.cls
'===============================================================================
Public Sub ShowJsonDemo()
    frmJsonDemo.Show
End Sub

Public Function GetSampleEnterpriseJson() As String
    GetSampleEnterpriseJson = Replace("{'company':'Acme Analytics','version':3.4,'active':true,'notes':null,'settings':{'theme':'slate-light','retryCount':5,'enableCache':true,'endpoints':{'api':'https://api.example.com/v2','timeoutMs':15000}},'employees':[{'id':101,'name':'Elena Vance','department':'Engineering','salary':148500,'remote':true,'skills':['VBA','C++','SQL'],'projects':[{'code':'PRJ-01','lead':true,'budget':250000},{'code':'PRJ-09','lead':false,'budget':85000}]},{'id':102,'name':'Marcus Sterling','department':'Quant Research','salary':162000,'remote':false,'skills':['Python','Monte Carlo'],'projects':[{'code':'PRJ-04','lead':true,'budget':410000}]},{'id':103,'name':'Sofia Lindqvist','department':'Product','salary':134000,'remote':true,'skills':['UX','JSON','Analytics'],'projects':[]}]}", "'", """")
End Function

Public Function GetSampleArrayPayload() As String
    Dim q As String: q = """"
    Dim sb As String
    sb = "["
    Dim i As Long
    For i = 1 To 40
        If i > 1 Then sb = sb & ","
        sb = sb & "{" & q & "id" & q & ":" & CStr(i) _
          & "," & q & "region" & q & ":" & q & IIf((i Mod 3) = 0, "EMEA", IIf((i Mod 3) = 1, "AMER", "APAC")) & q _
          & "," & q & "revenue" & q & ":" & CStr(10000 + i * 1375) _
          & "," & q & "approved" & q & ":" & IIf((i Mod 2) = 0, "true", "false") _
          & "," & q & "meta" & q & ":{" & q & "owner" & q & ":" & q & "User " & CStr(i) & q & "," & q & "tier" & q & ":" & CStr((i Mod 4) + 1) & "}" _
          & "}"
    Next i
    sb = sb & "]"
    GetSampleArrayPayload = sb
End Function

Public Function GetSampleDeepConfigJson() As String
    Dim q As String: q = """"
    Dim s As String
    s = "{"
    s = s & q & "service" & q & ":" & q & "pricing-engine" & q & ","
    s = s & q & "environment" & q & ":" & q & "production" & q & ","
    s = s & q & "security" & q & ":{"
    s = s & q & "oauth" & q & ":{"
    s = s & q & "enabled" & q & ":true,"
    s = s & q & "issuer" & q & ":" & q & "https://auth.example.com" & q & ","
    s = s & q & "tokenTtlSec" & q & ":3600,"
    s = s & q & "scopes" & q & ":[" & q & "read:prices" & q & "," & q & "write:orders" & q & "," & q & "admin:audit" & q & "]"
    s = s & "},"
    s = s & q & "rateLimit" & q & ":{" & q & "requestsPerMin" & q & ":600," & q & "burst" & q & ":120," & q & "strict" & q & ":false}"
    s = s & "},"
    s = s & q & "featureFlags" & q & ":{"
    s = s & q & "streamingQuotes" & q & ":true,"
    s = s & q & "betaOptimizer" & q & ":false,"
    s = s & q & "fallbackCurrency" & q & ":" & q & "USD" & q & ","
    s = s & q & "maintenanceNote" & q & ":null"
    s = s & "},"
    s = s & q & "clusters" & q & ":["
    s = s & "{" & q & "name" & q & ":" & q & "eu-west-1" & q & "," & q & "nodes" & q & ":6," & q & "healthy" & q & ":true," & q & "latencyMs" & q & ":14.2},"
    s = s & "{" & q & "name" & q & ":" & q & "us-east-1" & q & "," & q & "nodes" & q & ":8," & q & "healthy" & q & ":true," & q & "latencyMs" & q & ":9.8},"
    s = s & "{" & q & "name" & q & ":" & q & "ap-south-1" & q & "," & q & "nodes" & q & ":4," & q & "healthy" & q & ":false," & q & "latencyMs" & q & ":41.5}"
    s = s & "]"
    s = s & "}"
    GetSampleDeepConfigJson = s
End Function

Public Function GetSampleAreaUnitsJson() As String
    Dim q As String: q = """"
    Dim s As String
    s = "[" & vbCrLf
    s = s & "  {" & q & "code" & q & ":" & q & "SQFT" & q & "," & q & "name" & q & ":" & q & "Square Feet" & q & "," & q & "system" & q & ":" & q & "Imperial" & q & "," & q & "toSqmFactor" & q & ":0.092903," & q & "decimals" & q & ":0," & q & "active" & q & ":true," & q & "notes" & q & ":null}," & vbCrLf
    s = s & "  {" & q & "code" & q & ":" & q & "SQM" & q & "," & q & "name" & q & ":" & q & "Square Meters" & q & "," & q & "system" & q & ":" & q & "Metric" & q & "," & q & "toSqmFactor" & q & ":1," & q & "decimals" & q & ":2," & q & "active" & q & ":true," & q & "notes" & q & ":" & q & "SI base unit" & q & "}," & vbCrLf
    s = s & "  {" & q & "code" & q & ":" & q & "ACRE" & q & "," & q & "name" & q & ":" & q & "Acres" & q & "," & q & "system" & q & ":" & q & "Imperial" & q & "," & q & "toSqmFactor" & q & ":4046.856," & q & "decimals" & q & ":3," & q & "active" & q & ":true," & q & "notes" & q & ":null}" & vbCrLf
    s = s & "]"
    GetSampleAreaUnitsJson = s
End Function

Public Function GetSampleAreaUnitsSchema() As String
    Dim q As String: q = """"
    Dim s As String
    s = "{"
    s = s & q & "title" & q & ":" & q & "Area Units" & q & ","
    s = s & q & "type" & q & ":" & q & "array" & q & ","
    s = s & q & "minItems" & q & ":1,"
    s = s & q & "items" & q & ":{"
    s = s & q & "type" & q & ":" & q & "object" & q & ","
    s = s & q & "additionalProperties" & q & ":false,"
    s = s & q & "required" & q & ":[" & q & "code" & q & "," & q & "name" & q & "," & q & "system" & q & "," & q & "toSqmFactor" & q & "," & q & "decimals" & q & "," & q & "active" & q & "],"
    s = s & q & "properties" & q & ":{"
    s = s & q & "code" & q & ":{" & q & "type" & q & ":" & q & "string" & q & "," & q & "minLength" & q & ":1," & q & "maxLength" & q & ":12," & q & "default" & q & ":" & q & "NEW" & q & "},"
    s = s & q & "name" & q & ":{" & q & "type" & q & ":" & q & "string" & q & "," & q & "minLength" & q & ":1," & q & "default" & q & ":" & q & "New Area Unit" & q & "},"
    s = s & q & "system" & q & ":{" & q & "type" & q & ":" & q & "string" & q & "," & q & "enum" & q & ":[" & q & "Metric" & q & "," & q & "Imperial" & q & "," & q & "Custom" & q & "]," & q & "default" & q & ":" & q & "Metric" & q & "},"
    s = s & q & "toSqmFactor" & q & ":{" & q & "type" & q & ":" & q & "number" & q & "," & q & "exclusiveMinimum" & q & ":0," & q & "default" & q & ":1},"
    s = s & q & "decimals" & q & ":{" & q & "type" & q & ":" & q & "integer" & q & "," & q & "minimum" & q & ":0," & q & "maximum" & q & ":6," & q & "default" & q & ":2},"
    s = s & q & "active" & q & ":{" & q & "type" & q & ":" & q & "boolean" & q & "," & q & "default" & q & ":true},"
    s = s & q & "notes" & q & ":{" & q & "type" & q & ":[" & q & "string" & q & "," & q & "null" & q & "]," & q & "default" & q & ":null}"
    s = s & "}"
    s = s & "}"
    s = s & "}"
    GetSampleAreaUnitsSchema = s
End Function
