Option Explicit

Dim mail, progId, key, value, sender, displayName, subject, header, text
Dim recipient, cc, bcc, html, arrayValue, result, i, errorNumber
For Each progId In Array("MLC.Email", "MLC.Email.1")
    Set mail = CreateObject(progId)
    For i = 1 To 50
        key = "name"
        value = "Ren" & ChrW(233) & "e"
        mail.setData key, value
        Check "name", key, "ByRef key"
        Check "Ren" & ChrW(233) & "e", value, "ByRef value"
        Check value, mail.getData(key), "Unicode return"
        mail.getData key
        Check "name", key, "discarded return"
    Next
    mail.setData (key), (value)
    Check value, mail.getData(key), "legacy parenthesized call"

    arrayValue = Array("first", "second")
    key = "array"
    mail.setData key, arrayValue
    result = mail.getData(key)
    Check "first", result(0), "array element 0"
    Check "second", result(1), "array element 1"
    Check "first", arrayValue(0), "ByRef input array"

    sender = "sender@example.invalid"
    displayName = value
    subject = "Hello {{name}}"
    header = "X-MLC-Test"
    text = "plain"
    recipient = "to@example.invalid"
    cc = "cc@example.invalid"
    bcc = "blind@example.invalid"
    html = "<p>Hello {{name}}</p>"
    mail.setFrom sender
    mail.setFrom sender, displayName
    mail.setSubject subject
    mail.setHeader header, value
    mail.addTo recipient
    mail.addCc cc
    mail.addBcc bcc
    mail.addText text
    mail.addHTMLBody html
    Check "sender@example.invalid", sender, "ByRef sender"
    Check value, displayName, "ByRef display name"
    Check "Hello {{name}}", subject, "ByRef subject"
    Check "X-MLC-Test", header, "ByRef header name"
    Check "Ren" & ChrW(233) & "e", value, "ByRef header value"
    Check "to@example.invalid", recipient, "ByRef To"
    Check "cc@example.invalid", cc, "ByRef Cc"
    Check "blind@example.invalid", bcc, "ByRef Bcc"
    Check "plain", text, "ByRef body"
    Check "<p>Hello {{name}}</p>", html, "ByRef HTML"

    If WScript.Arguments.Count = 2 Then
        Dim server, attachment
        server = WScript.Arguments(0)
        attachment = WScript.Arguments(1)
        mail.setServer server
        mail.addFile attachment
        Check WScript.Arguments(0), server, "ByRef SMTP server"
        Check WScript.Arguments(1), attachment, "ByRef attachment"
        mail.send
    End If

    mail.clearData
    Err.Clear
    On Error Resume Next
    result = mail.getData(key)
    errorNumber = Err.Number
    On Error GoTo 0
    If errorNumber = 0 Then Fail "clearData did not remove the key"
    Set mail = Nothing
    WScript.Echo progId & " passed"
Next

Sub Check(expected, actual, description)
    If VarType(expected) <> VarType(actual) Then Fail description & " changed type"
    If actual <> expected Then Fail description & " changed value"
End Sub

Sub Fail(description)
    WScript.StdErr.WriteLine description
    WScript.Quit 1
End Sub
