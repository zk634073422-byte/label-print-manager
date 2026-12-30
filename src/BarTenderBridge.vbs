Option Explicit

' BarTender COM bridge for the label printing tool.
' Usage: cscript //nologo //B BarTenderBridge.vbs <request.xml> <response.xml>
' Stays alive and processes "RUN" lines on stdin until "QUIT" or EOF.

Dim requestPath, responsePath
Dim btApp, btFormat
Dim gTemplate, gPrinter

requestPath = WScript.Arguments(0)
responsePath = WScript.Arguments(1)

Sub RunMain()
    Dim line

    On Error Resume Next
    Set btApp = CreateObject("BarTender.Application")
    If Err.Number <> 0 Then
        WScript.StdOut.WriteLine "FATAL:" & Err.Description
        WScript.Quit 1
    End If
    btApp.Visible = False
    If Err.Number <> 0 Then
        WScript.StdOut.WriteLine "FATAL:" & Err.Description
        WScript.Quit 1
    End If
    Set btFormat = Nothing
    WScript.StdOut.WriteLine "READY"

    Do
        Err.Clear
        line = WScript.StdIn.ReadLine
        If Err.Number <> 0 Then Exit Do
        If IsEmpty(line) Then Exit Do
        If line = "" Then Exit Do
        If line = "QUIT" Then Exit Do
        If line = "RUN" Then
            Dim ok
            Err.Clear
            ok = ProcessRequest()
            If Err.Number <> 0 Then
                WScript.StdErr.WriteLine "REQUESTERR:" & Err.Number & " " & Err.Description
                Err.Clear
            End If
            If ok = "OK" Then
                WScript.StdOut.WriteLine "OK"
            Else
                WScript.StdOut.WriteLine "ERR"
            End If
        End If
    Loop

    Cleanup
End Sub

Sub Cleanup()
    On Error Resume Next
    If Not btFormat Is Nothing Then
        btFormat.Close 1
        Set btFormat = Nothing
    End If
    If Not btApp Is Nothing Then
        btApp.Quit 1
        Set btApp = Nothing
    End If
End Sub

Function NewResponse()
    Dim d
    Set d = CreateObject("Msxml2.DOMDocument.6.0")
    d.async = False
    d.loadXML "<Response/>"
    d.documentElement.setAttribute "ok", "1"
    d.documentElement.setAttribute "error", ""
    Set NewResponse = d
End Function

Function SaveResponse(resp)
    Dim fso, f, ok, stm
    ok = False
    On Error Resume Next
    Err.Clear
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set f = fso.CreateTextFile(responsePath, True, True)
    If Err.Number = 0 Then
        f.Write resp.xml
        If Err.Number = 0 Then f.Close
        If Err.Number = 0 Then ok = fso.FileExists(responsePath)
    End If
    If Not ok Then
        Err.Clear
        Set stm = CreateObject("ADODB.Stream")
        If Err.Number = 0 Then
            stm.Type = 2
            stm.Charset = "utf-8"
            stm.Open
            If Err.Number = 0 Then
                stm.WriteText resp.xml
                If Err.Number = 0 Then
                    stm.SaveToFile responsePath, 2
                    If Err.Number = 0 Then
                        If IsObject(fso) Then ok = fso.FileExists(responsePath) Else ok = True
                    End If
                End If
                stm.Close
            End If
        End If
    End If
    SaveResponse = ok
End Function

Sub AddError(resp, msg)
    Dim cur, clean
    clean = msg
    If IsNull(clean) Then clean = ""
    clean = Replace(clean, vbCrLf, " | ")
    clean = Replace(clean, vbCr, " | ")
    clean = Replace(clean, vbLf, " | ")
    cur = resp.documentElement.getAttribute("error")
    If cur = "" Then
        resp.documentElement.setAttribute "error", clean
    Else
        resp.documentElement.setAttribute "error", cur & " | " & clean
    End If
    resp.documentElement.setAttribute "ok", "0"
End Sub

Sub AddField(resp, name, value)
    Dim e
    Set e = resp.createElement("Field")
    e.setAttribute "name", name
    If Not IsNull(value) Then
        e.setAttribute "value", value
    End If
    resp.documentElement.appendChild e
End Sub

Function GetRequestText(xml, nodeName)
    Dim n
    On Error Resume Next
    Set n = xml.documentElement.selectSingleNode(nodeName)
    If n Is Nothing Then
        GetRequestText = ""
    Else
        GetRequestText = n.text
    End If
End Function

Sub ApplyFields(xml, resp)
    Dim fieldsNode, fieldNode, nm, val
    On Error Resume Next
    Set fieldsNode = xml.documentElement.selectSingleNode("Fields")
    If fieldsNode Is Nothing Then Exit Sub
    Dim actualNames, allSubs, idx, key, subItem
    Set allSubs = btFormat.NamedSubStrings
    If Err.Number <> 0 Then
        AddError resp, "Read fields: " & Err.Number & " " & Err.Description
        Exit Sub
    End If
    Set actualNames = CreateObject("Scripting.Dictionary")
    actualNames.CompareMode = 1
    For idx = 1 To allSubs.Count
        Set subItem = allSubs.Item(idx)
        key = CanonFieldName(subItem.Name)
        If Not actualNames.Exists(key) Then actualNames.Add key, subItem.Name
    Next
    For Each fieldNode In fieldsNode.selectNodes("Field")
        nm = fieldNode.getAttribute("name")
        val = fieldNode.text
        If nm <> "" Then
            key = CanonFieldName(nm)
            If actualNames.Exists(key) Then nm = actualNames.Item(key)
            Err.Clear
            btFormat.SetNamedSubStringValue nm, val
            If Err.Number <> 0 Then
                AddError resp, "Field [" & nm & "]: " & Err.Number & " " & Err.Description
            End If
        End If
    Next
End Sub

Function CanonFieldName(s)
    CanonFieldName = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
End Function

Function DoSetCopies(resp, n)
    Dim ok
    ok = False
    On Error Resume Next
    Err.Clear
    btFormat.IdenticalCopiesOfLabel = n
    If Err.Number = 0 Then
        ok = True
    Else
        Err.Clear
        btFormat.PrintSetup.IdenticalCopiesOfLabel = n
        If Err.Number = 0 Then ok = True
    End If
    If ok = False Then AddError resp, "Copies: " & Err.Number & " " & Err.Description
    DoSetCopies = ok
End Function

Function DoOpen(xml, resp)
    Dim tpl, printer, subs, s, i, j, fieldsNode, e
    Dim fieldNames(), fieldValues(), fieldUsed()
    Dim objects, obj, objCount, baseline(), baseOk(), readableCount, changed, sentinel, v
    On Error Resume Next
    tpl = GetRequestText(xml, "Template")
    printer = GetRequestText(xml, "Printer")

    If Not btFormat Is Nothing Then
        Err.Clear
        btFormat.Close 1
        Set btFormat = Nothing
        gTemplate = ""
        gPrinter = ""
    End If

    Err.Clear
    Set btFormat = btApp.Formats.Open(tpl, True, printer)
    If Err.Number <> 0 Then
        AddError resp, "Open template [" & tpl & "]: " & Err.Number & " " & Err.Description
        Set btFormat = Nothing
        gTemplate = ""
        gPrinter = ""
        DoOpen = False
        Exit Function
    End If
    gTemplate = tpl
    gPrinter = printer

    Set fieldsNode = resp.createElement("Fields")
    resp.documentElement.appendChild fieldsNode
    Set subs = btFormat.NamedSubStrings
    If Err.Number <> 0 Then
        AddError resp, "Read fields: " & Err.Number & " " & Err.Description
        DoOpen = False
        Exit Function
    End If

    ReDim fieldNames(subs.Count)
    ReDim fieldValues(subs.Count)
    ReDim fieldUsed(subs.Count)
    For i = 1 To subs.Count
        Set s = subs.Item(i)
        fieldNames(i) = s.Name
        fieldValues(i) = s.Value
        fieldUsed(i) = True
        If Err.Number <> 0 Then
            AddError resp, "Read fields: " & Err.Number & " " & Err.Description
            DoOpen = False
            Exit Function
        End If
    Next

    ' A BarTender template can contain named data sources that are not
    ' attached to any object (leftover substrings). Set each source to a
    ' temporary sentinel and observe whether any design object's value
    ' changes. Sources that affect no object do not need an Excel mapping.
    Set objects = Nothing
    objCount = 0
    Err.Clear
    Set objects = btFormat.Objects
    If Err.Number = 0 Then
        If Not objects Is Nothing Then
            Err.Clear
            objCount = objects.Count
            If Err.Number <> 0 Then objCount = 0
        End If
    End If
    Err.Clear
    If objCount > 0 Then
        ReDim baseline(objCount)
        ReDim baseOk(objCount)
        For i = 1 To subs.Count
            readableCount = 0
            For j = 1 To objCount
                baseOk(j) = False
                Err.Clear
                Set obj = objects.Item(j)
                If Err.Number = 0 Then
                    baseline(j) = obj.Value
                    If Err.Number = 0 Then
                        baseOk(j) = True
                        readableCount = readableCount + 1
                    End If
                End If
            Next
            Err.Clear
            sentinel = "__LabelToolUnused_" & i & "__"
            btFormat.SetNamedSubStringValue fieldNames(i), sentinel
            If Err.Number = 0 Then
                changed = 0
                For j = 1 To objCount
                    If baseOk(j) Then
                        Err.Clear
                        Set obj = objects.Item(j)
                        If Err.Number = 0 Then
                            v = obj.Value
                            If Err.Number = 0 Then
                                If CStr(v) <> CStr(baseline(j)) Then changed = changed + 1
                            End If
                        End If
                    End If
                Next
                If readableCount > 0 Then
                    If changed = 0 Then fieldUsed(i) = False
                End If
            End If
            Err.Clear
            btFormat.SetNamedSubStringValue fieldNames(i), fieldValues(i)
            Err.Clear
        Next
    End If
    Err.Clear

    For i = 1 To subs.Count
        Set e = resp.createElement("Field")
        e.setAttribute "name", fieldNames(i)
        e.setAttribute "value", fieldValues(i)
        If fieldUsed(i) Then
            e.setAttribute "used", "1"
        Else
            e.setAttribute "used", "0"
        End If
        fieldsNode.appendChild e
        If Err.Number <> 0 Then
            AddError resp, "Read fields: " & Err.Number & " " & Err.Description
            DoOpen = False
            Exit Function
        End If
    Next
    DoOpen = True
End Function

Function EnsureOpen(xml, resp)
    Dim tpl, printer, same
    On Error Resume Next
    tpl = GetRequestText(xml, "Template")
    printer = GetRequestText(xml, "Printer")
    If tpl = "" Then
        AddError resp, "No template selected"
        EnsureOpen = False
        Exit Function
    End If
    same = False
    If Not btFormat Is Nothing Then
        If StrComp(gTemplate, tpl, 1) = 0 And StrComp(gPrinter, printer, 1) = 0 Then
            same = True
        End If
    End If
    If same Then
        EnsureOpen = True
        Exit Function
    End If
    EnsureOpen = DoOpen(xml, resp)
End Function

Function DoPreview(xml, resp)
    Dim outPath, fso
    On Error Resume Next
    outPath = GetRequestText(xml, "Output")
    If EnsureOpen(xml, resp) = False Then
        DoPreview = False
        Exit Function
    End If
    ApplyFields xml, resp
    If resp.documentElement.getAttribute("ok") = "0" Then
        DoPreview = False
        Exit Function
    End If
    Err.Clear
    btFormat.ExportToFile outPath, "png", 4, 150, 2
    If Err.Number <> 0 Then
        AddError resp, "Preview export: " & Err.Number & " " & Err.Description
        DoPreview = False
        Exit Function
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Err.Number <> 0 Or Not IsObject(fso) Then
        AddError resp, "Preview export finished but its file could not be verified: " & Err.Number & " " & Err.Description
        DoPreview = False
        Exit Function
    End If
    If Not fso.FileExists(outPath) Then
        AddError resp, "Preview export finished but the preview file was not created: " & outPath
        DoPreview = False
    Else
        DoPreview = True
    End If
End Function

Function DoPrint(xml, resp)
    Dim copies, i, supports, printResult
    On Error Resume Next
    copies = CLng(GetRequestText(xml, "Copies"))
    If copies < 1 Then copies = 1
    If EnsureOpen(xml, resp) = False Then
        DoPrint = False
        Exit Function
    End If
    ApplyFields xml, resp
    If resp.documentElement.getAttribute("ok") = "0" Then
        DoPrint = False
        Exit Function
    End If

    supports = True
    Err.Clear
    supports = btFormat.SupportsSetIdenticalCopies
    If Err.Number <> 0 Then
        supports = True
        Err.Clear
    End If

    If supports = False Then
        ' The template gets its copy count from a data source. Setting copies
        ' is rejected by BarTender, so print one job for each requested copy.
        For i = 1 To copies
            Err.Clear
            printResult = btFormat.PrintOut(False, False)
            If Err.Number <> 0 Then
                AddError resp, "Print: " & Err.Number & " " & Err.Description
                DoPrint = False
                Exit Function
            End If
            resp.documentElement.setAttribute "printOut", CStr(printResult)
            WScript.Sleep 30
        Next
        DoPrint = True
        Exit Function
    End If

    If DoSetCopies(resp, copies) = False Then
        DoPrint = False
        Exit Function
    End If
    Err.Clear
    printResult = btFormat.PrintOut(False, False)
    If Err.Number <> 0 Then
        AddError resp, "Print: " & Err.Number & " " & Err.Description
        DoPrint = False
        Exit Function
    End If
    resp.documentElement.setAttribute "printOut", CStr(printResult)
    DoPrint = True
End Function

Function ProcessRequest()
    Dim xml, resp, cmd, loaded
    On Error Resume Next
    Set resp = NewResponse()

    Set xml = CreateObject("Msxml2.DOMDocument.6.0")
    xml.async = False
    loaded = xml.load(requestPath)
    If Not loaded Then
        AddError resp, "Cannot read request: " & xml.parseError.reason
        SaveResponse resp
        ProcessRequest = "ERR"
        Exit Function
    End If

    cmd = GetRequestText(xml, "Command")
    Select Case cmd
        Case "open"
            If DoOpen(xml, resp) = False Then
                ' ok attribute already set to 0 by AddError
            End If
        Case "preview"
            DoPreview xml, resp
        Case "print"
            DoPrint xml, resp
        Case Else
            AddError resp, "Unknown command: " & cmd
    End Select

    If Err.Number <> 0 Then
        AddError resp, "Unexpected error: " & Err.Number & " " & Err.Description
        Err.Clear
    End If

    If SaveResponse(resp) = False Then
        WScript.StdOut.WriteLine "SAVEFAIL:" & responsePath
        WScript.StdOut.WriteLine "ERR"
        ProcessRequest = "ERR"
    Else
        If resp.documentElement.getAttribute("ok") = "1" Then
            ProcessRequest = "OK"
        Else
            ProcessRequest = "ERR"
        End If
    End If
End Function

RunMain
