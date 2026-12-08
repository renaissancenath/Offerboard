Attribute VB_Name = "LinkMagic"
Option Explicit

' Paste a job link into the Link column on the Tasks tab and this fills in the
' boring stuff: added date + time, company, role, location, category, stage,
' priority and a due date a week out.
'
' It never overwrites something you already typed, so if it guesses wrong just
' fix the cell and it'll leave it alone.
'
' How it figures out the job:
'   1. LinkedIn -> asks LinkedIn's public guest page for the posting
'   2. anything else -> reads the page <title> / og:title
'   3. no internet (or on a Mac) -> reads whatever it can from the URL itself

Private hook As AppHook

Private Const UA As String = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 " & _
                             "(KHTML, like Gecko) Chrome/131.0 Safari/537.36"

' runs by itself when the workbook opens (macros enabled)
Public Sub Auto_Open()
    Set hook = New AppHook
    Set hook.App = Application
    FitToScreen
End Sub

' zooms the dashboard so it fills the window edge to edge, whatever the
' screen size. runs on open and every time you click the Dashboard tab
Public Sub FitToScreen()
    On Error Resume Next
    If ActiveSheet.Name <> "Dashboard" Then Exit Sub
    ActiveSheet.Range("A1:U1").Select
    ActiveWindow.Zoom = True
    ActiveSheet.Range("A1").Select
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
End Sub

' if events ever stop firing (crash, debug stop) run this once from Alt+F8
Public Sub WakeUp()
    Application.EnableEvents = True
    Auto_Open
    MsgBox "Link autofill is back on.", vbInformation, "OfferBoard"
End Sub

Public Sub OnTasksChanged(ByVal Target As Range)
    Dim lo As ListObject, hit As Range, cell As Range, watch As Range

    On Error GoTo done
    Set lo = Target.Worksheet.ListObjects("Tasks")
    If lo.DataBodyRange Is Nothing Then Exit Sub
    If Target.Cells.CountLarge > 40 Then Exit Sub   ' someone pasted a whole column, don't freeze excel

    Application.EnableEvents = False

    ' new links -> fill the row
    Set hit = Intersect(Target, lo.ListColumns("Link").DataBodyRange)
    If Not hit Is Nothing Then
        Application.StatusBar = "OfferBoard: reading the job link..."
        Dim emptied As Collection
        Set emptied = New Collection
        For Each cell In hit.Cells
            If Len(Trim$(CStr(cell.Value))) > 0 Then
                FillRow lo, cell.Row - lo.HeaderRowRange.Row
            Else
                emptied.Add cell.Row - lo.HeaderRowRange.Row
            End If
        Next cell
        If emptied.Count > 0 Then ClearRows lo, emptied
    End If

    ' ticked done / moved to a final stage -> stamp Closed On (the forecast needs it)
    Set watch = Union(lo.ListColumns("Done").DataBodyRange, lo.ListColumns("Stage").DataBodyRange)
    Set hit = Intersect(Target, watch)
    If Not hit Is Nothing Then
        For Each cell In hit.Cells
            StampClosed lo, cell.Row - lo.HeaderRowRange.Row
        Next cell
    End If

done:
    Application.StatusBar = False
    Application.EnableEvents = True
End Sub

Private Sub StampClosed(lo As ListObject, ByVal i As Long)
    Dim st As String, isDone As Boolean
    st = CStr(Col(lo, i, "Stage").Value)
    isDone = (CStr(Col(lo, i, "Done").Value) = ChrW(10004)) Or st = "Done" Or st = "Offer" Or st = "Rejected"
    If isDone Then
        If IsEmpty(Col(lo, i, "Closed On").Value) Then Col(lo, i, "Closed On").Value = Date
    Else
        ' picked the wrong stage by accident and switched back? then it's open again
        Col(lo, i, "Closed On").ClearContents
    End If
End Sub

' ---------------------------------------------------------------- filling

Private Sub FillRow(lo As ListObject, ByVal i As Long)
    Dim url As String, job As Variant

    url = Trim$(CStr(Col(lo, i, "Link").Value))
    MakeClickable Col(lo, i, "Link")

    If IsEmpty(Col(lo, i, "Added On").Value) Then Col(lo, i, "Added On").Value = Date
    If IsEmpty(Col(lo, i, "Added At").Value) Then Col(lo, i, "Added At").Value = Time

    job = ReadJob(url)   ' Array(company, role, location)
    SetIfEmpty Col(lo, i, "Company"), job(0)
    SetIfEmpty Col(lo, i, "Role / Task"), job(1)
    SetIfEmpty Col(lo, i, "Location"), job(2)

    SetIfEmpty Col(lo, i, "Category"), GuessCategory(url, CStr(Col(lo, i, "Role / Task").Value))
    SetIfEmpty Col(lo, i, "Stage"), "Not started"
    SetIfEmpty Col(lo, i, "Priority"), "Medium"
    If IsEmpty(Col(lo, i, "Due Date").Value) Then Col(lo, i, "Due Date").Value = Date + 7
End Sub

' link deleted -> offer to wipe the rest of that row. asks first because
' anything a macro changes can't be undone with ctrl+z
Private Sub ClearRows(lo As ListObject, which As Collection)
    Dim i As Variant, h As Variant, anything As Boolean
    Dim fields As Variant
    fields = Array("Done", "Company", "Role / Task", "Location", "Category", "Stage", "Priority", _
                   "Added On", "Added At", "Due Date", "Notes", "Closed On")

    ' nothing else in the row? then there's nothing to ask about
    For Each i In which
        For Each h In fields
            If Len(CStr(Col(lo, CLng(i), CStr(h)).Value)) > 0 Then anything = True
        Next h
    Next i
    If Not anything Then Exit Sub

    If MsgBox("Link removed. Clear the rest of " & IIf(which.Count = 1, "this row", "these " & which.Count & " rows") & _
              " too?" & vbCrLf & vbCrLf & "(this can't be undone with Ctrl+Z)", _
              vbYesNo + vbQuestion + vbDefaultButton1, "OfferBoard") <> vbYes Then Exit Sub

    For Each i In which
        Col(lo, CLng(i), "Link").Hyperlinks.Delete
        For Each h In fields
            Col(lo, CLng(i), CStr(h)).ClearContents
        Next h
    Next i
End Sub

' turns the link cell into a real hyperlink but keeps it looking like the rest
' of the row (excel's default blue + underline is unreadable in dark mode)
Private Sub MakeClickable(ByVal cell As Range)
    Dim url As String
    url = Trim$(CStr(cell.Value))
    If Len(url) = 0 Then Exit Sub
    If LCase$(Left$(url, 4)) <> "http" Then url = "https://" & url
    On Error Resume Next
    cell.Hyperlinks.Delete
    cell.Hyperlinks.Add Anchor:=cell, Address:=url, TextToDisplay:=CStr(cell.Value)
    With cell.Font
        .Name = "Aptos"
        .Size = 9
        .Underline = xlUnderlineStyleNone
        .Color = RGB(133, 127, 110)
    End With
End Sub

' one-off: run from Alt+F8 to make every link already in the table clickable
Public Sub MakeAllLinksClickable()
    Dim lo As ListObject, cell As Range, n As Long
    Set lo = ThisWorkbook.Worksheets("Tasks").ListObjects("Tasks")
    If lo.DataBodyRange Is Nothing Then Exit Sub
    Application.EnableEvents = False
    For Each cell In lo.ListColumns("Link").DataBodyRange.Cells
        If Len(Trim$(CStr(cell.Value))) > 0 Then MakeClickable cell: n = n + 1
    Next cell
    Application.EnableEvents = True
    MsgBox n & " links are clickable now.", vbInformation, "OfferBoard"
End Sub

Private Function Col(lo As ListObject, ByVal i As Long, ByVal header As String) As Range
    Set Col = lo.ListColumns(header).DataBodyRange.Cells(i)
End Function

Private Sub SetIfEmpty(target As Range, ByVal v As Variant)
    If Len(CStr(target.Value)) = 0 And Len(CStr(v)) > 0 Then target.Value = v
End Sub

Private Function GuessCategory(ByVal url As String, ByVal role As String) As String
    If Has(url, "github.com") Then
        GuessCategory = "Project"
    ElseIf Has(url, "linkedin.com/in/") Then
        GuessCategory = "Profile"
    ElseIf Has(role, "intern") Or Has(url, "internship") Or Has(url, "intern") Then
        GuessCategory = "Internship"
    ElseIf Has(url, "coursera") Or Has(url, "udemy") Or Has(url, "kaggle.com/learn") Then
        GuessCategory = "Learning"
    Else
        GuessCategory = "Job"
    End If
End Function

' ---------------------------------------------------------------- reading jobs

Private Function ReadJob(ByVal url As String) As Variant
    Dim r As Variant, html As String, page As String, id As String
    r = Array("", "", "")

    ' a plain company site (sony.com) has no job on it, so only take the
    ' company name and leave the role for me to type
    If IsHomepage(url) Then
        r(0) = SiteName(Fetch(url), url)
        ReadJob = r
        Exit Function
    End If

    If Has(url, "linkedin.com") And Has(url, "/jobs") Then
        id = LinkedInId(url)
        If Len(id) > 0 Then
            ' the guest endpoint gives back a small html card, way easier than the full page
            html = Fetch("https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/" & id)
            If Len(html) > 0 Then
                r(0) = TextOfClass(html, "topcard__org-name-link")
                r(1) = TextOfClass(html, "top-card-layout__title")
                r(2) = TextOfClass(html, "topcard__flavor--bullet")
            End If
        End If
    End If

    If Len(r(0)) = 0 Or Len(r(1)) = 0 Or Len(r(2)) = 0 Then
        page = Fetch(url)
        If Len(page) > 0 Then
            ' the hidden google-jobs block is the most reliable, try it first
            r = Merge(r, FromJsonLd(page))
            If Has(url, "myworkdayjobs.com") Then
                ' workday titles are just the job name, the company hides in the subdomain
                If Len(r(1)) = 0 Then r(1) = PageTitle(page)
            Else
                r = Merge(r, FromTitle(PageTitle(page)))
            End If
            If Len(html) = 0 Then html = page
        End If
    End If

    ' workday links carry the city: .../job/Bangalore-India/AI-Research-Intern_JR123
    If Len(r(2)) = 0 And Has(url, "myworkdayjobs.com") And Has(url, "/job/") Then
        r(2) = Pretty(Before(Before(After(url, "/job/"), "/"), "?"))
    End If

    If Len(r(1)) = 0 Or Len(r(0)) = 0 Then r = Merge(r, FromSlug(url))

    ' still no company? use the site itself (og:site_name, or the domain)
    If Len(r(0)) = 0 And Not IsJobBoard(url) Then r(0) = Company(html, url)
    r(1) = TidyRole(CStr(r(1)))
    ReadJob = r
End Function

' keeps whatever a already has, fills the gaps from b
Private Function Merge(a As Variant, b As Variant) As Variant
    Dim k As Long
    For k = 0 To 2
        If Len(a(k)) = 0 Then a(k) = b(k)
    Next k
    Merge = a
End Function

' "Sony hiring Data Science Intern in Bengaluru, Karnataka | LinkedIn"
' "Data Science Internship at Acme in Mumbai"
' "ML Engineer - Acme - Pune | Indeed.com"
Private Function FromTitle(ByVal t As String) As Variant
    Dim r As Variant, parts() As String, p As Long
    r = Array("", "", "")
    If Len(t) = 0 Then FromTitle = r: Exit Function
    ' login walls and error pages aren't jobs
    Dim junk As Variant
    For Each junk In Array("sign in", "sign up", "log in", "login", "join linkedin", "page not found", "access denied")
        If Has(t, junk) Then FromTitle = r: Exit Function
    Next junk

    ' all the dash flavours sites use -> one plain " - "
    t = Replace(t, " " & ChrW(8211) & " ", " - ")
    t = Replace(t, " " & ChrW(8212) & " ", " - ")
    t = TidyRole(t)

    ' drop the " | SiteName" tail
    p = InStrRev(t, " | ")
    If p > 0 Then t = Left$(t, p - 1)

    If InStr(1, t, " hiring ", vbTextCompare) > 0 Then
        r(0) = Before(t, " hiring ")
        t = After(t, " hiring ")
        If InStr(1, t, " in ", vbTextCompare) > 0 Then
            r(1) = Before(t, " in ")
            r(2) = After(t, " in ")
        Else
            r(1) = t
        End If
    ElseIf InStr(1, t, " at ", vbTextCompare) > 0 Then
        r(1) = Before(t, " at ")
        t = After(t, " at ")
        If InStr(1, t, " in ", vbTextCompare) > 0 Then
            r(0) = Before(t, " in ")
            r(2) = After(t, " in ")
        Else
            r(0) = t
        End If
    ElseIf InStr(t, " - ") > 0 Then
        parts = Split(t, " - ")
        r(1) = parts(0)
        If UBound(parts) >= 1 Then r(0) = parts(1)
        If UBound(parts) >= 2 Then r(2) = parts(2)
    Else
        r(1) = t
    End If

    For p = 0 To 2
        r(p) = Trim$(r(p))
    Next p
    FromTitle = r
End Function

' last resort, works offline. only some sites put the job in the url
Private Function FromSlug(ByVal url As String) As Variant
    Dim r As Variant, slug As String
    r = Array("", "", "")
    slug = LCase$(url)
    If InStr(slug, "?") > 0 Then slug = Left$(slug, InStr(slug, "?") - 1)
    Do While Right$(slug, 1) = "/"
        slug = Left$(slug, Len(slug) - 1)
    Loop
    slug = Mid$(slug, InStrRev(slug, "/") + 1)
    slug = StripTrailingDigits(slug)

    If InStr(slug, "-at-") > 0 Then
        r(1) = Before(slug, "-at-")
        r(0) = After(slug, "-at-")
        If InStr(r(1), "-in-") > 0 Then
            r(2) = After(r(1), "-in-")
            r(1) = Before(r(1), "-in-")
        End If
    End If

    r(0) = Pretty(r(0)): r(1) = Pretty(r(1)): r(2) = Pretty(r(2))
    FromSlug = r
End Function

' most job pages hide a JobPosting block for google jobs (schema.org json-ld).
' no json parser in vba, so this just plucks the few fields we care about
Private Function FromJsonLd(ByVal html As String) As Variant
    Dim r As Variant, p As Long, startP As Long, endP As Long, s As String
    Dim q As Long, city As String, country As String
    r = Array("", "", "")
    FromJsonLd = r
    p = InStr(1, html, "JobPosting", vbBinaryCompare)
    If p = 0 Then Exit Function
    startP = InStrRev(html, "<script", p, vbTextCompare)
    endP = InStr(p, html, "</script>", vbTextCompare)
    If startP = 0 Or endP = 0 Then Exit Function
    s = Mid$(html, startP, endP - startP)

    r(1) = JsonStr(s, "title")
    q = InStr(1, s, """hiringOrganization""", vbTextCompare)
    If q > 0 Then r(0) = JsonStr(Mid$(s, q), "name")

    city = JsonStr(s, "addressLocality")
    If Len(city) = 0 Then city = JsonStr(s, "addressRegion")
    country = JsonStr(s, "addressCountry")
    If Len(country) = 0 Then
        ' sometimes it's {"@type":"Country","name":"India"}
        q = InStr(1, s, """addressCountry""", vbTextCompare)
        If q > 0 Then country = JsonStr(Mid$(s, q, 200), "name")
    End If
    If Len(city) > 0 And Len(country) > 0 And LCase$(city) <> LCase$(country) Then
        r(2) = city & ", " & country
    ElseIf Len(city) > 0 Then
        r(2) = city
    Else
        r(2) = country
    End If
    If Len(r(2)) = 0 And Has(s, "TELECOMMUTE") Then r(2) = "Remote"

    FromJsonLd = r
End Function

' value of "key": "..." (string values only). handles \" \/ and \u0026 style escapes
Private Function JsonStr(ByVal s As String, ByVal key As String) As String
    Dim p As Long, i As Long, c As String, out As String
    p = InStr(1, s, """" & key & """", vbTextCompare)
    If p = 0 Then Exit Function
    i = p + Len(key) + 2
    Do While i <= Len(s) And Mid$(s, i, 1) Like "[ " & vbTab & vbCr & vbLf & "]"
        i = i + 1
    Loop
    If Mid$(s, i, 1) <> ":" Then Exit Function
    i = i + 1
    Do While i <= Len(s) And Mid$(s, i, 1) Like "[ " & vbTab & vbCr & vbLf & "]"
        i = i + 1
    Loop
    If Mid$(s, i, 1) <> """" Then Exit Function
    i = i + 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "\" Then
            c = Mid$(s, i + 1, 1)
            If c = "u" Then
                On Error Resume Next
                out = out & ChrW(CLng("&H" & Mid$(s, i + 2, 4)))
                On Error GoTo 0
                i = i + 6
            Else
                If c = "n" Or c = "t" Or c = "r" Then c = " "
                out = out & c
                i = i + 2
            End If
        ElseIf c = """" Then
            Exit Do
        Else
            out = out & c
            i = i + 1
        End If
    Loop
    JsonStr = Clean(out)
End Function

' "Careers- Data Analytics Intern" -> "Data Analytics Intern"
Private Function TidyRole(ByVal t As String) As String
    Dim w As Variant, again As Boolean, rest As String
    t = Trim$(t)
    Do
        again = False
        For Each w In Array("careers", "career", "jobs", "job", "openings", "apply")
            If LCase$(Left$(t, Len(w))) = w Then
                rest = Mid$(t, Len(w) + 1)
                ' only strip it when a separator follows, so "Jobs Analyst" stays
                If Left$(LTrim$(rest), 1) Like "[-|:" & ChrW(8211) & ChrW(8212) & "]" Then
                    t = LTrim$(Mid$(LTrim$(rest), 2))
                    again = True
                End If
            End If
        Next w
    Loop While again
    ' and the " - Careers" / " | Jobs" tails
    For Each w In Array(" - careers", " | careers", " - jobs", " | jobs", " - career", " | career")
        If LCase$(Right$(t, Len(w))) = w Then t = Left$(t, Len(t) - Len(w))
    Next w
    TidyRole = Trim$(t)
End Function

' on these the domain is the platform, not the employer, so never use it as the company
Private Function IsJobBoard(ByVal url As String) As Boolean
    Dim w As Variant
    For Each w In Array("linkedin.", "internshala.", "naukri.", "indeed.", "glassdoor.", "unstop.", _
                        "wellfound.", "aicte-india.", "instahyre.", "cutshort.", "foundit.", "apna.")
        If Has(url, w) Then IsJobBoard = True: Exit Function
    Next w
End Function

' company for when the page title didn't say
Private Function Company(ByVal html As String, ByVal url As String) As String
    Dim host As String
    host = LCase$(url)
    If InStr(host, "://") > 0 Then host = Mid$(host, InStr(host, "://") + 3)
    host = Before(host, "/")
    If InStr(host, ".myworkdayjobs.com") > 0 Then
        ' rollsroyce.wd3.myworkdayjobs.com -> Rollsroyce
        Company = Pretty(Before(host, "."))
    Else
        Company = SiteName(html, url)
    End If
End Function

Private Function IsHomepage(ByVal url As String) As Boolean
    Dim path As String
    path = LCase$(url)
    If InStr(path, "://") > 0 Then path = Mid$(path, InStr(path, "://") + 3)
    If InStr(path, "?") > 0 Then path = Left$(path, InStr(path, "?") - 1)
    If InStr(path, "#") > 0 Then path = Left$(path, InStr(path, "#") - 1)
    If InStr(path, "/") = 0 Then IsHomepage = True: Exit Function
    path = Mid$(path, InStr(path, "/"))
    ' "/", "/en", "/en-in/" and so on still count as the front page
    IsHomepage = (path = "/" Or Len(Replace(path, "/", "")) <= 5) And Not Has(path, "job")
End Function

' og:site_name if the page has one, otherwise the domain ("sony.com" -> "Sony")
Private Function SiteName(ByVal html As String, ByVal url As String) As String
    Dim p As Long, tagStart As Long, tagEnd As Long, s As String
    p = InStr(1, html, "og:site_name", vbTextCompare)
    If p > 0 Then
        tagStart = InStrRev(html, "<meta", p, vbTextCompare)
        tagEnd = InStr(p, html, ">")
        If tagStart > 0 And tagEnd > tagStart Then
            s = Clean(Before(After(Mid$(html, tagStart, tagEnd - tagStart), "content="""), """"))
        End If
    End If
    If Len(s) = 0 Then
        s = LCase$(url)
        If InStr(s, "://") > 0 Then s = Mid$(s, InStr(s, "://") + 3)
        s = Before(s, "/")
        If Left$(s, 4) = "www." Then s = Mid$(s, 5)
        If Left$(s, 8) = "careers." Then s = Mid$(s, 9)
        If Left$(s, 5) = "jobs." Then s = Mid$(s, 6)
        s = Pretty(Before(s, "."))
    End If
    SiteName = s
End Function

Private Function LinkedInId(ByVal url As String) As String
    Dim s As String
    If InStr(1, url, "currentJobId=", vbTextCompare) > 0 Then
        s = After(url, "currentJobId=")
    ElseIf InStr(1, url, "/jobs/view/", vbTextCompare) > 0 Then
        s = After(url, "/jobs/view/")
        If InStr(s, "/") > 0 Then s = Left$(s, InStr(s, "/") - 1)
        If InStr(s, "?") > 0 Then s = Left$(s, InStr(s, "?") - 1)
        If InStr(s, "-") > 0 Then s = Mid$(s, InStrRev(s, "-") + 1)
    End If
    LinkedInId = LeadingDigits(s)
End Function

' ---------------------------------------------------------------- web bits

Private Function Fetch(ByVal url As String) As String
    Dim http As Object
    On Error GoTo nope
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")   ' windows only, mac drops to slug parsing
    http.setTimeouts 4000, 4000, 6000, 6000
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", UA
    http.setRequestHeader "Accept-Language", "en-IN,en;q=0.9"
    http.send
    If http.Status = 200 Then Fetch = http.responseText
nope:
End Function

Private Function PageTitle(ByVal html As String) As String
    Dim t As String, p As Long
    Dim tagStart As Long, tagEnd As Long, tag As String
    p = InStr(1, html, "og:title", vbTextCompare)
    If p > 0 Then
        ' content= can sit before or after property=, so grab the whole <meta ...> tag
        tagStart = InStrRev(html, "<meta", p, vbTextCompare)
        tagEnd = InStr(p, html, ">")
        If tagStart > 0 And tagEnd > tagStart Then
            tag = Mid$(html, tagStart, tagEnd - tagStart)
            t = Before(After(tag, "content="""), """")
        End If
    End If
    If Len(t) = 0 Then t = Before(After(html, "<title"), "</title>")
    If InStr(t, ">") > 0 And InStr(t, ">") < 40 Then t = Mid$(t, InStr(t, ">") + 1)
    PageTitle = Clean(t)
End Function

' text right after the first tag carrying this class
Private Function TextOfClass(ByVal html As String, ByVal cls As String) As String
    Dim p As Long, s As String
    p = InStr(1, html, cls, vbTextCompare)
    If p = 0 Then Exit Function
    s = Mid$(html, p)
    s = Mid$(s, InStr(s, ">") + 1)
    If InStr(s, "<") > 0 Then s = Left$(s, InStr(s, "<") - 1)
    TextOfClass = Clean(s)
End Function

' ---------------------------------------------------------------- string helpers

Private Function Has(ByVal s As String, ByVal what As String) As Boolean
    Has = InStr(1, s, what, vbTextCompare) > 0
End Function

Private Function Before(ByVal s As String, ByVal sep As String) As String
    Dim p As Long
    p = InStr(1, s, sep, vbTextCompare)
    If p > 0 Then Before = Left$(s, p - 1) Else Before = s
End Function

Private Function After(ByVal s As String, ByVal sep As String) As String
    Dim p As Long
    p = InStr(1, s, sep, vbTextCompare)
    If p > 0 Then After = Mid$(s, p + Len(sep)) Else After = ""
End Function

Private Function LeadingDigits(ByVal s As String) As String
    Dim k As Long
    For k = 1 To Len(s)
        If Mid$(s, k, 1) Like "#" Then LeadingDigits = LeadingDigits & Mid$(s, k, 1) Else Exit For
    Next k
End Function

Private Function StripTrailingDigits(ByVal s As String) As String
    Do While Len(s) > 0 And (Right$(s, 1) Like "#" Or Right$(s, 1) = "-")
        s = Left$(s, Len(s) - 1)
    Loop
    StripTrailingDigits = s
End Function

' "data-science-intern" -> "Data Science Intern"
Private Function Pretty(ByVal s As String) As String
    s = Replace(s, "-", " ")
    s = Replace(s, "_", " ")
    Pretty = Trim$(StrConv(s, vbProperCase))
End Function

Private Function Clean(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, "&amp;", "&")
    s = Replace(s, "&#39;", "'")
    s = Replace(s, "&#x27;", "'")
    s = Replace(s, "&quot;", """")
    s = Replace(s, "&lt;", "<")
    s = Replace(s, "&gt;", ">")
    s = Replace(s, "&nbsp;", " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Clean = Trim$(s)
End Function

' ---------------------------------------------------------------- extras

' same thing as the dropdown on the Dashboard, just quicker (Alt+F8 -> ToggleTheme)
Public Sub ToggleTheme()
    With ThisWorkbook.Worksheets("Dashboard").Range("C6")
        If .Value = "Dark" Then .Value = "Light" Else .Value = "Dark"
    End With
End Sub

' dumps the table to tableau/tasks.csv so the Tableau board picks it up on refresh
Public Sub ExportForTableau()
    Dim lo As ListObject, r As Long, out As String, path As String
    Dim headers As Variant, k As Long, v As Variant, rowText As String

    Set lo = ThisWorkbook.Worksheets("Tasks").ListObjects("Tasks")
    headers = Array("No.", "Done", "Link", "Company", "Role / Task", "Platform", "Location", _
                    "Category", "Stage", "Priority", "Added On", "Added At", "Due Date", "Notes", "Closed On")

    rowText = ""
    For k = 0 To UBound(headers)
        rowText = rowText & IIf(k > 0, ",", "") & Quote(CStr(headers(k)))
    Next k
    out = rowText & vbCrLf

    If Not lo.DataBodyRange Is Nothing Then
        For r = 1 To lo.ListRows.Count
            rowText = ""
            For k = 0 To UBound(headers)
                v = lo.ListColumns(headers(k)).DataBodyRange.Cells(r).Value
                Select Case headers(k)
                    Case "Added On", "Due Date", "Closed On"
                        If IsDate(v) Then v = Format$(v, "yyyy-mm-dd") Else v = ""
                    Case "Added At"
                        If IsNumeric(v) And Not IsEmpty(v) Then v = Format$(v, "hh:nn") Else v = ""
                    Case "Platform"
                        v = Trim$(Replace(CStr(v), ChrW(8599), ""))
                        If v = ChrW(8212) Then v = ""
                End Select
                rowText = rowText & IIf(k > 0, ",", "") & Quote(CStr(v))
            Next k
            out = out & rowText & vbCrLf
        Next r
    End If

    path = ThisWorkbook.Path & Application.PathSeparator & ".." & Application.PathSeparator & "tableau"
    If Dir(path, vbDirectory) = "" Then path = ThisWorkbook.Path
    path = path & Application.PathSeparator & "tasks.csv"

    WriteUtf8 path, out
    MsgBox "Saved " & lo.ListRows.Count & " rows to" & vbCrLf & path, vbInformation, "OfferBoard"
End Sub

Private Function Quote(ByVal s As String) As String
    Quote = """" & Replace(s, """", """""") & """"
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim st As Object, f As Integer
    On Error GoTo plain
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText text
    st.SaveToFile path, 2
    st.Close
    Exit Sub
plain:
    ' mac has no ADODB, the tick mark might come out funny but the rest is fine
    f = FreeFile
    Open path For Output As #f
    Print #f, text;
    Close #f
End Sub
