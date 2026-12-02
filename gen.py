import json
d = json.load(open('data.json'))
d['DICT']['үндэсний'] = 'ᠦᠨᠳᠦᠰᠦᠨ ᠦ'
hx = lambda s: ' '.join('%04X' % ord(c) for c in s)

dict_lines = '\n'.join('    AddW "%s", "%s"' % (hx(k), hx(v)) for k, v in d['DICT'].items())
suf_s = ', '.join('"%s"' % hx(s) for s, k in d['SUF'])
suf_k = ', '.join('"%s"' % k for s, k in d['SUF'])
MSG_NOSEL = hx('Текст сонгоогүй байна. Баримтыг бүхэлд нь хөрвүүлэх үү?')
MSG_DONE = hx('Хөрвүүлж дууслаа.')
MSG_TITLE = hx('Монгол бичиг')

vba = r'''Attribute VB_Name = "MongolBichig"
' Kirill -> Mongol bichig khorvuulegch (Microsoft Word, Windows)
' Ashiglakh: Word deer tekstee songood KirillToMongol makrog ajilluulna.
' Ooriin ugiin san: Documents\mongol_toli.txt (UTF-8), mor bur "kirill = mongol".
Option Explicit

Private D As Object
Private SUF As Variant, SUFK As Variant, MVSSET As String

Private Function U(ByVal hx As String) As String
    Dim p As Variant, s As String, i As Long
    p = Split(hx, " ")
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then s = s & ChrW(CLng("&H" & p(i)))
    Next i
    U = s
End Function

Private Function CC(ByVal s As String, ByVal i As Long) As Long
    CC = AscW(Mid$(s, i, 1)) And &HFFFF&
End Function

Private Sub AddW(ByVal k As String, ByVal v As String)
    D(U(k)) = U(v)
End Sub

Private Sub Init()
    If Not D Is Nothing Then Exit Sub
    Set D = CreateObject("Scripting.Dictionary")
%DICT%
    Dim a As Variant, i As Long
    a = Array(%SUFS%)
    For i = 0 To UBound(a): a(i) = U(a(i)): Next i
    SUF = a
    SUFK = Array(%SUFK%)
    MVSSET = U("1828 182C 182D 182E 182F 1837 1836 1838 1834 1835")
    LoadUser
End Sub

' Ugiin sang dakhin achaalakh (mongol_toli.txt-g zassany daraa)
Public Sub MongolToliShinechlekh()
    Set D = Nothing
    Init
End Sub

Private Sub LoadUser()
    On Error GoTo done
    Dim f As String, st As Object, t As String, ln As Variant, a As Variant
    f = Environ$("USERPROFILE") & "\Documents\mongol_toli.txt"
    If Len(Dir$(f)) = 0 Then Exit Sub
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile f
    t = st.ReadText
    st.Close
    For Each ln In Split(Replace(t, vbCr, ""), vbLf)
        a = Split(ln, "=")
        If UBound(a) = 1 Then
            If Len(Trim$(a(0))) > 0 And Len(Trim$(a(1))) > 0 Then D(LowerC(Trim$(a(0)))) = Trim$(a(1))
        End If
    Next ln
done:
End Sub

Private Function IsCyr(ByVal c As Long) As Boolean
    IsCyr = (c >= &H410 And c <= &H44F) Or c = &H401 Or c = &H451 Or c = &H4E8 Or c = &H4E9 Or c = &H4AE Or c = &H4AF
End Function

Private Function LowerC(ByVal s As String) As String
    Dim i As Long, c As Long, o As String
    For i = 1 To Len(s)
        c = CC(s, i)
        If c >= &H410 And c <= &H42F Then
            c = c + &H20
        ElseIf c = &H401 Then
            c = &H451
        ElseIf c = &H4E8 Then
            c = &H4E9
        ElseIf c = &H4AE Then
            c = &H4AF
        End If
        o = o & ChrW(c)
    Next i
    LowerC = o
End Function

Private Function IsV(ByVal c As Long) As Boolean
    Select Case c
    Case &H430, &H44D, &H438, &H43E, &H443, &H4E9, &H4AF, &H44B, &H44F, &H435, &H451, &H44E
        IsV = True
    End Select
End Function

Private Function IsBack(ByVal w As String) As Boolean
    Dim i As Long
    For i = 1 To Len(w)
        Select Case CC(w, i)
        Case &H430, &H43E, &H443, &H44B, &H44F, &H451, &H44E
            IsBack = True
            Exit Function
        End Select
    Next i
End Function

Private Function VowM(ByVal c As Long) As Long
    Select Case c
    Case &H430: VowM = &H1820
    Case &H44D: VowM = &H1821
    Case &H438: VowM = &H1822
    Case &H43E: VowM = &H1823
    Case &H443: VowM = &H1824
    Case &H4E9: VowM = &H1825
    Case &H4AF: VowM = &H1826
    Case &H44B: VowM = &H1822
    End Select
End Function

Private Function ConsM(ByVal c As Long) As Long
    Select Case c
    Case &H431, &H432: ConsM = &H182A
    Case &H433: ConsM = &H182D
    Case &H434: ConsM = &H1833
    Case &H436, &H437: ConsM = &H1835
    Case &H43A: ConsM = &H183A
    Case &H43B: ConsM = &H182F
    Case &H43C: ConsM = &H182E
    Case &H43D: ConsM = &H1828
    Case &H43F: ConsM = &H182B
    Case &H440: ConsM = &H1837
    Case &H441: ConsM = &H1830
    Case &H442: ConsM = &H1832
    Case &H444: ConsM = &H1839
    Case &H445: ConsM = &H182C
    Case &H446, &H447: ConsM = &H1834
    Case &H448, &H449: ConsM = &H1831
    End Select
End Function

Private Function Phon(ByVal w As String) As String
    Dim back As Boolean, v As Variant, n As Long, i As Long, c As Long, p As Long, nx As Long
    Dim o As String, y As String, seenV As Boolean, afterC As Boolean, m As Long
    back = IsBack(w)
    w = Replace(w, ChrW(&H44A), "")
    For Each v In Array(&H430, &H44D, &H43E, &H4E9, &H443, &H4AF, &H438)
        w = Replace(w, ChrW(v) & ChrW(v), ChrW(v))
    Next v
    w = Replace(w, ChrW(&H438) & ChrW(&H439), ChrW(&H438))
    w = Replace(w, ChrW(&H44B) & ChrW(&H439), ChrW(&H438))
    n = Len(w)
    For i = 1 To n
        c = CC(w, i)
        p = 0: nx = 0
        If i > 1 Then p = CC(w, i - 1)
        If i < n Then nx = CC(w, i + 1)
        afterC = (i > 1) And Not IsV(p) And p <> &H439 And p <> &H44C
        If afterC Then y = ChrW(&H1822) & ChrW(&H1836) Else y = ChrW(&H1836)
        Select Case c
        Case &H44F
            o = o & y & ChrW(&H1820): seenV = True
        Case &H435
            o = o & y & ChrW(&H1821): seenV = True
        Case &H451
            o = o & y & ChrW(&H1823): seenV = True
        Case &H44E
            If back Then o = o & y & ChrW(&H1824) Else o = o & y & ChrW(&H1826)
            seenV = True
        Case &H439
            If i = 1 Or IsV(nx) Then
                o = o & ChrW(&H1836)
            ElseIf nx = 0 Then
                o = o & ChrW(&H1822)
            ElseIf p = &H430 Or p = &H44D Or p = &H43E Then
                o = o & ChrW(&H1836) & ChrW(&H1822)
            Else
                o = o & ChrW(&H1822)
            End If
        Case &H44C
            o = o & ChrW(&H1822)
        Case Else
            m = VowM(c)
            If m <> 0 Then
                If seenV And c = &H43E Then m = &H1824
                If seenV And c = &H4E9 Then m = &H1826
                o = o & ChrW(m)
                seenV = True
            ElseIf c = &H43D And nx = &H433 Then
                o = o & ChrW(&H1829)
            Else
                m = ConsM(c)
                If m <> 0 Then o = o & ChrW(m) Else o = o & ChrW(c)
            End If
        End Select
    Next i
    If Len(o) > 1 Then
        Dim lc As Long, pc As Long
        lc = CC(o, Len(o)): pc = CC(o, Len(o) - 1)
        If (lc = &H1820 Or lc = &H1821) And InStr(1, MVSSET, ChrW(pc), vbBinaryCompare) > 0 Then
            o = Left$(o, Len(o) - 1) & ChrW(&H180E) & ChrW(lc)
        End If
    End If
    Phon = o
End Function

Private Function Sfx(ByVal stem As String, ByVal kind As String, ByVal back As Boolean) As String
    Dim s As String, L As Long, vow As Boolean, uu As String, aa As String
    s = Replace(stem, ChrW(&H180E), "")
    L = CC(s, Len(s))
    vow = (L >= &H1820 And L <= &H1826)
    If back Then uu = ChrW(&H1824): aa = ChrW(&H1820) Else uu = ChrW(&H1826): aa = ChrW(&H1821)
    Select Case kind
    Case "gen"
        If vow Then
            Sfx = U("1836 1822 1828")
        ElseIf L = &H1828 Then
            Sfx = uu
        Else
            Sfx = uu & ChrW(&H1828)
        End If
    Case "acc"
        If vow Then Sfx = U("1836 1822") Else Sfx = ChrW(&H1822)
    Case "dat"
        Select Case L
        Case &H182D, &H182A, &H1830, &H1833, &H1837, &H1832, &H182C
            Sfx = ChrW(&H1832) & uu
        Case Else
            Sfx = ChrW(&H1833) & uu
        End Select
    Case "abl"
        Sfx = aa & ChrW(&H1834) & aa
    Case "com"
        Sfx = ChrW(&H1832) & aa & ChrW(&H1822)
    Case "ins"
        If vow Then Sfx = ChrW(&H182A) & aa & ChrW(&H1837) Else Sfx = ChrW(&H1822) & ChrW(&H1836) & aa & ChrW(&H1837)
    Case "pl"
        Sfx = uu & ChrW(&H1833)
    Case "nar"
        Sfx = ChrW(&H1828) & aa & ChrW(&H1837)
    End Select
End Function

Private Function ConvWord(ByVal w As String) As String
    Dim lw As String, i As Long, s As String, st As String
    lw = LowerC(w)
    If D.Exists(lw) Then ConvWord = D(lw): Exit Function
    For i = 0 To UBound(SUF)
        s = SUF(i)
        If Len(lw) > Len(s) + 1 Then
            If Right$(lw, Len(s)) = s Then
                st = Left$(lw, Len(lw) - Len(s))
                If D.Exists(st) Then
                    ConvWord = D(st) & ChrW(&H202F) & Sfx(D(st), SUFK(i), IsBack(st))
                    Exit Function
                End If
            End If
        End If
    Next i
    ConvWord = Phon(lw)
End Function

Private Function Punc(ByVal c As Long) As String
    Select Case c
    Case 48 To 57: Punc = ChrW(&H1810 + c - 48)
    Case 44: Punc = ChrW(&H1802)
    Case 46: Punc = ChrW(&H1803)
    Case 33: Punc = ChrW(&HFE15)
    Case 63: Punc = ChrW(&HFE16)
    Case 58: Punc = ChrW(&H1804)
    Case 59: Punc = ChrW(&HFE14)
    Case 171: Punc = ChrW(&H300A)
    Case 187: Punc = ChrW(&H300B)
    Case 34: Punc = ChrW(&H1800)
    Case Else: Punc = ChrW(c)
    End Select
End Function

' Tekst khorvuulekh funkts (busad makrood ashiglaj bolno)
Public Function MongolConvert(ByVal t As String) As String
    Dim i As Long, c As Long, o As String, wd As String
    Init
    For i = 1 To Len(t)
        c = CC(t, i)
        If IsCyr(c) Then
            wd = wd & ChrW(c)
        Else
            If Len(wd) > 0 Then o = o & ConvWord(wd): wd = ""
            o = o & Punc(c)
        End If
    Next i
    If Len(wd) > 0 Then o = o & ConvWord(wd)
    MongolConvert = o
End Function

' GOL MAKRO: songoson tekstiig (esvel buh barimtyg) mongol bichigt khorvuulne
Public Sub KirillToMongol()
    Dim r As Range, para As Paragraph, pr As Range, nt As String, last As String
    If Selection.Type = 1 Then
        If MsgBox(U("%NOSEL%"), vbYesNo + vbQuestion, U("%TITLE%")) <> vbYes Then Exit Sub
        Set r = ActiveDocument.Content
    Else
        Set r = Selection.Range
    End If
    Init
    Application.ScreenUpdating = False
    For Each para In r.Paragraphs
        Set pr = para.Range.Duplicate
        If pr.Start < r.Start Then pr.Start = r.Start
        If pr.End > r.End Then pr.End = r.End
        Do While pr.End > pr.Start
            last = Right$(pr.Text, 1)
            If last = vbCr Or last = Chr(7) Then pr.MoveEnd 1, -1 Else Exit Do
        Loop
        If pr.End > pr.Start Then
            nt = MongolConvert(pr.Text)
            If nt <> pr.Text Then
                pr.Text = nt
                pr.Font.Name = "Mongolian Baiti"
                pr.Font.NameOther = "Mongolian Baiti"
                pr.Font.NameBi = "Mongolian Baiti"
            End If
        End If
    Next para
    Application.ScreenUpdating = True
    Application.StatusBar = U("%DONE%")
End Sub
'''
vba = (vba.replace('%DICT%', dict_lines).replace('%SUFS%', suf_s).replace('%SUFK%', suf_k)
       .replace('%NOSEL%', MSG_NOSEL).replace('%DONE%', MSG_DONE).replace('%TITLE%', MSG_TITLE))
assert all(ord(c) < 128 for c in vba)
open('MongolBichig.bas', 'w', newline='\r\n').write(vba)
print(len(vba.splitlines()))
