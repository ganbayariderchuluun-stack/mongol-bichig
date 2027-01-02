# VBA модулиуд үүсгэгч: data.json + license/license-pub.json + product.json -> dist/vba/
#   MongolBichigCore.bas  — хөрвүүлэх логик + лиценз (Word, Excel хоёуланд)
#   MongolBichigWord.bas  — Word-ийн макро, туузны товчнууд
#   MongolBichigExcel.bas — Excel-ийн макро, туузны товчнууд, =MONGOL() томьёо
#   customUI-word.xml, customUI-excel.xml — туузны (ribbon) тодорхойлолт
# .bas файлууд зөвхөн ASCII (монгол текстийг hex кодоор), учир нь VBA импорт ANSI кодчилол ашигладаг.
import base64, json, os, re

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, 'dist', 'vba')
os.makedirs(OUT, exist_ok=True)

d = json.load(open(os.path.join(ROOT, 'data.json'), encoding='utf-8'))
P = json.load(open(os.path.join(ROOT, 'product.json'), encoding='utf-8'))
pub = json.load(open(os.path.join(ROOT, 'license', 'license-pub.json'), encoding='utf-8'))

def hx(s): return ' '.join('%04X' % ord(c) for c in s)
def M(s): return 'MBU("%s")' % hx(s)  # VBA илэрхийлэл: монгол/кирилл текст
def pv(k): v = P.get(k, ''); return '' if str(v).startswith('TODO') else str(v)
def b64u(s): return base64.urlsafe_b64decode(s + '=' * (-len(s) % 4))

pub_blob = b'ECS1' + (32).to_bytes(4, 'little') + b64u(pub['x']) + b64u(pub['y'])
assert len(pub_blob) == 72
PUBHEX = pub_blob.hex().upper()
# Онлайн (Gmail) лицензийн серверийн нийтийн түлхүүр — MB2 токены гарын үсэг шалгана
spub = json.load(open(os.path.join(ROOT, 'license', 'server-pub.json'), encoding='utf-8'))
srv_blob = b'ECS1' + (32).to_bytes(4, 'little') + b64u(spub['x']) + b64u(spub['y'])
assert len(srv_blob) == 72
SRVHEX = srv_blob.hex().upper()

dict_lines = '\n'.join('    AddW "%s", "%s"' % (hx(k), hx(v)) for k, v in d['DICT'].items())
suf_s = ', '.join('"%s"' % hx(s) for s, k in d['SUF'])
suf_k = ', '.join('"%s"' % k for s, k in d['SUF'])
# Нэр/үйлийн нөхцлийн дүрэм (conv.js RULES, урт нь эхэнд): AddR кирилл, төрөл, "хойт+эгшиг|хойт+гийг.|урд+эгшиг|урд+гийг."
rule_lines = '\n'.join('    AddR "%s", "%s", "%s"' % (hx(r[0]), r[1], hx('|'.join(r[2:6])) if r[1] == 'v' else '') for r in d['RULES'])

der_lines = '\n'.join('    AddQ "%s", "%s"' % (hx(r[0]), hx('|'.join(r[1:5]))) for r in d['DER'])
dash_lines = '\n'.join('    DS(MBU("%s")) = MBU("%s")' % (hx(k), hx(v)) for k, v in d['DASH'].items())
numw = ' Or '.join('lw = MBU("%s")' % hx(w) for w in d['NUMW'])
# VBA процедур 64 КБ-аас хэтрэхгүйн тулд дүрмийг хэсэглэнэ
_rl = rule_lines.split('\n')
_rc = [_rl[i:i + 90] for i in range(0, len(_rl), 90)]
rule_calls = '\n'.join('    Rules%d' % i for i in range(len(_rc)))
rule_subs = '\n\n'.join('Private Sub Rules%d()\n%s\nEnd Sub' % (i, '\n'.join(c)) for i, c in enumerate(_rc))

contact = []
if pv('priceYear'): contact.append('Жилийн лиценз: ' + pv('priceYear'))
if pv('contactPhone'): contact.append('Утас: ' + pv('contactPhone'))
if pv('contactEmail'): contact.append('Имэйл: ' + pv('contactEmail'))
CONTACT = ' & vbLf & '.join(M(c) for c in contact) if contact else '""'

CORE = r'''Attribute VB_Name = "MongolBichigCore"
' Mongol bichig khorvuulegch - gol logic, litsenz (Word / Excel). gen.py-aar uusgesen, garaar bu zas.
Option Explicit
Option Private Module

Private Declare PtrSafe Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" (ByRef phAlgorithm As LongPtr, ByVal pszAlgId As LongPtr, ByVal pszImplementation As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptImportKeyPair Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByVal hImportKey As LongPtr, ByVal pszBlobType As LongPtr, ByRef phKey As LongPtr, ByRef pbInput As Byte, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptDestroyKey Lib "bcrypt.dll" (ByVal hKey As LongPtr) As Long
Private Declare PtrSafe Function BCryptHash Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByVal pbSecret As LongPtr, ByVal cbSecret As Long, ByRef pbInput As Byte, ByVal cbInput As Long, ByRef pbOutput As Byte, ByVal cbOutput As Long) As Long
Private Declare PtrSafe Function BCryptVerifySignature Lib "bcrypt.dll" (ByVal hKey As LongPtr, ByVal pPaddingInfo As LongPtr, ByRef pbHash As Byte, ByVal cbHash As Long, ByRef pbSignature As Byte, ByVal cbSignature As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr

Private Const TRIAL_DAYS As Long = %TRIAL%
Private Const PUBHEX As String = "%PUBHEX%"
Private Const SRVHEX As String = "%SRVHEX%"
Public Const MB_FONT As String = "%FONT%"
Public Const MB_VERSION As String = "%VERSION%"

Private D As Object, T2 As Object
Private MVSSET As String
Private Gs As Object, LastG As Object, GCnt As Long
Private RC() As String, RK() As String, RV() As String, RN As Long
Private QC() As String, QV() As String, QN As Long, DS As Object
Private LicChecked As Boolean, LicOK As Boolean, LicState As String, LicName As String, LicExp As String, LicLeft As Long, LicDay As Date

Public Function MBU(ByVal hx As String) As String
    Dim p As Variant, s As String, i As Long
    p = Split(hx, " ")
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then s = s & ChrW(CLng("&H" & p(i)))
    Next i
    MBU = s
End Function

Public Function MB_Title() As String
    MB_Title = %TITLE%
End Function

' VBA-iin MsgBox ANSI tul kirill "????" bolno (Windows-iin non-Unicode khel kirill bish bol) - MessageBoxW ashiglana.
' Utga, tovchnuud MsgBox-toi adil (vbYesNo, vbYes, ...).
Public Function MB_Msg(ByVal t As String, Optional ByVal f As Long = 0, Optional ByVal ttl As String = "") As Long
    If Len(ttl) = 0 Then ttl = MB_Title()
    MB_Msg = MessageBoxW(GetActiveWindow(), StrPtr(t), StrPtr(ttl), f)
End Function

Private Function CC(ByVal s As String, ByVal i As Long) As Long
    CC = AscW(Mid$(s, i, 1)) And &HFFFF&
End Function

Private Sub AddW(ByVal k As String, ByVal v As String)
    D(MBU(k)) = MBU(v)
End Sub

Private Sub AddR(ByVal c As String, ByVal k As String, ByVal v As String)
    ReDim Preserve RC(RN): ReDim Preserve RK(RN): ReDim Preserve RV(RN)
    RC(RN) = MBU(c): RK(RN) = k: RV(RN) = MBU(v)
    RN = RN + 1
End Sub

Private Sub AddQ(ByVal c As String, ByVal v As String)
    ReDim Preserve QC(QN): ReDim Preserve QV(QN)
    QC(QN) = MBU(c): QV(QN) = MBU(v)
    QN = QN + 1
End Sub

%RULESUBS%

Private Sub InitDer()
    QN = 0
%DER%
    Set DS = CreateObject("Scripting.Dictionary")
%DASH%
End Sub

Private Sub Init()
    If Not D Is Nothing Then Exit Sub
    Set D = CreateObject("Scripting.Dictionary")
%DICT%
    RN = 0
%RULES%
    InitDer
    MVSSET = MBU("1828 182C 182D 182E 182F 1837 1836 1838 1834 1835")
    Set T2 = CreateObject("Scripting.Dictionary")
    LoadScriptDict "mongol-script.txt", D
    LoadScriptDict "mongol-script-toli.txt", T2
    LoadUser
End Sub

' Tom ugiin san (Wiktionary CC BY-SA + garaar nemsen): suulgasan khavtas\mongol-script.txt, mor bur "kirill<TAB>mongol"
' mongol-script-toli.txt (toli.query.mn, CC BY-NC-SA 3.0): nooots san, D-d oldoogui ugend l
Private Sub LoadScriptDict(ByVal fn As String, ByVal D As Object)
    On Error GoTo done
    Dim f As String, t As String, ln As Variant, p As Long
    f = Environ$("LOCALAPPDATA") & "\Programs\MongolBichig\" & fn
    If Len(Dir$(f)) = 0 Then Exit Sub
    t = ReadUtf8(f)
    For Each ln In Split(Replace(t, vbCr, ""), vbLf)
        p = InStr(1, ln, vbTab, vbBinaryCompare)
        If p > 1 Then D(Left$(ln, p - 1)) = Mid$(ln, p + 1)
    Next ln
done:
End Sub

' Ugiin sang dakhin achaalakh (Documents\mongol_toli.txt-g zassany daraa)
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

Public Function MB_HasCyr(ByVal t As String) As Boolean
    Dim i As Long
    For i = 1 To Len(t)
        If IsCyr(CC(t, i)) Then MB_HasCyr = True: Exit Function
    Next i
End Function

' Khorvuulekh yum baigaa esekh: kirill, esvel khuulj irsen mongol bichig dekh buruu (Ali Gali) useg - Punc zasna
Public Function MB_NeedConv(ByVal t As String) As Boolean
    MB_NeedConv = InStr(1, t, ChrW(&H1889), vbBinaryCompare) > 0 Or InStr(1, t, ChrW(&H1888), vbBinaryCompare) > 0
    If Not MB_NeedConv Then MB_NeedConv = MB_HasCyr(t)
    If Not MB_NeedConv Then MB_NeedConv = (FixYi(t) <> t)
End Function

' conv.js fixYi: egshig + U+1836 + U+1822 + giiguulegch -> U+1836-giin ard FVS1 (degeegui "i": baina, sain, aimag)
Private Function FixYi(ByVal s As String) As String
    Dim p As Long, a As Long, z As Long, yi As String
    yi = ChrW(&H1836) & ChrW(&H1822)
    p = InStr(1, s, yi, vbBinaryCompare)
    Do While p > 0
        If p > 1 And p + 2 <= Len(s) Then
            a = CC(s, p - 1): z = CC(s, p + 2)
            If a >= &H1820 And a <= &H1827 And z >= &H1828 And z <= &H1842 Then s = Left$(s, p) & ChrW(&H180B) & Mid$(s, p + 1)
        End If
        p = InStr(p + 1, s, yi, vbBinaryCompare)
    Loop
    FixYi = s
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
    w = LongAG(w)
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

' Giiguulegchiin dundakh urt aa/ee -> a-g-a / e-g-e (baatar, geed) - conv.js phonetic()-tei adil
Private Function IsConsC(ByVal c As Long) As Boolean
    Select Case c
    Case &H431 To &H434, &H436, &H437, &H43A To &H43D, &H43F To &H442, &H444 To &H449
        IsConsC = True
    End Select
End Function

Private Function LongAG(ByVal w As String) As String
    Dim i As Long, n As Long, o As String, c As Long
    n = Len(w): i = 1
    Do While i <= n
        If i + 3 <= n Then
            c = CC(w, i + 1)
            If IsConsC(CC(w, i)) And (c = &H430 Or c = &H44D) And CC(w, i + 2) = c And IsConsC(CC(w, i + 3)) Then
                o = o & Mid$(w, i, 1) & ChrW(c) & ChrW(&H433) & ChrW(c)
                i = i + 3
                GoTo nxt
            End If
        End If
        o = o & Mid$(w, i, 1)
        i = i + 1
nxt:
    Loop
    LongAG = o
End Function

Private Function IsFvs(ByVal c As Long) As Boolean
    IsFvs = (c >= &H180B And c <= &H180F) Or c = &H202F Or c = 32
End Function

' Mongol bichgiin suuliin useg (FVS, MVS, zaig algasna); 0 = khooson
Private Function LastBare(ByVal s As String) As Long
    Dim i As Long
    For i = Len(s) To 1 Step -1
        If Not IsFvs(CC(s, i)) Then LastBare = CC(s, i): Exit Function
    Next i
End Function

' Egshig zokhitsol: mongol bichgees (a o u - khoit, e o u (urd)), zovkhon i bol kirillees
Private Function SBack(ByVal s As String, ByVal cyr As String) As Boolean
    Dim i As Long, c As Long
    For i = 1 To Len(s)
        c = CC(s, i)
        If c = &H1820 Or c = &H1823 Or c = &H1824 Then SBack = True: Exit Function
    Next i
    For i = 1 To Len(s)
        c = CC(s, i)
        If c = &H1821 Or c = &H1825 Or c = &H1826 Then SBack = False: Exit Function
    Next i
    SBack = IsBack(cyr)
End Function

' "-kh" khelbereer togssog (q + u/ue, FVS-tei baij bolno): q-iin bairlal (1-ees), ugui bol 0
Private Function HuEnd(ByVal v As String) As Long
    Dim n As Long, c As Long
    n = Len(v)
    If n > 0 Then
        c = CC(v, n)
        If c >= &H180B And c <= &H180D Then n = n - 1
    End If
    If n < 2 Then Exit Function
    c = CC(v, n)
    If c <> &H1824 And c <> &H1826 Then Exit Function
    n = n - 1
    c = CC(v, n)
    If c >= &H180B And c <= &H180D Then n = n - 1
    If n < 1 Then Exit Function
    If CC(v, n) = &H182C Then HuEnd = n
End Function

' Ner ugiin undes: yag ter, +zoolnii temdeg, +nokhtsliin ekhnii egshig, geegdsen egshig (kherg -> khereg)
Private Function NounStems(ByVal st As String, ByVal s As String) As Collection
    Dim c As New Collection, n As Long, v As Variant, f As Long, nS As Boolean
    If s = MBU("0439 043D") Then ' zuin -> zui
        c.Add st & ChrW(&H439)
        Set NounStems = c
        Exit Function
    End If
    ' -nd, -naas/-nees, -ny... (dald n; "nar" bish). moront: "moron"+d ni "mor"+ond-oos turuulne
    nS = (CC(s, 1) = &H43D) And s <> MBU("043D 0430 0440")
    If nS Then c.Add st & ChrW(&H43D)
    If Left$(s, 2) = MBU("0438 0439") And IsBack(st) Then ' khuviin -> khuv' (khuv bish)
        c.Add st & ChrW(&H44C)
        c.Add st
    Else
        c.Add st
        c.Add st & ChrW(&H44C)
    End If
    f = CC(s, 1)
    If f = &H443 Or f = &H4AF Then ' baiguullaguud -> baiguullaga
        If IsBack(st) Then v = Array(&H430, &H43E) Else v = Array(&H44D, &H4E9)
        c.Add st & ChrW(v(0))
        c.Add st & ChrW(v(1))
    End If
    Select Case f
    Case &H430, &H44D, &H43E, &H4E9, &H443, &H4AF, &H438
        c.Add st & ChrW(f)
    End Select
    n = Len(st)
    If n >= 3 Then
        If IsConsC(CC(st, n)) And IsConsC(CC(st, n - 1)) Then
            If IsBack(st) Then v = Array(&H430, &H43E, &H443, &H438) Else v = Array(&H44D, &H4E9, &H4AF, &H438)
            For f = 0 To 3
                c.Add Left$(st, n - 1) & ChrW(v(f)) & Right$(st, 1)
            Next f
        End If
    End If
    ' zakhialgyg -> zakhialga, mongiig -> mongo: -yg/-iin omno g-iin ard egshig geegdsen
    f = CC(s, 1)
    If (f = &H44B Or f = &H438) And n >= 1 Then
        If CC(st, n) = &H433 Then
            If IsBack(st) Then v = Array(&H430, &H43E) Else v = Array(&H44D, &H4E9)
            c.Add st & ChrW(v(0))
            c.Add st & ChrW(v(1))
        End If
    End If
    ' bairand -> bair: n-tei nokhtsliin omnokh kholbokh egshig
    If nS And n >= 3 Then
        Select Case CC(st, n)
        Case &H430, &H44D, &H43E, &H4E9
            c.Add Left$(st, n - 1)
        End Select
    End If
    Set NounStems = c
End Function

Private Function Sfx(ByVal stem As String, ByVal kind As String, ByVal back As Boolean) As String
    Dim L As Long, vow As Boolean, uu As String, aa As String
    L = LastBare(stem)
    vow = (L >= &H1820 And L <= &H1826)
    If back Then uu = ChrW(&H1824): aa = ChrW(&H1820) Else uu = ChrW(&H1826): aa = ChrW(&H1821)
    Select Case kind
    Case "gen"
        If vow Then
            Sfx = MBU("1836 1822 1828")
        ElseIf L = &H1828 Then
            Sfx = uu
        Else
            Sfx = uu & ChrW(&H1828)
        End If
    Case "acc"
        If vow Then Sfx = MBU("1836 1822") Else Sfx = ChrW(&H1822)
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
        If vow Then Sfx = ChrW(&H1828) & uu & ChrW(&H182D) & uu & ChrW(&H1833) Else Sfx = uu & ChrW(&H1833)
    Case "drf"
        Select Case L
        Case &H182D, &H182A, &H1830, &H1833, &H1837, &H1832, &H182C
            Sfx = ChrW(&H1832) & aa & ChrW(&H182D) & aa & ChrW(&H1828)
        Case Else
            Sfx = ChrW(&H1833) & aa & ChrW(&H182D) & aa & ChrW(&H1828)
        End Select
    Case "nar"
        Sfx = ChrW(&H1828) & aa & ChrW(&H1837)
    Case "rfl"
        If vow Then Sfx = ChrW(&H182A) & aa & ChrW(&H1828) Else Sfx = ChrW(&H1822) & ChrW(&H1836) & aa & ChrW(&H1828)
    End Select
End Function

' conv.js addSuf: "n:" = dald n (khugatsaa -> ...n u), "+" = daraalsan nokhtsol, neg = ugui
Private Function AddSuf(ByVal m As String, ByVal kind As String, ByVal back As Boolean) As String
    Dim k As Variant, L As Long, n As Long, z As String, c As Long
    If Left$(kind, 2) = "n:" Then
        kind = Mid$(kind, 3)
        L = LastBare(m)
        If L >= &H1820 And L <= &H1826 Then
            n = Len(m)
            z = ""
            If CC(m, n) = &H1820 Or CC(m, n) = &H1821 Then z = Right$(m, 1): n = n - 1
            Do While n > 0
                c = CC(m, n)
                If c < &H180B Or c > &H180F Then Exit Do
                n = n - 1
            Loop
            m = Left$(m, n) & z & ChrW(&H1828)
        End If
    End If
    For Each k In Split(kind, "+")
        If k = "neg" Then
            m = m & MBU("0020 1826 182D 1821 1822")
            back = False
        Else
            m = m & ChrW(&H202F) & Sfx(m, CStr(k), back)
        End If
    Next k
    AddSuf = m
End Function

' conv.js verbStem: "-kh" khelber tolind (esvel uusmel) baival undes; b = khoit egshig, vw = egshgeer togssog
Private Function VerbStem(ByVal st As String, ByVal D As Object, ByVal dep As Long, ByRef stem As String, ByRef b As Boolean, ByRef vw As Boolean) As Boolean
    Dim sv As String, n As Long, c As New Collection, e As Variant, w As Variant, v As String, k As Long, L As Long
    sv = st
    If Len(st) > 0 Then
        If CC(st, Len(st)) = &H44C Then sv = Left$(st, Len(st) - 1)
    End If
    n = Len(sv)
    c.Add sv & ChrW(&H445)
    For Each e In Array(&H430, &H44D, &H43E, &H4E9, &H438)
        c.Add sv & ChrW(e) & ChrW(&H445)
    Next e
    If n >= 4 Then
        If IsConsC(CC(sv, n)) And IsConsC(CC(sv, n - 2)) Then
            Select Case CC(sv, n - 1)
            Case &H430, &H44D, &H43E, &H4E9, &H443, &H4AF, &H438
                For Each e In Array(&H430, &H44D, &H43E, &H4E9)
                    c.Add Left$(sv, n - 2) & Right$(sv, 1) & ChrW(e) & ChrW(&H445)
                Next e
            End Select
        End If
    End If
    For Each w In c
        v = ""
        If D.Exists(w) Then v = D(w)
        If Len(v) = 0 And dep < 2 Then v = Derive(CStr(w), D, dep + 1)
        If Len(v) > 0 Then
            k = HuEnd(v)
            If k > 0 Then
                stem = Left$(v, k - 1)
                b = SBack(stem, st)
                L = LastBare(stem)
                vw = (L >= &H1820 And L <= &H1826)
                VerbStem = True
                Exit Function
            End If
        End If
    Next w
End Function

Private Function Pick(ByVal stem As String, ByVal r As String, ByVal b As Boolean, ByVal vw As Boolean) As String
    Dim i As Long
    If Not b Then i = 2
    If Not vw Then i = i + 1
    Pick = stem & Replace(Split(r, "|")(i), "_", ChrW(&H202F))
End Function

' conv.js derive: uil ugnees uussen ug (khyana-lt, burtg-uulekh, batla-gdakh)
Private Function Derive(ByVal lw As String, ByVal D As Object, ByVal dep As Long) As String
    Dim i As Long, q As String, stem As String, b As Boolean, vw As Boolean
    For i = 0 To QN - 1
        q = QC(i)
        If Len(lw) >= Len(q) + 3 Then
            If Right$(lw, Len(q)) = q Then
                If VerbStem(Left$(lw, Len(lw) - Len(q)), D, dep, stem, b, vw) Then Derive = Pick(stem, QV(i), b, vw): Exit Function
            End If
        End If
    Next i
End Function

' conv.js word()-tei yag adil: tol -> nokhtsol (urt n ekhend; ner: undes tolind, uil: "-kh" khelber tolind) -> duudlaga
Private Function ConvWord(ByVal w As String) As String
    Dim lw As String
    lw = LowerC(w)
    ConvWord = LookW(lw, D)
    If Len(ConvWord) = 0 Then ConvWord = LookW(lw, T2)
    If Len(ConvWord) = 0 Then
        ConvWord = Phon(lw)
        If Not Gs Is Nothing Then Gs(lw) = Gs(lw) + 1: GCnt = GCnt + 1
    End If
    ConvWord = FixYi(ConvWord)
End Function

' ---------------------------------------------------------------- "Shalgakh ugs": durmeer taamaglasan ugs
' MB_GuessBegin -> MongolConvert... -> MB_GuessEnd; MB_Review tsonkh (MongolSpell.exe /review) zasvaryg
' Documents\mongol_toli.txt-d khadgalna, daraa ni ugiin sang dakhin achaalna.
Public Sub MB_GuessBegin()
    Set Gs = CreateObject("Scripting.Dictionary")
    GCnt = 0
End Sub

Public Sub MB_GuessEnd()
    Set LastG = Gs
    Set Gs = Nothing
End Sub

' Kirill tekst oldoogui: omnokh jagsaaltyg uldeene
Public Sub MB_GuessDrop()
    Set Gs = Nothing
End Sub

' Odoog khurtel taamaglasan niit too (khesegt taamag baisan esekhiig ilruulne)
Public Function MB_GuessTotal() As Long
    MB_GuessTotal = GCnt
End Function

' Shalgaj duusaagui taamaglasan ugiin too
Public Function MB_GuessCount() As Long
    If Not LastG Is Nothing Then MB_GuessCount = LastG.Count
End Function

Public Function MB_ReviewAuto() As Boolean
    MB_ReviewAuto = (Len(Dir$(Environ$("APPDATA") & "\MongolBichig\review-off.txt")) = 0)
End Function

' True = ug khadgalsan (duudagch barimtaa dakhin khorvuulne)
Public Function MB_Review() As Boolean
    Dim exe As String, fin As String, s As String, k As Variant, rc As Long, rest As Object
    If MB_GuessCount() = 0 Then Exit Function
    exe = SpellExe()
    If Len(Dir$(exe)) = 0 Then MB_Msg %S_NOSPELL%, vbExclamation, MB_Title(): Exit Function
    On Error GoTo fail
    For Each k In LastG.Keys
        s = s & k & vbTab & Phon(CStr(k)) & vbTab & LastG(k) & vbLf
    Next k
    fin = Environ$("TEMP") & "\mb-review-in.txt"
    WriteUtf8 fin, s
    rc = CreateObject("WScript.Shell").Run(Chr$(34) & exe & Chr$(34) & " /review " & Chr$(34) & fin & Chr$(34), 1, True)
    On Error Resume Next
    Kill fin
    On Error GoTo fail
    If rc <> 0 Then Exit Function
    MongolToliShinechlekh
    Set rest = CreateObject("Scripting.Dictionary")
    For Each k In LastG.Keys
        If Len(LookW(CStr(k), D)) = 0 Then rest(k) = LastG(k)
    Next k
    Set LastG = rest
    MB_Review = True
    Exit Function
fail:
    MB_Msg Err.Description, vbExclamation, MB_Title()
End Function

' conv.js lookup(): oldokhgui bol ""
Private Function LookW(ByVal lw As String, ByVal D As Object) As String
    Dim i As Long, s As String, st As String, c As Variant, v As String
    Dim stem As String, b As Boolean, vw As Boolean, z As Long, z2 As Long, f As Long, ok As Boolean
    If D.Exists(lw) Then LookW = D(lw): Exit Function
    LookW = Derive(lw, D, 1)
    If Len(LookW) > 0 Then Exit Function
    For i = 0 To RN - 1
        s = RC(i)
        If Len(lw) > Len(s) Then
            If Right$(lw, Len(s)) = s Then
                st = Left$(lw, Len(lw) - Len(s))
                z = CC(st, Len(st)): z2 = ChAt(st, Len(st) - 1): f = CC(s, 1)
                If RK(i) <> "v" Then
                    ok = (Len(st) >= 2)
                    ' uurgees: uur+gees bish
                    If ok And f = &H433 And Len(s) > 1 Then
                        If CC(s, 2) <> &H4AF And Not IsV(z) And z <> &H43D And z <> &H439 Then ok = False
                    End If
                    If ok Then
                        For Each c In NounStems(st, s)
                            v = ""
                            If D.Exists(c) Then v = D(c)
                            If Len(v) = 0 Then v = Derive(CStr(c), D, 1)
                            If Len(v) > 0 Then
                                LookW = AddSuf(v, RK(i), SBack(v, c))
                                Exit Function
                            End If
                        Next c
                    End If
                Else
                    ok = True
                    ' khuleen: khule+en bish, khulee+n; -n/-v zovkhon urt egshgiin ard
                    If z = f And (f = &H430 Or f = &H44D Or f = &H43E Or f = &H4E9) Then ok = False
                    If Len(s) = 1 And (f = &H43D Or f = &H432) Then
                        If z <> z2 Or Not IsV(z) Then ok = False
                    End If
                    If ok Then
                        If VerbStem(st, D, 0, stem, b, vw) Then LookW = Pick(stem, RV(i), b, vw): Exit Function
                    End If
                End If
            End If
        End If
    Next i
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
    Case &H1889: Punc = ChrW(&H182D)
    Case &H1888: Punc = ChrW(&H182C)
    Case Else: Punc = ChrW(c)
    End Select
End Function

Private Function ChAt(ByVal t As String, ByVal i As Long) As Long
    If i >= 1 And i <= Len(t) Then ChAt = CC(t, i)
End Function

Private Function IsDig(ByVal c As Long) As Boolean
    IsDig = (c >= 48 And c <= 57)
End Function

' conv.js convert(): 01-nii, BNShK-yn (zuraasny daraakh zalgavar); 8 dugaar, 8.4 dekh (narin zai)
Private Sub PutWord(ByRef o As String, ByVal t As String, ByVal p As Long, ByVal wd As String)
    Dim lw As String, c1 As Long, c2 As Long
    lw = LowerC(wd)
    c1 = ChAt(t, p - 1): c2 = ChAt(t, p - 2)
    If c1 = 45 And c2 > 32 And c2 <> &HA0 And c2 <> &H202F And DS.Exists(lw) Then
        o = o & ChrW(&H202F) & DS(lw)
        Exit Sub
    End If
    If (c1 = 32 Or c1 = &HA0) And IsDig(c2) Then
        If %NUMW% Then o = Left$(o, Len(o) - 1) & ChrW(&H202F)
    End If
    o = o & ConvWord(wd)
End Sub

' conv.js numDot(): 8.4, moriin ekhnii "1.", neriin ekhnii useg "B." -> neg tseg (oguulber togsgokhgui)
Private Function NumDot(ByVal t As String, ByVal i As Long) As Boolean
    Dim p As Long, c As Long, nx As Long, lo As Long
    p = ChAt(t, i - 1): nx = ChAt(t, i + 1)
    If IsDig(p) Then
        If IsDig(nx) Or IsCyr(nx) Then NumDot = True: Exit Function
        lo = i - 24: If lo < 1 Then lo = 1
        p = i - 1
        Do While p >= lo
            If Not IsDig(CC(t, p)) And CC(t, p) <> 46 Then Exit Do
            p = p - 1
        Loop
        Do While p >= lo
            If CC(t, p) <> 32 And CC(t, p) <> &HA0 Then Exit Do
            p = p - 1
        Loop
        If p < lo Then NumDot = True: Exit Function
        c = CC(t, p)
        NumDot = (c = 7 Or (c >= 9 And c <= 13))
    ElseIf (p >= &H410 And p <= &H42F) Or p = &H401 Or p = &H4E8 Or p = &H4AE Then
        NumDot = Not IsCyr(ChAt(t, i - 2))
    End If
End Function

' Tekst khorvuulekh (litsenz shalgakhgui - duudagch n MB_CanUse-g shalgana)
Public Function MongolConvert(ByVal t As String) As String
    Dim i As Long, c As Long, o As String, wd As String
    Init
    For i = 1 To Len(t)
        c = CC(t, i)
        If IsCyr(c) Then
            wd = wd & ChrW(c)
        Else
            If Len(wd) > 0 Then PutWord o, t, i - Len(wd), wd: wd = ""
            If c = 46 And NumDot(t, i) Then o = o & ChrW(&H1802) Else o = o & Punc(c)
        End If
    Next i
    If Len(wd) > 0 Then PutWord o, t, i - Len(wd), wd
    MongolConvert = FixYi(o)
End Function

' ---------------------------------------------------------------- Litsenz
Private Function HexBytes(ByVal h As String) As Byte()
    Dim b() As Byte, i As Long
    ReDim b(Len(h) \ 2 - 1)
    For i = 0 To UBound(b)
        b(i) = CByte("&H" & Mid$(h, i * 2 + 1, 2))
    Next i
    HexBytes = b
End Function

Private Function B64U(ByVal s As String) As Byte()
    Dim el As Object
    s = Replace(Replace(s, "-", "+"), "_", "/")
    Do While Len(s) Mod 4 <> 0: s = s & "=": Loop
    Set el = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    el.DataType = "bin.base64"
    el.Text = s
    B64U = el.nodeTypedValue
End Function

Private Function Utf8(b() As Byte) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.Write b
    st.Position = 0: st.Type = 2: st.Charset = "utf-8"
    Utf8 = st.ReadText
    st.Close
End Function

Private Function CleanKey(ByVal k As String) As String
    Dim i As Long, c As String, o As String
    For i = 1 To Len(k)
        c = Mid$(k, i, 1)
        If c Like "[A-Za-z0-9._-]" Then o = o & c
    Next i
    CleanKey = o
End Function

' Litsenz, turshiltyn ognoo: APPDATA\MongolBichig\license.txt ("ner=utga" moruud).
' (Click-to-Run Office SaveSetting-iig virtual registryd khadgaldag tul fail ashiglana.)
Private Function CfgPath() As String
    CfgPath = Environ$("APPDATA") & "\MongolBichig\license.txt"
End Function

Private Function CfgGet(ByVal k As String) As String
    Dim f As Integer, ln As String, p As Long
    On Error GoTo done
    If Len(Dir$(CfgPath())) = 0 Then Exit Function
    f = FreeFile
    Open CfgPath() For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        p = InStr(ln, "=")
        If p > 1 Then
            If Left$(ln, p - 1) = k Then CfgGet = Trim$(Mid$(ln, p + 1))
        End If
    Loop
done:
    If f <> 0 Then Close #f
End Function

Private Sub CfgSet(ByVal k As String, ByVal v As String)
    Dim f As Integer, ln As String, keep As String, dirp As String
    On Error GoTo done
    dirp = Environ$("APPDATA") & "\MongolBichig"
    If Len(Dir$(dirp, vbDirectory)) = 0 Then MkDir dirp
    If Len(Dir$(CfgPath())) > 0 Then
        f = FreeFile
        Open CfgPath() For Input As #f
        Do While Not EOF(f)
            Line Input #f, ln
            If Len(ln) > 0 And Left$(ln, Len(k) + 1) <> k & "=" Then keep = keep & ln & vbCrLf
        Loop
        Close #f
    End If
    f = FreeFile
    Open CfgPath() For Output As #f
    Print #f, keep;
    If Len(v) > 0 Then Print #f, k & "=" & v
    Close #f
    Exit Sub
done:
    If f <> 0 Then Close #f
End Sub

Private Function YmdToDate(ByVal s As String) As Date
    YmdToDate = DateSerial(CLng(Left$(s, 4)), CLng(Mid$(s, 6, 2)), CLng(Mid$(s, 9, 2)))
End Function

Private Function EcdsaOk(pay() As Byte, sig() As Byte, ByVal pubHex As String) As Boolean
    Dim hA As LongPtr, hH As LongPtr, hK As LongPtr, blob() As Byte, hash(31) As Byte
    blob = HexBytes(pubHex)
    If BCryptOpenAlgorithmProvider(hH, StrPtr("SHA256"), 0, 0) <> 0 Then GoTo done
    If BCryptHash(hH, 0, 0, pay(0), UBound(pay) + 1, hash(0), 32) <> 0 Then GoTo done
    If BCryptOpenAlgorithmProvider(hA, StrPtr("ECDSA_P256"), 0, 0) <> 0 Then GoTo done
    If BCryptImportKeyPair(hA, 0, StrPtr("ECCPUBLICBLOB"), hK, blob(0), UBound(blob) + 1, 0) <> 0 Then GoTo done
    EcdsaOk = (BCryptVerifySignature(hK, 0, hash(0), 32, sig(0), 64, 0) = 0)
done:
    If hK <> 0 Then BCryptDestroyKey hK
    If hA <> 0 Then BCryptCloseAlgorithmProvider hA, 0
    If hH <> 0 Then BCryptCloseAlgorithmProvider hH, 0
End Function

' Komp'yuteriin kod: SHA256("MBDEV|" & sistemiin diskiin serial & "|" & COMPUTERNAME)-iin ekhnii 8 bait, hex.
' MongolSpell.exe (License.cs DeviceId)-tai yag ijil baikh yostoi - online tulkhuur ene kodod olgogdono.
Public Function MB_DeviceId() As String
    Dim ser As Double, drv As String, pc As String, s As String, i As Long, c As String
    Dim b() As Byte, h(31) As Byte, hA As LongPtr, o As String
    drv = Environ$("SystemDrive")
    If Len(drv) = 0 Then drv = "C:"
    On Error Resume Next
    ser = CreateObject("Scripting.FileSystemObject").GetDrive(drv).SerialNumber
    On Error GoTo 0
    If ser < 0 Then ser = ser + 4294967296#
    pc = UCase$(Environ$("COMPUTERNAME"))
    For i = 1 To Len(pc)
        c = Mid$(pc, i, 1)
        If c Like "[A-Z0-9_-]" Then s = s & c
    Next i
    b = StrConv("MBDEV|" & Format$(ser, "0") & "|" & s, vbFromUnicode)
    If BCryptOpenAlgorithmProvider(hA, StrPtr("SHA256"), 0, 0) <> 0 Then Exit Function
    If BCryptHash(hA, 0, 0, b(0), UBound(b) + 1, h(0), 32) = 0 Then
        For i = 0 To 7
            o = o & Right$("0" & Hex$(h(i)), 2)
        Next i
    End If
    BCryptCloseAlgorithmProvider hA, 0
    MB_DeviceId = o
End Function

' Garyn useg, khelberiig shalgana (khugatsaag bish).
' MB1 (offline): nm = ner, vu = "". MB2 (Gmail-aar online): nm = email, vu = internetgui ajillakh suuliin odor;
' MB2 ene komp'yuteriin kodod olgogdson baikh yostoi.
Private Function VerifyKey(ByVal key As String, ByRef nm As String, ByRef ex As String, ByRef vu As String) As Boolean
    Dim parts() As String, pay() As Byte, sig() As Byte, f() As String
    On Error GoTo fail
    vu = ""
    key = CleanKey(key)
    parts = Split(key, ".")
    If UBound(parts) <> 1 Then Exit Function
    If Len(parts(0)) < 8 Or Len(parts(1)) < 80 Then Exit Function
    pay = B64U(parts(0))
    sig = B64U(parts(1))
    If UBound(sig) <> 63 Then Exit Function
    f = Split(Utf8(pay), "|")
    If f(0) = "MB1" And UBound(f) = 3 Then
        If Not (f(3) Like "####-##-##") Then Exit Function
        If Not EcdsaOk(pay, sig, PUBHEX) Then Exit Function
        nm = f(2): ex = f(3)
    ElseIf f(0) = "MB2" And UBound(f) = 4 Then
        If Not (f(2) Like "####-##-##") Or Not (f(4) Like "####-##-##") Then Exit Function
        If f(3) <> MB_DeviceId() Then Exit Function
        If Not EcdsaOk(pay, sig, SRVHEX) Then Exit Function
        nm = f(1): ex = f(2): vu = f(4)
    Else
        Exit Function
    End If
    VerifyKey = True
fail:
End Function

Public Sub MB_Refresh()
    Dim k As String, nm As String, ex As String, vu As String, st As String
    LicChecked = True: LicDay = Date: LicOK = False: LicState = "": LicName = "": LicExp = "": LicLeft = 0
    k = CfgGet("Key")
    If Len(k) > 0 Then
        If VerifyKey(k, nm, ex, vu) Then
            LicName = nm: LicExp = ex
            LicLeft = YmdToDate(ex) - Date
            If LicLeft < 0 Then
                LicState = "expired"
            ElseIf Len(vu) > 0 And vu < Format$(Date, "yyyy\-mm\-dd") Then
                LicState = "stale"
            Else
                LicOK = True: LicState = "licensed"
                Exit Sub
            End If
        End If
    End If
    st = CfgGet("TrialStart")
    If Not (st Like "####-##-##") Then
        st = Format$(Date, "yyyy\-mm\-dd")
        CfgSet "TrialStart", st
    End If
    If Len(LicState) > 0 Then Exit Sub
    LicLeft = TRIAL_DAYS - (Date - YmdToDate(st))
    If LicLeft > 0 Then LicOK = True: LicState = "trial" Else LicState = "trial-over"
End Sub

' Ashiglaj bolokh esekh. Ugui bol (ard tald shinechlegdsen baij magadgui) dakhin shalgana; odor bur dakhin unshina.
Public Function MB_CanUse() As Boolean
    If Not LicChecked Or Not LicOK Or LicDay <> Date Then MB_Refresh
    MB_CanUse = LicOK
End Function

' Odort neg udaa ard tald (nuutsaar, khuleekhgui): MongolSpell.exe /daily - online (MB2) tulkhuuriig shinechilne,
' shine khuvilbar baival tataad Word, Excel khaagdakhad suulgana. Internetgui bol daraagiin udaa dakhin oroldono
' (/daily amjilttai bol "Daily=" ognoog bichne).
Public Sub MB_AutoRefresh()
    Dim exe As String, lv As String
    On Error GoTo done
    lv = CfgGet("LastVer")
    If lv <> MB_VERSION Then
        CfgSet "LastVer", MB_VERSION
        If Len(lv) > 0 Then Application.StatusBar = %S_UPDATED% & " " & MB_VERSION
    End If
    If CfgGet("Daily") = Format$(Date, "yyyy\-mm\-dd") Then Exit Sub
    exe = Environ$("LOCALAPPDATA") & "\Programs\MongolBichig\MongolSpell.exe"
    If Len(Dir$(exe)) = 0 Then Exit Sub
    Shell Chr$(34) & exe & Chr$(34) & " /daily", vbHide
done:
End Sub

Public Function MB_StatusText() As String
    MB_Refresh
    Select Case LicState
    Case "licensed"
        MB_StatusText = %S_LIC% & " " & LicName & vbLf & LicExp & " " & %S_UNTIL% & " (" & LicLeft & " " & %S_DAYS% & ")"
    Case "trial"
        MB_StatusText = %S_TRIAL% & " " & LicLeft & " " & %S_DAYS%
    Case "expired"
        MB_StatusText = LicName & ": " & %S_EXPIRED% & " " & LicExp
    Case "stale"
        MB_StatusText = LicName & ": " & %S_STALE%
    Case Else
        MB_StatusText = %S_TRIALOVER%
    End Select
End Function

Private Function ClipText() As String
    Dim h As LongPtr, p As LongPtr, n As Long, s As String
    If OpenClipboard(0) = 0 Then Exit Function
    h = GetClipboardData(13)
    If h <> 0 Then
        p = GlobalLock(h)
        If p <> 0 Then
            n = lstrlenW(p)
            If n > 0 And n < 4000 Then
                s = String$(n, vbNullChar)
                CopyMemory StrPtr(s), p, n * 2
            End If
            GlobalUnlock h
        End If
    End If
    CloseClipboard
    ClipText = s
End Function

Private Function Contact() As String
    Contact = %CONTACT%
End Function

Public Sub MB_ShowLocked()
    Dim c As String
    c = Contact()
    If Len(c) > 0 Then c = vbLf & vbLf & c
    MB_Msg MB_StatusText() & vbLf & vbLf & %S_HOWTO% & c, vbExclamation, MB_Title()
End Sub

' "Litsenz" tovch: sanakh oid (clipboard) tulkhuur baival idevkhjuulne, ugui bol MongolSpell.exe /license
' tsonkh (Gmail-aar idevkhjuulekh, shinechlekh, offline tulkhuur); exe baikhgui bol tuluv kharuulna
Public Sub MB_LicenseDialog()
    Dim k As String, nm As String, ex As String, vu As String, c As String, exe As String
    k = CleanKey(ClipText())
    If Len(k) > 90 And InStr(k, ".") > 1 And k <> CfgGet("Key") Then
        If VerifyKey(k, nm, ex, vu) Then
            If YmdToDate(ex) < Date Then
                MB_Msg %S_KEYOLD% & " " & ex, vbExclamation, MB_Title()
                Exit Sub
            End If
            If MB_Msg(%S_FOUND% & vbLf & vbLf & nm & vbLf & ex & " " & %S_UNTIL% & vbLf & vbLf & %S_ACTIVATE%, vbYesNo + vbQuestion, MB_Title()) = vbYes Then
                CfgSet "Key", k
                MB_Refresh
                MB_Msg %S_DONE% & vbLf & vbLf & MB_StatusText(), vbInformation, MB_Title()
            End If
            Exit Sub
        Else
            MB_Msg %S_BADKEY%, vbExclamation, MB_Title()
            Exit Sub
        End If
    End If
    exe = Environ$("LOCALAPPDATA") & "\Programs\MongolBichig\MongolSpell.exe"
    If Len(Dir$(exe)) > 0 Then
        On Error Resume Next
        CreateObject("WScript.Shell").Run Chr$(34) & exe & Chr$(34) & " /license", 1, True
        On Error GoTo 0
        MB_Refresh
        Application.StatusBar = Replace(MB_StatusText(), vbLf, " ")
        Exit Sub
    End If
    c = Contact()
    If Len(c) > 0 Then c = vbLf & vbLf & c
    MB_Msg MB_StatusText() & vbLf & vbLf & %S_HOWTO% & c & vbLf & vbLf & "v" & MB_VERSION, vbInformation, MB_Title()
End Sub

Public Sub MB_RemoveLicense()
    On Error Resume Next
    CfgSet "Key", ""
    MB_Refresh
End Sub

' ---------------------------------------------------------------- Zuv bichig
' MongolSpell.exe (suulgagch LOCALAPPDATA\Programs\MongolBichig-d khiine) tsonkhoor aldaatai ugsiig
' kharuulj, songoson zasvaryg "buruu<TAB>zuv" moroor butsaana.
Private Function SpellExe() As String
    SpellExe = Environ$("LOCALAPPDATA") & "\Programs\MongolBichig\MongolSpell.exe"
End Function

Public Sub WriteUtf8(ByVal p As String, ByVal s As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText s
    st.SaveToFile p, 2
    st.Close
End Sub

Public Function ReadUtf8(ByVal p As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile p
    ReadUtf8 = st.ReadText
    st.Close
End Function

' Butsaakh: zasvaryn too (0 = zasvargui), -1 = bolison / aldaa.
' Mor: "buruu<TAB>zuv[<TAB>1]" - 1 = avtomat zasvart nemekh (learn)
Public Function MB_Spell(ByVal txt As String, bad() As String, good() As String, learn() As Boolean) As Long
    Dim exe As String, fin As String, fout As String, rc As Long, s As String, ln() As String, i As Long, n As Long, f() As String
    MB_Spell = -1
    exe = SpellExe()
    If Len(Dir$(exe)) = 0 Then MB_Msg %S_NOSPELL%, vbExclamation, MB_Title(): Exit Function
    fin = Environ$("TEMP") & "\mb-spell-in.txt"
    fout = Environ$("TEMP") & "\mb-spell-out.txt"
    On Error Resume Next
    Kill fout
    On Error GoTo fail
    WriteUtf8 fin, txt
    rc = CreateObject("WScript.Shell").Run(Chr$(34) & exe & Chr$(34) & " " & Chr$(34) & fin & Chr$(34) & " " & Chr$(34) & fout & Chr$(34), 1, True)
    On Error Resume Next
    Kill fin
    On Error GoTo fail
    If rc <> 0 Then Exit Function
    If Len(Dir$(fout)) = 0 Then Exit Function
    s = ReadUtf8(fout)
    Kill fout
    MB_Spell = 0
    ln = Split(Replace(s, vbCr, ""), vbLf)
    If UBound(ln) < 0 Then Exit Function
    ReDim bad(0 To UBound(ln)): ReDim good(0 To UBound(ln)): ReDim learn(0 To UBound(ln))
    For i = 0 To UBound(ln)
        f = Split(ln(i), vbTab)
        If UBound(f) >= 1 Then
            If Len(f(0)) > 0 And Len(f(1)) > 0 Then
                bad(n) = f(0): good(n) = f(1)
                If UBound(f) >= 2 Then learn(n) = (f(2) = "1")
                n = n + 1
            End If
        End If
    Next i
    MB_Spell = n
    Exit Function
fail:
    MB_Msg Err.Description, vbExclamation, MB_Title()
    MB_Spell = -1
End Function

' ---------------------------------------------------------------- Avtomat zasvar (Office AutoCorrect)
' Bichikh yavtsad (zai, tseg darakhad) Word/Excel ooroo zasna. Office AutoCorrect jagsaalt khelnees khamaarna:
' Word ni bichij bui tekstiin khelnii (mn-MN = 1104) jagsaaltyg, Excel ni zasvaryn khelnii jagsaaltyg ashiglana,
' tiimees Word-d tur barimtaar mongol jagsaaltyg idevkhjuulj nemne; Excel-d ReplacementList-iig neg dor solino (khurdan).
' Bidnii nemsen khosuudyg APPDATA\MongolBichig\autocorrect-word.txt / -excel.txt-d temdeglej, "Ugui" tovchoor khasna.
Private Function IsWordApp() As Boolean
    IsWordApp = (InStr(1, Application.Name, "Word", vbTextCompare) > 0)
End Function

Private Function ACLogPath() As String
    ACLogPath = Environ$("APPDATA") & "\MongolBichig\autocorrect-" & IIf(IsWordApp(), "word", "excel") & ".txt"
End Function

Private Function ACListPath() As String
    ACListPath = Environ$("LOCALAPPDATA") & "\Programs\MongolBichig\autocorrect.txt"
End Function

Private Function ReadLines(ByVal p As String) As String()
    Dim s As String
    If Len(Dir$(p)) > 0 Then s = ReadUtf8(p)
    ReadLines = Split(Replace(s, vbCr, ""), vbLf)
End Function

' "muu<TAB>zuv" moruudyg Dictionary bolgono (tom jijig useg yalgana)
Private Function PairDict(ln() As String) As Object
    Dim d As Object, i As Long, p As Long
    Set d = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(ln)
        p = InStr(ln(i), vbTab)
        If p > 1 Then d(Left$(ln(i), p - 1)) = Mid$(ln(i), p + 1)
    Next i
    Set PairDict = d
End Function

Private Sub ACLogWrite(ByVal d As Object)
    Dim k As Variant, s As String, dirp As String
    On Error Resume Next
    dirp = Environ$("APPDATA") & "\MongolBichig"
    If Len(Dir$(dirp, vbDirectory)) = 0 Then MkDir dirp
    If d.Count = 0 Then
        If Len(Dir$(ACLogPath())) > 0 Then Kill ACLogPath()
        Exit Sub
    End If
    For Each k In d.Keys
        s = s & k & vbTab & d(k) & vbCrLf
    Next k
    WriteUtf8 ACLogPath(), s
End Sub

' Word: tur (kharagdakhgui) barimtand mongol khelt khesgiig songoj AutoCorrect.Entries-iig mongol jagsaalt bolgono
Private Function ACWordBegin(prev As Object) As Object
    Dim t As Object, app As Object
    On Error Resume Next
    Set app = Application
    Set prev = Nothing
    If app.Documents.Count > 0 Then Set prev = app.ActiveDocument
    app.ScreenUpdating = False
    Set t = app.Documents.Add(Visible:=False)
    t.Range.Text = " "
    t.Range.LanguageID = 1104
    t.Range.Select
    Set ACWordBegin = t
End Function

Private Sub ACWordEnd(ByVal t As Object, ByVal prev As Object)
    Dim app As Object
    On Error Resume Next
    Set app = Application
    ' Word mongol jagsaaltyg zovkhon khaakhad khadgaldag, ter uyed angli tekst bichsen bol oorchlolt alga bolno.
    ' AutoCorrect tsonkhyg (wdDialogToolsAutoCorrect = 378) kharagdakhgui Execute khiikhed MSO1104.acl shuud bichigdene.
    app.Dialogs(378).Execute
    If Not t Is Nothing Then t.Close False
    If Not prev Is Nothing Then prev.Activate
    Application.ScreenUpdating = True
End Sub

' Khosuudyg nemne (bga ugiig davkhar nemekhgui; force = utga ondoo bol solino). Butsaakh: shineer nemsen khosuud
Private Function ACAddMany(ByVal ad As Object, ByVal force As Boolean) As Object
    Dim ac As Object, e As Object, t As Object, prev As Object, k As Variant, done As Object
    Dim cur As Variant, ex As Object, i As Long, n As Long, arr() As Variant
    Set done = CreateObject("Scripting.Dictionary")
    Set ACAddMany = done
    If ad.Count = 0 Then Exit Function
    Set ac = Application.AutoCorrect
    If IsWordApp() Then
        Set t = ACWordBegin(prev)
        On Error Resume Next
        For Each k In ad.Keys
            Set e = Nothing
            Set e = ac.Entries(k)
            Err.Clear
            If e Is Nothing Then
                ac.Entries.Add k, ad(k)
                If Err.Number = 0 Then done(k) = ad(k)
            ElseIf force And e.Value <> ad(k) Then
                e.Value = ad(k)
                If Err.Number = 0 Then done(k) = ad(k)
            End If
            Err.Clear
        Next k
        On Error GoTo 0
        ACWordEnd t, prev
    Else
        cur = ac.ReplacementList
        Set ex = CreateObject("Scripting.Dictionary")
        For i = LBound(cur, 1) To UBound(cur, 1)
            ex(CStr(cur(i, 1))) = CStr(cur(i, 2))
        Next i
        For Each k In ad.Keys
            If Not ex.Exists(k) Then
                ex(k) = ad(k): done(k) = ad(k)
            ElseIf force And ex(k) <> ad(k) Then
                ex(k) = ad(k): done(k) = ad(k)
            End If
        Next k
        If done.Count = 0 Then Exit Function
        ReDim arr(1 To ex.Count, 1 To 2)
        For Each k In ex.Keys
            n = n + 1: arr(n, 1) = k: arr(n, 2) = ex(k)
        Next k
        ac.ReplacementList = arr
    End If
End Function

' Bidnii nemsen khosuudyg (utga n ooerchlogdoogui bol) khasna. Butsaakh: khassan too
Private Function ACRemoveMany(ByVal dl As Object) As Long
    Dim ac As Object, e As Object, t As Object, prev As Object, k As Variant
    Dim cur As Variant, i As Long, n As Long, m As Long, arr() As Variant, a As String
    If dl.Count = 0 Then Exit Function
    Set ac = Application.AutoCorrect
    If IsWordApp() Then
        Set t = ACWordBegin(prev)
        On Error Resume Next
        For Each k In dl.Keys
            Set e = Nothing
            Set e = ac.Entries(k)
            Err.Clear
            If Not e Is Nothing Then
                If e.Value = dl(k) Then e.Delete: If Err.Number = 0 Then m = m + 1
            End If
            Err.Clear
        Next k
        On Error GoTo 0
        ACWordEnd t, prev
    Else
        cur = ac.ReplacementList
        ReDim arr(1 To UBound(cur, 1) - LBound(cur, 1) + 1, 1 To 2)
        For i = LBound(cur, 1) To UBound(cur, 1)
            a = CStr(cur(i, 1))
            If dl.Exists(a) Then
                If dl(a) = CStr(cur(i, 2)) Then m = m + 1: GoTo nexti
            End If
            n = n + 1: arr(n, 1) = cur(i, 1): arr(n, 2) = cur(i, 2)
nexti:
        Next i
        If m = 0 Then Exit Function
        cur = arr: ReDim arr(1 To n, 1 To 2)
        For i = 1 To n
            arr(i, 1) = cur(i, 1): arr(i, 2) = cur(i, 2)
        Next i
        ac.ReplacementList = arr
    End If
    ACRemoveMany = m
End Function

' Zuv bichgiin tsonkhond "avtomat zasvart nemekh" songoson khosuudyg nemne. Butsaakh: nemsen too
Public Function MB_Learn(bad() As String, good() As String, learn() As Boolean, ByVal n As Long) As Long
    Dim i As Long, ad As Object, done As Object, lg As Object, k As Variant
    On Error GoTo fail
    Set ad = CreateObject("Scripting.Dictionary")
    For i = 0 To n - 1
        If learn(i) Then ad(bad(i)) = good(i)
    Next i
    If ad.Count = 0 Then Exit Function
    Set done = ACAddMany(ad, True)
    If done.Count > 0 Then
        Set lg = PairDict(ReadLines(ACLogPath()))
        For Each k In done.Keys
            lg(k) = done(k)
        Next k
        ACLogWrite lg
    End If
    MB_Learn = done.Count
    Exit Function
fail:
    MB_Learn = 0
End Function

' "Avtomat zasvar" tovch: Tiim = tugeemel aldaany jagsaalt nemekh, Ugui = bidnii nemsen bugdiig khasakh
Public Sub MB_AutoCorrectDialog()
    Dim lst As Object, lg As Object, done As Object, k As Variant, r As Long, s As String, m As Long
    If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    Set lst = PairDict(ReadLines(ACListPath()))
    Set lg = PairDict(ReadLines(ACLogPath()))
    s = %S_AC_INFO% & vbLf & vbLf
    s = s & %S_AC_YES% & " (" & lst.Count & " " & %S_WORD% & ")" & vbLf
    s = s & %S_AC_NO% & " (" & lg.Count & " " & %S_WORD% & ")" & vbLf
    s = s & %S_AC_CANCEL%
    r = MB_Msg(s, vbYesNoCancel + vbQuestion, MB_Title())
    s = ""
    On Error GoTo fail
    If r = vbYes Then
        If lst.Count = 0 Then MB_Msg %S_NOSPELL%, vbExclamation, MB_Title(): Exit Sub
        Application.StatusBar = %S_AC_WAIT%
        Set done = ACAddMany(lst, False)
        For Each k In done.Keys
            lg(k) = done(k)
        Next k
        If done.Count > 0 Then ACLogWrite lg
        If IsWordApp() Then Application.StatusBar = " " Else Application.StatusBar = False
        MB_Msg %S_AC_ADDED% & " " & done.Count & " " & %S_WORD% & "." & vbLf & vbLf & %S_AC_HOW%, vbInformation, MB_Title()
    ElseIf r = vbNo Then
        m = ACRemoveMany(lg)
        lg.RemoveAll
        ACLogWrite lg
        MB_Msg %S_AC_REMOVED% & " " & m & " " & %S_WORD% & ".", vbInformation, MB_Title()
    End If
    Exit Sub
fail:
    Application.ScreenUpdating = True
    If IsWordApp() Then Application.StatusBar = " " Else Application.StatusBar = False
    MB_Msg Err.Description, vbExclamation, MB_Title()
End Sub
'''

WORD = r'''Attribute VB_Name = "MongolBichigWord"
' Mongol bichig - Word. gen.py-aar uusgesen.
Option Explicit

Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function SendMessageTimeoutW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByRef lpdwResult As LongPtr) As LongPtr

Private Type MB_CDS
    dwData As LongPtr
    cbData As Long
    lpData As LongPtr
End Type

' Baruun tovchny tsesiin sanal (MB_SugRefresh)
Private SugKey As String, SugT As Single, SugW As String, SugBad As Boolean, SugN As Long
Private SugList(0 To 9) As String
Private SugRange As Range
' Suuld khorvuulsen, taamagtai kheseg: bairlal, ekh kirill, garsan mongol ("Shalgakh ugs" zasvaryg oruulakhad)
Private RvR() As Range, RvS() As String, RvT() As String, RvN As Long

Public Sub MB_RibbonConvert(control As IRibbonControl)
    KirillToMongol
End Sub

Public Sub MB_RibbonConvertAll(control As IRibbonControl)
    If MB_Msg(%S_ALLQ%, vbYesNo + vbQuestion, MB_Title()) = vbYes Then ConvertRange ActiveDocument.Content
End Sub

Public Sub MB_RibbonLicense(control As IRibbonControl)
    MB_LicenseDialog
    MB_EnsureWatch
End Sub

Public Sub MB_RibbonReview(control As IRibbonControl)
    MongolShalgakhUgs
End Sub

Public Sub MB_RibbonSpell(control As IRibbonControl)
    MongolZuvBichig
End Sub

Public Sub MB_RibbonAutoCorrect(control As IRibbonControl)
    MongolAvtomatZasvar
End Sub

Public Sub MongolAvtomatZasvar()
    MB_AutoCorrectDialog
End Sub

' ---------------- Bichikh yavtsad aldaatai ugiin door ulaan zuraas (MongolSpell.exe /watch <pid>)
' Barimtad yu ch nemekhgui: exe ni Word-iin deer tunglag tsonkhoor zurna. Untraakh: underline-off.txt
Private Function MB_UlFlag() As String
    MB_UlFlag = Environ$("APPDATA") & "\MongolBichig\underline-off.txt"
End Function

Private Function MB_UlOn() As Boolean
    MB_UlOn = (Len(Dir$(MB_UlFlag())) = 0)
End Function

' Bichikh yavtsad zasakh (ajiglagch neg ug duusakhad itgeltei sanalaar solino). Untraakh: autofix-off.txt
Private Function MB_AfFlag() As String
    MB_AfFlag = Environ$("APPDATA") & "\MongolBichig\autofix-off.txt"
End Function

Private Function MB_AfOn() As Boolean
    MB_AfOn = (Len(Dir$(MB_AfFlag())) = 0)
End Function

Private Sub MB_FlagWrite(ByVal p As String)
    Dim dirp As String, f As Integer
    On Error Resume Next
    dirp = Environ$("APPDATA") & "\MongolBichig"
    If Len(Dir$(dirp, vbDirectory)) = 0 Then MkDir dirp
    f = FreeFile
    Open p For Output As #f
    Print #f, "off"
    Close #f
End Sub

Public Sub MB_AutoFixPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = MB_AfOn()
End Sub

Public Sub MB_RibbonAutoFix(control As IRibbonControl, pressed As Boolean)
    On Error Resume Next
    If pressed Then
        If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
        Kill MB_AfFlag()
        MongolDoogurZurahEkhluulekh
        Application.StatusBar = %S_AF_ON%
    Else
        MB_FlagWrite MB_AfFlag()
        Application.StatusBar = %S_AF_OFF%
    End If
End Sub

' Word ekhlekhed: tuuz achaalagdakhad (barimt neegdsenees ~15 sek-iin daraa). AutoExec ekhlel delgetstei Word-d duudagdakhgui.
Public Sub MB_RibbonLoad(ribbon As IRibbonUI)
    MB_AutoRefresh
    MongolDoogurZurahEkhluulekh
End Sub

Public Sub AutoExec()
    MongolDoogurZurahEkhluulekh
End Sub

Public Sub MongolDoogurZurahEkhluulekh()
    Dim exe As String
    On Error Resume Next
    If Not MB_UlOn() And Not MB_AfOn() Then Exit Sub
    If Not MB_CanUse() Then Exit Sub
    exe = Environ$("LOCALAPPDATA") & "\Programs\MongolBichig\MongolSpell.exe"
    If Len(Dir$(exe)) = 0 Then Exit Sub
    Shell Chr$(34) & exe & Chr$(34) & " /watch " & GetCurrentProcessId(), vbNormalNoFocus
End Sub

' Word neegdekhed litsenz duussan baisan bol ajiglagch asaagui baidag: litsenz idevkhjsen daraa asaana
Private Sub MB_EnsureWatch()
    On Error Resume Next
    If FindWindowW(0, StrPtr("MongolBichigSuggest_" & GetCurrentProcessId())) = 0 Then MongolDoogurZurahEkhluulekh
End Sub

Public Sub MB_UnderlinePressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = MB_UlOn()
End Sub

Public Sub MB_RibbonUnderline(control As IRibbonControl, pressed As Boolean)
    Dim dirp As String, f As Integer
    On Error Resume Next
    If pressed Then
        If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
        Kill MB_UlFlag()
        MongolDoogurZurahEkhluulekh
        Application.StatusBar = %S_UL_ON%
    Else
        MB_FlagWrite MB_UlFlag()
        Application.StatusBar = %S_UL_OFF%
    End If
End Sub

' ---------------- Bosoo khuudas: mongol bichgiin bagana ZUUNEES baruun tiish.
' Word-iin "Vertical" (tbRl = 1) ni Khyatad/Yapon shig baruunaas ekhelne; 5 = tbLrV (zuunees baruun).

Private Function MB_OrientGet(ByVal r As Range) As Long
    MB_OrientGet = -1
    On Error Resume Next
    If r.Information(wdWithInTable) Then MB_OrientGet = r.Cells(1).Range.Orientation Else MB_OrientGet = r.Orientation
End Function

' onlyRl = True: zuvkhun baruunaas ekheldeg bosoo (1, 3) bairshliig zasna; khevteeg khondokhgui
Private Sub MB_OrientOne(ByVal x As Range, ByVal v As Long, ByVal onlyRl As Boolean)
    Dim o As Long
    On Error Resume Next
    o = x.Orientation
    If (Not onlyRl) Or o = 1 Or o = 3 Then
        If o <> v Then x.Orientation = v
    End If
End Sub

Private Sub MB_OrientSet(ByVal r As Range, ByVal v As Long, ByVal onlyRl As Boolean)
    Dim c As Cell, s As Section, t As Table
    On Error Resume Next
    If r.Information(wdWithInTable) Then
        For Each c In r.Cells
            MB_OrientOne c.Range, v, onlyRl
        Next c
    ElseIf r.StoryType = wdMainTextStory Then
        For Each s In r.Sections
            MB_OrientOne s.Range, v, onlyRl
        Next s
        For Each t In r.Tables
            For Each c In t.Range.Cells
                MB_OrientOne c.Range, v, True
            Next c
        Next t
    Else
        MB_OrientOne r, v, onlyRl
    End If
End Sub

' Songoson tekstiig (undsen bichvert) inline bosoo (tbLrV) tekst khairtsagt zoono - khuudas, busad mor khevtee khevendee.
' Word khairtsgiig dogol moriin ekhend bekhelne: ekhleed inline bolgoj, daraa ni tekstiig khuulna (ugui bol
' "You can't put drawing objects into a text box" tsonkh garna). Dogol moriin dund bol khairtsgiig songoltyn bairand zoono.
Private Function MB_VertBox(ByVal r As Range) As Boolean
    Dim d As Document, s As Long, e As Long, ps As Long, shp As Shape, rr As Range, h As Single, L As Single, fs As Single, sc As Boolean
    sc = Options.SmartCutPaste
    On Error GoTo done
    Set d = r.Document
    s = r.Start: e = r.End
    Do While e > s
        If d.Range(e - 1, e).Text = vbCr Then e = e - 1 Else Exit Do
    Loop
    If e <= s Then Exit Function
    Set rr = d.Range(s, e)
    If rr.ShapeRange.Count > 0 Then Exit Function
    fs = rr.Font.Size
    If fs <= 0 Or fs > 400 Then fs = 12
    With r.Sections(1).PageSetup
        h = .PageHeight - .TopMargin - .BottomMargin - 2 * fs
    End With
    L = Len(rr.Text) * fs * 0.32 + 2 * fs
    If L < h Then h = L
    If h < 3 * fs Then h = 3 * fs
    ps = rr.Paragraphs(1).Range.Start
    Set shp = d.Shapes.AddTextbox(1, 0, 0, 2 * fs, h, d.Range(ps, ps))
    shp.WrapFormat.Type = 7
    Set rr = d.Range(s + 1, e + 1)
    shp.TextFrame.TextRange.FormattedText = rr.FormattedText
    shp.TextFrame.TextRange.Orientation = 5
    shp.Line.Visible = 0
    shp.Fill.Visible = 0
    With shp.TextFrame
        .MarginLeft = 2: .MarginRight = 2: .MarginTop = 2: .MarginBottom = 2
        .AutoSize = True
    End With
    Options.SmartCutPaste = False
    rr.Delete
    If s > ps Then
        rr.FormattedText = d.Range(ps, ps + 1).FormattedText
        d.Range(ps, ps + 1).Delete
    End If
    MB_VertBox = True
done:
    Options.SmartCutPaste = sc
End Function

' Tuuz: "Bosoo" - khusnegtiin nud / tekst khairtsag: bosoo <-> khevtee; undsen bichvert songoson tekstiig bosoo
' khairtsagt zoono (khuudsyg khondokhgui); khuudas ali khediin bosoo (1, 3, 5) bol khuuchin journalaar solino.
Public Sub MB_RibbonVertical(control As IRibbonControl)
    Dim r As Range, ur As Object, v As Long, o As Long, ok As Boolean, box As Boolean, cyr As Boolean, s As Long, tl As Long, dc As Document
    If Documents.Count = 0 Then Exit Sub
    Set r = Selection.Range
    box = False
    If r.StoryType = wdMainTextStory And Not r.Information(wdWithInTable) Then
        o = r.Sections(1).Range.Orientation
        If o <> 1 And o <> 3 And o <> 5 Then
            box = True
            If r.Start = r.End Then MB_Msg %S_VERT_SEL%, vbInformation: Exit Sub
        End If
    End If
    If Not box Then
        If MB_OrientGet(r) = 5 Then v = 0 Else v = 5
    End If
    ' Bosoo bolgokhod kirill tekst baival ekhleed khorvuulne (neg tovch: songokh -> Bosoo)
    cyr = False
    If box Or v = 5 Then cyr = MB_NeedConv(r.Text)
    If cyr Then
        If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    End If
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord MB_Title()
    On Error GoTo 0
    If cyr Then
        ' Range bukhleeree soligdvol khumigdana: ekhlel ba barimtyn togsgol khurtelkh urtyg khadgalj sergeene
        Set dc = r.Document
        s = r.Start: tl = dc.Content.End - r.End
        ConvertRange r
        If box Then Set r = dc.Range(s, dc.Content.End - tl)
    End If
    If box Then
        Application.ScreenUpdating = False
        On Error Resume Next
        ok = MB_VertBox(r)
        On Error GoTo 0
        Application.ScreenUpdating = True
    Else
        MB_OrientSet r, v, False
    End If
    If Not ur Is Nothing Then ur.EndCustomRecord
    If box Then
        If ok Then
            Application.StatusBar = %S_VERT_BOX%
        Else
            MB_Msg %S_VERT_SEL%, vbInformation
        End If
    ElseIf v = 5 Then
        Application.StatusBar = %S_VERT_ON%
    Else
        Application.StatusBar = %S_VERT_OFF%
    End If
End Sub

' ---------------- Baruun tovchny tses: kursoryn doorkh aldaatai ugiin sanal (Word-iin oorinkh shig)
' Sanalyg ajiglagch (MongolSpell.exe /watch) WM_COPYDATA-aar shuud ugnu. Ajillaagui (doogur zurakh untarsan) bol\n' sanal kharuulakhgui - /suggest ni ~1 sek achaalakh tul baruun tovch udaashirna.
Private Function MB_IsWordCh(ByVal c As String) As Boolean
    Dim a As Long
    If Len(c) <> 1 Then Exit Function
    a = AscW(c)
    MB_IsWordCh = (a >= &H400 And a <= &H4FF) Or a = 45
End Function

Private Function MB_CursorWord() As Range
    Dim r As Range, c As Range, e As Long
    On Error GoTo none
    If Documents.Count = 0 Then Exit Function
    Set r = Selection.Range.Duplicate
    If r.End - r.Start > 60 Then Exit Function
    Set c = r.Duplicate
    e = r.StoryLength
    If r.Start = r.End Then
        Do While r.Start > 0
            c.SetRange r.Start - 1, r.Start
            If Not MB_IsWordCh(c.Text) Then Exit Do
            r.MoveStart wdCharacter, -1
        Loop
        Do While r.End < e
            c.SetRange r.End, r.End + 1
            If Not MB_IsWordCh(c.Text) Then Exit Do
            r.MoveEnd wdCharacter, 1
        Loop
    End If
    Do While r.End > r.Start
        If AscW(Right$(r.Text, 1)) <> 45 And MB_IsWordCh(Right$(r.Text, 1)) Then Exit Do
        r.MoveEnd wdCharacter, -1
    Loop
    Do While r.End > r.Start
        If AscW(Left$(r.Text, 1)) <> 45 And MB_IsWordCh(Left$(r.Text, 1)) Then Exit Do
        r.MoveStart wdCharacter, 1
    Loop
    If r.End - r.Start < 2 Then Exit Function
    Set MB_CursorWord = r
none:
End Function

' cmd 1 = shalgaj sanal avakh, 2 = toliid nemekh. Butsaakh: "1"/"0" + sanal mor bureer
Private Function MB_SugAsk(ByVal cmd As Long, ByVal w As String) As String
    Dim h As LongPtr, cds As MB_CDS, res As LongPtr, f As String, ud As String, old As String
    On Error Resume Next
    f = Environ$("TEMP") & "\mb-sugg-" & GetCurrentProcessId() & ".txt"
    If Len(Dir$(f)) > 0 Then Kill f
    h = FindWindowW(0, StrPtr("MongolBichigSuggest_" & GetCurrentProcessId()))
    If h <> 0 Then
        cds.dwData = cmd: cds.cbData = LenB(w): cds.lpData = StrPtr(w)
        SendMessageTimeoutW h, &H4A, 0, VarPtr(cds), 2, 3000, res
    ElseIf cmd = 2 Then
        ud = Environ$("APPDATA") & "\MongolBichig\userdict.txt"
        If Len(Dir$(ud)) > 0 Then old = ReadUtf8(ud)
        If Len(old) > 0 And Right$(old, 1) <> vbLf Then old = old & vbCrLf
        WriteUtf8 ud, old & w & vbCrLf
    End If
    If Len(Dir$(f)) > 0 Then MB_SugAsk = ReadUtf8(f): Kill f
End Function

Private Sub MB_SugRefresh()
    Dim r As Range, s As String, a() As String, i As Long, k As String
    On Error GoTo none
    Set r = MB_CursorWord()
    If r Is Nothing Then GoTo none
    k = r.StoryType & ":" & r.Start & ":" & r.End & ":" & r.Text
    If k = SugKey And Abs(Timer - SugT) < 2 Then Exit Sub
    SugKey = k: SugT = Timer: Set SugRange = r: SugW = r.Text
    SugBad = False: SugN = 0
    s = Replace(MB_SugAsk(1, SugW), vbCr, "")
    If Len(s) = 0 Then Exit Sub
    a = Split(s, vbLf)
    SugBad = (a(0) = "0")
    For i = 1 To UBound(a)
        If Len(a(i)) > 0 And SugN < 10 Then SugList(SugN) = a(i): SugN = SugN + 1
    Next i
    Exit Sub
none:
    SugKey = "": SugBad = False: SugN = 0: Set SugRange = Nothing
End Sub

Public Sub MB_SugVisible(control As IRibbonControl, ByRef returnedVal)
    Dim t As String
    On Error Resume Next
    returnedVal = False
    If Not MB_CanUse() Then Exit Sub
    MB_SugRefresh
    If Not SugBad Then Exit Sub
    t = control.Tag
    Select Case t
    Case "add": returnedVal = True
    Case "more": returnedVal = (SugN > 3)
    Case "none": returnedVal = (SugN = 0)
    Case Else: returnedVal = (Val(t) >= 1 And Val(t) <= SugN)
    End Select
End Sub

Public Sub MB_SugLabel(control As IRibbonControl, ByRef returnedVal)
    Dim i As Long
    i = Val(control.Tag)
    If i >= 1 And i <= SugN Then returnedVal = SugList(i - 1) Else returnedVal = " "
End Sub

Public Sub MB_SugMore(control As IRibbonControl, ByRef returnedVal)
    Dim s As String, i As Long
    s = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">"
    For i = 4 To SugN
        s = s & "<button id=""mbSugM" & i & """ tag=""" & i & """ label=""" & SugList(i - 1) & """ onAction=""MB_SugPick""/>"
    Next i
    returnedVal = s & "</menu>"
End Sub

Public Sub MB_SugPick(control As IRibbonControl)
    Dim i As Long
    On Error Resume Next
    i = Val(control.Tag)
    If i < 1 Or i > SugN Or SugRange Is Nothing Then Exit Sub
    If SugRange.Text <> SugW Then Exit Sub
    SugRange.Text = SugList(i - 1)
    SugKey = ""
End Sub

Public Sub MB_SugAdd(control As IRibbonControl)
    On Error Resume Next
    If Len(SugW) = 0 Then Exit Sub
    MB_SugAsk 2, SugW
    Application.StatusBar = %S_SUG_ADDED% & " " & SugW
    SugKey = ""
End Sub
' Kirill tekstiin zuv bichig: songoson (songoogui bol buh) barimt
Public Sub MongolZuvBichig()
    Dim r As Range, fr As Range, bad() As String, good() As String, learn() As Boolean, n As Long, i As Long, ur As Object, k As Long
    If Documents.Count = 0 Then Exit Sub
    If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    MB_EnsureWatch
    If Selection.Type = wdSelectionIP Or Selection.Type = wdNoSelection Then
        Set r = ActiveDocument.Content
    Else
        Set r = Selection.Range
    End If
    If Not MB_HasCyr(r.Text) Then MB_Msg %S_NOCYRSP%, vbInformation, MB_Title(): Exit Sub
    n = MB_Spell(r.Text, bad, good, learn)
    If n <= 0 Then Exit Sub
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord %S_SPELLUNDO%
    On Error GoTo 0
    Application.ScreenUpdating = False
    For i = 0 To n - 1
        Set fr = r.Duplicate
        With fr.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = bad(i)
            .Replacement.Text = good(i)
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchCase = True
            .MatchWholeWord = True
            .MatchWildcards = False
            .MatchSoundsLike = False
            .MatchAllWordForms = False
            .Execute Replace:=wdReplaceAll
        End With
    Next i
    Application.ScreenUpdating = True
    If Not ur Is Nothing Then ur.EndCustomRecord
    k = MB_Learn(bad, good, learn, n)
    Application.StatusBar = %S_SPELLED% & " (" & n & ")" & IIf(k > 0, " - " & %S_AC_LEARNED% & " (" & k & ")", "")
End Sub

' Songoson tekstiig (songoogui bol asuugaad buh barimtyg) khorvuulne
Public Sub KirillToMongol()
    If Documents.Count = 0 Then Exit Sub
    If Selection.Type = wdSelectionIP Or Selection.Type = wdNoSelection Then
        If MB_Msg(%S_NOSEL%, vbYesNo + vbQuestion, MB_Title()) <> vbYes Then Exit Sub
        ConvertRange ActiveDocument.Content
    Else
        ConvertRange Selection.Range
    End If
End Sub

Private Sub ConvertRange(ByVal r As Range)
    Dim para As Paragraph, pr As Range, nt As String, last As String, n As Long, ur As Object, g As Long, src As String
    If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    MB_EnsureWatch
    RvN = 0: Erase RvR: Erase RvS: Erase RvT
    MB_GuessBegin
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord MB_Title()
    On Error GoTo 0
    Application.ScreenUpdating = False
    For Each para In r.Paragraphs
        Set pr = para.Range.Duplicate
        If pr.Start < r.Start Then pr.Start = r.Start
        If pr.End > r.End Then pr.End = r.End
        Do While pr.End > pr.Start
            last = Right$(pr.Text, 1)
            If last = vbCr Or last = Chr(7) Then pr.MoveEnd wdCharacter, -1 Else Exit Do
        Loop
        If pr.End > pr.Start Then
            If MB_NeedConv(pr.Text) Then
                src = pr.Text: g = MB_GuessTotal()
                nt = MongolConvert(src)
                pr.Text = nt
                MB_SetFont pr
                n = n + 1
                If MB_GuessTotal() > g Then
                    ReDim Preserve RvR(RvN): ReDim Preserve RvS(RvN): ReDim Preserve RvT(RvN)
                    Set RvR(RvN) = pr: RvS(RvN) = src: RvT(RvN) = pr.Text
                    RvN = RvN + 1
                End If
            End If
        End If
    Next para
    MB_GuessEnd
    If n > 0 Then MB_OrientSet r, 5, True
    Application.ScreenUpdating = True
    If Not ur Is Nothing Then ur.EndCustomRecord
    If n = 0 Then
        MB_Msg %S_NOCYR%, vbInformation, MB_Title()
    Else
        Application.StatusBar = %S_CONVERTED% & " (" & n & ")" & MB_GuessNote()
        If MB_GuessCount() > 0 And MB_ReviewAuto() Then MB_ReviewDoc
    End If
End Sub

Private Function MB_GuessNote() As String
    If MB_GuessCount() > 0 Then MB_GuessNote = " - " & %S_RV_NOTE% & " " & MB_GuessCount()
End Function

Private Sub MB_SetFont(ByVal r As Range)
    r.Font.Name = MB_FONT
    r.Font.NameOther = MB_FONT
    r.Font.NameBi = MB_FONT
End Sub

' "Shalgakh ugs" tsonkh; khadgalsan bol suuld khorvuulsen kheseguudiig ekh kirilleesee dakhin khorvuulne.
' Khereglegch ter khesgiig oorchilson (tekst ooroor bolson) bol khurekhgui.
Private Sub MB_ReviewDoc()
    Dim i As Long, nt As String, ur As Object, m As Long, cur As String
    If Not MB_Review() Then Exit Sub
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord %S_REVIEW%
    Application.ScreenUpdating = False
    For i = 0 To RvN - 1
        cur = ""
        cur = RvR(i).Text
        If Len(cur) > 0 And cur = RvT(i) Then
            nt = MongolConvert(RvS(i))
            If nt <> cur Then
                RvR(i).Text = nt
                MB_SetFont RvR(i)
                RvT(i) = RvR(i).Text
                m = m + 1
            End If
        End If
    Next i
    Application.ScreenUpdating = True
    If Not ur Is Nothing Then ur.EndCustomRecord
    Application.StatusBar = %S_RV_DONE% & " (" & m & ")" & MB_GuessNote()
End Sub

' Tovch: songoson (esvel baaimtad uldsen) kirill tekst baival tuunii taamaglasan ugsiig urdchilan shalgana,
' ugui bol suuld khorvuulsen tekstiinkhiig
Public Sub MongolShalgakhUgs()
    Dim r As Range, t As String
    If Documents.Count = 0 Then Exit Sub
    If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    If Selection.Type = wdSelectionIP Or Selection.Type = wdNoSelection Then
        If MB_GuessCount() = 0 Then Set r = ActiveDocument.Content
    Else
        Set r = Selection.Range
    End If
    If Not r Is Nothing Then
        If MB_HasCyr(r.Text) Then
            RvN = 0
            MB_GuessBegin
            t = MongolConvert(r.Text)
            MB_GuessEnd
        End If
    End If
    If MB_GuessCount() = 0 Then MB_Msg %S_RV_NONE%, vbInformation, MB_Title(): Exit Sub
    MB_ReviewDoc
End Sub
'''

EXCEL = r'''Attribute VB_Name = "MongolBichigExcel"
' Mongol bichig - Excel. gen.py-aar uusgesen.
Option Explicit

Private Warned As Boolean
Private RvC() As Range, RvS() As String, RvT() As String, RvN As Long

' Tomyo: =MONGOL(A1)
Public Function MONGOL(ByVal text As Variant) As Variant
    If IsError(text) Then MONGOL = text: Exit Function
    If Not MB_CanUse() Then MONGOL = %S_NEEDLIC%: Exit Function
    MONGOL = MongolConvert(CStr(text))
End Function

Public Sub MB_RibbonConvert(control As IRibbonControl)
    MongolConvertCells
End Sub

Public Sub MB_RibbonLicense(control As IRibbonControl)
    MB_LicenseDialog
    Application.CalculateFull
End Sub

Public Sub MB_RibbonReview(control As IRibbonControl)
    MongolShalgakhUgs
End Sub

' "Shalgakh ugs" tsonkh; khadgalsan bol suuld khorvuulsen nuduudiig, =MONGOL() tomyog shinechilne
Private Sub MB_ReviewCells()
    Dim i As Long, nt As String, m As Long, cur As String
    If Not MB_Review() Then Exit Sub
    On Error Resume Next
    For i = 0 To RvN - 1
        cur = ""
        cur = CStr(RvC(i).Value)
        If Len(cur) > 0 And cur = RvT(i) And Not RvC(i).HasFormula Then
            nt = MongolConvert(RvS(i))
            If nt <> cur Then RvC(i).Value = nt: RvT(i) = nt: m = m + 1
        End If
    Next i
    Application.CalculateFull
    Application.StatusBar = %S_RV_DONE% & " (" & m & ")"
End Sub

Public Sub MongolShalgakhUgs()
    Dim rng As Range, c As Range, t As String, n As Long
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    On Error Resume Next
    If Selection.Cells.CountLarge > 1 Then
        Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    ElseIf MB_GuessCount() = 0 Then
        Set rng = ActiveSheet.UsedRange
    End If
    On Error GoTo 0
    If Not rng Is Nothing Then
        MB_GuessBegin
        For Each c In rng.Cells
            If VarType(c.Value) = vbString Then
                If MB_HasCyr(c.Value) Then t = MongolConvert(c.Value): n = n + 1
            End If
        Next c
        If n > 0 Then RvN = 0: MB_GuessEnd Else MB_GuessDrop
    End If
    If MB_GuessCount() = 0 Then MB_Msg %S_RV_NONE%, vbInformation, MB_Title(): Exit Sub
    MB_ReviewCells
End Sub

' Excel ekhlekhed: online tulkhuuriig odort neg udaa ard tald shinechilne
Public Sub MB_RibbonLoadX(ribbon As IRibbonUI)
    MB_AutoRefresh
End Sub

Public Sub MB_RibbonSpell(control As IRibbonControl)
    MongolZuvBichig
End Sub

Public Sub MB_RibbonAutoCorrect(control As IRibbonControl)
    MongolAvtomatZasvar
End Sub

Public Sub MongolAvtomatZasvar()
    MB_AutoCorrectDialog
End Sub

Private Function WCh(ByVal s As String, ByVal i As Long) As Boolean
    Dim c As Long
    If i < 1 Or i > Len(s) Then Exit Function
    c = AscW(Mid$(s, i, 1))
    WCh = (c >= &H400 And c <= &H4FF) Or (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122)
End Function

' Bukh ugeer (kirill/latin useg, toonoos tusgaarlagdsan) solino
Private Function ReplaceWord(ByVal s As String, ByVal a As String, ByVal b As String) As String
    Dim p As Long, st As Long, o As String, ok As Boolean, e As Long
    st = 1
    p = InStr(1, s, a, vbBinaryCompare)
    Do While p > 0
        e = p + Len(a)
        ok = Not WCh(s, p - 1) And Not WCh(s, e)
        If ok And p > 2 Then
            If Mid$(s, p - 1, 1) = "-" And WCh(s, p - 2) Then ok = False
        End If
        If ok And e < Len(s) Then
            If Mid$(s, e, 1) = "-" And WCh(s, e + 1) Then ok = False
        End If
        If ok Then
            o = o & Mid$(s, st, p - st) & b
            st = e
            p = InStr(st, s, a, vbBinaryCompare)
        Else
            p = InStr(p + 1, s, a, vbBinaryCompare)
        End If
    Loop
    ReplaceWord = o & Mid$(s, st)
End Function

' Songoson nuduudiin (neg nud bol buh khuudasny) kirill tekstiin zuv bichig
Public Sub MongolZuvBichig()
    Dim rng As Range, c As Range, parts() As String, k As Long, bad() As String, good() As String
    Dim n As Long, i As Long, v As String, nv As String, cnt As Long, learn() As Boolean, lk As Long
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    On Error Resume Next
    If Selection.Cells.CountLarge = 1 Then
        Set rng = ActiveSheet.UsedRange.SpecialCells(xlCellTypeConstants, xlTextValues)
    Else
        Set rng = Selection.SpecialCells(xlCellTypeConstants, xlTextValues)
    End If
    On Error GoTo 0
    If rng Is Nothing Then MB_Msg %S_NOCYRSP%, vbInformation, MB_Title(): Exit Sub
    ReDim parts(0 To rng.Cells.CountLarge)
    For Each c In rng.Cells
        If VarType(c.Value) = vbString Then
            If MB_HasCyr(c.Value) Then parts(k) = c.Value: k = k + 1
        End If
    Next c
    If k = 0 Then MB_Msg %S_NOCYRSP%, vbInformation, MB_Title(): Exit Sub
    ReDim Preserve parts(0 To k - 1)
    n = MB_Spell(Join(parts, vbLf), bad, good, learn)
    If n <= 0 Then Exit Sub
    lk = MB_Learn(bad, good, learn, n)
    If Not Warned Then
        If MB_Msg(%S_NOUNDO%, vbOKCancel + vbInformation, MB_Title()) <> vbOK Then Exit Sub
        Warned = True
    End If
    Application.ScreenUpdating = False
    For Each c In rng.Cells
        If Not c.HasFormula And VarType(c.Value) = vbString Then
            v = c.Value
            nv = v
            For i = 0 To n - 1
                If InStr(1, nv, bad(i), vbBinaryCompare) > 0 Then nv = ReplaceWord(nv, bad(i), good(i))
            Next i
            If nv <> v Then c.Value = nv: cnt = cnt + 1
        End If
    Next c
    Application.ScreenUpdating = True
    Application.StatusBar = %S_SPELLED% & " (" & cnt & ")" & IIf(lk > 0, " - " & %S_AC_LEARNED% & " (" & lk & ")", "")
End Sub

' Songoson nuduudiin kirill tekstiig khorvuulne (tomyotoi nuded khurekhgui)
Public Sub MongolConvertCells()
    Dim rng As Range, c As Range, n As Long, v As String, g As Long, nt As String, n0 As Long
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Not MB_CanUse() Then MB_ShowLocked: Exit Sub
    If Selection.Cells.CountLarge = 1 Then
        Set rng = Selection
    Else
        On Error Resume Next
        Set rng = Selection.SpecialCells(xlCellTypeConstants, xlTextValues)
        On Error GoTo 0
    End If
    If rng Is Nothing Then MB_Msg %S_NOCYR%, vbInformation, MB_Title(): Exit Sub
    If Not Warned Then
        If MB_Msg(%S_NOUNDO%, vbOKCancel + vbInformation, MB_Title()) <> vbOK Then Exit Sub
        Warned = True
    End If
    RvN = 0: Erase RvC: Erase RvS: Erase RvT
    MB_GuessBegin
    Application.ScreenUpdating = False
    For Each c In rng.Cells
        If Not c.HasFormula And VarType(c.Value) = vbString Then
            v = c.Value
            If MB_NeedConv(v) Then
                g = MB_GuessTotal()
                nt = MongolConvert(v)
                If MB_GuessTotal() > g Then
                    ReDim Preserve RvC(RvN): ReDim Preserve RvS(RvN): ReDim Preserve RvT(RvN)
                    Set RvC(RvN) = c: RvS(RvN) = v: RvT(RvN) = nt
                    RvN = RvN + 1
                End If
                c.Value = nt
                c.Font.Name = MB_FONT
                n = n + 1
            End If
        End If
    Next c
    Application.ScreenUpdating = True
    MB_GuessEnd
    If n = 0 Then
        MB_Msg %S_NOCYR%, vbInformation, MB_Title()
    Else
        n0 = MB_GuessCount()
        Application.StatusBar = %S_CONVERTED% & " (" & n & ")" & IIf(n0 > 0, " - " & %S_RV_NOTE% & " " & n0, "")
        If n0 > 0 And MB_ReviewAuto() Then MB_ReviewCells
    End If
End Sub
'''

S = {
    'S_REVIEW': 'Шалгах үгс',
    'S_RV_NOTE': '«Шалгах үгс» товчоор хянах таамагласан үг:',
    'S_RV_DONE': 'Шалгасан үгс баримтад засагдлаа',
    'S_RV_NONE': 'Шалгах үг алга: бүх үг үгийн сангаас олдсон, эсвэл хөрвүүлсэн текст байхгүй байна.\n\nКирилл текстээ сонгоод дахин дарвал хөрвүүлэхээс өмнө ч шалгаж болно.',
    'S_LIC': 'Лицензтэй:', 'S_UNTIL': 'хүртэл хүчинтэй', 'S_DAYS': 'хоног',
    'S_TRIAL': 'Үнэгүй туршилт: үлдсэн', 'S_EXPIRED': 'лицензийн хугацаа дууссан:',
    'S_TRIALOVER': 'Үнэгүй туршилтын хугацаа дууслаа.',
    'S_HOWTO': 'Лиценз идэвхжүүлэх: «Лиценз» товчийг дараад Gmail хаягаа оруулна уу (эсвэл илгээсэн түлхүүрээ хуулаад (Ctrl+C) «Лиценз» товчийг дарна).',
    'S_UPDATED': '«Монгол бичиг» шинэ хувилбар руу шинэчлэгдлээ:',
    'S_STALE': 'лицензээ шалгах шаардлагатай — интернэтэд холбогдоод «Лиценз» товч → «Шинэчлэх» дарна уу.',
    'S_KEYOLD': 'Энэ түлхүүрийн хугацаа дууссан байна:',
    'S_FOUND': 'Санах ойд лицензийн түлхүүр байна:', 'S_ACTIVATE': 'Энэ компьютерт идэвхжүүлэх үү?',
    'S_DONE': 'Лиценз идэвхжлээ. Баярлалаа!',
    'S_BADKEY': 'Санах ойд байгаа түлхүүр буруу байна. Түлхүүрээ бүтнээр нь дахин хуулна уу.',
    'S_ALLQ': 'Бүх баримтын кирилл текстийг монгол бичигт хөрвүүлэх үү?',
    'S_NOSEL': 'Текст сонгоогүй байна. Бүх баримтыг хөрвүүлэх үү?',
    'S_NOCYR': 'Хөрвүүлэх кирилл текст олдсонгүй.',
    'S_CONVERTED': 'Монгол бичигт хөрвүүллээ',
    'S_NEEDLIC': '#ЛИЦЕНЗ',
    'S_NOSPELL': 'Зөв бичгийн шалгагч суугаагүй байна. «Монгол бичиг»-ийн суулгагчийг дахин ажиллуулна уу.',
    'S_NOCYRSP': 'Шалгах кирилл текст олдсонгүй.',
    'S_SPELLED': 'Зөв бичгийн засвар хийлээ',
    'S_SPELLUNDO': 'Зөв бичгийн засвар',
    'S_WORD': 'үг',
    'S_AC_INFO': 'Автомат засвар: Word, Excel-д бичих явцад (зай, цэг дарахад) алдаатай үгийг өөрөө засна.',
    'S_AC_YES': 'Тийм — түгээмэл алдааны жагсаалтыг нэмэх',
    'S_AC_NO': 'Үгүй — «Монгол бичиг»-ийн нэмсэн бүх автомат засварыг хасах',
    'S_AC_CANCEL': 'Болих — юу ч өөрчлөхгүй',
    'S_AC_WAIT': 'Автомат засвар нэмж байна…',
    'S_AC_ADDED': 'Автомат засварт нэмлээ:',
    'S_AC_HOW': 'Одоо «хүмүсийн» гэж бичээд зай дарахад «хүмүүсийн» болно. «Зөв бичиг» цонхонд сонгосон засвар ч автоматаар нэмэгдэнэ.',
    'S_AC_REMOVED': 'Автомат засвараас хаслаа:',
    'S_AC_LEARNED': 'автомат засварт нэмэв',
    'S_UL_ON': 'Бичих явцад алдаатай үгийн доогуур улаанаар зурна.',
    'S_UL_OFF': 'Доогуур зурахыг унтраалаа.',
    'S_AF_ON': 'Бичих явцад засна: алдаатай үгийн ард зай/цэг дарахад тод зөв хувилбартай бол өөрөө солигдоно (Ctrl+Z буцаана, буцаасан үгийг дахин засахгүй).',
    'S_AF_OFF': 'Бичих явцад засахыг унтраалаа.',
    'S_SUG_ADDED': 'Толинд нэмлээ:',
    'S_VERT_ON': 'Босоо: мөр зүүнээс баруун тийш (монгол бичгийн журмаар).',
    'S_VERT_OFF': 'Хэвтээ болголоо.',
    'S_VERT_BOX': 'Сонгосон текстийг босоо хайрцагт орууллаа — хуудасны бусад хэсэг өөрчлөгдөөгүй. Хайрцгийн булангаас чирж хэмжээг нь өөрчилнө; Ctrl+Z буцаана.',
    'S_VERT_SEL': 'Босоо болгох текстээ эхлээд сонгоод дахин дарна уу.\n\nХуудас бүхэлдээ өөрчлөгдөхгүй — зөвхөн сонгосон текст босоо хайрцагт орж, байрандаа үлдэнэ.',
    'S_NOUNDO':'Excel-д макроны өөрчлөлтийг Ctrl+Z-ээр буцаах боломжгүй. Шаардлагатай бол файлаа хадгалаад үргэлжлүүлнэ үү.',
}

def fill(t):
    t = (t.replace('%DICT%', dict_lines).replace('%RULES%', rule_calls).replace('%RULESUBS%', rule_subs).replace('%DER%', der_lines).replace('%DASH%', dash_lines).replace('%NUMW%', numw).replace('%SUFS%', suf_s).replace('%SUFK%', suf_k)
          .replace('%PUBHEX%', PUBHEX).replace('%SRVHEX%', SRVHEX).replace('%TRIAL%', str(int(P.get('trialDays', 14))))
          .replace('%FONT%', P.get('font', 'Mongolian Baiti')).replace('%VERSION%', P['version'])
          .replace('%TITLE%', M(P.get('shortName', 'Монгол бичиг'))).replace('%CONTACT%', CONTACT))
    for k, v in S.items():
        t = t.replace('%' + k + '%', M(v))
    left = re.findall(r'%[A-Z_]+%', t)
    assert not left, left
    assert all(ord(c) < 128 for c in t)
    # VBA-ийн нэг мөр 1023 тэмдэгтээс урт бол тэр процедур хөрвүүлэгдэхгүй (MBU hex текст урт болгодог)
    long_lines = [l[:60] for l in t.split('\n') if len(l) > 1000]
    assert not long_lines, long_lines
    return t

for name, src in (('MongolBichigCore', CORE), ('MongolBichigWord', WORD), ('MongolBichigExcel', EXCEL)):
    with open(os.path.join(OUT, name + '.bas'), 'w', newline='\r\n', encoding='ascii') as f:
        f.write(fill(src))

BTN_SPELL = '          <button id="mbSpell" label="Зөв бичиг" size="large" imageMso="Spelling" onAction="MB_RibbonSpell" screentip="Кирилл текстийн зөв бичиг" supertip="Сонгосон (сонгоогүй бол бүх) кирилл текстийн алдаатай үгсийг олж, засах санал гаргана. Толь: mn_MN (Hunspell)."/>' + '\n' + \
    '          <button id="mbAutoCorrect" label="Автомат засвар" size="normal" imageMso="AutoCorrect" onAction="MB_RibbonAutoCorrect" screentip="Бичих явцад автоматаар засах" supertip="Түгээмэл алдааны жагсаалтыг Office-ийн автомат засварт (AutoCorrect) нэмэх эсвэл хасах. Нэмсний дараа алдаатай үг бичээд зай дарахад өөрөө засагдана."/>'

BTN_AUTOFIX = '          <toggleButton id="mbAutoFix" label="Бичих явцад засах" size="normal" imageMso="ReviewAcceptChange" getPressed="MB_AutoFixPressed" onAction="MB_RibbonAutoFix" screentip="Бичих явцад алдааг өөрөө засах" supertip="Кирилл үг бичээд зай, цэг дарахад алдаатай бөгөөд зөв хувилбар нь тодорхой байвал өөрөө солигдоно (жагсаалтаас үл хамааран бүх үгэнд). Ctrl+Z дарвал буцаж, тэр үгийг толинд нэмээд дахин засахгүй. Том үсгээр эхэлсэн үг (нэр) болон эргэлзээтэй үгэнд хүрэхгүй."/>'

BTN_UNDERLINE = '          <toggleButton id="mbUnderline" label="Доогуур зурах" size="normal" imageMso="Underline" getPressed="MB_UnderlinePressed" onAction="MB_RibbonUnderline" screentip="Бичих явцад алдааг доогуур зурах" supertip="Кирилл текстийн алдаатай үгийн доогуур улаан долгион зурна (Word-ын зөв бичгийн шалгагч шиг). Баримтад юу ч нэмэгдэхгүй — хэвлэх, хадгалахад харагдахгүй."/>'

def ctx_menus():
    out = []
    for k, mso in enumerate(('ContextMenuText', 'ContextMenuTextTable', 'ContextMenuList', 'ContextMenuHeading')):
        s = f'S{k}'
        items = [f'      <button id="mbSug{i}{s}" tag="{i}" getLabel="MB_SugLabel" getVisible="MB_SugVisible" onAction="MB_SugPick" insertBeforeMso="Cut"/>' for i in (1, 2, 3)]
        items.append(f'      <dynamicMenu id="mbSugMore{s}" tag="more" label="Бусад санал" getVisible="MB_SugVisible" getContent="MB_SugMore" insertBeforeMso="Cut"/>')
        items.append(f'      <button id="mbSugNone{s}" tag="none" label="(Санал олдсонгүй)" enabled="false" getVisible="MB_SugVisible" insertBeforeMso="Cut"/>')
        items.append(f'      <button id="mbSugAdd{s}" tag="add" label="Толинд нэмэх" getVisible="MB_SugVisible" onAction="MB_SugAdd" insertBeforeMso="Cut"/>')
        out.append(f'    <contextMenu idMso="{mso}">\n' + '\n'.join(items) + '\n    </contextMenu>')
    return '  <contextMenus>\n' + '\n'.join(out) + '\n  </contextMenus>\n'

BTN_REVIEW = '          <button id="mbReview" label="Шалгах үгс" size="normal" imageMso="ReviewShowAllComments" onAction="MB_RibbonReview" screentip="Алдаатай байж болох үгс" supertip="Үгийн сангаас олдоогүй тул дүрмээр таамаглаж хөрвүүлсэн үгсийг жагсааж харуулна. Буруу бичигдсэнийг засахад баримтад шууд солигдож, өөрийн үгийн санд хадгалагдана. Кирилл текст сонгоод дарвал хөрвүүлэхээс өмнө шалгана."/>'

# Дээд цэсэнд өөрийн «Монгол бичиг» таб (бусад нэмэлтийн табын хажууд): Хөрвүүлэх | Зөв бичиг | Лиценз
def ribbon(buttons, spell=BTN_SPELL, onload='', ctx=''):
    b = '\n'.join(buttons)
    name = P.get('shortName', 'Монгол бичиг')
    return f'''<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"{onload}>
  <ribbon>
    <tabs>
      <tab id="mbTab" label="{name}" keytip="MB">
        <group id="mbGroup" label="Хөрвүүлэх" image="mbicon">
{b}
        </group>
        <group id="mbSpellGroup" label="Зөв бичиг" imageMso="Spelling">
{spell}
        </group>
        <group id="mbLicGroup" label="{name}" image="mbicon">
{BTN_LIC}
        </group>
      </tab>
    </tabs>
  </ribbon>
{ctx}</customUI>
'''

BTN_CONV = '          <button id="mbConvert" label="Хөрвүүлэх" size="large" image="mbicon" onAction="MB_RibbonConvert" screentip="Монгол бичигт хөрвүүлэх" supertip="%s"/>'
BTN_ALL = '          <button id="mbConvertAll" label="Бүх баримт" size="normal" imageMso="SelectAll" onAction="MB_RibbonConvertAll" screentip="Бүх баримтыг хөрвүүлэх" supertip="Баримтын бүх кирилл текстийг монгол бичигт хөрвүүлнэ."/>'
BTN_VERT = '          <button id="mbVertical" label="Босоо" size="large" image="mbvert" onAction="MB_RibbonVertical" screentip="Босоо (зүүнээс баруун тийш)" supertip="Сонгосон текстийг (кирилл бол монгол бичигт хөрвүүлээд) босоо хайрцагт оруулж, монгол бичгийн журмаар босоо болгоно: эхний мөр ЗҮҮН талд. Хуудас, бусад мөр хэвтээгээрээ үлдэнэ — албан бичгийн загварт тохиромжтой. Хүснэгтийн нүд, бичвэрийн хайрцаг дотор дарвал тэр нүд/хайрцаг босоо ↔ хэвтээ болно."/>'
BTN_LIC = '          <button id="mbLicense" label="Лиценз" size="large" imageMso="AdpPrimaryKey" onAction="MB_RibbonLicense" screentip="Лиценз" supertip="Лицензийн төлөв харах, Gmail хаягаараа идэвхжүүлэх, хугацаа сунгасныг шинэчлэх. Офлайн түлхүүрээ хуулаад (Ctrl+C) дарахад ч идэвхжинэ."/>'

open(os.path.join(OUT, 'customUI-word.xml'), 'w', encoding='utf-8').write(
    ribbon([BTN_CONV % 'Сонгосон кирилл текстийг монгол бичигт хөрвүүлнэ. Сонгоогүй бол бүх баримтыг хөрвүүлэх эсэхийг асууна.', BTN_VERT, BTN_ALL, BTN_REVIEW], BTN_SPELL + '\n' + BTN_AUTOFIX + '\n' + BTN_UNDERLINE, ' onLoad="MB_RibbonLoad"', ctx_menus()))
open(os.path.join(OUT, 'customUI-excel.xml'), 'w', encoding='utf-8').write(
    ribbon([BTN_CONV % 'Сонгосон нүднүүдийн кирилл текстийг монгол бичигт хөрвүүлнэ. Томьёо: =MONGOL(A1)', BTN_REVIEW], onload=' onLoad="MB_RibbonLoadX"'))

print('dist/vba:', ', '.join(sorted(os.listdir(OUT))))
