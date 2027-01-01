Attribute VB_Name = "SKW_NameRules"
' =====================================================================
' Stationkeeper Tools: people's names, the rules (1.77.0; NC-2 of claude/stationkeeper-technical-editing-direction.md, "People's
' names: spelled right and the same way throughout"). The Stationkeeper app's Copy Review runs the same steps in the same order
' (namecheck.py): change both. test/fixtures/Names lists.txt and Names cases.txt are the app's own, and both answer them alike.
'   SKW_NrStart   the effort's people, the names kept as right and the proper nouns
'   SKW_NrPara    a paragraph's text, one after another
'   SKW_NrFind    the places: each a Dictionary (para, at, raw, fix or choices, why, pair)
' Close: the first or the last name is the same and the other is one letter off (two in a name of six letters or more; two
' letters swapped count as one). Two people on the lists are never taken for each other. A name on no list is compared with
' the other names in the document, and the form used most is offered. Nothing here touches a document: SKW_TeNames does.
' =====================================================================
Option Explicit

' Names in one group are one name: Bob and Robert. A name may be in more than one.
Private Const NICKNAMES As String = "Robert Bob Bobby Rob Robbie|William Bill Billy Will Willie Liam|Richard Rick Ricky Rich Dick|James Jim Jimmy Jamie|John Johnny Jack|Jonathan Jon|Joseph Joe Joey|Michael Mike Mikey " & _
    "Mick|Thomas Tom Tommy|Charles Charlie Chuck|Christopher Chris|Christine Christina Chris Chrissy Tina|Daniel Dan Danny|David Dave Davey|Edward Ed Eddie Ted Ned|Theodore Ted Teddy " & _
    "Theo|Anthony Tony|Andrew Andy Drew|Matthew Matt|Steven Steve|Stephen Steve|Kenneth Ken Kenny|Ronald Ron Ronnie|Donald Don Donnie|Gregory Greg|Jeffrey Jeff|Geoffrey Geoff Jeff|Lawrence " & _
    "Larry|Gerald Gerry Jerry|Jerome Jerry|Samuel Sam Sammy|Samantha Sam Sammy|Benjamin Ben Benny|Nicholas Nick Nicky|Alexander Alex Xander Sandy|Alexandra Alex Alexa Sandra Sandy|Patrick Pat " & _
    "Paddy|Patricia Pat Patty Trish Tricia|Timothy Tim Timmy|Peter Pete|Philip Phil|Phillip Phil|Raymond Ray|Walter Walt|Frederick Fred Freddie|Francis Frank|Franklin Frank|Albert Al Bert|Alan " & _
    "Al|Allen Al|Arthur Art|Zachary Zach Zack|Joshua Josh|Jacob Jake|Nathaniel Nathan Nate|Vincent Vince Vinny|Leonard Len Lenny Leo|Douglas Doug|Harold Hal Harry|Henry Hank Harry|Eugene " & _
    "Gene|Martin Marty|Russell Russ|Stanley Stan|Terrence Terry|Theresa Teresa Terry Tess|Elizabeth Liz Lizzie Beth Betty Betsy Eliza|Margaret Maggie Meg Peggy Marge|Katherine Kathy Kate Katie " & _
    "Kat|Catherine Cathy Cate Kate Katie|Kathleen Kathy Kate|Jennifer Jen Jenny|Jessica Jess Jessie|Rebecca Becky Becca|Deborah Debbie Deb|Debra Debbie Deb|Barbara Barb Babs|Susan Sue " & _
    "Susie|Susanna Sue Susie|Kimberly Kim|Victoria Vicky Vicki Tori|Cynthia Cindy|Pamela Pam|Judith Judy|Jacqueline Jackie|Abigail Abby|Amanda Mandy|Angela Angie|Veronica Ronnie|Virginia " & _
    "Ginny|Dorothy Dot Dottie|Josephine Josie Jo|Joanna Jo|Melissa Missy Mel|Melanie Mel|Gabriel Gabe|Gabrielle Gabby|Isabella Bella Izzy|Valerie Val|Maximilian Max|Dominic Dom|Sebastian " & _
    "Seb|Bradley Brad|Curtis Curt|Clifford Cliff|Clinton Clint|Mitchell Mitch|Randall Randy|Randolph Randy|Rodney Rod|Wesley Wes"
' Given names that say a pair of capitalized words is a person, when no list does (with every name above)
Private Const GIVEN As String = "Aaron Adam Adrian Aisha Aiden Alice Alicia Alison Allison Alyssa Amy Ana Andre Andrea Anita Ann Anna Anne Annie Antonio April Ashley Audrey Austin Barry Beatrice Bernard Beverly Blake " & _
    "Bonnie Brandon Brenda Brendan Brent Brett Brian Brianna Bridget Bruce Bryan Byron Caleb Cameron Candace Carl Carla Carlos Carmen Carol Caroline Carolyn Carrie Casey Cecilia Chad Chandra " & _
    "Charlotte Chelsea Cheryl Claire Clara Claudia Clayton Cody Colin Colleen Connie Connor Corey Courtney Craig Crystal Dale Damon Dana Darlene Darren Darryl Dawn Dean Deepak Denise Dennis " & _
    "Derek Diana Diane Diego Dolores Donna Doris Duane Dustin Dwight Dylan Earl Edith Eduardo Eileen Elaine Eleanor Elena Eli Elijah Ellen Emily Emma Eric Erica Erik Erin Ernest Ethan Eva Evan " & _
    "Evelyn Faith Felicia Felix Fernando Florence Gail Gary George Georgia Gina Glenn Gloria Gordon Grace Graham Grant Gwen Hannah Harvey Heather Hector Heidi Helen Herbert Holly Hope Howard " & _
    "Hugh Ian Ingrid Irene Isaac Ivan Jackson Jane Janet Janice Jared Jason Javier Jay Jean Jeanne Jeremy Jill Joan Joann Joanne Jodi Joel Jordan Jorge Jose Joyce Juan Juanita Judy Julia Julian " & _
    "Julie June Justin Karen Karl Katrina Kayla Keith Kelly Kelvin Kerry Kevin Kirk Kristen Kristin Kristina Kurt Kyle Lance Laura Lauren Laurie Leah Lee Leslie Lewis Linda Lindsay Lisa Lloyd " & _
    "Logan Lois Lori Louis Louise Lucas Lucy Luis Luke Lydia Lynn Madison Manuel Marc Marcia Marcus Maria Marian Marie Marilyn Mario Marion Marisa Marjorie Mark Marlene Marsha Marvin Mary " & _
    "Maureen Maurice May Megan Meghan Melinda Meredith Michele Michelle Miguel Mildred Miranda Miriam Molly Monica Morgan Nancy Naomi Natalie Natasha Neil Nicole Nina Noah Noel Nora Norma Norman " & _
    "Olivia Omar Oscar Owen Pablo Paige Paul Paula Paulina Pauline Pearl Pedro Perry Phyllis Priya Rachel Rafael Rajesh Ralph Ramon Raul Ravi Regina Renee Ricardo Rita Roberta Roberto Robin " & _
    "Robyn Roger Roland Rosa Rosemary Ross Roy Ruben Ruby Ruth Ryan Sally Sandra Sanjay Sara Sarah Scott Sean Seth Shane Shannon Sharon Shaun Shawn Sheila Shelby Shelly Sherry Shirley Sidney " & _
    "Simon Sofia Sonia Sophia Spencer Stacey Stacy Stella Stephanie Stuart Sunil Sylvia Tamara Tammy Tanya Tara Taylor Tiffany Todd Tracey Tracy Travis Trevor Troy Tyler Vanessa Vera Vernon " & _
    "Vickie Victor Vivian Wanda Warren Wayne Wendy Whitney Yolanda Yvette Yvonne"
' Given names that are also ordinary words, months or places: with these, two ordinary words are not a person (Grant Programs)
Private Const DOUBTFUL As String = "april art august austin bill charlotte chase chuck dale dawn dean don drew earl faith florence frank gene georgia grace grant hope jack jackson jean june logan madison mark may merit pat " & _
    "pearl ray rich rob rod ross ruby spencer sue virginia warren will"
Private Const TITLES As String = "mr ms mrs dr miss prof"
Private Const SUFFIXES As String = "jr sr ii iii iv"
Private Const PARTICLES As String = "de del della der den di da das do dos du la le van von bin al el ter ten y"
Private Const CAP_PARTICLES As String = "de del della di da du la le van von"
' The last word of a job title or a heading on a resume's top line: it is no person
Private Const NOT_PEOPLE As String = "engineer manager director lead leader architect analyst officer specialist president scientist technician administrator coordinator consultant developer designer resume personnel team " & _
    "office group program support expert chief executive assistant associate operator planner scheduler writer editor tester inspector supervisor controller counsel estimator instructor trainer " & _
    "vitae experience summary position services systems operations management engineering"
' The plain letter of each accented one: 192 to 255, then 256 to 383
Private Const PLAIN As String = "AAAAAAACEEEEIIIIDNOOOOO*OUUUUYTsaaaaaaaceeeeiiiidnooooo/ouuuuyty" & _
    "AaAaAaCcCcCcCcDdDdEeEeEeEeEeGgGgGgGgHhHhIiIiIiIiIiIiJjKkkLlLlLlLlLlNnNnNnnNnOoOoOoOoRrRrRrSsSsSsSsTtTtTtUuUuUuUuUuUuWwYyYZzZzZzs"
Private Const LETTERS As String = "A-Za-z\u00c0-\u00d6\u00d8-\u00f6\u00f8-\u024f"
Private Const HYPHENS As String = "\-\u2010\u2011\x1e"
Private Const MOST_MIDDLE As Long = 2

Private mNick As Object              ' a name -> "|bob|bobby|rob|", every name it goes with
Private mGiven As Object
Private mSpell As Object             ' lower-case word -> an ordinary word
Private mGivenWords As Object        ' the tests: these words are ordinary and no others
Private mRxWord As Object
' the people
Private mAll As Collection           ' each a Collection of forms: one person, every way the lists write the name
Private mByLast As Object, mByFirst As Object, mByWhole As Object, mLasts As Object, mWords As Object
Private mKeep As Object, mProper As Object
' the runs of capitalized words in the text read last: each word's place, kind (w a word, i an initial, t a title) and letters
Private pA() As Long, pB() As Long, pK() As String, pS() As String, pTaken() As Boolean, pN As Long
Private qFrom() As Long, qTo() As Long, qN As Long
' the runs with names on no list, kept until the document is read
Private tA() As Long, tB() As Long, tK() As String, tS() As String, tTaken() As Boolean, tUsed() As Boolean, tN As Long
Private rPara() As Long, rFrom() As Long, rTo() As Long, rN As Long
Private mText As Object              ' paragraph -> its text, when something in it is still to be looked at
Private mOut As Collection
Private mExact As Object             ' person -> the places the name is written as one of the lists' forms
Private mNear As Object              ' a word by itself -> the forms whose last name it is close to
Private mForms As Object             ' others: key -> name
Private wAt() As Long, wTo() As Long, wN As Long

Public Function SKW_NrList(ByVal nm As String) As String
    Select Case nm
        Case "NICKNAMES": SKW_NrList = NICKNAMES
        Case "GIVEN": SKW_NrList = GIVEN
        Case "DOUBTFUL": SKW_NrList = DOUBTFUL
        Case "TITLES": SKW_NrList = TITLES
        Case "SUFFIXES": SKW_NrList = SUFFIXES
        Case "PARTICLES": SKW_NrList = PARTICLES
        Case "CAP_PARTICLES": SKW_NrList = CAP_PARTICLES
        Case "NOT_PEOPLE": SKW_NrList = NOT_PEOPLE
        Case "PLAIN": SKW_NrList = PLAIN
    End Select
End Function

' ---------------------------------------------------------------------
' Words
' ---------------------------------------------------------------------
Private Function InList(ByVal list As String, ByVal w As String) As Boolean
    InList = InStr(" " & list & " ", " " & w & " ") > 0
End Function

' Lower case, no accents.
Private Function Fold(ByVal w As String) As String
    Dim i As Long, c As Long
    For i = 1 To Len(w)
        c = AscW(Mid$(w, i, 1))
        If c >= 192 And c < 384 And c <> 215 And c <> 247 Then Mid$(w, i, 1) = Mid$(PLAIN, c - 191, 1)
    Next
    Fold = LCase$(w)
End Function

' A name's letters alone: Smith-Jones, Smith Jones and SmithJones are one.
Public Function SKW_NrSquash(ByVal w As String) As String
    Dim v As Variant
    w = Fold(w)
    For Each v In Array("'", ChrW(8217), "-", ChrW(8208), ChrW(8209), ChrW(30), " ", ChrW(160), ".")
        If InStr(w, v) > 0 Then w = Replace(w, v, "")
    Next
    SKW_NrSquash = w
End Function

' A name as written, capitals and the kind of apostrophe, hyphen and space aside.
Public Function SKW_NrKey(ByVal t As String) As String
    t = Replace(Replace(Replace(t, ChrW(8208), "-"), ChrW(8209), "-"), ChrW(30), "-")
    t = Replace(Replace(t, ChrW(8217), "'"), ChrW(160), " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    SKW_NrKey = LCase$(Trim$(t))
End Function

Private Sub Ready()
    Dim g As Variant, w As Variant, x As Variant, a As String, b As String
    If Not mNick Is Nothing Then Exit Sub
    Set mRxWord = SKW_TeRx("[" & LETTERS & "]+(?:['\u2019" & HYPHENS & "][" & LETTERS & "]+)*")
    Set mGiven = CreateObject("Scripting.Dictionary")
    Set mNick = CreateObject("Scripting.Dictionary")
    For Each g In Split(NICKNAMES, "|")
        For Each w In Split(g, " ")
            a = Fold(w)
            mGiven(a) = 1
            If Not mNick.Exists(a) Then mNick(a) = "|"
            For Each x In Split(g, " ")
                b = Fold(x)
                If InStr(mNick(a), "|" & b & "|") = 0 Then mNick(a) = mNick(a) & b & "|"
            Next
        Next
    Next
    For Each w In Split(GIVEN, " ")
        mGiven(Fold(w)) = 1
    Next
End Sub

' How many letters apart, two swapped letters as one; most + 1 when more.
Private Function LettersOff(ByVal a As String, ByVal b As String, ByVal most As Long) As Long
    Dim i As Long, j As Long, la As Long, lb As Long, d() As Long, best As Long, v As Long, ca As String
    la = Len(a): lb = Len(b)
    LettersOff = most + 1
    If Abs(la - lb) > most Then Exit Function
    ReDim d(0 To la, 0 To lb)
    For j = 0 To lb: d(0, j) = j: Next
    For i = 1 To la
        d(i, 0) = i
        best = i
        ca = Mid$(a, i, 1)
        For j = 1 To lb
            v = d(i - 1, j - 1)
            If ca <> Mid$(b, j, 1) Then v = v + 1
            If d(i - 1, j) + 1 < v Then v = d(i - 1, j) + 1
            If d(i, j - 1) + 1 < v Then v = d(i, j - 1) + 1
            If i > 1 And j > 1 Then
                If ca = Mid$(b, j - 1, 1) And Mid$(a, i - 1, 1) = Mid$(b, j, 1) Then
                    If d(i - 2, j - 2) + 1 < v Then v = d(i - 2, j - 2) + 1
                End If
            End If
            d(i, j) = v
            If v < best Then best = v
        Next
        If best > most + 1 Then Exit Function              ' no later line can come back from here
    Next
    If d(la, lb) <= most Then LettersOff = d(la, lb)
End Function

' 1 or 2 when a is b misspelled, else 0.
Private Function Off(ByVal a As String, ByVal b As String) As Long
    Dim n As Long, most As Long
    If a = b Then Exit Function
    n = IIf(Len(a) < Len(b), Len(a), Len(b))
    If n < 2 Then Exit Function
    most = IIf(n >= 6, 2, 1)
    n = LettersOff(a, b, most)
    If n <= most Then Off = n
End Function

' Word's own dictionary for an ordinary word.
Private Function Known(ByVal w As String) As Boolean
    If Not mGivenWords Is Nothing Then Known = mGivenWords.Exists(w): Exit Function
    If mSpell Is Nothing Then Set mSpell = CreateObject("Scripting.Dictionary")
    If Not mSpell.Exists(w) Then
        On Error Resume Next
        mSpell(w) = Application.CheckSpelling(w)
        If Err.Number <> 0 Then mSpell(w) = True
        On Error GoTo 0
    End If
    Known = mSpell(w)
End Function

' Tests: the ordinary words, or Nothing for Word's own.
Public Function SKW_NrSpeller(ByVal words As Object) As Boolean
    Set mGivenWords = words
    SKW_NrSpeller = True
End Function

' ---------------------------------------------------------------------
' Reading
' ---------------------------------------------------------------------
Private Function Cap(ByVal w As String) As Boolean
    Cap = Left$(w, 1) <> LCase$(Left$(w, 1))
End Function

' Only spaces from a up to b (from 0), and at least one.
Private Function AllGap(ByVal t As String, ByVal a As Long, ByVal b As Long) As Boolean
    Dim i As Long, c As String
    For i = a + 1 To b
        c = Mid$(t, i, 1)
        If c <> " " And c <> ChrW(160) Then Exit Function
    Next
    AllGap = b > a
End Function

Private Sub EndRun(ByRef open1 As Long)
    If open1 >= 0 Then
        If qN > UBound(qFrom) Then ReDim Preserve qFrom(0 To qN * 2): ReDim Preserve qTo(0 To qN * 2)
        qFrom(qN) = open1: qTo(qN) = pN - 1
        qN = qN + 1
    End If
    open1 = -1
End Sub

' The runs of capitalized words in t. A small word, a number or any mark ends a run; de la in Anna de la Cruz does not, and
' goes with the word after it.
Private Sub Runs(ByVal t As String)
    Dim m As Object, a As Long, b As Long, w As String, low As String, tail As Boolean, joined As Boolean, open1 As Long, last As Long, held As Long, k As String, c As Boolean
    ReDim qFrom(0 To 15): ReDim qTo(0 To 15)
    ReDim pA(0 To 31): ReDim pB(0 To 31): ReDim pK(0 To 31): ReDim pS(0 To 31)
    pN = 0: qN = 0: open1 = -1: last = -1: held = -1
    For Each m In mRxWord.Execute(t)
        a = m.FirstIndex: w = m.Value
        b = a + Len(w)
        tail = False
        If Len(w) > 2 Then
            If LCase$(Right$(w, 1)) = "s" Then tail = (Mid$(w, Len(w) - 1, 1) = "'" Or Mid$(w, Len(w) - 1, 1) = ChrW(8217))
        End If
        If tail Then b = b - 2: w = Left$(w, Len(w) - 2)
        c = Cap(w)
        joined = False
        If last >= 0 Then
            If a > last Then
                joined = AllGap(t, last, a)
            ElseIf open1 >= 0 Then
                If pK(pN - 1) = "i" Then joined = (Mid$(t, last, 1) = ".")
            End If
        End If
        If Not joined Then EndRun open1: held = -1
        low = LCase$(w)
        If open1 >= 0 And Not tail Then
            If pK(pN - 1) <> "t" Then
                If InList(IIf(c, CAP_PARTICLES, PARTICLES), low) Then
                    If held < 0 Then held = a
                    last = b
                    GoTo NextWord
                End If
            End If
        End If
        If Not c Then
            EndRun open1
            held = -1: last = -1
            GoTo NextWord
        End If
        k = "w"
        If InList(TITLES, low) Then
            k = "t"
        ElseIf Len(w) = 1 Then
            k = "i"
        End If
        If k <> "w" And Mid$(t, b + 1, 1) = "." Then b = b + 1
        If k = "t" Then EndRun open1
        If pN > UBound(pA) Then
            ReDim Preserve pA(0 To pN * 2): ReDim Preserve pB(0 To pN * 2): ReDim Preserve pK(0 To pN * 2): ReDim Preserve pS(0 To pN * 2)
        End If
        If open1 < 0 Then open1 = pN
        If held >= 0 Then a = held
        pA(pN) = a: pB(pN) = b: pK(pN) = k: pS(pN) = SKW_NrSquash(Mid$(t, a + 1, b - a))
        pN = pN + 1
        held = -1
        last = IIf(tail, -1, b)
NextWord:
    Next
    EndRun open1
    ReDim pTaken(0 To pN)
End Sub

' What words from to to1 of the text read last say as a name.
Private Function NameOf(ByVal t As String, ByVal from1 As Long, ByVal to1 As Long) As Object
    Dim n As Object, i As Long, s As String, whole As String
    Set n = CreateObject("Scripting.Dictionary")
    n("text") = Mid$(t, pA(from1) + 1, pB(to1) - pA(from1))
    n("key") = SKW_NrKey(n("text"))
    n("first") = pS(from1): n("last") = pS(to1)
    For i = from1 To to1
        whole = whole & pS(i)
        If i > from1 And i < to1 Then s = s & IIf(Len(s) > 0, "|", "") & pK(i) & pS(i)
    Next
    n("mids") = s: n("whole") = whole
    Set NameOf = n
End Function

Private Function TitleCase(ByVal s As String) As String
    Dim m As Object, w As String
    For Each m In SKW_TeRx("[" & LETTERS & "]+").Execute(s)
        w = m.Value
        Mid$(s, m.FirstIndex + 1, Len(w)) = Left$(w, 1) & LCase$(Mid$(w, 2))
    Next
    TitleCase = s
End Function

Private Function Bare(ByVal s As String) As String
    Do While Len(s) > 0 And (Left$(s, 1) = " " Or Left$(s, 1) = ".")
        s = Mid$(s, 2)
    Loop
    Do While Len(s) > 0 And (Right$(s, 1) = " " Or Right$(s, 1) = ".")
        s = Left$(s, Len(s) - 1)
    Loop
    Bare = LCase$(s)
End Function

Private Function WordsIn(ByVal s As String) As Long
    s = Trim$(s)
    If Len(s) > 0 Then WordsIn = UBound(Split(s, " ")) + 1
End Function

' A list's line as a name, its title and credentials set aside; Nothing when it is not a person's name (a file's name, a job
' title, one word).
Private Function Person(ByVal s As String) As Object
    Dim v As Variant, n As Object, a As Long, b As Long, rest As String, before As String
    s = SKW_TeRx("\([^)]*\)|[""\u201c][^""\u201d]*[""\u201d]").Replace(s, " ")
    s = Trim$(SKW_TeRx("\s+").Replace(s, " "))
    If Len(s) = 0 Then Exit Function
    v = Split(s, ",")
    s = Trim$(v(0))
    If UBound(v) > 0 Then
        If InStr(s, " ") = 0 And WordsIn(v(1)) <= 3 And Not InList(SUFFIXES, SKW_NrSquash(v(1))) Then s = Trim$(v(1)) & " " & s    ' Tanner, Robert
    End If
    If SKW_TeRx("[^" & LETTERS & " .'\u2019\u00a0\-\u2010\u2011]").Test(s) Then Exit Function
    Runs s
    If qN <> 1 Then Exit Function
    a = qFrom(0): b = qTo(0)
    If pK(a) = "t" Then a = a + 1
    If b - a + 1 > 2 Then
        If InList(SUFFIXES, pS(b)) Then b = b - 1
    End If
    If b - a + 1 < 2 Or b - a + 1 > 2 + MOST_MIDDLE Then Exit Function
    If pK(a) <> "w" Or pK(b) <> "w" Then Exit Function
    rest = Bare(Mid$(s, pB(b) + 1)): before = Bare(Left$(s, pA(a)))
    If Len(rest) > 0 And Not InList(SUFFIXES, rest) Then Exit Function
    If Len(before) > 0 And Not InList(TITLES, before) Then Exit Function
    Set n = NameOf(s, a, b)
    If InList(NOT_PEOPLE, n("last")) Or InList(NOT_PEOPLE, n("first")) Then Exit Function
    n("lastw") = Mid$(s, pA(b) + 1, pB(b) - pA(b))
    n("caps") = (n("text") = UCase$(n("text")))
    If n("caps") Then n("text") = TitleCase(n("text")): n("lastw") = TitleCase(n("lastw"))
    Set Person = n
End Function

' ---------------------------------------------------------------------
' The lists' people
' ---------------------------------------------------------------------
Private Function IsNick(ByVal a As String, ByVal b As String) As Boolean
    If a = b Then IsNick = True: Exit Function
    If mNick.Exists(a) Then IsNick = InStr(mNick(a), "|" & b & "|") > 0
End Function

Private Function MidsAgree(ByVal a As String, ByVal b As String) As Boolean
    Dim x As Variant, y As Variant, i As Long
    MidsAgree = True
    If Len(a) = 0 Or Len(b) = 0 Then Exit Function
    x = Split(a, "|"): y = Split(b, "|")
    For i = 0 To IIf(UBound(x) < UBound(y), UBound(x), UBound(y))
        If Mid$(x(i), 2, 1) <> Mid$(y(i), 2, 1) Then MidsAgree = False
        If Left$(x(i), 1) = "w" And Left$(y(i), 1) = "w" And x(i) <> y(i) Then MidsAgree = False
    Next
End Function

' One person, however evenly written.
Private Function Same(ByVal a As Object, ByVal b As Object) As Boolean
    If a("whole") = b("whole") Then Same = True: Exit Function
    If a("last") <> b("last") Then Exit Function
    If IsNick(a("first"), b("first")) Then Same = MidsAgree(a("mids"), b("mids"))
End Function

Private Sub Under(ByVal d As Object, ByVal k As String, ByVal f As Object)
    If Not d.Exists(k) Then d.Add k, New Collection
    d(k).Add f
End Sub

Private Function MidCount(ByVal f As Object) As Long
    If Len(f("mids")) > 0 Then MidCount = UBound(Split(f("mids"), "|")) + 1
End Function

' people: rows with name and from, in the lists' order. keep: rows with name. proper: a Dictionary whose keys are proper nouns.
' Returns how many people the lists name.
Public Function SKW_NrStart(ByVal people As Collection, ByVal keep As Collection, ByVal proper As Object) As Long
    Dim r As Object, n As Object, f As Object, forms As Collection, byKey As Object, groups As Collection, g As Collection, hit As Collection, hits As Long, m As Long, ok As Boolean
    Dim from1 As String, seen As Object, v As Variant, w As Variant, k As Variant
    Ready
    Set mAll = New Collection
    Set mByLast = CreateObject("Scripting.Dictionary"): Set mByFirst = CreateObject("Scripting.Dictionary"): Set mByWhole = CreateObject("Scripting.Dictionary")
    Set mLasts = CreateObject("Scripting.Dictionary"): Set mWords = CreateObject("Scripting.Dictionary")
    Set mKeep = CreateObject("Scripting.Dictionary"): Set mProper = CreateObject("Scripting.Dictionary")
    Set mText = CreateObject("Scripting.Dictionary"): Set mExact = CreateObject("Scripting.Dictionary"): Set mNear = CreateObject("Scripting.Dictionary")
    Set mOut = New Collection
    tN = 0: rN = 0
    ReDim tA(0 To 255): ReDim tB(0 To 255): ReDim tK(0 To 255): ReDim tS(0 To 255): ReDim tTaken(0 To 255)
    ReDim rPara(0 To 127): ReDim rFrom(0 To 127): ReDim rTo(0 To 127)
    For Each r In keep
        mKeep(SKW_NrKey(SKW_TeGet(r, "name"))) = 1
    Next
    For Each k In proper.Keys
        mProper(SKW_NrSquash(k)) = 1
    Next
    Set forms = New Collection
    Set byKey = CreateObject("Scripting.Dictionary")
    For Each r In people
        Set n = Person(SKW_TeGet(r, "name"))
        If Not n Is Nothing Then
            from1 = SKW_TeGet(r, "from")
            If Not byKey.Exists(n("key")) Then
                n("from") = IIf(Len(from1) > 0, from1, "the effort's lists")
                forms.Add n
                Set byKey(n("key")) = n
            Else
                Set f = byKey(n("key"))
                If f("caps") And Not n("caps") Then f("text") = n("text"): f("lastw") = n("lastw"): f("caps") = False
                If Len(from1) > 0 And InStr("|" & f("from") & "|", "|" & from1 & "|") = 0 Then f("from") = f("from") & "|" & from1
            End If
        End If
    Next
    ' the fullest first, so John A. and John B. stay two people and a plain John is his own
    Set groups = New Collection
    For m = MOST_MIDDLE To 0 Step -1
        For Each f In forms
            If MidCount(f) = m Then
                hits = 0
                For Each g In groups
                    ok = True
                    For Each n In g
                        If Not Same(f, n) Then ok = False: Exit For
                    Next
                    If ok Then hits = hits + 1: Set hit = g
                Next
                If hits <> 1 Then Set hit = New Collection: groups.Add hit: f("g") = groups.Count Else f("g") = hit(1)("g")
                hit.Add f
            End If
        Next
    Next
    Set seen = CreateObject("Scripting.Dictionary")        ' people, and each one's forms, in the lists' order
    For Each f In forms
        If Not seen.Exists(f("g")) Then
            Set g = New Collection
            mAll.Add g
            seen(f("g")) = mAll.Count
        End If
        f("who") = seen(f("g"))
        mAll(f("who")).Add f
    Next
    For Each g In mAll
        For Each f In g
            Under mByLast, f("last"), f
            Under mByWhole, f("whole"), f
            If mNick.Exists(f("first")) Then
                For Each w In Split(mNick(f("first")), "|")
                    If Len(w) > 0 Then Under mByFirst, CStr(w), f
                Next
            Else
                Under mByFirst, f("first"), f
            End If
            mWords(f("first")) = 1: mWords(f("last")) = 1
            For Each v In Split(f("mids"), "|")
                If Len(v) > 1 Then mWords(Mid$(v, 2)) = 1
            Next
            If Not mLasts.Exists(f("last")) Then mLasts.Add f("last"), f
        Next
    Next
    SKW_NrStart = mAll.Count
End Function

' The numbers in d's keys, the smallest first.
Private Function InOrder(ByVal d As Object) As Collection
    Dim i As Long, out As New Collection
    If d.Count > 0 Then
        For i = 1 To mAll.Count
            If d.Exists(i) Then out.Add i
        Next
    End If
    Set InOrder = out
End Function

Private Function SamePeople(ByVal n As Object) As Collection
    Dim d As Object, f As Object
    Set d = CreateObject("Scripting.Dictionary")
    If mByWhole.Exists(n("whole")) Then
        For Each f In mByWhole(n("whole"))
            d(f("who")) = 1
        Next
    End If
    If mByLast.Exists(n("last")) Then
        For Each f In mByLast(n("last"))
            If Same(n, f) Then d(f("who")) = 1
        Next
    End If
    Set SamePeople = InOrder(d)
End Function

' The people n is a misspelling of, the nearest.
Private Function ClosePeople(ByVal n As Object) As Collection
    Dim d As Object, f As Object, best As Long
    Set d = CreateObject("Scripting.Dictionary")
    best = 9
    If mByLast.Exists(n("last")) Then
        For Each f In mByLast(n("last"))
            Nearer d, best, n, f, "first"
        Next
        If d.Count > 0 And Not mGiven.Exists(n("first")) Then
            If Known(n("first")) Then d.RemoveAll: best = 9
        End If
    End If
    If mByFirst.Exists(n("first")) Then
        If Not InList(DOUBTFUL, n("first")) Then
            For Each f In mByFirst(n("first"))
                Nearer d, best, n, f, "last"
            Next
        ElseIf Not Known(n("last")) Then
            For Each f In mByFirst(n("first"))
                Nearer d, best, n, f, "last"
            Next
        End If
    End If
    Set ClosePeople = InOrder(d)
End Function

Private Sub Nearer(ByVal d As Object, ByRef best As Long, ByVal n As Object, ByVal f As Object, ByVal part As String)
    Dim x As Long
    x = Off(n(part), f(part))
    If x = 0 Or x > best Then Exit Sub
    If Not MidsAgree(n("mids"), f("mids")) Then Exit Sub
    If x < best Then d.RemoveAll: best = x
    d(f("who")) = 1
End Sub

' ---------------------------------------------------------------------
' The check
' ---------------------------------------------------------------------
Private Function Lists(ByVal from1 As String) As String
    Dim v As Variant, i As Long
    v = Split(from1, "|")
    Lists = v(0)
    For i = 1 To UBound(v)
        Lists = Lists & IIf(i = UBound(v), " and ", ", ") & v(i)
    Next
End Function

Private Function Times(ByVal n As Long) As String
    Times = IIf(n = 1, "once", n & " times")
End Function

' choices: the forms to pick from, "|" between them, or "" when fixTo is the one right spelling.
Private Sub AddPlace(ByVal para As Long, ByVal a As Long, ByVal b As Long, ByVal t As String, ByVal fixTo As String, ByVal choices As String, ByVal why As String, ByVal pair As Boolean)
    Dim raw As String, x As Object
    raw = Mid$(t, a + 1, b - a)
    If mKeep.Exists(SKW_NrKey(raw)) Then Exit Sub
    If raw = UCase$(raw) Then fixTo = UCase$(fixTo): choices = UCase$(choices)
    If Len(choices) = 0 And fixTo = raw Then Exit Sub
    Set x = CreateObject("Scripting.Dictionary")
    x("para") = para: x("at") = a: x("raw") = raw
    x("fix") = IIf(Len(choices) > 0, "", fixTo): x("choices") = choices: x("why") = why: x("pair") = pair
    mOut.Add x
End Sub

' "John Smith (Resumes), Joan Smith (the Author List)", or the forms themselves with "|" between them.
Private Function Named(ByVal forms As Collection, ByVal where As Boolean, Optional ByVal part As String = "text") As String
    Dim f As Object
    For Each f In forms
        If where Then
            Named = Named & IIf(Len(Named) > 0, ", ", "") & f("text") & " (" & Lists(f("from")) & ")"
        Else
            Named = Named & IIf(Len(Named) > 0, "|", "") & f(part)
        End If
    Next
End Function

Private Function Ways(ByVal forms As Collection) As String
    Ways = "The effort's lists write this name more than one way: " & Named(forms, True) & "."
End Function

' A place that means these people, written another way.
Private Sub Offer(ByVal para As Long, ByVal a As Long, ByVal b As Long, ByVal t As String, ByVal who As Collection)
    Dim forms As New Collection, w As Variant, f As Object
    For Each w In who
        For Each f In mAll(w)
            forms.Add f
        Next
    Next
    If forms.Count = 1 Then
        AddPlace para, a, b, t, forms(1)("text"), "", forms(1)("text") & " is on " & Lists(forms(1)("from")) & ".", False
    ElseIf who.Count = 1 Then
        AddPlace para, a, b, t, "", Named(forms, False), Ways(forms), False
    Else
        AddPlace para, a, b, t, "", Named(forms, False), "Close to more than one name: " & Named(forms, True) & ".", False
    End If
End Sub

' The name that starts at a word of the run, the longest first. Returns how many words it takes.
Private Function NamesAt(ByVal para As Long, ByVal t As String, ByVal at As Long, ByVal hi As Long, ByVal close1 As Boolean) As Long
    Dim mids As Long, j As Long, k As Long, ok As Boolean, n As Object, who As Collection, f As Object, exact As Boolean, whole As String
    If pK(at) <> "w" Or pTaken(at) Then Exit Function
    For mids = MOST_MIDDLE To 0 Step -1
        j = at + mids + 1
        ok = (j <= hi)
        If ok Then ok = (pK(j) = "w")
        If ok Then
            whole = ""
            For k = at To j
                If pTaken(k) Then ok = False
                If k < j And pK(k) = "t" Then ok = False
                If close1 And k > at And k < j And pK(k) <> "i" Then ok = False
                whole = whole & pS(k)
            Next
        End If
        If ok Then                                         ' no name on the lists shares a part with it
            ok = mByLast.Exists(pS(j))
            If Not ok Then If close1 Then ok = mByFirst.Exists(pS(at)) Else ok = mByWhole.Exists(whole)
        End If
        If ok Then
            Set n = NameOf(t, at, j)
            If close1 Then Set who = ClosePeople(n) Else Set who = SamePeople(n)
            If who.Count > 0 Then
                For k = at To j
                    pTaken(k) = True
                Next
                exact = False
                If Not close1 And who.Count = 1 Then
                    For Each f In mAll(who(1))
                        If f("key") = n("key") Then exact = True
                    Next
                End If
                If exact Then
                    If mAll(who(1)).Count > 1 And Not mKeep.Exists(n("key")) Then
                        If Not mExact.Exists(who(1)) Then mExact.Add who(1), New Collection
                        mExact(who(1)).Add Array(para, pA(at), pB(j), n("key"))
                        mText(para) = t
                    End If
                ElseIf close1 Or who.Count = 1 Then
                    Offer para, pA(at), pB(j), t, who
                End If
                NamesAt = mids + 2
                Exit Function
            End If
        End If
    Next
End Function

Private Sub LastAlone(ByVal para As Long, ByVal t As String, ByVal at As Long, ByVal lo As Long, ByVal hi As Long)
    Dim w As String, titled As Boolean, k As String, forms As Collection, f As Object, words As String, n As Long
    w = Mid$(t, pA(at) + 1, pB(at) - pA(at))
    If at > lo Then
        If pK(at - 1) = "t" Then
            titled = (at = hi)
            If Not titled Then titled = (pK(at + 1) <> "w")
        End If
    End If
    If Not titled And (Len(pS(at)) < 5 Or w = UCase$(w)) Then Exit Sub
    k = pS(at) & IIf(titled, "|t", "")
    If Not mNear.Exists(k) Then mNear.Add k, LastsNear(pS(at), titled)
    Set forms = mNear(k)
    If forms.Count = 0 Then Exit Sub
    If Not titled Then
        If SomeoneElse(at, lo, hi) Then Exit Sub
    End If
    For Each f In forms
        If InStr("|" & words & "|", "|" & f("lastw") & "|") = 0 Then words = words & IIf(n > 0, "|", "") & f("lastw"): n = n + 1
    Next
    If n = 1 Then
        AddPlace para, pA(at), pB(at), t, words, "", forms(1)("text") & " is on " & Lists(forms(1)("from")) & ".", False
    Else
        AddPlace para, pA(at), pB(at), t, "", words, "Close to more than one name: " & Named(forms, True) & ".", False
    End If
End Sub

' Part of another person's name: a given name before it (Paul Tannor), or a name that is no word after it.
Private Function SomeoneElse(ByVal at As Long, ByVal lo As Long, ByVal hi As Long) As Boolean
    If at > lo Then
        If pK(at - 1) = "w" And mGiven.Exists(pS(at - 1)) Then SomeoneElse = True: Exit Function
    End If
    If at < hi Then
        If pK(at + 1) = "w" Then SomeoneElse = Not Known(pS(at + 1))
    End If
End Function

Private Function LastsNear(ByVal sq As String, ByVal titled As Boolean) As Collection
    Dim x As Variant, d As Long, best As Long, got As Collection
    Set got = New Collection
    Set LastsNear = got
    If mWords.Exists(sq) Or mLasts.Exists(sq) Then Exit Function
    If Not titled Then
        If mGiven.Exists(sq) Or mProper.Exists(sq) Then Exit Function
        If Right$(sq, 1) = "s" Then
            If mLasts.Exists(Left$(sq, Len(sq) - 1)) Then Exit Function
            If Right$(sq, 2) = "es" Then If mLasts.Exists(Left$(sq, Len(sq) - 2)) Then Exit Function
        End If
    End If
    best = 9
    For Each x In mLasts.Keys
        d = Off(sq, x)
        If d > 0 And d <= best And (d = 1 Or Left$(sq, 1) = Left$(x, 1)) Then
            If d < best Then Set got = New Collection: best = d
            got.Add mLasts(x)
        End If
    Next
    If got.Count > 0 And Not titled Then
        If Known(sq) Then Exit Function                    ' an ordinary word; asked last, because Word takes its time
    End If
    Set LastsNear = got
End Function

' One paragraph: the lists' names in it, then misspelled ones, then last names by themselves. What is left waits for SKW_NrFind.
Public Sub SKW_NrPara(ByVal para As Long, ByVal t As String)
    Dim q As Long, at As Long, n As Long, pass As Long, left1 As Long, size1 As Long
    Runs t
    For q = 0 To qN - 1
        If mAll.Count > 0 Then
            For pass = 0 To 1
                at = qFrom(q)
                Do While at < qTo(q)
                    n = NamesAt(para, t, at, qTo(q), pass = 1)
                    at = at + IIf(n > 0, n, 1)
                Loop
            Next
            For at = qFrom(q) To qTo(q)
                If Not pTaken(at) And pK(at) = "w" Then LastAlone para, t, at, qFrom(q), qTo(q)
            Next
        End If
        left1 = 0
        For at = qFrom(q) To qTo(q)
            If pK(at) = "w" And Not pTaken(at) Then left1 = left1 + 1
        Next
        If left1 > 1 Then
            If tN + qTo(q) - qFrom(q) + 1 > UBound(tA) Then
                size1 = (tN + qTo(q) - qFrom(q) + 1) * 2
                ReDim Preserve tA(0 To size1): ReDim Preserve tB(0 To size1): ReDim Preserve tK(0 To size1): ReDim Preserve tS(0 To size1): ReDim Preserve tTaken(0 To size1)
            End If
            If rN > UBound(rPara) Then ReDim Preserve rPara(0 To rN * 2): ReDim Preserve rFrom(0 To rN * 2): ReDim Preserve rTo(0 To rN * 2)
            rPara(rN) = para: rFrom(rN) = tN
            For at = qFrom(q) To qTo(q)
                tA(tN) = pA(at): tB(tN) = pB(at): tK(tN) = pK(at): tS(tN) = pS(at): tTaken(tN) = pTaken(at)
                tN = tN + 1
            Next
            rTo(rN) = tN - 1
            rN = rN + 1
            mText(para) = t
        End If
    Next
End Sub

' A person the lists write more than one way: fine while the draft keeps to one of them.
Private Sub Mixed()
    Dim who As Variant, x As Variant, k As String, two As Boolean
    For Each who In mExact.Keys
        k = "": two = False
        For Each x In mExact(who)
            If Len(k) > 0 And x(3) <> k Then two = True
            k = x(3)
        Next
        If two Then
            For Each x In mExact(who)
                AddPlace x(0), x(1), x(2), mText(x(0)), "", Named(mAll(who), False), Ways(mAll(who)), True
            Next
        End If
    Next
End Sub

' ---------------------------------------------------------------------
' Names on no list, against each other
' ---------------------------------------------------------------------
Private Sub PutName(ByVal r As Long, ByVal at As Long, ByVal j As Long)
    Dim n As Object, i As Long, s As String, whole As String, t As String
    t = Mid$(mText(rPara(r)), tA(at) + 1, tB(j) - tA(at))
    For i = at To j
        tUsed(i) = True
        whole = whole & tS(i)
        If i > at And i < j Then s = s & IIf(Len(s) > 0, "|", "") & tK(i) & tS(i)
    Next
    If Not mForms.Exists(SKW_NrKey(t)) Then
        Set n = CreateObject("Scripting.Dictionary")
        n("text") = t: n("key") = SKW_NrKey(t): n("first") = tS(at): n("last") = tS(j): n("mids") = s: n("whole") = whole
        Set n("places") = New Collection
        mForms.Add n("key"), n
    End If
    mForms(SKW_NrKey(t))("places").Add Array(r, at, j)
End Sub

' Each two-word name of run r, initials between; full: one whole word between.
Private Sub Windows1(ByVal r As Long, ByVal full As Boolean)
    Dim at As Long, j As Long, words As Long
    wN = 0
    ReDim wAt(0 To rTo(r) - rFrom(r) + 1): ReDim wTo(0 To rTo(r) - rFrom(r) + 1)
    For at = rFrom(r) To rTo(r)
        If tK(at) = "w" And Not tTaken(at) Then
            words = 0
            For j = at + 1 To rTo(r)
                If tTaken(j) Or tK(j) = "t" Or j - at > MOST_MIDDLE + 1 Then Exit For
                If tK(j) = "w" Then
                    If words = IIf(full, 1, 0) Then
                        wAt(wN) = at: wTo(wN) = j
                        wN = wN + 1
                        Exit For
                    End If
                    words = words + 1
                End If
            Next
        End If
    Next
End Sub

Private Sub Others()
    Dim r As Long, i As Long, at As Long, j As Long, ok As Boolean, pairs As Object, f As Object, k As Variant, p As Variant, kept As Collection, byLast As Object, byFirst As Object, x As Variant
    If rN = 0 Then Exit Sub
    Set mForms = CreateObject("Scripting.Dictionary")
    ReDim tUsed(0 To tN)
    For r = 0 To rN - 1                                    ' a given name or a title says who is a person
        Windows1 r, False
        For i = 0 To wN - 1
            at = wAt(i): j = wTo(i)
            If Not tUsed(at) And Not InList(SUFFIXES, tS(j)) Then
                ok = mGiven.Exists(tS(at))
                If Not ok And at > rFrom(r) Then ok = (tK(at - 1) = "t")
                If ok Then PutName r, at, j
            End If
        Next
    Next
    If mForms.Count = 0 Then Exit Sub
    Set pairs = CreateObject("Scripting.Dictionary")
    For Each k In mForms.Keys
        pairs(mForms(k)("first") & "|" & mForms(k)("last")) = 1
    Next
    For r = 0 To rN - 1                                    ' John Robert Smith, when John Smith is there too
        Windows1 r, True
        For i = 0 To wN - 1
            at = wAt(i): j = wTo(i)
            If pairs.Exists(tS(at) & "|" & tS(j)) Then
                For Each k In mForms.Keys
                    Set f = mForms(k)
                    ok = False
                    For Each p In f("places")
                        If p(0) = r And p(1) <= j And p(2) >= at Then ok = True
                    Next
                    If ok Then
                        Set kept = New Collection
                        For Each p In f("places")
                            If Not (p(0) = r And p(1) <= j And p(2) >= at) Then kept.Add p
                        Next
                        Set f("places") = kept
                    End If
                Next
                PutName r, at, j
            End If
        Next
    Next
    Set byLast = CreateObject("Scripting.Dictionary"): Set byFirst = CreateObject("Scripting.Dictionary")
    For Each k In mForms.Keys
        Set f = mForms(k)
        If f("places").Count > 0 Then
            If Not byLast.Exists(f("last")) Then byLast.Add f("last"), CreateObject("Scripting.Dictionary")
            byLast(f("last"))(f("first")) = 1
            If Not byFirst.Exists(f("first")) Then byFirst.Add f("first"), CreateObject("Scripting.Dictionary")
            byFirst(f("first"))(f("last")) = 1
        End If
    Next
    For r = 0 To rN - 1                                    ' the same names with no title, or a misspelled first name
        Windows1 r, False
        For i = 0 To wN - 1
            at = wAt(i): j = wTo(i)
            If Not tUsed(at) And Not tUsed(j) Then
                ok = False
                If byLast.Exists(tS(j)) Then
                    For Each x In byLast(tS(j)).Keys
                        If x = tS(at) Then
                            ok = True
                        ElseIf Off(tS(at), x) > 0 Then
                            If Not Known(tS(at)) Then ok = True
                        End If
                        If ok Then Exit For
                    Next
                End If
                If Not ok And byFirst.Exists(tS(at)) Then
                    For Each x In byFirst(tS(at)).Keys
                        If Off(tS(j), x) > 0 Then ok = True: Exit For
                    Next
                End If
                If ok Then PutName r, at, j
            End If
        Next
    Next
    PairUp
End Sub

' Each name against the ones like it: the form used most is offered; with a tie, both are listed to pick from.
Private Sub PairUp()
    Dim names() As Object, arr() As String, n As Long, i As Long, k As Variant, f As Object, g As Object, idx As Object, m As Variant, key1 As Variant, best As Long, w As Variant
    Dim tie As Boolean, a As Object, b As Object, why As String, p As Variant, r As Long, keys1 As Collection
    ReDim arr(1 To mForms.Count)
    For Each k In mForms.Keys
        If mForms(k)("places").Count > 0 Then
            n = n + 1
            p = mForms(k)("places")(1)
            arr(n) = Format$(p(1), "0000000000") & "|" & k        ' words are numbered through the whole document
        End If
    Next
    If n < 2 Then Exit Sub
    ReDim Preserve arr(1 To n)
    SKW_TeSortDown arr, 1, n
    ReDim names(1 To n)
    Set idx = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        Set names(i) = mForms(Mid$(arr(n + 1 - i), 12))
        Set f = names(i)
        Under2 idx, "l|" & f("last"), i
        Under2 idx, "w|" & f("whole"), i
        If mNick.Exists(f("first")) Then
            For Each w In Split(mNick(f("first")), "|")
                If Len(w) > 0 Then Under2 idx, "f|" & w, i
            Next
        Else
            Under2 idx, "f|" & f("first"), i
        End If
    Next
    For i = 1 To n
        Set f = names(i)
        best = 0
        For Each key1 In Array("l|" & f("last"), "w|" & f("whole"), "f|" & f("first"))
            If idx.Exists(key1) Then
                For Each m In idx(key1)
                    If m <> i And m <> best Then
                        If best = 0 Then
                            If Alike(f, names(m)) Then best = m
                        ElseIf names(m)("places").Count > names(best)("places").Count Or (names(m)("places").Count = names(best)("places").Count And m < best) Then
                            If Alike(f, names(m)) Then best = m
                        End If
                    End If
                Next
            End If
        Next
        If best > 0 Then
            Set g = names(best)
            If g("places").Count >= f("places").Count Then
                tie = (g("places").Count = f("places").Count)
                If tie And i < best Then Set a = f: Set b = g Else Set a = g: Set b = f
                why = "Written " & a("text") & " " & Times(a("places").Count) & ", " & b("text") & " " & Times(b("places").Count) & "."
                For Each p In f("places")
                    r = p(0)
                    AddPlace rPara(r), tA(p(1)), tB(p(2)), mText(rPara(r)), g("text"), IIf(tie, a("text") & "|" & b("text"), ""), why, True
                Next
            End If
        End If
    Next
End Sub

Private Sub Under2(ByVal d As Object, ByVal k As String, ByVal n As Long)
    If Not d.Exists(k) Then d.Add k, New Collection
    d(k).Add n
End Sub

Private Function Alike(ByVal f As Object, ByVal g As Object) As Boolean
    Dim x As String, y As String
    If mKeep.Exists(f("key")) Or mKeep.Exists(g("key")) Then Exit Function
    If Same(f, g) Then Alike = True: Exit Function
    If Not MidsAgree(f("mids"), g("mids")) Then Exit Function
    x = f("last"): y = g("last")
    If x = y Then Alike = Off(f("first"), g("first")) > 0: Exit Function
    If Not IsNick(f("first"), g("first")) Then Exit Function
    If Off(x, y) = 0 Then Exit Function
    If InList(DOUBTFUL, f("first")) Or InList(DOUBTFUL, g("first")) Or x & "s" = y Or y & "s" = x Then
        If Known(x) Then If Known(y) Then Exit Function     ' Grant Program and Grant Programs
    End If
    Alike = Not mProper.Exists(x) And Not mProper.Exists(y)
End Function

' Every place, in reading order.
Public Function SKW_NrFind() As Collection
    Dim out As New Collection, arr() As String, i As Long
    Mixed
    Others
    Set SKW_NrFind = out
    If mOut.Count = 0 Then Exit Function
    ReDim arr(1 To mOut.Count)
    For i = 1 To mOut.Count
        arr(i) = Format$(mOut(i)("para"), "0000000000") & Format$(mOut(i)("at"), "0000000000") & "|" & i
    Next
    SKW_TeSortDown arr, 1, mOut.Count
    For i = mOut.Count To 1 Step -1
        out.Add mOut(CLng(Split(arr(i), "|")(1)))
    Next
End Function
