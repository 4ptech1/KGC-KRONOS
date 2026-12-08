VCL 0.7
BUILD
# ASSUME: row 1 has BF Joining Date, BFID, First Name, Last Name, Adhar no, Mobile No, Passport No and DOB
# ASSUME: only the To fix column is written (added at the end if missing) and rebuilt on every run
# ASSUME: under 16 means born less than 5844 days ago; a BF ID is BF or BFID with 7 digits, or 8 starting 1000
# ASSUME: the real sheet is "Blue Force"; the TESTs use Workers
GOAL     Write in a To fix column of the worker master list why each row would be refused or looks typed twice.
NAME     MasterListCheck
TARGET   xlsm
ENTRY    modMain.Run
MODULE   modMain
MODULE   modText
MODULE   modChecks
SIG      modMain.Run()
SIG      modMain.RunHeadless(ws As Worksheet) As Long
SIG      modText.DigitsOf(s As String) As String
SIG      modText.LettersOf(s As String) As String
SIG      modText.DayText(s As String) As String
SIG      modText.AddNote(ws As Worksheet, r As Long, c As Long, why As String)
SIG      modChecks.CheckNumbers(ws As Worksheet, cFix As Long)
SIG      modChecks.CheckEntries(ws As Worksheet, cFix As Long)
SIG      modChecks.CheckSameIds(ws As Worksheet, cFix As Long)
SIG      modChecks.CheckRepeats(ws As Worksheet, cFix As Long)
FLOW     modMain.Run -> modMain.RunHeadless -> modChecks.CheckNumbers -> modText.DigitsOf
FLOW     modMain.RunHeadless -> modChecks.CheckEntries -> modText.DayText
FLOW     modMain.RunHeadless -> modChecks.CheckSameIds -> modText.DigitsOf
FLOW     modChecks.CheckSameIds -> modText.AddNote
FLOW     modMain.RunHeadless -> modChecks.CheckRepeats -> modText.DayText
FLOW     modChecks.CheckNumbers -> modText.LettersOf
FLOW     modChecks.CheckNumbers -> modText.AddNote
FLOW     modChecks.CheckEntries -> modText.LettersOf
FLOW     modChecks.CheckEntries -> modText.DigitsOf
FLOW     modChecks.CheckEntries -> modText.AddNote
FLOW     modChecks.CheckRepeats -> modText.LettersOf
FLOW     modChecks.CheckRepeats -> modText.DigitsOf
FLOW     modChecks.CheckRepeats -> modText.AddNote
FIXTURE  master_01.xlsx sheet=Workers cols=A:BF Joining Date,B:BFID,C:First Name,D:Last Name,E:Adhar no,F:Mobile No,G:Passport No,H:DOB rows=12 data=A:dates(2024-01-01,2024-12-31)+boundary(2024-01-10,2024-01-11,2024-01-12,2099-01-01,2024-01-14,2024-01-15,"","",2024-01-17,2024-01-18,2024-01-19,2024-01-20);B:values("BF-1000001"x1,"BF-100002"x1,"BF-1000003"x1,"BF-1000004"x1,"BFID-1000001"x1,"BF-1000006"x1,""x1,"BF-1000008"x1,"BF-1000009"x1,"BF-1000010"x1,"BF-10001001"x1,"BF-1000012"x1)+boundary("BF-1000001","BF-100002","BF-1000003","BF-1000004","BFID-1000001","BF-1000006","","BF-1000008","BF-1000009","BF-1000010","BF-10001001","BF-1000012");C:values("Asha"x3,"ASHA"x1,"Bina"x1,""x2,"Chand"x1,"Dev"x1,"Eka"x1,"Farid"x1,"Gita"x1)+boundary("Asha","Bina","","Chand","Dev","ASHA","","Eka","Farid","Gita","Asha","Asha");D:values("Demo"x3,"demo"x1,"Mock"x4,"Test"x1,"Sample"x1,""x1,"Clean"x1)+boundary("Demo","Mock","Mock","Test","Sample","demo","","Clean","Mock","Mock","Demo","Demo");E:values("200000000001"x1,"300000000002"x1,"1234"x1,""x5,"Not available"x1,"100000000009"x1,"2000 0000 0010 A"x1,"2000-0000-0001"x1)+boundary("200000000001","300000000002","1234","","","","","Not available","100000000009","2000 0000 0010 A","","2000-0000-0001");F:values("9000000001"x1,"12345"x1,"9000000003"x1,"9000000004"x1,"9000000005"x1,"+91 90000 00001"x1,""x1,"09000000008"x1,"9000000009 9000000019"x1,"5000000010"x1,"0"x1,"919000000012"x1)+boundary("9000000001","12345","9000000003","9000000004","9000000005","+91 90000 00001","","09000000008","9000000009 9000000019","5000000010","0","919000000012");G:values("K1234567"x1,"K1000002"x1,"K1000003"x1,"123456"x1,""x4,"NA"x1,"AB 123456"x1,"ABC123456"x1,"K12345"x1)+boundary("K1234567","K1000002","K1000003","123456","","","","NA","AB 123456","ABC123456","","K12345");H:values("05/03/1991"x1,"06/04/1992"x1,"1990"x1,"31/02/1990"x1,"07/05/1993"x1,""x2,"-"x1,"01/01/1949"x1,"01-01-2020"x1,"05.03.1991"x1,"01/01/1950"x1)+boundary("05/03/1991","06/04/1992","1990","31/02/1990","07/05/1993","","","-","01/01/1949","01-01-2020","05.03.1991","01/01/1950")
FIXTURE  master_02.xlsx sheet=Workers cols=A:BF Joining Date,B:BFID,C:First Name,D:Last Name,E:Adhar no,F:Mobile No,G:Passport No,H:DOB,I:To fix rows=5 stale=2 data=A:reldates(-10,5)+boundary(0,1,-3,-4,"");B:values("BF-1000101"x1,"BF-1000102"x1,"BF-1000103"x1,"BF-1000104"x1,""x1)+boundary("BF-1000101","BF-1000102","BF-1000103","BF-1000104","");C:values("Hari"x1,"Isha"x1,"Jai"x1,"Kiran"x1,""x1)+boundary("Hari","Isha","Jai","Kiran","");D:values("Mock"x4,""x1)+boundary("Mock","Mock","Mock","Mock","");E:values(""x5);F:values(""x5);G:values(""x5);H:reldates(-20000,-5000)+boundary(-5844,-5843,-9000,-9001,"");I:values("old note"x5)
FIXTURE  master_03.xlsx sheet=Workers cols=A:BF Joining Date,B:BFID,C:First Name,D:Last Name,E:Adhar no,F:Mobile No,G:Passport No,H:DOB rows=4 data=A:values("soon"x1,"N/A"x1,"05/03/2024"x1,"0"x1)+boundary("soon","N/A","05/03/2024","0");B:values("BF-1000201"x1,"BF-1000202"x1,"BF-1000203"x1,"BF-1000204"x1);C:values("Lata"x1,"Mohan"x1,"Nila"x1,"Omar"x1);D:values("Mock"x4);E:values(""x4);F:values(""x4);G:values(""x4);H:values("1991-03-05"x1,""x3)+boundary("1991-03-05")
FIXTURE  master_03.xlsx sheet=Notes cols=A:Note rows=1 data=A:values("only a note"x1)
FIXTURE  master_04.xlsx sheet=Workers cols=A:BF Joining Date,B:BFID,C:First Name,D:Last Name,E:Adhar no,F:Mobile No,G:Passport No,H:DOB rows=14 data=A:dates(2024-01-01,2024-12-31);B:values("BF-1000301"x1,"BF-1000302"x1,"BF-1000303"x1,"BF-1000304"x1,""x2,"BF-7"x2,"BF-1000310"x1,"BF-1000311"x1,"BF-1000312"x1,"BF-1000313"x1,"BF-1000314"x1,"BF-1000315"x1)+boundary("BF-1000301","BF-1000302","BF-1000303","BF-1000304","","","BF-7","BF-7","BF-1000310","BF-1000311","BF-1000312","BF-1000313","BF-1000314","BF-1000315");C:values("Zia"x1,"Ia"x1,"Zed"x1,"Ed"x1,"Pia"x1,"Quin"x1,""x2,"A"x2,"Ravi"x2,"Sana"x2)+boundary("Zia","Ia","Zed","Ed","Pia","Quin","","","A","A","Ravi","Ravi","Sana","Sana");D:values("Qadir"x2,"Test"x2,"Mock"x6,""x4)+boundary("Qadir","Qadir","Test","Test","Mock","Mock","","","","","Mock","Mock","Mock","Mock");E:values("0"x1,"5"x1,""x10,"500000000014"x2)+boundary("0","5","","","","","","","","","","","500000000014","500000000014");F:values("7"x1,"9000000033"x1,"6000000003"x2,"6000000001 6000000002"x1,"9000000001 5000000002"x1,"9000000001 9500000002"x2,"999000000001"x1,"19000000002"x1,"9000000055"x2,""x2)+boundary("7","9000000033","6000000003","6000000003","6000000001 6000000002","9000000001 5000000002","9000000001 9500000002","9000000001 9500000002","999000000001","19000000002","9000000055","9000000055","","");G:values("Z1234567"x1,"K12345678"x1,"0"x1,"9"x1,"K123456789"x1,"123456K"x1,"KL 12345"x1,""x7)+boundary("Z1234567","K12345678","0","9","K123456789","123456K","KL 12345","","","","","","","");H:values(""x11,"0"x1,"02/02/1992"x2)+boundary("","0","","","","","","","02/02/1992","02/02/1992","","","","")
TEST     fixture=master_01.xlsx call=modMain.RunHeadless(Workers) runs=2 assert=RESULT = 10 AND ERROR_COUNT = 0 AND VALUE(Workers!I1) = "To fix" AND VALUE(Workers![To fix]2) = "Same BF ID as row 6; Same name and mobile as row 7; Same name and date of birth as row 12; Same name and Aadhaar as row 13" AND VALUE(Workers![To fix]3) = "Mobile: not a 10-digit Indian mobile; BF ID: not a BF ID" AND VALUE(Workers![To fix]4) = "Aadhaar: not a 12-digit Aadhaar number; First name: missing; Date of birth: cannot be read" AND VALUE(Workers![To fix]5) = "Passport: not a passport number; Joining date: in the future; Date of birth: cannot be read" AND VALUE(Workers![To fix]6) = "Same BF ID as row 2" AND VALUE(Workers![To fix]7) = "Same name and mobile as row 2"
TEST     fixture=master_01.xlsx call=modMain.RunHeadless(Workers) assert=RESULT = 10 AND ERROR_COUNT = 0 AND COUNTA(Workers![To fix]) = 11 AND VALUE(Workers![To fix]9) = "" AND VALUE(Workers![To fix]10) = "Aadhaar: not a 12-digit Aadhaar number; Date of birth: before 1950" AND VALUE(Workers![To fix]11) = "Mobile: not a 10-digit Indian mobile; Aadhaar: not a 12-digit Aadhaar number; Passport: not a passport number; Date of birth: under 16" AND VALUE(Workers![To fix]12) = "Same name and date of birth as row 2" AND VALUE(Workers![To fix]13) = "Passport: not a passport number; Same name and Aadhaar as row 2" AND FILL_COUNT(Workers![To fix], #FFFF00) = 10 AND COUNTA(Workers![BFID]) = PRE_COUNTA(Workers![BFID]) AND COUNTA(Workers![Mobile No]) = PRE_COUNTA(Workers![Mobile No]) AND VALUE(Workers![Mobile No]7) = "+91 90000 00001"
TEST     fixture=master_02.xlsx call=modMain.RunHeadless(Workers) assert=RESULT = 1 AND ERROR_COUNT = 0 AND VALUE(Workers![To fix]2) = "" AND VALUE(Workers![To fix]3) = "Joining date: in the future; Date of birth: under 16" AND VALUE(Workers![To fix]4) = "" AND VALUE(Workers![To fix]6) = "" AND COUNTA(Workers![To fix]) = 2
TEST     fixture=master_03.xlsx call=modMain.RunHeadless(Workers) assert=RESULT = 2 AND ERROR_COUNT = 0 AND VALUE(Workers![To fix]2) = "Joining date: cannot be read; Date of birth: cannot be read" AND VALUE(Workers![To fix]3) = "" AND VALUE(Workers![To fix]4) = "Joining date: cannot be read" AND VALUE(Workers![To fix]5) = ""
TEST     fixture=master_04.xlsx call=modMain.RunHeadless(Workers) runs=2 assert=RESULT = 13 AND ERROR_COUNT = 0 AND VALUE(Workers!I1) = "To fix" AND VALUE(Workers![To fix]2) = "Mobile: not a 10-digit Indian mobile" AND VALUE(Workers![To fix]3) = "Aadhaar: not a 12-digit Aadhaar number" AND VALUE(Workers![To fix]4) = "" AND VALUE(Workers![To fix]5) = "Passport: not a passport number" AND VALUE(Workers![To fix]6) = "Passport: not a passport number; BF ID: not a BF ID" AND VALUE(Workers![To fix]7) = "Mobile: not a 10-digit Indian mobile; Passport: not a passport number; BF ID: not a BF ID" AND VALUE(Workers![To fix]8) = "Passport: not a passport number; BF ID: not a BF ID; First name: missing; Same BF ID as row 9" AND VALUE(Workers![To fix]9) = "BF ID: not a BF ID; First name: missing; Same BF ID as row 8" AND VALUE(Workers![To fix]10) = "Mobile: not a 10-digit Indian mobile; Same name and date of birth as row 11" AND VALUE(Workers![To fix]11) = "Mobile: not a 10-digit Indian mobile; Same name and date of birth as row 10" AND VALUE(Workers![To fix]12) = "Same name and mobile as row 13" AND VALUE(Workers![To fix]13) = "Same name and mobile as row 12" AND VALUE(Workers![To fix]14) = "Same name and Aadhaar as row 15" AND VALUE(Workers![To fix]15) = "Same name and Aadhaar as row 14"
TEST     fixture=master_03.xlsx call=modMain.RunHeadless(Notes) assert=RESULT = -1 AND ERROR_COUNT = 1
---
VCL 0.7
TASK
GOAL     Check the worker master list on its own sheet and tell the user how many rows have something to fix.
PROC     Run
KIND     Sub
MODULE   modMain
VAR      n As Long
OP       CALL(modMain.RunHeadless, SHEET(THIS_BOOK, "Blue Force"), into=n)
OP       MSG("Rows with something to fix: " & n)
ERR      standard
---
VCL 0.7
TASK
GOAL     Rebuild the To fix column of the master list with every check and return how many rows have a note.
PROC     RunHeadless
KIND     Function
MODULE   modMain
ARGS     ws As Worksheet
RET      Long
VAR      cFix As Long
VAR      last As Long
VAR      n As Long
PRE      COL($ws, "BF Joining Date") > 0; COL($ws, "BFID") > 0; COL($ws, "First Name") > 0; COL($ws, "Last Name") > 0; COL($ws, "Adhar no") > 0; COL($ws, "Mobile No") > 0; COL($ws, "Passport No") > 0; COL($ws, "DOB") > 0
MODIFIES $ws
OP       LET(cFix, COL($ws, "To fix"))
OP       IF cFix = 0 THEN LET(cFix, LASTCOL($ws, 1) + 1)
OP       SET_VALUE(CELL($ws, 1, cFix), "To fix")
OP       LET(last, MAX(LASTROW($ws, COL($ws, "BFID")), LASTROW($ws, COL($ws, "First Name"))))
OP       LET(last, MAX(last, LASTROW($ws, cFix)))
OP       LOOP_ROWS dir=down from=2 to=last var=r
OP         CLEAR(CELL($ws, r, cFix), what=all)
OP       CALL(modChecks.CheckNumbers, $ws, cFix)
OP       CALL(modChecks.CheckEntries, $ws, cFix)
OP       CALL(modChecks.CheckSameIds, $ws, cFix)
OP       CALL(modChecks.CheckRepeats, $ws, cFix)
OP       LOOP_ROWS dir=down from=2 to=last var=r
OP         IF NOT IS_EMPTY(CELL($ws, r, cFix))
OP           FORMAT(CELL($ws, r, cFix), fill=yellow)
OP           LET(n, n + 1)
OP       RETURN(n)
ERR      standard
---
VCL 0.7
TASK
GOAL     Give back only the digits of a typed value, so spaces, dashes and country signs do not matter.
PROC     DigitsOf
KIND     Function
MODULE   modText
ARGS     s As String
RET      String
VAR      found As String
VAR      ch As String
OP       LOOP_ROWS dir=down from=1 to=LEN($s) var=i
OP         LET(ch, RIGHT(LEFT($s, i), 1))
OP         IF IS_NUMBER(ch) THEN LET(found, found & ch)
OP       RETURN(found)
ERR      standard
---
VCL 0.7
TASK
GOAL     Give back only the letters A to Z of a typed value, as capitals, for ID prefixes and names.
PROC     LettersOf
KIND     Function
MODULE   modText
ARGS     s As String
RET      String
VAR      found As String
VAR      ch As String
OP       LOOP_ROWS dir=down from=1 to=LEN($s) var=i
OP         LET(ch, UPPER(RIGHT(LEFT($s, i), 1)))
OP         IF ch >= "A" AND ch <= "Z" THEN LET(found, found & ch)
OP       RETURN(found)
ERR      standard
---
VCL 0.7
TASK
GOAL     Give back a date typed as a date or as day, month and year text in one form, or nothing if unreadable.
PROC     DayText
KIND     Function
MODULE   modText
ARGS     s As String
RET      String
VAR      d As Variant
OP       LET(d, PARSE_DATE($s, "yyyy-mm-dd"))
OP       IF NOT IS_DATE(d) THEN LET(d, PARSE_DATE($s, "dd/mm/yyyy"))
OP       IF NOT IS_DATE(d) THEN LET(d, PARSE_DATE($s, "dd-mm-yyyy"))
OP       IF NOT IS_DATE(d) THEN LET(d, PARSE_DATE($s, "dd.mm.yyyy"))
OP       IF IS_DATE(d) THEN RETURN("" & d)
OP       RETURN("")
ERR      standard
---
VCL 0.7
TASK
GOAL     Add one reason to a row's To fix cell, after any reason already written there.
PROC     AddNote
KIND     Sub
MODULE   modText
ARGS     ws As Worksheet, r As Long, c As Long, why As String
MODIFIES $ws
OP       IF IS_EMPTY(CELL($ws, $r, $c))
OP         SET_VALUE(CELL($ws, $r, $c), $why)
OP       ELSE
OP         SET_VALUE(CELL($ws, $r, $c), CELL($ws, $r, $c) & "; " & $why)
ERR      standard
---
VCL 0.7
TASK
GOAL     Note every mobile, Aadhaar and passport number in the master list that is not written as a real one.
PROC     CheckNumbers
KIND     Sub
MODULE   modChecks
ARGS     ws As Worksheet, cFix As Long
VAR      cMobile As Long
VAR      cAadhaar As Long
VAR      cPassport As Long
VAR      typed As String
VAR      digits As String
VAR      letters As String
PRE      COL($ws, "BFID") > 0; COL($ws, "First Name") > 0; COL($ws, "Adhar no") > 0; COL($ws, "Mobile No") > 0; COL($ws, "Passport No") > 0
MODIFIES $ws
OP       LET(cMobile, COL($ws, "Mobile No"))
OP       LET(cAadhaar, COL($ws, "Adhar no"))
OP       LET(cPassport, COL($ws, "Passport No"))
OP       LOOP_ROWS dir=down from=2 to=MAX(LASTROW($ws, COL($ws, "BFID")), LASTROW($ws, COL($ws, "First Name"))) var=r
OP         LET(typed, TRIM(CELL($ws, r, cMobile)))
OP         CALL(modText.DigitsOf, typed, into=digits)
OP         IF LEN(digits) > 0 AND typed <> "0"
OP           IF LEN(digits) = 20
OP             IF LEFT(digits, 1) >= "6" AND RIGHT(LEFT(digits, 11), 1) >= "6" THEN LET(digits, LEFT(digits, 10))
OP           IF LEN(digits) = 12 AND LEFT(digits, 2) = "91" THEN LET(digits, RIGHT(digits, 10))
OP           IF LEN(digits) = 11 AND LEFT(digits, 1) = "0" THEN LET(digits, RIGHT(digits, 10))
OP           IF LEN(digits) <> 10 OR LEFT(digits, 1) < "6" THEN CALL(modText.AddNote, $ws, r, $cFix, "Mobile: not a 10-digit Indian mobile")
OP         LET(typed, TRIM(CELL($ws, r, cAadhaar)))
OP         CALL(modText.DigitsOf, typed, into=digits)
OP         IF LEN(digits) > 0 AND typed <> "0"
OP           CALL(modText.LettersOf, typed, into=letters)
OP           IF LEN(digits) <> 12 OR LEFT(digits, 1) < "2" OR LEN(letters) > 0 THEN CALL(modText.AddNote, $ws, r, $cFix, "Aadhaar: not a 12-digit Aadhaar number")
OP         LET(typed, UPPER(TRIM(CELL($ws, r, cPassport))))
OP         CALL(modText.DigitsOf, typed, into=digits)
OP         IF LEN(digits) > 0 AND typed <> "0"
OP           CALL(modText.LettersOf, typed, into=letters)
OP           IF LEN(letters) < 1 OR LEN(letters) > 2 OR LEN(digits) < 6 OR LEN(digits) > 8 OR LEFT(typed, 1) <> LEFT(letters, 1) THEN CALL(modText.AddNote, $ws, r, $cFix, "Passport: not a passport number")
ERR      standard
---
VCL 0.7
TASK
GOAL     Note every row with a wrong BF ID, no first name, or a joining date or date of birth that cannot be used.
PROC     CheckEntries
KIND     Sub
MODULE   modChecks
ARGS     ws As Worksheet, cFix As Long
VAR      cJoin As Long
VAR      cId As Long
VAR      cFirst As Long
VAR      cDob As Long
VAR      typed As String
VAR      digits As String
VAR      letters As String
VAR      good As Boolean
VAR      born As Variant
VAR      day As String
PRE      COL($ws, "BF Joining Date") > 0; COL($ws, "BFID") > 0; COL($ws, "First Name") > 0; COL($ws, "Mobile No") > 0; COL($ws, "DOB") > 0
MODIFIES $ws
OP       LET(cJoin, COL($ws, "BF Joining Date"))
OP       LET(cId, COL($ws, "BFID"))
OP       LET(cFirst, COL($ws, "First Name"))
OP       LET(cDob, COL($ws, "DOB"))
OP       LOOP_ROWS dir=down from=2 to=MAX(LASTROW($ws, cId), LASTROW($ws, cFirst)) var=r
OP         SKIP_IF IS_EMPTY(CELL($ws, r, cId)) AND IS_EMPTY(CELL($ws, r, cFirst)) AND IS_EMPTY(CELL($ws, r, COL($ws, "Mobile No")))
OP         LET(typed, UPPER(TRIM(CELL($ws, r, cId))))
OP         CALL(modText.LettersOf, typed, into=letters)
OP         CALL(modText.DigitsOf, typed, into=digits)
OP         LET(good, FALSE)
OP         IF letters = "BF" OR letters = "BFID"
OP           IF LEN(digits) = 7 OR LEN(digits) = 8 AND LEFT(digits, 4) = "1000" THEN LET(good, TRUE)
OP         IF NOT good THEN CALL(modText.AddNote, $ws, r, $cFix, "BF ID: not a BF ID")
OP         IF IS_EMPTY(CELL($ws, r, cFirst)) THEN CALL(modText.AddNote, $ws, r, $cFix, "First name: missing")
OP         SELECT_CASE LOWER(TRIM(CELL($ws, r, cJoin)))
OP           CASE "", "-", "--", "na", "n/a", "n.a", "nil", "none", "null", "no", "0", "."
OP           CASE_ELSE
OP             IF IS_DATE(CELL($ws, r, cJoin))
OP               IF CELL($ws, r, cJoin) > TODAY THEN CALL(modText.AddNote, $ws, r, $cFix, "Joining date: in the future")
OP             ELSE
OP               CALL(modText.AddNote, $ws, r, $cFix, "Joining date: cannot be read")
OP         SELECT_CASE LOWER(TRIM(CELL($ws, r, cDob)))
OP           CASE "", "-", "--", "na", "n/a", "n.a", "nil", "none", "null", "no", "0", "."
OP           CASE_ELSE
OP             LET(typed, TRIM(CELL($ws, r, cDob)))
OP             CALL(modText.DayText, typed, into=day)
OP             IF NOT IS_DATE(CELL($ws, r, cDob)) AND RIGHT(LEFT(typed, 5), 1) = "-" THEN LET(day, "")
OP             LET(born, PARSE_DATE(day, "yyyy-mm-dd"))
OP             IF IS_DATE(born)
OP               IF LEFT(day, 4) < "1950" THEN CALL(modText.AddNote, $ws, r, $cFix, "Date of birth: before 1950")
OP               IF born > TODAY - 5844 THEN CALL(modText.AddNote, $ws, r, $cFix, "Date of birth: under 16")
OP             ELSE
OP               CALL(modText.AddNote, $ws, r, $cFix, "Date of birth: cannot be read")
ERR      standard
---
VCL 0.7
TASK
GOAL     Note every row of the master list that has the same BF number as another row, naming that row.
PROC     CheckSameIds
KIND     Sub
MODULE   modChecks
ARGS     ws As Worksheet, cFix As Long
VAR      cId As Long
VAR      seen As Dictionary
VAR      digits As String
VAR      k As String
VAR      hit As Variant
PRE      COL($ws, "BFID") > 0; COL($ws, "First Name") > 0
MODIFIES $ws
OP       LET(cId, COL($ws, "BFID"))
OP       LOOP_ROWS dir=down from=2 to=MAX(LASTROW($ws, cId), LASTROW($ws, COL($ws, "First Name"))) var=r
OP         CALL(modText.DigitsOf, TRIM(CELL($ws, r, cId)), into=digits)
OP         IF LEN(digits) > 0
OP           LET(k, "I" & digits)
OP           IF EXISTS(seen, k)
OP             DICT_GET(seen, k, into=hit)
OP             IF IS_NUMBER(hit)
OP               CALL(modText.AddNote, $ws, r, $cFix, "Same BF ID as row " & hit)
OP               CALL(modText.AddNote, $ws, hit, $cFix, "Same BF ID as row " & r)
OP           ELSE
OP             DICT_ADD(seen, k, r, mode=keep)
ERR      standard
---
VCL 0.7
TASK
GOAL     Note rows where one name has the same mobile, date of birth or Aadhaar number on another row.
PROC     CheckRepeats
KIND     Sub
MODULE   modChecks
ARGS     ws As Worksheet, cFix As Long
VAR      cId As Long
VAR      cFirst As Long
VAR      seen As Dictionary
VAR      who As String
VAR      typed As String
VAR      digits As String
VAR      k As String
VAR      hit As Variant
PRE      COL($ws, "BFID") > 0; COL($ws, "First Name") > 0; COL($ws, "Last Name") > 0; COL($ws, "Adhar no") > 0; COL($ws, "Mobile No") > 0; COL($ws, "DOB") > 0
MODIFIES $ws
OP       LET(cId, COL($ws, "BFID"))
OP       LET(cFirst, COL($ws, "First Name"))
OP       LOOP_ROWS dir=down from=2 to=MAX(LASTROW($ws, cId), LASTROW($ws, cFirst)) var=r
OP         CALL(modText.LettersOf, TRIM(CELL($ws, r, cFirst)) & TRIM(CELL($ws, r, COL($ws, "Last Name"))), into=who)
OP         SKIP_IF LEN(who) = 0
OP         CALL(modText.DigitsOf, TRIM(CELL($ws, r, COL($ws, "Mobile No"))), into=digits)
OP         IF LEN(digits) >= 10
OP           LET(k, "M" & who & "|" & RIGHT(digits, 10))
OP           IF EXISTS(seen, k)
OP             DICT_GET(seen, k, into=hit)
OP             IF IS_NUMBER(hit)
OP               CALL(modText.AddNote, $ws, r, $cFix, "Same name and mobile as row " & hit)
OP               CALL(modText.AddNote, $ws, hit, $cFix, "Same name and mobile as row " & r)
OP           ELSE
OP             DICT_ADD(seen, k, r, mode=keep)
OP         CALL(modText.DayText, TRIM(CELL($ws, r, COL($ws, "DOB"))), into=typed)
OP         IF LEN(typed) > 0
OP           LET(k, "D" & who & "|" & typed)
OP           IF EXISTS(seen, k)
OP             DICT_GET(seen, k, into=hit)
OP             IF IS_NUMBER(hit)
OP               CALL(modText.AddNote, $ws, r, $cFix, "Same name and date of birth as row " & hit)
OP               CALL(modText.AddNote, $ws, hit, $cFix, "Same name and date of birth as row " & r)
OP           ELSE
OP             DICT_ADD(seen, k, r, mode=keep)
OP         CALL(modText.DigitsOf, TRIM(CELL($ws, r, COL($ws, "Adhar no"))), into=digits)
OP         IF LEN(digits) = 12
OP           LET(k, "A" & who & "|" & digits)
OP           IF EXISTS(seen, k)
OP             DICT_GET(seen, k, into=hit)
OP             IF IS_NUMBER(hit)
OP               CALL(modText.AddNote, $ws, r, $cFix, "Same name and Aadhaar as row " & hit)
OP               CALL(modText.AddNote, $ws, hit, $cFix, "Same name and Aadhaar as row " & r)
OP           ELSE
OP             DICT_ADD(seen, k, r, mode=keep)
ERR      standard
