Option Explicit

' Kinetic Cut. Studio coordinates are zero-based, clip and source IDs start at 1.
' State 1..48 = clips, 51..82 = media. State row 0 holds the current selection.
' Calc can process Wayland's drag-leave event during Basic module initialization,
' before the first line of BinFiles_drop. One record keeps startup short enough
' to suspend rescheduling while Qt still owns the file list. Add fields here.
Private Type EditorState
 ui As Object
 db As Object
 fm As Object
 cv As Object
 cuts As Variant
 media As Variant
 sel As Long
 binId As Long
 pos As Long
 span As Long
 page As Long
 doing As Boolean
 pending As Boolean
 failure As String
 scratch As String
 queuedFiles As String
 clipped As Long
 aviOut As Object
 aviAudio As Object
 aviFrames As Long
End Type
Private ed As EditorState

' Only listener state must survive between separate Basic calls.
Global dropWindow As Object, dropTarget As Object, dropListener As Object
Global dropReady As Boolean, fileDrag As Boolean
Private Const capacity = 7200
Private Const rate = 24

Private Function cellAt(sh As Object,x As Long,y As Long) As Object
 cellAt=sh.getCellByPosition(x,y)
End Function

Private Function band(sh As Object,x As Long,y As Long,w As Long,h As Long) As Object
 band=sh.getCellRangeByPosition(x,y,x+w-1,y+h-1)
End Function

Private Function low(a As Long,b As Long) As Long
 low=a
 If b<a Then low=b
End Function

Private Function high(a As Long,b As Long) As Long
 high=a
 If b>a Then high=b
End Function

Private Function two(v As Long) As String
 two=Right("0" & CStr(v),2)
End Function

Private Function stamp(f As Long) As String
 stamp="00:" & two(f \ 1440) & ":" & two((f \ rate) Mod 60) & ":" & two(f Mod rate)
End Function

Private Sub refuse(why As String)
 ed.failure=why
 Error 1001
End Sub

Private Sub notice(tag As String,msg As String)
 cellAt(ed.ui,0,72).String=tag
 cellAt(ed.ui,4,72).String=Left(msg,132)
 If tag="CHECK" Then
  cellAt(ed.ui,0,72).CharColor=RGB(255,153,139)
 Else
  cellAt(ed.ui,0,72).CharColor=RGB(101,228,198)
 End If
End Sub

Private Sub readProject()
 Dim j As Long
 ed.cuts=band(ed.db,0,0,11,49).getDataArray()
 ed.media=band(ed.db,0,50,6,33).getDataArray()
 ed.sel=ed.cuts(0)(0) : ed.binId=ed.cuts(0)(1) : ed.pos=ed.cuts(0)(2)
 ed.page=ed.cuts(0)(3)
 ed.span=0
 For j=1 To 48
  If ed.cuts(j)(0)<>"" Then ed.span=high(ed.span,ed.cuts(j)(2)+ed.cuts(j)(4))
 Next
End Sub

Private Sub remember()
 Dim n As Long,hs As Object
 hs=ThisComponent.Sheets.getByName("History")
 n=cellAt(ed.db,4,0).Value
 band(hs,0,(n Mod 24)*83,11,83).setDataArray(band(ed.db,0,0,11,83).getDataArray())
 cellAt(ed.db,4,0).Value=n+1
 cellAt(ed.db,6,0).Value=high(0,n+1-24)
 If ed.cuts(0)(6)>cellAt(ed.db,6,0).Value Then cellAt(ed.db,6,0).Value=ed.cuts(0)(6)
 ed.pending=True
End Sub

Private Sub restore()
 Dim n As Long,first As Long,hs As Object,lastWidth As Long
 lastWidth=cellAt(ed.db,5,0).Value
 hs=ThisComponent.Sheets.getByName("History")
 n=cellAt(ed.db,4,0).Value
 first=cellAt(ed.db,6,0).Value
 If n<=first Then refuse("No earlier editor action.")
 band(ed.db,0,0,11,83).setDataArray(band(hs,0,((n-1) Mod 24)*83,11,83).getDataArray())
 cellAt(ed.db,6,0).Value=first
 cellAt(ed.db,5,0).Value=high(lastWidth,cellAt(ed.db,5,0).Value)
 ed.pending=False
 readProject
End Sub

Private Sub chooseClip(j As Long)
 ed.sel=j : cellAt(ed.db,0,0).Value=j
 If j>0 Then
  ed.binId=ed.cuts(j)(0)
  cellAt(ed.db,1,0).Value=ed.binId
  ed.page=(ed.binId-1) \ 8 : cellAt(ed.db,3,0).Value=ed.page
 End If
End Sub

Private Function dataEntry(x As Long,y As Long,lo As Long,hi As Long,title As String) As Long
 Dim el As Object,v As Double
 el=cellAt(ed.ui,x,y)
 v=el.Value
 If el.Type=0 Or el.Type=2 Or el.Error<>0 Or v<lo Or v>hi Or v<>Int(v) Then refuse(title & " needs a whole number from " & lo & " to " & hi & ".")
 dataEntry=CLng(v)
End Function

Private Function laneAt(r As Long) As Long
 laneAt=Choose(r+1,3,2,1,4,5)
End Function

Private Function shade(j As Long) As Long
 If ed.cuts(j)(1)>3 Then
  shade=Choose(1+((j-1) Mod 3),RGB(67,202,174),RGB(69,173,160),RGB(73,191,138))
 Else
  shade=Choose(1+((j-1) Mod 5),RGB(124,162,255),RGB(185,140,252),RGB(251,159,114),RGB(97,197,224),RGB(218,126,165))
 End If
End Function

Private Function atFrame(track As Long,f As Long) As Long
 Dim j As Long,best As Long
 best=-1
 For j=1 To 48
  If ed.cuts(j)(1)=track Then
   If ed.cuts(j)(2)<=f And ed.cuts(j)(2)+ed.cuts(j)(4)>f And ed.cuts(j)(2)>best Then
    atFrame=j : best=ed.cuts(j)(2)
   End If
  End If
 Next
End Function

Private Function overlap(j As Long,incoming As Boolean) As Long
 Dim k As Long,off As Long
 off=0
 For k=1 To 48
  If ed.cuts(k)(1)=ed.cuts(j)(1) And k<>j Then
   If incoming And ed.cuts(k)(2)<ed.cuts(j)(2) Then off=high(off,ed.cuts(k)(2)+ed.cuts(k)(4)-ed.cuts(j)(2))
   If Not incoming And ed.cuts(k)(2)>ed.cuts(j)(2) Then off=high(off,ed.cuts(j)(2)+ed.cuts(j)(4)-ed.cuts(k)(2))
  End If
 Next
 overlap=off
End Function

Private Sub validate()
 Dim j As Long,k As Long,b As Long,l As Long,r As Long
 For j=1 To 48
  If ed.cuts(j)(0)<>"" Then
   b=ed.cuts(j)(0)
   If ed.cuts(j)(1)<4 And ed.media(b)(3)=0 Then refuse("Audio sources need lane 4 or 5.")
   If ed.cuts(j)(1)>3 And ed.media(b)(4)=0 Then refuse("This source has no audio. Use lane 1, 2 or 3.")
   If ed.cuts(j)(3)+ed.cuts(j)(4)>ed.media(b)(2) Then refuse("Source ends at " & ed.media(b)(2) & " frames. Shorten length or reduce In.")
   If ed.cuts(j)(2)<0 Or ed.span>capacity Then refuse("Keep clips within frames 0 to 7199.")
   l=overlap(j,True) : r=overlap(j,False)
   If l+r>ed.cuts(j)(4) Or high(l,r)>=ed.cuts(j)(4) Then refuse("Nested clips or triple overlap. Move to another lane.")
   For k=1 To j-1
    If ed.cuts(k)(1)=ed.cuts(j)(1) And ed.cuts(k)(2)=ed.cuts(j)(2) Then refuse("Two clips start together on this lane.")
   Next
  End If
 Next
End Sub

Private Sub showBin()
 Dim j As Long,y As Long,k As Long,t As String
 cellAt(ed.ui,8,2).String=(ed.page+1) & "   /   4"
 For j=0 To 7
  k=ed.page*8+j+1 : y=3+j*5
  cellAt(ed.ui,0,y).String=two(k)
  cellAt(ed.ui,2,y).String=Left(ed.media(k)(1),20)
  t=""
  If ed.media(k)(0)<>"" Then t=CStr(ed.media(k)(2)) & " f"
  cellAt(ed.ui,9,y).String=t
  If ed.binId=k Then
   band(ed.ui,0,y,12,5).CellBackColor=RGB(48,70,104)
  Else
   band(ed.ui,0,y,12,5).CellBackColor=RGB(27+3*(j Mod 2),34+4*(j Mod 2),48+5*(j Mod 2))
  End If
 Next
End Sub

Private Sub inspectClip()
 Dim a As Variant,track As Long
 track=1
 If ed.binId>0 Then
  If ed.media(ed.binId)(3)=0 Then track=4
 End If
 a=Array(ed.binId,track,ed.pos,0,0,80,100,100,100)
 If ed.sel>0 Then
  a=ed.cuts(ed.sel)
  cellAt(ed.ui,308,2).String="CLIP  " & two(ed.sel)
 Else
  cellAt(ed.ui,308,2).String="SOURCE"
  If ed.binId>0 Then a(4)=low(ed.media(ed.binId)(2),capacity-ed.pos)
 End If
 If ed.binId>0 Then
  cellAt(ed.ui,300,3).String=Left(ed.media(ed.binId)(1),30)
 Else
  cellAt(ed.ui,300,3).String="Choose media"
 End If
 cellAt(ed.ui,303,9).Value=a(1)
 cellAt(ed.ui,309,9).Value=a(2)
 cellAt(ed.ui,303,15).Value=a(3)
 cellAt(ed.ui,309,15).Value=a(4)
 cellAt(ed.ui,303,21).Value=a(5)
 cellAt(ed.ui,300,37).Value=a(6)
 cellAt(ed.ui,304,37).Value=a(7)
 cellAt(ed.ui,308,37).Value=a(8)
 showBin
End Sub

Private Sub drawStrip(sh As Object,x As Long,y As Long,track As Long,startAt As Long,n As Long,detail As Boolean)
 Dim rowValues() As Variant
 Dim sorted(48) As Long,i As Long,k As Long,j As Long,l As Long,b As Long,e As Long,z As Long,t As Object
 t=band(sh,x,y,n,1)
 t.clearContents(23)
 t.CellBackColor=RGB(35,43,57)
 If detail Then
  t.CharColor=RGB(15,26,43)
  t.CharHeight=9 : t.CharWeight=150
  t.HoriJustify=2 : t.VertJustify=2
 End If
 For j=1 To 48
  If ed.cuts(j)(1)=track Then
   l=l+1 : k=l
   Do While k>1
    If ed.cuts(sorted(k-1))(2)<ed.cuts(j)(2) Then Exit Do
    sorted(k)=sorted(k-1) : k=k-1
   Loop
   sorted(k)=j
  End If
 Next
 For i=1 To l
  j=sorted(i)
  b=high(startAt,ed.cuts(j)(2))
  e=low(startAt+n,ed.cuts(j)(2)+ed.cuts(j)(4))
  If e>b Then
   t=band(sh,x+b-startAt,y,e-b,1)
   t.CellBackColor=shade(j)
   ReDim rowValues(e-b-1)
   For k=0 To e-b-1
    rowValues(k)=CDbl(j)
   Next
   t.setDataArray(Array(rowValues()))
   z=low(e,ed.cuts(j)(2)+overlap(j,True))
   If z>b Then band(sh,x+b-startAt,y,z-b,1).CellBackColor=RGB(250,201,106)
   If Not detail And b=ed.cuts(j)(2) Then cellAt(sh,x+b-startAt,y).CellBackColor=RGB(219,234,255)
  End If
 Next
End Sub

Private Sub drawMain()
 Dim j As Long,k As Long,f As Long,r As Long,text As String
 f=(ed.pos \ 288)*288
 cellAt(ed.ui,67,60).String="FRAMES     " & f & "   –   " & (f+287)
 cellAt(ed.ui,7,60).String=ed.span & " f"
 cellAt(ed.ui,117,2).String=stamp(ed.pos)
 cellAt(ed.ui,5,61).Value=ed.pos
 For j=0 To 11
  cellAt(ed.ui,12+24*j,61).Value=f+j*24
 Next
 For j=0 To 4
  r=62+j*2
  drawStrip ed.ui,12,r,laneAt(j),f,288,False
  k=atFrame(laneAt(j),ed.pos)
  text=""
  If k>0 Then text=two(k) & "    " & Left(ed.media(ed.cuts(k)(0))(1),25)
  cellAt(ed.ui,300,r).String=text
 Next
 band(ed.ui,12,63,288,1).CellBackColor=RGB(16,20,29)
 band(ed.ui,12,65,288,1).CellBackColor=RGB(16,20,29)
 band(ed.ui,12,67,288,1).CellBackColor=RGB(16,20,29)
 band(ed.ui,12,69,288,1).CellBackColor=RGB(16,20,29)
 band(ed.ui,12+ed.pos-f,62,1,9).CellBackColor=RGB(255,103,111)
End Sub

Private Sub rebuild()
 Dim i As Long,j As Long,k As Long,n As Long,old As Long,wide As Long,area As Object,rr As String
 Dim fx As String,vals() As Variant,prev As Long,head As String,midp As String,tail As String
 n=high(48,ed.span)
 old=high(n,cellAt(ed.db,5,0).Value)
 cellAt(ed.db,5,0).Value=n
 For i=0 To 4
  drawStrip ed.fm,1,4+i,laneAt(i),0,old,True
 Next
 area=band(ed.fm,1,2,old,2)
 area.clearContents(23) : area.CharColor=RGB(182,205,238)
 area.CellBackColor=RGB(27,34,48) : area.CharHeight=8
 area.HoriJustify=2 : area.VertJustify=2
 ReDim vals(n-1)
 For i=0 To n-1
  vals(i)=CDbl(i)
  If i Mod 24=0 Then cellAt(ed.fm,1+i,2).String=(i \ 24) & "s"
 Next
 band(ed.fm,1,3,n,1).setDataArray(Array(vals()))
 area=band(ed.cv,0,3,12,48)
 area.clearContents(23)
 area.CellBackColor=RGB(27,34,48)
 area.CharColor=RGB(207,221,242)
 area.CharHeight=9
 band(ed.cv,12,2,capacity,49).clearContents(23)
 wide=1
 For j=1 To 48
  If ed.cuts(j)(0)<>"" Then
   i=j+2 : rr=CStr(i+1) : n=ed.cuts(j)(4)
   wide=high(wide,n)
   band(ed.cv,0,i,12,1).setDataArray(Array(Array(CDbl(j),ed.cuts(j)(1),ed.cuts(j)(2),ed.cuts(j)(3),ed.cuts(j)(4),ed.cuts(j)(5),ed.cuts(j)(6),ed.cuts(j)(7),ed.cuts(j)(8),ed.cuts(j)(9),ed.cuts(j)(10),CDbl(overlap(j,True)))))
   cellAt(ed.cv,0,i).CellBackColor=shade(j) : cellAt(ed.cv,0,i).CharColor=RGB(13,23,38)
   band(ed.cv,6,i,3,1).CharColor=RGB(252,214,141)
   head="$G" & rr : midp="$H" & rr : tail="$I" & rr
   ' Two linear segments evaluated by Calc. Offset keeps cuts on their original curve.
   fx="=ROUND(MAX(0;MIN(100;(" & head & "+(" & midp & "-" & head & ")*MIN(1;@)+(" & tail & "-" & midp & ")*MAX(0;@-1))*IF($L" & rr & "<2;1;MIN(1;(COLUMN()-13)/MAX(1;$L" & rr & "-1)))));3)"
   fx=Replace(fx,"@","(2*(COLUMN()-13+$J" & rr & ")/MAX(1;$K" & rr & "-1))")
   ReDim vals(n-1)
   For k=0 To n-1
    vals(k)=fx
   Next
   area=band(ed.cv,12,i,n,1)
   area.setFormulaArray(Array(vals()))
   area.CellBackColor=RGB(36,49,71)
   area.CharColor=RGB(125,232,209)
   area.CharHeight=8 : area.HoriJustify=2 : area.VertJustify=2
   area.NumberFormat=1
  End If
 Next
 ReDim vals(wide-1)
 For i=0 To wide-1
  vals(i)=CDbl(i)
 Next
 area=band(ed.cv,12,2,wide,1)
 area.setDataArray(Array(vals()))
 area.CellBackColor=RGB(38,47,64) : area.CharColor=RGB(210,222,245)
 area.CharHeight=9 : area.HoriJustify=2 : area.VertJustify=2
 ThisComponent.calculateAll()
End Sub

Private Sub marker()
 Dim i As Long
 i=cellAt(ed.db,7,0).Value
 cellAt(ed.fm,1+i,3).CellBackColor=RGB(27,34,48)
 cellAt(ed.fm,1+ed.pos,3).CellBackColor=RGB(200,65,84)
 cellAt(ed.db,7,0).Value=ed.pos
End Sub

Private Function freeClip() As Long
 Dim j As Long
 For j=1 To 48
  If ed.cuts(j)(0)="" Then
   freeClip=j : Exit Function
  End If
 Next
 refuse("All 48 clip slots are in use.")
End Function

Private Sub editCut(cmd As String)
 Dim j As Long,k As Long,offset As Long,dur As Long,gain As Long,src As Long,track As Long,t As Long,fade As Long
 Dim h As Long,m As Long,e As Long,best As Long,splitAt As Long,spanK As Long,bias As Long
 j=ed.sel
 If j=0 And cmd<>"place" And cmd<>"clear" Then refuse("Double-click a timeline clip first.")
 If cmd="place" Or cmd="apply" Then
  If ed.binId=0 Then refuse("Import or select media first.")
  If cmd="place" Then j=freeClip()
  track=dataEntry(303,9,1,5,"Lane")
  t=dataEntry(309,9,0,capacity-1,"Start")
  src=dataEntry(303,15,0,99999999,"In")
  dur=dataEntry(309,15,1,capacity,"Length")
  gain=dataEntry(303,21,0,200,"Gain")
  h=dataEntry(300,37,0,100,"Head opacity")
  m=dataEntry(304,37,0,100,"Middle opacity")
  e=dataEntry(308,37,0,100,"Tail opacity")
  spanK=dur
  If cmd="apply" Then
   If ed.cuts(j)(4)=dur And ed.cuts(j)(6)=h And ed.cuts(j)(7)=m And ed.cuts(j)(8)=e Then
    bias=ed.cuts(j)(9) : spanK=ed.cuts(j)(10)
   End If
  End If
  remember
  band(ed.db,0,j,11,1).setDataArray(Array(Array(CDbl(ed.binId),CDbl(track),CDbl(t),CDbl(src),CDbl(dur),CDbl(gain),CDbl(h),CDbl(m),CDbl(e),CDbl(bias),CDbl(spanK))))
  ed.pos=t
 ElseIf cmd="clear" Then
  remember
  band(ed.db,0,1,11,82).clearContents(23)
  j=0 : ed.pos=0 : cellAt(ed.db,1,0).Value=0 : cellAt(ed.db,3,0).Value=0
 Else
  t=ed.cuts(j)(2) : dur=ed.cuts(j)(4) : src=ed.cuts(j)(3)
  offset=ed.pos-t
  Select Case cmd
  Case "split","in","out"
   If offset<0 Or offset>=dur Then refuse("Move the playhead inside the selected clip.")
   If cmd="split" And offset=0 Then refuse("Choose a frame after clip start.")
   remember
   If cmd="out" Then
    cellAt(ed.db,4,j).Value=offset+1
   Else
    If cmd="split" Then
     k=freeClip()
     band(ed.db,0,k,11,1).setDataArray(band(ed.db,0,j,11,1).getDataArray())
     cellAt(ed.db,4,j).Value=offset
    Else
     k=j
    End If
    cellAt(ed.db,2,k).Value=ed.pos : cellAt(ed.db,3,k).Value=src+offset
    cellAt(ed.db,4,k).Value=dur-offset : cellAt(ed.db,9,k).Value=ed.cuts(j)(9)+offset
    j=k
   End If
  Case "rip","lift"
   remember
   band(ed.db,0,j,11,1).clearContents(23)
   If cmd="rip" Then
    For k=1 To 48
     If ed.cuts(k)(1)=ed.cuts(j)(1) And ed.cuts(k)(2)>t Then cellAt(ed.db,2,k).Value=high(t,ed.cuts(k)(2)-dur)
    Next
   End If
   j=0 : ed.pos=t
  Case "fade"
   fade=dataEntry(309,21,2,capacity,"Fade length")
   best=-1
   For k=1 To 48
    If ed.cuts(k)(1)=ed.cuts(j)(1) And ed.cuts(k)(2)<t And ed.cuts(k)(2)>best Then
     best=ed.cuts(k)(2) : splitAt=best+ed.cuts(k)(4)
    End If
   Next
   If best<0 Then refuse("Select the later of two clips on one lane.")
   If fade>=dur Or fade>=splitAt-best Then refuse("Fade must be shorter than both clips.")
   remember
   cellAt(ed.db,2,j).Value=splitAt-fade : ed.pos=splitAt-(fade \ 2)
  End Select
 End If
 cellAt(ed.db,2,0).Value=ed.pos
 readProject
 validate
 chooseClip j
 ed.pending=False
End Sub

' File paths are data. Only generated filter options reach the filter graph.
Private Function quoteArg(t As String) As String
 quoteArg="'" & Replace(t,"'","'" & Chr(34) & "'" & Chr(34) & "'") & "'"
End Function

Private Function localPath(t As String) As String
 Dim pathName As String
 pathName=t
 If Left(t,2)="~/" Then pathName=Environ("HOME") & Mid(t,2)
 If Left(pathName,1)<>"/" Or InStr(t,Chr(10))>0 Or InStr(t,Chr(13))>0 Or InStr(t,Chr(0))>0 Then refuse("Use an absolute local path or a path beginning with ~/ .")
 localPath=pathName
End Function

Private Sub workspace()
 Dim tmp As Object,tempName As String
 If ed.scratch<>"" Then Exit Sub
 tmp=CreateUnoService("com.sun.star.io.TempFile")
 tempName=ConvertFromURL(tmp.Uri) & ".cut"
 MkDir tempName
 ed.scratch=tempName
End Sub

Private Sub cleanUp()
 On Error Resume Next
 Dim files As Object
 If ed.aviFrames>0 Then aviClose
 If ed.scratch<>"" And Right(ed.scratch,4)=".cut" Then
  files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
  files.kill(ConvertToURL(ed.scratch))
 End If
 ed.scratch=""
End Sub

Private Sub writeText(fn As String,v As String)
 Dim num As Integer
 num=FreeFile
 Open ed.scratch & "/" & fn For Output As #num
 Print #num,v
 Close #num
End Sub

Private Function readText(fn As String) As String
 Dim num As Integer,t As String,lineText As String
 If Not FileExists(ed.scratch & "/" & fn) Then Exit Function
 num=FreeFile
 Open ed.scratch & "/" & fn For Input As #num
 Do While Not EOF(num)
  Line Input #num,lineText
  t=t & lineText & Chr(10)
 Loop
 Close #num
 readText=t
End Function

Private Sub executeJob(job As String)
 Dim msg As String,nl As String
 nl=Chr(10)
 writeText "run","set -e" & nl & "umask 077" & nl & "cd " & quoteArg(ed.scratch) & nl & "export LC_ALL=C" & nl & "exec 2>errors" & nl & "rm -f done" & nl & job & nl & "touch done"
 Shell("/bin/sh",0,Chr(34) & ed.scratch & "/run" & Chr(34),True)
 If Not FileExists(ed.scratch & "/done") Then
  msg=Replace(readText("errors"),Chr(10)," ")
  If msg="" Then msg="Could not run FFmpeg. Check local tools and paths."
  refuse(Left(msg,132))
 End If
End Sub

' Verify local media before changing the bin. Negative IDs mean already linked.
Private Function addSource(pathText As String) As Long
 Dim j As Long,p As String,s As String,n As Long,v As Long,a As Long,parts As Variant,probe As String,bytes As Long
 On Error GoTo skipped
 ed.failure=""
 p=localPath(pathText)
 If Not FileExists(p) Then refuse("Source file missing. Check the path in Studio.")
 For j=1 To 32
  If ed.media(j)(0)=p Then
   addSource=-j
   Exit Function
  End If
  If ed.media(j)(0)="" Then Exit For
 Next
 If j>32 Then refuse("All 32 bin slots are in use.")
 Dim idx As Variant
 idx=mpegIndex(p)
 n=aviSource(p)
 If IsArray(idx) Then
  v=1 : n=UBound(idx,1)+1
  If LCase(Right(p,4))=".mpg" Then a=1
 ElseIf n>0 Then
  v=1 : a=1
 ElseIf waveData(p,bytes)>0 Then
  a=1 : n=Int(bytes/8000+0.5)
 Else
  workspace
  probe="test -f " & quoteArg(p) & Chr(10) & "ffprobe -v error -protocol_whitelist file -show_entries stream=codec_name,codec_type:format=duration -of default=nw=1 " & quoteArg(p) & " >probe"
  executeJob probe
  s=readText("probe")
  If InStr(s,"codec_type=video")>0 Then v=1
  If InStr(s,"codec_type=audio")>0 Then a=1
  If InStr(s,"duration=")>0 Then n=Int(Val(Split(s,"duration=")(1))*rate+0.5)
  ' Foreign MPEG-1 sequence and program streams can report a duration
  ' shorter than the last picture. Sum the video clock before rounding.
  If InStr(s,"codec_name=mpeg1video")>0 Then
   probe="ffprobe -v error -protocol_whitelist file -select_streams v:0 -show_entries packet=duration_time -of default=nw=1:nk=1 " & quoteArg(p)
   executeJob probe & " | awk '$1+0>0 {t+=$1; next} {bad=1} END {if (!bad) print t}' >clock"
   s=readText("clock")
   If Val(s)>0 Then n=Int(Val(s)*rate+0.5)
  End If
 End If
 If n<1 Or (a=0 And v=0) Then refuse("Select an audio or video file with a known duration.")
 parts=Split(p,"/")
 On Error GoTo 0
 If Not ed.pending Then remember
 band(ed.db,0,j+50,6,1).setDataArray(Array(Array(p,parts(UBound(parts)),CDbl(n),CDbl(v),CDbl(a),CDbl(0))))
 readProject
 addSource=j
 Exit Function
skipped:
 If ed.failure="" Then ed.failure=Error$
 addSource=0
End Function

Private Function importSource(batch As Boolean) As String
 Dim j As Long,chosen As Long,added As Long,known As Long,miss As Long,it As Variant,p As String,msg As String
 If batch Then
  For Each it In Split(ed.queuedFiles,Chr(10))
   If it<>"" And Left(it,1)<>"#" Then
    p=localURI(CStr(it))
    j=0
    If p<>"" Then j=addSource(p)
    If j>0 Then
     added=added+1
     If added=1 Then chosen=j
    ElseIf j<0 Then
     known=known+1
     If chosen=0 Then chosen=-j
    Else
     miss=miss+1
    End If
   End If
  Next
  If chosen=0 Then
   If ed.failure="" Then ed.failure="Drop local video or audio files on MEDIA BIN."
   refuse(ed.failure)
  End If
  cellAt(ed.ui,6,73).String=ed.media(chosen)(0)
  msg=added & " added, " & known & " already linked, " & miss & " skipped. "
  If miss>0 And ed.media(32)(0)<>"" Then msg=msg & "Bin full. "
  msg=msg & "Double-click a bin row, then PLACE."
 Else
  chosen=Abs(addSource(cellAt(ed.ui,6,73).String))
  If chosen=0 Then refuse(ed.failure)
  msg=ed.media(chosen)(1) & "    /    " & ed.media(chosen)(2) & " frames. Set lane and start, then double-click PLACE."
 End If
 ed.failure=""
 cellAt(ed.db,0,0).Value=0 : cellAt(ed.db,1,0).Value=chosen : cellAt(ed.db,3,0).Value=(chosen-1) \ 8
 readProject
 inspectClip
 ed.pending=False
 importSource=msg
End Function

' The fourth embedded reel is a two-second cut encoded by this workbook.
' Link it on request so NEW CUT still gives an empty bin.
Private Sub linkSample()
 Dim j As Long,cache As Object,n As Long
 For j=1 To 32
  If ed.media(j)(0)="" Or ed.media(j)(0)="@3" Then Exit For
 Next
 If j>32 Then refuse("All 32 bin slots are in use.")
 If ed.media(j)(0)="" Then
  cache=ThisComponent.Sheets.getByName("Reels")
  Do While cellAt(cache,3,n).String<>""
   n=n+1
   If n>64 Then refuse("Invalid MPEG demo data.")
  Loop
  If n=0 Then refuse("Missing MPEG demo data.")
  remember
  band(ed.db,0,j+50,6,1).setDataArray(Array(Array("@3","Crossing · MPEG-1",48.0,1.0,1.0,CDbl(n))))
 End If
 cellAt(ed.db,0,0).Value=0 : cellAt(ed.db,1,0).Value=j : cellAt(ed.db,3,0).Value=(j-1) \ 8
 readProject
 inspectClip
 ed.pending=False
End Sub

Private Function mediaPath(b As Long,ByRef prep As String) As String
 Dim p As String,k As Long,j As Long,cache As Object,fn As String,num As Integer
 p=ed.media(b)(0)
 If Left(p,1)="@" Then
  k=Val(Mid(p,2))
  cache=ThisComponent.Sheets.getByName("Reels")
  fn="reel" & CStr(k)
  If Not FileExists(ed.scratch & "/" & fn & ".b64") Then
   num=FreeFile
   Open ed.scratch & "/" & fn & ".b64" For Output As #num
   For j=0 To ed.media(b)(5)-1
    Print #num,cellAt(cache,k,j).String
   Next
   Close #num
   If k=3 Then
    executeJob "base64 -d reel3.b64 > sample.mpg"
   Else
    prep=prep & "base64 -d " & fn & ".b64 > " & fn & Chr(10)
   End If
  End If
  mediaPath=fn
  If k=3 Then mediaPath=ed.scratch & "/sample.mpg"
 Else
  p=localPath(p)
  If Not FileExists(p) Then refuse("Missing source " & p)
  mediaPath=p
 End If
End Function

' Read each clip's Calc opacity formulas once, before any frame is decoded.
' Later clips on a lane are above earlier clips. V3 is above V2 and V1.
Private Function videoStack(fromF As Long,n As Long,order() As Long,curves() As Variant) As Long
 Dim j As Long,k As Long,i As Long,count As Long,key(48) As Long,l As Long,r As Long,first As Long
 Dim row As Variant,weights() As Double,z As Variant
 For j=1 To 48
  If ed.cuts(j)(0)<>"" And ed.cuts(j)(1)<=3 Then
   first=ed.cuts(j)(2)
   l=high(fromF,first) : r=low(fromF+n,first+ed.cuts(j)(4))
   If l<r Then
    row=band(ed.cv,12+l-first,j+2,r-l,1).getDataArray()
    ReDim weights(r-l-1)
    For k=0 To r-l-1
     z=row(0)(k)
     If Not IsNumeric(z) Then refuse("Invalid opacity on Curves, clip " & j & ", frame " & (l-first+k))
     If z<0 Or z>100 Then refuse("Opacity must be 0 to 100 on Curves.")
     weights(k)=CDbl(z)/100
    Next
    curves(j)=weights()
    key(j)=ed.cuts(j)(1)*capacity+first
    count=count+1 : i=count
    Do While i>1
     If key(order(i-1))<key(j) Then Exit Do
     order(i)=order(i-1) : i=i-1
    Loop
    order(i)=j
   End If
  End If
 Next
 videoStack=count
End Function

' UNO exposes signed octets. Convert both samples to 0..255 before blending.
' Uniform alpha applies equally to luma and chroma, including subsampled planes.
Function blendSamples(bottom As Variant,top As Variant,weight As Double) As Variant
 Dim i As Long,keep As Double
 keep=1-weight
 For i=0 To UBound(bottom)
  bottom(i)=(bottom(i) And 255)*keep+(top(i) And 255)*weight
 Next
 blendSamples=bottom
End Function

Private Function readSamples(st As Object,n As Long) As Variant
 Dim data() As Byte
 If st.readBytes(data(),n)<>n Then refuse("Incomplete decoded video frame.")
 readSamples=data()
End Function

Private Function framePath(prefix As String,k As Long) As String
 framePath=ed.scratch & "/" & prefix & Right("0000" & k,4) & ".raw"
End Function

' Limited-range YUV black is Y=16, U=V=128. Reuse this plate for gaps and fades.
Private Sub blackPlate(files As Object,full As Boolean)
 Dim st As Object,i As Long,blockSize As Long,blocks As Long,raw() As Byte
 If FileExists(ed.scratch & "/black") Then Exit Sub
 st=files.openFileWrite(ConvertToURL(ed.scratch & "/black"))
 blockSize=5184 : blocks=1
 If full Then blockSize=9216 : blocks=100
 ReDim raw(blockSize-1)
 For i=0 To blockSize-1
  raw(i)=16
 Next
 For i=1 To blocks
  st.writeBytes(raw())
 Next
 For i=0 To blockSize-1
  raw(i)=128
 Next
 blocks=2 : If full Then blocks=50
 For i=1 To blocks
  st.writeBytes(raw())
 Next
 st.closeOutput()
End Sub

' Decode one source in isolation. Each file contains exactly one uncompressed frame.
Private Function decodeLayer(j As Long,first As Long,last As Long,batchStart As Long,full As Boolean,ByRef prep As String) As String
 Dim src As Long,source As String,filters As String,cmd As String,seekSec As Long
 src=ed.cuts(j)(3)+batchStart+first-ed.cuts(j)(2)
 source=mediaPath(ed.cuts(j)(0),prep)
 If nativeMpeg(source,src,j,first,last,full,False) Then Exit Function
 If aviSource(source)>0 Then
  aviLayer source,src,j,first,last,full
  Exit Function
 End If
 cmd="ffmpeg -nostdin -v error -n -threads 2 -protocol_whitelist file"
 ' Keep one second of preroll. The final cut stays on the 24 fps frame grid.
 If src>=48 Then
  seekSec=(src \ rate)-1
  src=src-seekSec*rate
  cmd=cmd & " -ss " & seekSec
 End If
 ' Preserve fractional timestamps after a seek, e.g. for 29.97 fps footage.
 filters="fps=24:start_time=0:round=near,tpad=stop_mode=clone:stop=2,trim=start_frame=" & src & ":end_frame=" & (src+last-first+1) & ",setpts=PTS-STARTPTS"
 filters=filters & ",scale=1280:720:force_original_aspect_ratio=decrease:force_divisible_by=2,pad=1280:720:(ow-iw)/2:(oh-ih)/2,setsar=1,format=yuv420p"
 If Not full Then filters=filters & ",scale=96:54:flags=area,format=yuv444p"
 decodeLayer=cmd & " -i " & quoteArg(source) & " -map 0:v:0 -an -vf " & quoteArg(filters) & " -c:v rawvideo -threads 1 -f image2 -start_number " & first & " layer" & j & "_%04d.raw" & Chr(10)
End Function

Private Sub renderProgress(frame As Long,total As Long)
 notice "RENDER","Basic compositor    /    frame " & (frame+1) & " of " & total & "    /    Keep Calc open."
 ThisComponent.unlockControllers()
 Wait 1
 ThisComponent.lockControllers()
End Sub

' Process each frame in strips. A full 720p array of boxed Basic values
' would occupy far more memory than the 1,382,400 bytes in the raw file.
Private Sub mixFrame(files As Object,paths() As String,weights() As Double,layers As Long,outPath As String,full As Boolean)
 Dim streams(49) As Object,st As Object,i As Long,j As Long,strips As Long,size As Long
 Dim canvas As Variant,layer As Variant
 strips=1 : size=15552
 If full Then strips=24 : size=57600
 For j=1 To layers
  streams(j)=files.openFileRead(ConvertToURL(paths(j)))
 Next
 st=files.openFileWrite(ConvertToURL(outPath))
 For i=1 To strips
  canvas=readSamples(streams(1),size)
  For j=2 To layers
   layer=readSamples(streams(j),size)
   canvas=blendSamples(canvas,layer,weights(j))
  Next
  st.writeBytes(canvas)
 Next
 st.closeOutput()
 For j=1 To layers
  streams(j).closeInput()
 Next
End Sub

' A batch holds at most four seconds of decoded video. Walk down from V3
' until an opaque layer hides everything beneath it, then blend upwards.
Private Sub composeBatch(files As Object,batchStart As Long,n As Long,fromF As Long,full As Boolean,order() As Long,count As Long,curves() As Variant)
 Dim i As Long,j As Long,k As Long,t As Long,first(48) As Long,last(48) As Long,beginAt As Long
 Dim alpha(48,95) As Double,w As Double,prep As String,cmd As String
 Dim outPath As String,paths(49) As String,weights(49) As Double,layers As Long
 For j=1 To 48
  first(j)=n
 Next
 For k=0 To n-1
  t=batchStart+k
  For i=count To 1 Step -1
   j=order(i) : beginAt=ed.cuts(j)(2)
   If t>=beginAt And t<beginAt+ed.cuts(j)(4) Then
    w=curves(j)(t-high(fromF,beginAt))
    If w>0 Then
     alpha(j,k)=w
     first(j)=low(k,first(j)) : last(j)=k
     If w=1 Then Exit For
    End If
   End If
  Next
 Next
 For j=1 To 48
  If first(j)<n Then cmd=cmd & decodeLayer(j,first(j),last(j),batchStart,full,prep)
 Next
 If cmd<>"" Then executeJob prep & cmd
 For k=0 To n-1
  outPath=framePath("out",k) : layers=0
  For i=1 To count
   j=order(i) : w=alpha(j,k)
   If w>0 Then
    If layers=0 And w<1 Then
     blackPlate files,full
     layers=1 : paths(1)=ed.scratch & "/black"
    End If
    layers=layers+1 : weights(layers)=w
    paths(layers)=framePath("layer" & j & "_",k)
    If Not FileExists(paths(layers)) Then refuse("Missing decoded frame on clip " & j & " at frame " & (batchStart+k))
   End If
  Next
  If layers=0 Then
   blackPlate files,full
   FileCopy ed.scratch & "/black",outPath
  ElseIf layers=1 Then
   ' An opaque frame needs only a rename, even at 1280 x 720.
   Name paths(1) As outPath
  Else
   If full Then renderProgress batchStart+k,ed.span
   mixFrame files,paths(),weights(),layers,outPath,full
  End If
 Next
End Sub

Private Function readLE(buf As Variant,p As Long,n As Long) As Double
 Dim i As Long,v As Double
 For i=p+n-1 To p Step -1
  v=v*256+(buf(i) And 255)
 Next
 readLE=v
End Function

Private Function fourCC(buf As Variant,p As Long) As String
 Dim i As Long,s As String
 For i=p To p+3
  s=s & Chr(buf(i) And 255)
 Next
 fourCC=s
End Function

' Locate the sample payload in ordinary 48 kHz stereo PCM WAVs. Skip optional
' chunks and alignment bytes. Other encodings go through the source decoder.
Private Function waveData(path As String,ByRef bytes As Long) As Long
 Dim files As Object,st As Object,buf() As Byte,p As Long,lim As Double,size As Double
 Dim chunk As Long,kind As String,valid As Boolean
 If LCase(Right(path,4))<>".wav" Then Exit Function
 On Error GoTo done
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 st=files.openFileRead(ConvertToURL(path))
 If st.readBytes(buf(),12)<>12 Then GoTo done
 If fourCC(buf(),0)<>"RIFF" Or fourCC(buf(),8)<>"WAVE" Then GoTo done
 lim=readLE(buf(),4,4)+8
 If lim>st.getLength() Or lim>2147483647 Then GoTo done
 p=12
 For chunk=1 To 256
  If p+8>lim Then Exit For
  st.seek(p)
  If st.readBytes(buf(),8)<>8 Then Exit For
  kind=fourCC(buf(),0) : size=readLE(buf(),4,4) : p=p+8
  If p+size>lim Then Exit For
  If kind="fmt " And size>=16 Then
   If st.readBytes(buf(),16)<>16 Then Exit For
   valid=(readLE(buf(),0,2)=1 And readLE(buf(),2,2)=2 And readLE(buf(),4,4)=48000 And readLE(buf(),12,2)=4 And readLE(buf(),14,2)=16)
  ElseIf kind="data" And valid Then
   If size>=4 And size Mod 4=0 Then
    bytes=CLng(size)
    waveData=p
   End If
   Exit For
  End If
  p=p+size+(size Mod 2)
 Next
done:
 On Error Resume Next
 st.closeInput()
End Function

' One timeline frame contains 2,000 left/right pairs at 48 kHz. Each decoder
' produces just one source. Basic positions the stream and mixes every sample.
Private Function decodeAudio(j As Long,src As Long,n As Long,ByRef prep As String,ByRef skip As Long) As String
 Dim source As String,cmd As String,seconds As Long
 source=mediaPath(ed.cuts(j)(0),prep)
 skip=0
 If nativeMpeg(source,src,j,0,n-1,False,True) Then Exit Function
 If aviSource(source)>0 Then
  aviTrack source,src,j,n
  Exit Function
 End If
 cmd="ffmpeg -nostdin -v error -n -threads 2 -protocol_whitelist file"
 ' Always decode from the same point for a given clip. Seeking directly
 ' to the playhead can change AAC samples relative to a full export.
 seconds=high(0,(ed.cuts(j)(3) \ rate)-2)
 If seconds>0 Then cmd=cmd & " -ss " & seconds
 skip=(src-seconds*rate)*8000&
 decodeAudio=cmd & " -i " & quoteArg(source) & " -map 0:a:0 -vn -t " & ((src-seconds*rate+n+23) \ rate) & " -ac 2 -ar 48000 -f s16le track" & j & ".pcm" & Chr(10)
End Function

' UNO reads signed bytes. Only the high byte of a PCM word carries its sign.
Private Sub sumTrack(raw As Variant,got As Long,total() As Double,gain As Double,delta As Double)
 Dim i As Long,k As Long,w As Double
 w=gain
 For i=0 To got-4 Step 4
  total(k)=total(k)+((raw(i) And 255)+raw(i+1)*256&)*w
  total(k+1)=total(k+1)+((raw(i+2) And 255)+raw(i+3)*256&)*w
  k=k+2 : w=w+delta
 Next
End Sub

' Sum in floating point first. Opposite phases can cancel even above full scale.
Private Sub writeMix(st As Object,total() As Double)
 Dim raw(7999) As Byte,i As Long,k As Long,q As Long
 For i=0 To 3999
  q=CLng(total(i))
  If q>32767 Then
   q=32767 : ed.clipped=ed.clipped+1
  ElseIf q< -32768 Then
   q=-32768 : ed.clipped=ed.clipped+1
  End If
  raw(k)=q And 255
  raw(k+1)=(q And 65535) \ 256
  k=k+2
 Next
 st.writeBytes(raw())
End Sub

Private Sub renderAudio(fromF As Long,n As Long)
 Dim files As Object,streams(48) As Object,st As Object,prep As String,cmd As String
 Dim first(48) As Long,last(48) As Long,skip(48) As Long,fi(48) As Long,fo(48) As Long
 Dim paths(48) As String,leftBytes(48) As Long,header As Long
 Dim ids(48) As Long,count As Long,j As Long,b As Long,i As Long,t As Long,src As Long,offset As Long
 Dim active(48) As Long,tracks As Long,gain As Double,delta As Double,remain As Long
 Dim raw() As Byte,silence(7999) As Byte,got As Long,total() As Double,passed As Boolean
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 ed.clipped=0
 For j=1 To 48
  b=ed.cuts(j)(0)
  If b>0 Then
   first(j)=high(fromF,ed.cuts(j)(2))
   last(j)=low(fromF+n,ed.cuts(j)(2)+ed.cuts(j)(4))
   If last(j)>first(j) And ed.media(b)(4)=1 And ed.cuts(j)(5)>0 Then
    count=count+1 : ids(count)=j
    src=ed.cuts(j)(3)+first(j)-ed.cuts(j)(2)
    fi(j)=overlap(j,True) : fo(j)=overlap(j,False)
    paths(j)=ed.media(b)(0)
    header=waveData(paths(j),leftBytes(j))
    If header>0 Then
     skip(j)=header+low(leftBytes(j),src*8000&)
     leftBytes(j)=high(0,leftBytes(j)-src*8000&)
    Else
     cmd=cmd & decodeAudio(j,src,last(j)-first(j),prep,skip(j))
     paths(j)=ed.scratch & "/track" & j & ".pcm"
     leftBytes(j)=(last(j)-first(j))*8000&
    End If
   End If
  End If
 Next
 If cmd<>"" Then executeJob prep & cmd
 For i=1 To count
  j=ids(i)
  streams(j)=files.openFileRead(ConvertToURL(paths(j)))
  streams(j).seek(low(skip(j),streams(j).getLength()))
 Next
 st=files.openFileWrite(ConvertToURL(ed.scratch & "/mix.pcm"))
 For t=fromF To fromF+n-1
  If ed.doing And n>72 And (t-fromF) Mod 48=0 Then
   notice "MIX","Basic stereo mix    /    frame " & (t-fromF+1) & " of " & n
   ThisComponent.unlockControllers()
   Wait 1
   ThisComponent.lockControllers()
  End If
  tracks=0
  For i=1 To count
   j=ids(i)
   If t>=first(j) And t<last(j) Then
    tracks=tracks+1 : active(tracks)=j
   End If
  Next
  If tracks=0 Then
   st.writeBytes(silence())
  Else
   passed=False
   For i=1 To tracks
    j=active(i)
    offset=t-ed.cuts(j)(2) : remain=ed.cuts(j)(4)-offset
    gain=ed.cuts(j)(5)/100 : delta=0
    ' The ramp belongs to the clip, even if playback starts mid-dissolve.
    If offset<fi(j) Then
     delta=gain/(fi(j)*2000&)
     gain=gain*offset/fi(j)
    ElseIf remain<=fo(j) Then
     delta=-gain/(fo(j)*2000&)
     gain=gain*remain/fo(j)
    End If
    got=0
    If leftBytes(j)>0 Then
     got=streams(j).readBytes(raw(),low(8000,leftBytes(j)))
     leftBytes(j)=leftBytes(j)-got
    End If
    If tracks=1 And gain=1 And delta=0 And got=8000 Then
     st.writeBytes(raw())
     passed=True
    Else
     If i=1 Then
      ReDim total(3999)
     End If
     If got>0 Then sumTrack raw(),got,total(),gain,delta
    End If
   Next
   If Not passed Then writeMix st,total()
  End If
 Next
 st.closeOutput()
 For i=1 To count
  streams(ids(i)).closeInput()
 Next
End Sub

' Write a standard stereo PCM WAV without encoding or processing the mix again.
Private Sub writeWave(n As Long)
 Dim files As Object,st As Object,src As Object,raw() As Byte,bytes As Long,k As Long
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 bytes=n*8000&
 src=files.openFileRead(ConvertToURL(ed.scratch & "/mix.pcm"))
 st=files.openFileWrite(ConvertToURL(ed.scratch & "/sound.wav"))
 writeWords st,Array("RIFF",bytes+36,"WAVE","fmt ",16,1+2*65536,48000,192000,4+16*65536,"data",bytes)
 Do While bytes>0
  k=low(bytes,64000)
  If src.readBytes(raw(),k)<>k Then refuse("Incomplete stereo mix.")
  st.writeBytes(raw())
  bytes=bytes-k
 Loop
 st.closeOutput()
 src.closeInput()
End Sub

Private Sub publishFile(fn As String,dest As String)
 executeJob "mv -nT -- " & quoteArg(fn) & " " & quoteArg(dest) & Chr(10) & "if test -e " & quoteArg(fn) & "; then echo 'Output already exists.' >&2; exit 1; fi"
End Sub

' Classic AVI with one I420 image and 2,000 stereo PCM samples per frame.
' 324-byte header, 1,390,416 bytes per pair, then idx1 (8 + 32 per pair).
Private Sub aviCheck(n As Long)
 If n<1 Or n>1544 Then refuse("Uncompressed AVI supports 1 to 1544 frames (about 64 s). Use MP4 for longer edits.")
End Sub

' Four-character identifiers and little-endian DWORDs share 4-byte slots.
Private Sub writeWords(st As Object,values As Variant)
 Dim buf() As Byte,p As Long,k As Long,v As Variant,d As Long
 ReDim buf((UBound(values)+1)*4-1)
 For Each v In values
  If VarType(v)=8 Then
   For k=1 To 4
    buf(p)=Asc(Mid(v,k,1)) : p=p+1
   Next
  Else
   d=CLng(v)
   For k=1 To 4
    buf(p)=d And 255 : p=p+1
    If d>=0 Then d=d \ 256
   Next
  End If
 Next
 st.writeBytes(buf())
End Sub

Private Sub aviStart(n As Long)
 Dim files As Object
 aviCheck n
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 ed.aviFrames=n
 ed.aviAudio=files.openFileRead(ConvertToURL(ed.scratch & "/mix.pcm"))
 If ed.aviAudio.getLength()<>n*8000& Then refuse("Audio length does not match the AVI timeline.")
 ed.aviOut=files.openFileWrite(ConvertToURL(ed.scratch & "/movie.avi"))
 aviHeader ed.aviOut,n
End Sub

Private Sub aviHeader(st As Object,n As Long)
 Dim videoSize As Long,rect As Long
 videoSize=1382400 : rect=1280+720*65536
 writeWords st,Array("RIFF",324+n*1390448,"AVI ","LIST",292,"hdrl")
 writeWords st,Array("avih",56,41667,1390416*24,0,272,n,0,2,videoSize,1280,720,0,0,0,0)
 writeWords st,Array("LIST",116,"strl","strh",56,"vids","I420",0,0,0,1,24,0,n,videoSize,-1,0,0,rect)
 writeWords st,Array("strf",40,40,1280,720,1+12*65536,"I420",videoSize,0,0,0,0)
 writeWords st,Array("LIST",92,"strl","strh",56,"auds",0,0,0,0,4,192000,0,n*2000&,8000,-1,4,0,0)
 writeWords st,Array("strf",16,1+2*65536,48000,192000,4+16*65536)
 writeWords st,Array("LIST",4+n*1390416,"movi")
End Sub

Private Sub aviAppend(batchStart As Long,length As Long)
 Dim files As Object,src As Object,k As Long,i As Long,buf() As Byte
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 For k=0 To length-1
  If k Mod 12=0 Then renderProgress batchStart+k,ed.aviFrames
  src=files.openFileRead(ConvertToURL(framePath("out",k)))
  writeWords ed.aviOut,Array("00db",1382400)
  For i=1 To 24
   If src.readBytes(buf(),57600)<>57600 Then refuse("Incomplete image for AVI frame " & (batchStart+k))
   ed.aviOut.writeBytes(buf())
  Next
  src.closeInput()
  writeWords ed.aviOut,Array("01wb",8000)
  If ed.aviAudio.readBytes(buf(),8000)<>8000 Then refuse("Incomplete audio for AVI frame " & (batchStart+k))
  ed.aviOut.writeBytes(buf())
 Next
End Sub

Private Sub aviIndex(st As Object,n As Long)
 Dim k As Long,offset As Long
 writeWords st,Array("idx1",n*32&)
 ' Offsets start at the movi identifier. Every I420 frame can be sought independently.
 offset=4
 For k=1 To n
  writeWords st,Array("00db",16,offset,1382400,"01wb",16,offset+1382408,8000)
  offset=offset+1390416
 Next
End Sub

Private Sub aviFinish(dest As String)
 aviIndex ed.aviOut,ed.aviFrames
 ed.aviAudio.closeInput()
 ed.aviOut.closeOutput()
 ed.aviAudio=Nothing : ed.aviOut=Nothing
 If FileLen(ed.scratch & "/movie.avi")<>332+ed.aviFrames*1390448 Then refuse("AVI file is incomplete.")
 publishFile "movie.avi",dest
End Sub

' Only accept the exact two-stream AVI layout written here. The same header
' and index builders serve the reader and the writer, including every offset.
Private Function aviMatches(st As Object,expected As Object,n As Long) As Boolean
 Dim got() As Byte,want() As Byte,i As Long
 If st.readBytes(got(),n)<>n Then Exit Function
 If expected.readBytes(want(),n)<>n Then Exit Function
 For i=0 To n-1
  If got(i)<>want(i) Then Exit Function
 Next
 aviMatches=True
End Function

Private Function aviSource(path As String) As Long
 Dim files As Object,st As Object,expected As Object,n As Long,size As Double
 If LCase(Right(path,4))<>".avi" Then Exit Function
 On Error GoTo done
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 st=files.openFileRead(ConvertToURL(path))
 size=st.getLength()
 If size<1390780 Or size>2147483647 Then GoTo done
 n=(CLng(size)-332) \ 1390448
 If n>1544 Or size<>332+n*1390448 Then GoTo done
 expected=CreateUnoService("com.sun.star.io.Pipe")
 aviHeader expected,n
 If Not aviMatches(st,expected,324) Then GoTo done
 st.seek(324+n*1390416)
 aviIndex expected,n
 If aviMatches(st,expected,8+n*32&) Then aviSource=n
done:
 On Error Resume Next
 st.closeInput()
 expected.closeOutput()
 expected.closeInput()
End Function

' Check each requested chunk before reading samples. Offsets derive from
' frame numbers and fixed sizes, never from externally supplied pointers.
Private Sub aviSeek(st As Object,frame As Long,kind As String)
 Dim p As Long,size As Long,buf() As Byte
 If frame<0 Or frame>=1544 Then refuse("AVI frame outside the source.")
 p=324+frame*1390416 : size=1382400
 If kind="01wb" Then p=p+1382408 : size=8000
 st.seek(p)
 If st.readBytes(buf(),8)<>8 Then refuse("Incomplete AVI source.")
 If fourCC(buf(),0)<>kind Or readLE(buf(),4,4)<>size Then refuse("Unexpected AVI chunk at frame " & frame)
End Sub

' Fast monitor samples pixel centers. PROOF requests the complete frame
' and uses the shared area scaler after compositing.
Private Sub aviPreview(st As Object,out As Object)
 Dim plane As Long,row As Long,x As Long,w As Long,h As Long,p As Long,offset As Long
 Dim sample(95) As Long,scan() As Byte,preview(15551) As Byte
 offset=st.getPosition()
 For plane=0 To 2
  w=640 : h=360
  If plane=0 Then w=1280 : h=720
  For x=0 To 95
   sample(x)=((2*x+1)*w) \ 192
  Next
  For row=0 To 53
   st.seek(offset+(((2*row+1)*h) \ 108)*w)
   If st.readBytes(scan(),w)<>w Then refuse("Incomplete AVI preview.")
   For x=0 To 95
    preview(p)=scan(sample(x)) And 255 : p=p+1
   Next
  Next
  offset=offset+w*h
 Next
 out.writeBytes(preview())
End Sub

Private Sub aviLayer(path As String,src As Long,j As Long,first As Long,last As Long,full As Boolean)
 Dim files As Object,st As Object,out As Object,buf() As Byte,k As Long,i As Long
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 st=files.openFileRead(ConvertToURL(path))
 For k=first To last
  aviSeek st,src+k-first,"00db"
  out=files.openFileWrite(ConvertToURL(framePath("layer" & j & "_",k)))
  If full Then
   For i=1 To 24
    If st.readBytes(buf(),57600)<>57600 Then refuse("Incomplete AVI picture.")
    out.writeBytes(buf())
   Next
  Else
   aviPreview st,out
  End If
  out.closeOutput()
 Next
 st.closeInput()
End Sub

Private Sub aviTrack(path As String,src As Long,j As Long,n As Long)
 Dim files As Object,st As Object,out As Object,buf() As Byte,k As Long
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 st=files.openFileRead(ConvertToURL(path))
 out=files.openFileWrite(ConvertToURL(ed.scratch & "/track" & j & ".pcm"))
 For k=0 To n-1
  aviSeek st,src+k,"01wb"
  If st.readBytes(buf(),8000)<>8000 Then refuse("Incomplete AVI audio.")
  out.writeBytes(buf())
 Next
 out.closeOutput()
 st.closeInput()
End Sub

Private Sub aviClose()
 On Error Resume Next
 ed.aviAudio.closeInput()
 ed.aviOut.closeOutput()
 ed.aviAudio=Nothing : ed.aviOut=Nothing
End Sub

' Read only pictures from the requested trim. The MPEG module checks offsets,
' packet sizes, channel layout and the encoder signature before native reads.
Private Function nativeMpeg(path As String,src As Long,j As Long,first As Long,last As Long,full As Boolean,audioOnly As Boolean) As Boolean
 Dim entries As Variant,files As Object,st As Object,out As Object,k As Long,f As Long
 Dim packet As Variant,pixels As Variant
 entries=mpegIndex(path)
 If Not IsArray(entries) Then Exit Function
 If src<0 Or src+last-first>UBound(entries,1) Then refuse("Trim exceeds the MPEG source.")
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 st=files.openFileRead(ConvertToURL(path))
 If audioOnly Then
  If LCase(Right(path,4))<>".mpg" Then refuse("M1V has no audio track.")
  out=files.openFileWrite(ConvertToURL(ed.scratch & "/track" & j & ".pcm"))
 End If
 For k=first To last
  f=src+k-first
  If audioOnly Then
   st.seek(entries(f,0)+entries(f,1)+21)
   psStereo st,out
  Else
   If last>first And (k-first) Mod 4=0 Then renderProgress k-first,last-first+1
   st.seek(entries(f,0))
   packet=readSamples(st,entries(f,1))
   pixels=mpegPixels(packet)
   If Not IsArray(pixels) Then refuse("Invalid MPEG picture at source frame " & f)
   out=files.openFileWrite(ConvertToURL(framePath("layer" & j & "_",k)))
   If full Then
    mpegExpand pixels,out
   Else
    out.writeBytes(pixels)
   End If
   out.closeOutput()
  End If
 Next
 If audioOnly Then out.closeOutput()
 st.closeInput()
 nativeMpeg=True
End Function

' Render exactly the 96 x 54 monitor composite. The .m1v elementary stream
' carries pictures alone. The .mpg program stream adds lossless stereo.
Private Sub renderMpeg(files As Object,n As Long,dest As String,order() As Long,count As Long,curves() As Variant)
 Dim packed As Boolean,st As Object,sound As Object,src As Object,k As Long
 Dim batchStart As Long,length As Long,data As Variant,video As Variant
 packed=(LCase(Right(dest,4))=".mpg")
 st=files.openFileWrite(ConvertToURL(ed.scratch & "/mpeg"))
 If packed Then
  renderAudio 0,n
  sound=files.openFileRead(ConvertToURL(ed.scratch & "/mix.pcm"))
  psStart st,n
 End If
 For batchStart=0 To n-1 Step 24
  length=low(24,n-batchStart)
  renderProgress batchStart,n
  composeBatch files,batchStart,length,0,False,order(),count,curves()
  For k=0 To length-1
   If k Mod 4=0 Then
    notice "MPEG-1","Encoding in Basic    /    96 × 54    /    frame " & (batchStart+k+1) & " of " & n
    ThisComponent.unlockControllers()
    Wait 1
    ThisComponent.lockControllers()
   End If
   src=files.openFileRead(ConvertToURL(framePath("out",k)))
   data=readSamples(src,15552)
   src.closeInput()
   video=mpegPicture(data,batchStart+k,n)
   If packed Then
    psFrame st,sound,batchStart+k,video
   Else
    st.writeBytes(video)
   End If
  Next
  executeJob "rm -f layer*.raw out*.raw"
 Next
 If packed Then
  psFinish st
  sound.closeInput()
 End If
 st.closeOutput()
 publishFile "mpeg",dest
End Sub

Private Sub renderCut(fromF As Long,n As Long,mode As String,dest As String)
 Dim files As Object,order(48) As Long,curves(48) As Variant,count As Long,batchStart As Long,length As Long
 Dim chunks As String,chunk As String,full As Boolean,cmd As String,avi As Boolean
 workspace
 ThisComponent.calculateAll()
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 full=(mode="export")
 avi=(full And LCase(Right(dest,4))=".avi")
 If mode="wave" Then
  renderAudio fromF,n
  writeWave n
  publishFile "sound.wav",dest
  Exit Sub
 End If
 count=videoStack(fromF,n,order(),curves())
 If full And (LCase(Right(dest,4))=".mpg" Or LCase(Right(dest,4))=".m1v") Then
  renderMpeg files,n,dest,order(),count,curves()
  Exit Sub
 End If
 If mode="proof" Then
  composeBatch files,fromF,1,fromF,True,order(),count,curves()
  Exit Sub
 End If
 If mode<>"still" Then renderAudio fromF,n
 If mode="play" Then writeWave n
 If avi Then aviStart n
 For batchStart=fromF To fromF+n-1 Step 96
  length=low(96,fromF+n-batchStart)
  If full Then renderProgress batchStart,n
  composeBatch files,batchStart,length,fromF,full,order(),count,curves()
  If avi Then
   aviAppend batchStart,length
   executeJob "rm -f layer*.raw out*.raw"
  ElseIf full Then
   chunk="part" & batchStart & ".mp4"
   chunks=chunks & "file " & chunk & Chr(10)
   cmd="ffmpeg -nostdin -v error -n -f image2 -c:v rawvideo -pixel_format yuv420p -video_size 1280x720 -framerate 24 -start_number 0 -i out%04d.raw -c:v libx264 -threads 4 -preset veryfast -crf 17 " & chunk
   executeJob cmd & Chr(10) & "rm -f layer*.raw out*.raw"
  End If
 Next
 If avi Then
  aviFinish dest
 ElseIf full Then
  writeText "parts",chunks
  executeJob "ffmpeg -nostdin -v error -n -f concat -safe 1 -i parts -f s16le -ar 48000 -ac 2 -i mix.pcm -map 0:v:0 -map 1:a:0 -c:v copy -c:a aac -b:a 192k -movflags +faststart -f mp4 " & quoteArg(dest)
 End If
End Sub

Private Function channel(v As Double) As Double
 If v<0 Then
  channel=0
 ElseIf v>255 Then
  channel=255
 Else
  channel=CInt(v)
 End If
End Function

' Read one planar 1280x720 YUV420 frame. Return 96x54 YUV444 in monitor order.
' With coordinates in thirds of a sample, three output rows cover exactly
' 40 luma rows or 20 chroma rows. Only the edge samples get fractional weights.
Private Function scalePreview(st As Object) As Variant
 Dim result(15551) As Byte,src() As Byte,tmp(95,39) As Long
 Dim lo(95) As Long,hi(95) As Long,leftW(95) As Long,rightW(95) As Long
 Dim plane As Long,stepSize As Long,width As Long,area As Long,row As Long
 Dim strip As Long,y As Long,x As Long,p As Long,i As Long,v As Long
 For plane=0 To 2
  stepSize=20
  If plane=0 Then stepSize=40
  width=stepSize*32 : area=stepSize*stepSize
  For x=0 To 95
   lo(x)=(x*stepSize) \ 3
   hi(x)=((x+1)*stepSize-1) \ 3
   leftW(x)=3*(lo(x)+1)-x*stepSize
   rightW(x)=(x+1)*stepSize-3*hi(x)
  Next
  For strip=0 To 17
   If st.readBytes(src(),width*stepSize)<>width*stepSize Then refuse("Incomplete 720p video frame.")
   For y=0 To stepSize-1
    row=width*y
    For x=0 To 95
     v=0
     For i=row+lo(x)+1 To row+hi(x)-1
      v=v+(src(i) And 255)
     Next
     tmp(x,y)=3*v+leftW(x)*(src(row+lo(x)) And 255)+rightW(x)*(src(row+hi(x)) And 255)
    Next
   Next
   For y=0 To 2
    For x=0 To 95
     v=0
     For i=lo(y)+1 To hi(y)-1
      v=v+tmp(x,i)
     Next
     v=3*v+leftW(y)*tmp(x,lo(y))+rightW(y)*tmp(x,hi(y))
     result(p)=(v+area\2) \ area
     p=p+1
    Next
   Next
  Next
 Next
 scalePreview=result()
End Function

' Unpack the three 96 x 54 planes into the monitor's numeric R/G/B cells.
Private Sub paintPixels(files As Object,k As Long,proof As Boolean)
 Dim data As Variant,pixels(53) As Variant,rowData() As Variant,y As Long,x As Long,p As Long
 Dim lum As Double,u As Double,v As Double,st As Object
 st=files.openFileRead(ConvertToURL(framePath("out",k)))
 If proof Then
  data=scalePreview(st)
 Else
  data=readSamples(st,15552)
 End If
 st.closeInput()
 For y=0 To 53
  ReDim rowData(287)
  For x=0 To 287 Step 3
   lum=1.164384*((data(p) And 255)-16)
   u=(data(p+5184) And 255)-128
   v=(data(p+10368) And 255)-128
   rowData(x)=channel(lum+1.596027*v)
   rowData(x+1)=channel(lum-0.391762*u-0.812968*v)
   rowData(x+2)=channel(lum+2.017232*u)
   p=p+1
  Next
  pixels(y)=rowData()
 Next
 band(ed.ui,12,3,288,54).setDataArray(pixels())
End Sub

Private Sub monitor(play As Boolean,proof As Boolean)
 Dim files As Object,n As Long,k As Long,started As Double,elapsed As Double,goal As Long,original As Long
 n=1 : original=ed.pos
 If play Then
  If ed.pos>=ed.span Then refuse("Move the playhead inside the sequence.")
  n=low(72,ed.span-ed.pos)
  renderCut ed.pos,n,"play",""
 ElseIf proof Then
  notice "PROOF","Compositing at 1280 × 720 and scaling in Basic. Allow several seconds."
  ThisComponent.unlockControllers()
  Wait 20
  ThisComponent.lockControllers()
  renderCut ed.pos,1,"proof",""
 Else
  renderCut ed.pos,1,"still",""
 End If
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 If play Then
  Dim soundFile As String,player As String
  soundFile=quoteArg(ed.scratch & "/sound.wav")
  player="if command -v ffplay >/dev/null; then exec ffplay -loglevel quiet -nodisp -autoexit -i " & soundFile & "; else exec aplay -q " & soundFile & "; fi"
  Shell("/bin/sh",0,"-c " & Chr(34) & player & Chr(34),False)
 End If
 started=CDbl(GetSystemTicks())
 Do
  paintPixels files,k,proof
  ed.pos=original+k
  cellAt(ed.ui,117,2).String=stamp(ed.pos)
  cellAt(ed.ui,5,61).Value=ed.pos
  If play Then drawMain
  If k>=n-1 Then Exit Do
  ThisComponent.unlockControllers()
  Do
   Wait 8
   elapsed=(CDbl(GetSystemTicks())-started)/1000
   If elapsed<0 Then elapsed=elapsed+4294967.296
  Loop While elapsed*rate<low(n-1,k+3)
  ThisComponent.lockControllers()
  goal=low(n-1,high(k+1,Int(elapsed*rate)))
  k=goal
 Loop
 If play Then
  cellAt(ed.db,2,0).Value=ed.pos
  drawMain
  marker
 End If
End Sub

' Install a per-document listener on Calc's grid. Keep normal cell drags intact.
Sub Attach(Optional eventData)
 Dim pane As Object, child As Object, tk As Object, area As Double, largest As Double
 On Error GoTo unavailable
 Detach
 tk=CreateUnoService("com.sun.star.awt.Toolkit")
 For Each pane In ThisComponent.CurrentController.Frame.ComponentWindow.Windows
  If HasUnoInterfaces(pane,"com.sun.star.awt.XWindow2") And pane.PosSize.Width>60 And pane.PosSize.Height>60 Then
   For Each child In pane.Windows
    area=CDbl(child.PosSize.Width)*child.PosSize.Height
    If area>largest Then
     largest=area
     dropWindow=child
    End If
   Next
  End If
 Next
 If largest<=0 Then Exit Sub
 dropTarget=tk.getDropTarget(dropWindow)
 dropListener=CreateUnoListener("BinFiles_","com.sun.star.datatransfer.dnd.XDropTargetListener")
 dropTarget.addDropTargetListener(dropListener)
 dropReady=True
 Exit Sub
unavailable:
 dropReady=False
End Sub

Sub Detach(Optional eventData)
 On Error Resume Next
 If dropReady Then dropTarget.removeDropTargetListener(dropListener)
 dropReady=False : fileDrag=False
 dropListener=Nothing : dropTarget=Nothing : dropWindow=Nothing
End Sub

Sub BinFiles_disposing(ev)
 dropReady=False
End Sub

Private Function uriFlavor(item As Variant) As Boolean
 uriFlavor=(LCase(Trim(Split(item.MimeType,";")(0)))="text/uri-list")
End Function

Sub BinFiles_dragEnter(ev)
 EnableReschedule False
 Dim item As Variant
 fileDrag=False
 If ThisComponent.CurrentController.ActiveSheet.Name<>"Studio" Then Exit Sub
 For Each item In ev.SupportedDataFlavors
  If uriFlavor(item) Then
   fileDrag=True
   ev.Context.acceptDrag(1)
   Exit Sub
  End If
 Next
End Sub

Sub BinFiles_dragOver(ev)
 EnableReschedule False
 If fileDrag Then ev.Context.acceptDrag(1)
End Sub

Sub BinFiles_dropActionChanged(ev)
 EnableReschedule False
 If fileDrag Then ev.Context.acceptDrag(1)
End Sub

Sub BinFiles_dragExit(ev)
 EnableReschedule False
 fileDrag=False
End Sub

Private Function overBin(x As Long,y As Long) As Boolean
 Dim ctrl As Object,s As Object,j As Long,leftCol As Long,topRow As Long
 Dim w As Long,h As Long,topY As Long,unit As New com.sun.star.awt.Size,px As Variant,zoom As Double
 ctrl=ThisComponent.CurrentController : s=ctrl.ActiveSheet
 leftCol=ctrl.FirstVisibleColumn : topRow=ctrl.FirstVisibleRow
 If s.Name<>"Studio" Or leftCol>=12 Or topRow>56 Then Exit Function
 unit.Width=10000 : unit.Height=10000
 px=dropWindow.convertSizeToPixel(unit,0)
 zoom=ctrl.ZoomValue/1000000
 w=(12-leftCol)*high(1,Int(s.Columns.getByIndex(0).Width*px.Width*zoom))
 For j=topRow To 56
  h=h+high(1,CLng(s.Rows.getByIndex(j).Height*px.Height*zoom))
  If j<2 Then topY=h
 Next
 overBin=(x>=0 And x<w And y>=topY And y<h)
End Function

Private Function uriText(raw As Variant) As String
 Dim pipe As Object,reader As Object,t As String
 If IsArray(raw) Then
  pipe=CreateUnoService("com.sun.star.io.Pipe")
  pipe.writeBytes(raw)
  pipe.closeOutput()
  reader=CreateUnoService("com.sun.star.io.TextInputStream")
  reader.setInputStream(pipe)
  reader.setEncoding("UTF-8")
  Do While Not reader.isEOF()
   t=t & reader.readLine() & Chr(10)
  Loop
  reader.closeInput()
 Else
  t=CStr(raw)
 End If
 uriText=Replace(t,Chr(13),Chr(10))
End Function

Sub BinFiles_drop(ev)
 ' Keep the native drop alive until we have our own copy of the URI list.
 EnableReschedule False
 Dim item As Variant,source As Object,ok As Boolean
 On Error GoTo badDrop
 If Not fileDrag Then GoTo done
 fileDrag=False
 ev.Context.acceptDrop(1)
 If ed.doing Then GoTo reject
 ed.ui=ThisComponent.Sheets.getByName("Studio")
 If Not overBin(ev.LocationX,ev.LocationY) Then
  notice "CHECK","Drop files on MEDIA BIN, above the UNDO button."
  GoTo reject
 End If
 source=ev.Transferable
 For Each item In source.getTransferDataFlavors()
  If uriFlavor(item) Then
   ed.queuedFiles=uriText(source.getTransferData(item))
   Exit For
  End If
 Next
 ok=(Len(ed.queuedFiles)>0)
 ev.Context.dropComplete(ok)
 EnableReschedule True
 If ok Then
  runAction "batch",0,0
 Else
  notice "CHECK","No file paths received. Use SOURCE PATH and IMPORT."
 End If
 ed.queuedFiles=""
 Exit Sub
badDrop:
 On Error Resume Next
 fileDrag=False : ed.queuedFiles=""
 notice "CHECK","Drop failed. Use SOURCE PATH and IMPORT."
reject:
 On Error Resume Next
 ev.Context.dropComplete(False)
done:
 EnableReschedule True
End Sub

Private Function localURI(entry As String) As String
 On Error GoTo ignore
 If LCase(Left(entry,17))="file://localhost/" Then entry="file:///" & Mid(entry,18)
 If LCase(Left(entry,8))<>"file:///" Then Exit Function
 If InStr(entry,"%00") Or InStr(entry,"?") Or InStr(entry,"#") Then Exit Function
 localURI=ConvertFromURL(entry)
ignore:
End Function

' All controls are spreadsheet cells, dispatched through the sheet double-click event.
Function ClickCell(target As Object) As Boolean
 Dim x As Long,y As Long,a As Variant,cmd As String,v As Long,w As Long
 ClickCell=True
 If ed.doing Then Exit Function
 If Not dropReady Then Attach
 a=target.RangeAddress : x=a.StartColumn : y=a.StartRow
 If a.Sheet=1 Then
  If x>0 And x<=capacity And y>=2 And y<=8 Then
   cmd="track" : v=x-1
   If y>=4 Then w=laneAt(y-4)
  End If
 ElseIf a.Sheet=0 Then
  Select Case y
  Case 0
   If x>=300 Then cmd="export"
  Case 2
   If x>=195 And x<300 Then cmd="proof"
  Case 3 To 56
   If x<12 Then
    If y<43 Then
     cmd="bin" : v=(y-3) \ 5
    ElseIf y<48 Then
     If x<4 Then cmd="binback"
     If x>=4 And x<8 Then cmd="sample"
     If x>=8 Then cmd="binnext"
    End If
   ElseIf x>=300 Then
    If y>=44 And y<=49 Then
     cmd="place" : If x>=306 Then cmd="apply"
    ElseIf y>=51 Then
     cmd="in" : If x>=306 Then cmd="out"
    ElseIf (y>=9 And y<=26) Or (y>=37 And y<=41) Then
     ClickCell=False
    End If
   End If
  Case 58
   Select Case x
   Case 0 To 5
    cmd="undo"
   Case 6 To 11
    cmd="lift"
   Case 12 To 55
    cmd="home"
   Case 56 To 101
    cmd="prev"
   Case 102 To 167
    cmd="play"
   Case 168 To 213
    cmd="next"
   Case 214 To 259
    cmd="view"
   Case 260 To 299
    cmd="end"
   Case 300 To 305
    cmd="split"
   Case Else
    cmd="rip"
   End Select
  Case 60
   If x>=12 And x<67 Then cmd="back"
   If x>=245 And x<300 Then cmd="forward"
   If x>=300 And x<306 Then cmd="fade"
   If x>=306 Then cmd="clear"
  Case 61
   If x>=5 And x<9 Then ClickCell=False
   If x>=9 And x<12 Then cmd="go"
   If x>=12 And x<300 Then cmd="ruler" : v=((x-12) \ 24)*24
  Case 62 To 70
   If y Mod 2=0 Then
    w=laneAt((y-62) \ 2)
    If x<12 Then
     cmd="lane"
    ElseIf x<300 Then
     cmd="main" : v=x-12
    Else
     cmd="active"
    End If
   End If
  Case 73,75
   If x>=303 Then
    cmd="import" : If y=75 Then cmd="export"
   ElseIf x>=6 Then
    ClickCell=False
   End If
  End Select
 End If
 If cmd<>"" Then runAction cmd,v,w
End Function

Function StartStudio() As Boolean
 StartStudio=runAction("init",0,0)
End Function

Private Function runAction(cmd As String,v As Long,w As Long) As Boolean
 Dim j As Long,k As Long,t As Long,refresh As Boolean,repaint As Boolean,redraw As Boolean
 Dim result As String,dest As String,tag As String,problem As String,trapped As Boolean
 If ed.doing Then Exit Function
 ed.doing=True : ed.pending=False : ed.failure="" : ed.scratch="" : ed.clipped=0
 On Error GoTo bad
 ed.ui=ThisComponent.Sheets.getByName("Studio")
 ed.fm=ThisComponent.Sheets.getByName("Frames")
 ed.cv=ThisComponent.Sheets.getByName("Curves")
 ed.db=ThisComponent.Sheets.getByName("State")
 ThisComponent.lockControllers()
 readProject
 tag="READY"
 result="Double-click a clip or command. Amber fields are editable. See Guide for details."
 Select Case cmd
 Case "export"
  If ed.span<1 Then refuse("Place a clip first.")
  dest=localPath(cellAt(ed.ui,6,75).String)
  Select Case LCase(Right(dest,4))
  Case ".avi"
   aviCheck ed.span
  Case ".mp4",".wav",".mpg",".m1v"
  Case Else
   refuse("Use an output path ending in .mp4, .mpg, .m1v, .avi or .wav.")
  End Select
  If FileExists(dest) Then refuse("File already exists. Choose another output name.")
  validate
  notice "RENDER","Rendering " & ed.span & " frames. Keep Calc open."
  ThisComponent.unlockControllers()
  Wait 40
  ThisComponent.lockControllers()
  If LCase(Right(dest,4))=".wav" Then
   renderCut 0,ed.span,"wave",dest
  Else
   renderCut 0,ed.span,"export",dest
  End If
  tag="SAVED" : result=stamp(ed.span) & "    /    " & dest
 Case "sample"
  linkSample
  result="Crossing    /    48 frames with sound. Set start and lane, then double-click PLACE."
  tag="LOADED"
 Case "import","batch"
  result=importSource(cmd="batch")
  tag="LOADED"
 Case "binback","binnext"
  If cmd="binback" Then ed.page=high(0,ed.page-1)
  If cmd="binnext" Then ed.page=low(3,ed.page+1)
  cellAt(ed.db,3,0).Value=ed.page
  showBin
 Case "bin"
  j=ed.page*8+v+1
  If ed.media(j)(0)="" Then refuse("Empty bin slot. Enter a source path and double-click IMPORT.")
  cellAt(ed.db,1,0).Value=j
  chooseClip 0
  readProject : inspectClip
  result="Set lane, start, source in and length, then double-click PLACE."
 Case "lane"
  cellAt(ed.ui,303,9).Value=w
  cellAt(ed.ui,309,9).Value=ed.pos
  result="Lane " & w & " at frame " & ed.pos & ". PLACE a copy or APPLY to move the selected clip."
 Case "init","undo","clear","place","apply","rip","lift","split","in","out","fade"
  If cmd="undo" Then
   restore
   result="Previous editor action restored."
  ElseIf cmd<>"init" Then
   editCut cmd
   result="Sequence updated. Double-click UNDO to restore the preceding edit."
  End If
  rebuild
  inspectClip
  redraw=True : repaint=True
 Case Else
  t=ed.pos
  Select Case cmd
  Case "go"
   t=dataEntry(5,61,0,capacity-1,"Frame")
  Case "prev"
   t=ed.pos-1
  Case "next"
   t=ed.pos+1
  Case "home"
   t=0
  Case "end"
   t=ed.span-1
  Case "back"
   t=((ed.pos \ 288)-1)*288
  Case "forward"
   t=((ed.pos \ 288)+1)*288
  Case "main","ruler"
   t=(ed.pos \ 288)*288+v
  Case "track"
   t=v
   ThisComponent.CurrentController.setActiveSheet(ed.ui)
   ThisComponent.CurrentController.select(cellAt(ed.ui,5,61))
  End Select
  ed.pos=high(0,low(capacity-1,t))
  cellAt(ed.db,2,0).Value=ed.pos
  If w>0 Then
   k=atFrame(w,ed.pos)
   chooseClip k
   inspectClip
   If k=0 Then
    cellAt(ed.ui,303,9).Value=w
    result="Empty frame. Set length and double-click PLACE."
   Else
    result="Clip " & two(k) & "    /    Source frame " & (ed.pos-ed.cuts(k)(2)+ed.cuts(k)(3)) & "    /    " & ed.media(ed.binId)(1)
   End If
  ElseIf ed.sel=0 Then
   cellAt(ed.ui,309,9).Value=ed.pos
  End If
  redraw=True : repaint=True
 End Select
 If redraw Then
  drawMain
  marker
 End If
 If repaint Then Call monitor(cmd="play",cmd="proof")
 If cmd="proof" Then result="720p proof scaled to 96 × 54 in Basic. Double-click VIEW for a fast preview."
 If ed.clipped>0 Then result="Clipped " & ed.clipped & " samples. Lower gain.    /    " & result
 notice tag,result
 runAction=True
 GoTo finish
bad:
 problem=ed.failure
 If problem="" Then problem="Calc " & Err & " at " & Erl & "   " & Error$
 On Error Resume Next
 If ed.pending Then restore
 notice "CHECK",problem
finish:
 On Error Resume Next
 cleanUp
 ThisComponent.unlockControllers()
 ed.doing=False
End Function
