Option Explicit

' MPEG-1 intra pictures at the cell monitor's native 96 x 54, 24 frames/s.
' Keep all bit cursors local. A failed export must leave no encoder state behind.

' Append up to 20 bits, most significant first. The unused bits of the last
' byte stay zero, so rounding the cursor up at a slice boundary pads it.
Private Sub mpBits(buf() As Byte,ByRef bitPos As Long,ByVal value As Long,ByVal width As Long)
 Dim p As Long,free As Long,unit As Long
 p=bitPos \ 8 : free=8-(bitPos And 7)
 bitPos=bitPos+width
 Do While width>free
  width=width-free : unit=2^width
  buf(p)=buf(p)+(value \ unit)
  value=value Mod unit
  p=p+1 : free=8
 Loop
 buf(p)=buf(p)+value*2^(free-width)
End Sub

' Orthonormal 8-point DCT. Reuse the same butterflies on rows and columns,
' transposing each pass. Coefficient 0 of the second pass is 8 x the mean.
Private Sub mpPass(a() As Double,b() As Double)
 Dim i As Long,j As Long,s0 As Double,s1 As Double,s2 As Double,s3 As Double
 Dim d0 As Double,d1 As Double,d2 As Double,d3 As Double
 For i=0 To 7
  j=i*8
  s0=a(j)+a(j+7) : d0=a(j)-a(j+7)
  s1=a(j+1)+a(j+6) : d1=a(j+1)-a(j+6)
  s2=a(j+2)+a(j+5) : d2=a(j+2)-a(j+5)
  s3=a(j+3)+a(j+4) : d3=a(j+3)-a(j+4)
  b(i)=0.353553390593274*(s0+s3+s1+s2)
  b(i+32)=0.353553390593274*(s0+s3-s1-s2)
  b(i+16)=0.461939766255643*(s0-s3)+0.191341716182545*(s1-s2)
  b(i+48)=0.191341716182545*(s0-s3)-0.461939766255643*(s1-s2)
  b(i+8)=0.490392640201615*d0+0.415734806151273*d1+0.277785116509801*d2+0.097545161008064*d3
  b(i+24)=0.415734806151273*d0-0.097545161008064*d1-0.490392640201615*d2-0.277785116509801*d3
  b(i+40)=0.277785116509801*d0-0.490392640201615*d1+0.097545161008064*d2+0.415734806151273*d3
  b(i+56)=0.097545161008064*d0-0.277785116509801*d1+0.415734806151273*d2-0.490392640201615*d3
 Next
End Sub

Private Sub mpBlock(buf() As Byte,ByRef bitPos As Long,blockData() As Double,ByRef predictor As Long,plane As Long,zig As Variant,scale() As Double)
 Dim tmp(63) As Double,i As Long,dc As Long,diff As Long,size As Long,unit As Long
 Dim idx As Long,level As Long,run As Long,codes As Variant,widths As Variant
 mpPass blockData(),tmp()
 mpPass tmp(),blockData()
 dc=CLng(blockData(0)/8)
 diff=dc-predictor : predictor=dc : unit=1
 Do While unit<=Abs(diff)
  size=size+1 : unit=unit*2
 Loop
 If plane=0 Then
  codes=Array(4,0,1,5,6,14,30,62,126)
  widths=Array(3,2,2,3,3,4,5,6,7)
 Else
  codes=Array(0,1,2,6,14,30,62,126,254)
  widths=Array(2,2,2,3,4,5,6,7,8)
 End If
 If diff<0 Then diff=diff+unit-1
 mpBits buf(),bitPos,codes(size)*unit+diff,widths(size)+size
 For i=1 To 63
  idx=zig(i)
  level=CLng(blockData(idx)*scale(idx))
  If level=0 Then
   run=run+1
  Else
   ' The frequent (0,1) pair has a three-bit signed VLC. Other nonzero
   ' coefficients use escape, run, signed level and optional extension.
   If run=0 And Abs(level)=1 Then
    mpBits buf(),bitPos,6-(level<0),3
   Else
    mpBits buf(),bitPos,64+run,12
    If level>127 Then
     mpBits buf(),bitPos,level,16
    ElseIf level< -127 Then
     mpBits buf(),bitPos,33024+level,16
    Else
     mpBits buf(),bitPos,level And 255,8
    End If
   End If
   run=0
  End If
 Next
 mpBits buf(),bitPos,2,2
End Sub

' MPEG user data tags each picture with an ASCII signature, total frame
' count and byte length. Readers can skip whole pictures without a bit scan.
Private Sub mpHeader(buf() As Byte,k As Long,n As Long,bytes As Long)
 Dim i As Long,m As Long,s As Long,f As Long,tag As String
 buf(2)=1 : buf(3)=179
 buf(4)=6 : buf(6)=54 : buf(7)=18
 buf(8)=255 : buf(9)=255 : buf(10)=224 : buf(11)=160
 m=k \ 1440 : s=(k \ 24) Mod 60 : f=k Mod 24
 buf(14)=1 : buf(15)=184
 buf(16)=m \ 16 : buf(17)=(m Mod 16)*16+8+(s \ 8)
 buf(18)=(s Mod 8)*32+(f \ 2) : buf(19)=(f Mod 2)*128+64
 buf(22)=1 : buf(23)=178
 tag="KC01" & Right("000" & Hex(n),4) & Right("000" & Hex(bytes),4)
 For i=1 To 12
  buf(i+23)=Asc(Mid(tag,i,1))
 Next
 buf(38)=1 : buf(41)=15 : buf(42)=255 : buf(43)=248
End Sub

' Encode one composited YUV444 monitor frame. Pad the bottom with the last
' visible row and average each 2 x 2 chroma footprint to produce 4:2:0.
Function mpegPicture(data As Variant,k As Long,n As Long) As Variant
 Dim buf() As Byte,bitPos As Long,size As Long,byRow As Long,bx As Long,b As Long
 Dim blockData(63) As Double,dc(2) As Long,x As Long,y As Long,p As Long
 Dim i As Long,r As Long,plane As Long,zig As Variant,matrix As Variant,scale(63) As Double
 Const quant=4
 mpTables zig,matrix
 For i=1 To 63
  scale(i)=8/(quant*matrix(i))
 Next
 ' At most 144 blocks of 63 escaped coefficients plus headers.
 ReDim buf(32767)
 bitPos=44*8
 For byRow=0 To 3
  p=bitPos \ 8
  buf(p+2)=1 : buf(p+3)=byRow+1 : buf(p+4)=quant*8
  bitPos=bitPos+38
  dc(0)=128 : dc(1)=128 : dc(2)=128
  For bx=0 To 80 Step 16
   mpBits buf(),bitPos,3,2
   For b=0 To 5
    i=0
    If b<4 Then
     plane=0
     For y=0 To 7
      r=byRow*16+(b \ 2)*8+y
      If r>53 Then r=53
      p=r*96+bx+(b Mod 2)*8
      For x=p To p+7
       blockData(i)=data(x) And 255 : i=i+1
      Next
     Next
    Else
     plane=b-3
     For y=0 To 14 Step 2
      r=byRow*16+y
      If r>52 Then r=52
      p=plane*5184+r*96+bx
      For x=p To p+14 Step 2
       blockData(i)=((data(x) And 255)+(data(x+1) And 255)+(data(x+96) And 255)+(data(x+97) And 255))/4
       i=i+1
      Next
     Next
    End If
    mpBlock buf(),bitPos,blockData(),dc(plane),plane,zig,scale()
   Next
  Next
  bitPos=((bitPos+7) \ 8)*8
 Next
 size=bitPos \ 8
 If k=n-1 Then
  buf(size+2)=1 : buf(size+3)=183 : size=size+4
 End If
 mpHeader buf(),k,n,size
 ReDim Preserve buf(size-1)
 mpegPicture=buf()
End Function

' MPEG-1 zigzag and default intra matrix in raster order, shared in both directions.
Private Sub mpTables(ByRef zig As Variant,ByRef matrix As Variant)
 zig=Array(0,1,8,16,9,2,3,10,17,24,32,25,18,11,4,5,12,19,26,33,40,48,41,34,27,20,13,6,7,14,21,28,35,42,49,56,57,50,43,36,29,22,15,23,30,37,44,51,58,59,52,45,38,31,39,46,53,60,61,54,47,55,62,63)
 matrix=Array(8,16,19,22,26,27,29,34,16,16,22,24,27,29,34,37,19,22,26,27,29,34,34,38,22,22,26,27,29,34,37,40,22,26,27,29,32,35,40,48,26,27,29,32,35,40,48,58,26,27,29,34,38,46,56,69,27,29,35,38,46,56,69,83)
End Sub

' MPEG-2 Program Stream with one MPEG-1 I-picture and one stereo LPCM packet
' per pack. The 90 kHz clock advances 3750 ticks per frame at 24 fps.
Private Sub psBytes(st As Object,values As Variant)
 Dim buf() As Byte,i As Long
 ReDim buf(UBound(values))
 For i=0 To UBound(values)
  buf(i)=values(i)
 Next
 st.writeBytes(buf())
End Sub

Private Sub psPack(st As Object,ts As Long)
 ' SCR base, zero clock extension, 20 Mbit/s mux bound, no stuffing.
 ' With the five-minute limit the six highest SCR bits are always zero.
 psBytes st,Array(0,0,1,&HBA,&H44,ts \ 1048576,((ts \ 4096) And 248)+4+((ts \ 8192) And 3),(ts \ 32) And 255,(ts And 31)*8+4,1,&H03,&H0D,&H43,&HF8)
End Sub

Private Sub psTime(st As Object,tag As Long,ts As Long)
 ' PTS/DTS fields use three groups separated by marker bits.
 psBytes st,Array(tag,ts \ 4194304,((ts \ 16384) And 254)+1,(ts \ 128) And 255,(ts And 127)*2+1)
End Sub

Sub psStart(st As Object,n As Long)
 If n<1 Or n>7200 Then Error 5
 psPack st,0
 ' One video stream E0 and one private audio stream BD.
 psBytes st,Array(0,0,1,&HBB,0,12,&H81,&H86,&HA1,4,&H21,&H7F,&HE0,&HE1,0,&HBD,&HC1,0)
End Sub

Sub psFrame(st As Object,sound As Object,k As Long,video As Variant)
 Dim ts As Long,packet As Long
 ts=k*3750&
 packet=UBound(video)+1+13
 If packet>65535 Then Error 5
 If k>0 Then psPack st,ts
 ' Deliver each picture one frame before presentation.
 psBytes st,Array(0,0,1,&HE0,packet \ 256,packet And 255,&H84,&HC0,10)
 psTime st,&H31,ts+9000
 psTime st,&H11,ts+5250
 st.writeBytes(video)
 ' Private stream 1, substream A0: 25 units of 80 stereo sample pairs.
 psBytes st,Array(0,0,1,&HBD,&H1F,&H4F,&H84,&H80,5)
 psTime st,&H21,ts+9000
 psBytes st,Array(&HA0,25,0,4,0,1,&H80)
 psStereo sound,st
End Sub

' DVD LPCM uses big-endian words. The same swap works in either direction.
Sub psStereo(sound As Object,st As Object)
 Dim raw() As Byte,pcm(7999) As Byte,i As Long
 If sound.readBytes(raw(),8000)<>8000 Then Error 62
 For i=0 To 7999 Step 2
  pcm(i)=raw(i+1) And 255
  pcm(i+1)=raw(i) And 255
 Next
 st.writeBytes(pcm())
End Sub

Sub psFinish(st As Object)
 psBytes st,Array(0,0,1,&HB9)
End Sub

' Kinetic Cut MPEG-1 subset. Bits are read most significant first.
Private Function kcBits(video As Variant,ByRef pos As Long,ByVal n As Long) As Long
 Dim take As Long,free As Long,b As Long,v As Long
 If pos+n>8&*(UBound(video)+1) Then Error 5
 Do While n>0
  free=8-(pos Mod 8)
  take=n : If take>free Then take=free
  b=video(pos\8) And 255
  v=v*2^take+((b\(2^(free-take))) Mod (2^take))
  pos=pos+take : n=n-take
 Loop
 kcBits=v
End Function

Private Function kcStart(video As Variant,ByRef pos As Long) As Long
 If pos Mod 8<>0 Then
  If kcBits(video,pos,8-pos Mod 8)<>0 Then Error 5
 End If
 If kcBits(video,pos,24)<>1 Then Error 5
 kcStart=kcBits(video,pos,8)
End Function

' Luma and chroma have separate VLCs for the size of the DC difference.
Private Function kcDelta(video As Variant,ByRef pos As Long,chroma As Boolean) As Long
 Dim code As Long,n As Long,v As Long
 code=kcBits(video,pos,2)
 If chroma Then
  n=code
 Else
  If code<2 Then
   n=code+1
  ElseIf code=2 Then
   n=3*kcBits(video,pos,1)
  Else
   n=4
  End If
 End If
 If code=3 Then
  Do While kcBits(video,pos,1)=1
   n=n+1
   If n>8 Then Error 5
  Loop
 End If
 If n>0 Then
  v=kcBits(video,pos,n)
  If v<2^(n-1) Then v=v+1-2^n
  kcDelta=v
 End If
End Function

' Add each nonzero cosine component to its block. Skip all work for zero AC.
Private Sub kcBlock(video As Variant,ByRef pos As Long,q As Long,dc As Long,scan As Variant,quant As Variant,basis() As Double,pixels() As Byte,origin As Long,zoom As Long)
 Dim ac(7,7) As Double,j As Long,z As Long,code As Long,level As Long,v As Long
 Dim x As Long,y As Long,h As Long,k As Long,a As Double,dst As Long
 Dim used(7) As Boolean,hm(7,7) As Double
 Do
  code=kcBits(video,pos,2)
  If code=2 Then Exit Do
  If code=3 Then
   j=j+1
   level=1-2*kcBits(video,pos,1)
  Else
   If code<>0 Then Error 5
   If kcBits(video,pos,4)<>1 Then Error 5
   j=j+1+kcBits(video,pos,6)
   level=kcBits(video,pos,8)
   If level=0 Then
    level=kcBits(video,pos,8)
    If level=0 Then Error 5
   ElseIf level=128 Then
    level=kcBits(video,pos,8)-256
    If level< -255 Then Error 5
   ElseIf level>128 Then
    level=level-256
   End If
  End If
  If j>63 Then Error 5
  z=scan(j)
  v=(Abs(level)*q*quant(z))\8
  v=(((v-1) Or 1)*Sgn(level))
  If v< -2048 Then v=-2048
  If v>2047 Then v=2047
  h=z Mod 8 : k=z\8
  used(k)=True
  For x=0 To 7
   hm(x,k)=hm(x,k)+v*basis(h,x)
  Next
 Loop
 If zoom=1 And origin>=5184 Then Exit Sub
 For k=0 To 7
  If used(k) Then
   For y=0 To 7
    a=basis(k,y)
    For x=0 To 7
     ac(x,y)=ac(x,y)+a*hm(x,k)
    Next
   Next
  End If
 Next
 For y=0 To 7
  dst=origin+y*96*zoom
  If (origin Mod 5184)+y*96*zoom>=5184 Then Exit For
  For x=0 To 7
   v=Int(dc+ac(x,y)+0.5)
   If v<0 Then v=0
   If v>255 Then v=255
   pixels(dst)=v
   If zoom=2 Then
    pixels(dst+1)=v : pixels(dst+96)=v : pixels(dst+97)=v
   End If
   dst=dst+zoom
  Next
 Next
End Sub

' Decode one 96x54 I-picture, optionally including its sequence/GOP headers.
' Unsupported syntax or missing bytes return Empty. No general MPEG support.
Function mpegPixels(video As Variant) As Variant
 Dim pixels(15551) As Byte,basis(7,7) As Double,pred(2) As Long,scan As Variant,quant As Variant
 Dim pos As Long,code As Long,q As Long,row As Long,col As Long,j As Long,ch As Long
 Dim x As Long,y As Long,origin As Long,zoom As Long
 On Error GoTo invalid
 If LBound(video)<>0 Or UBound(video)>32767 Then Exit Function
 code=kcStart(video,pos)
 If code=179 Then
  If kcBits(video,pos,12)<>96 Then Exit Function
  If kcBits(video,pos,12)<>54 Then Exit Function
  If kcBits(video,pos,8)<>18 Then Exit Function
  pos=pos+18
  If kcBits(video,pos,1)<>1 Then Exit Function
  pos=pos+11
  If kcBits(video,pos,2)<>0 Then Exit Function
  code=kcStart(video,pos)
 End If
 If code=184 Then
  pos=pos+27
  code=kcStart(video,pos)
 End If
 If code=178 Then
  pos=pos+96
  code=kcStart(video,pos)
 End If
 If code<>0 Then Exit Function
 pos=pos+10
 If kcBits(video,pos,3)<>1 Then Exit Function
 pos=pos+16
 If kcBits(video,pos,1)<>0 Then Exit Function
 mpTables scan,quant
 For x=0 To 7
  basis(0,x)=Sqr(0.125)
  For y=1 To 7
   basis(y,x)=0.5*Cos((2*x+1)*y*Atn(1)/4)
  Next
 Next
 For row=0 To 3
  If kcStart(video,pos)<>row+1 Then Exit Function
  q=kcBits(video,pos,5)
  If q=0 Then Exit Function
  If kcBits(video,pos,1)<>0 Then Exit Function
  pred(0)=128 : pred(1)=128 : pred(2)=128
  For col=0 To 5
   If kcBits(video,pos,2)<>3 Then Exit Function
   For j=0 To 5
    origin=(row*96+col)*16
    If j<4 Then
     ch=0 : zoom=1
     origin=origin+(j Mod 2)*8+(j\2)*768
    Else
     ch=j-3 : zoom=2
     origin=origin+ch*5184
    End If
    pred(ch)=pred(ch)+kcDelta(video,pos,ch>0)
    If pred(ch)<0 Or pred(ch)>255 Then Exit Function
    kcBlock video,pos,q,pred(ch),scan,quant,basis(),pixels(),origin,zoom
   Next
  Next
 Next
 If pos Mod 8<>0 Then
  If kcBits(video,pos,8-pos Mod 8)<>0 Then Exit Function
 End If
 If pos<8&*(UBound(video)+1) Then
  If kcStart(video,pos)<>183 Then Exit Function
 End If
 If pos=8&*(UBound(video)+1) Then mpegPixels=pixels()
invalid:
End Function

' Only claim streams marked by our encoder. Each entry points to a picture,
' followed by its length. Unknown profiles use the regular source decoder.
Private Function mpNumber(buf As Variant,offset As Long) As Long
 Dim i As Long,d As Long,v As Long
 For i=offset To offset+3
  d=(buf(i) And 255)-48
  If d>9 Then
   If d<17 Or d>22 Then Error 5
   d=d-7
  End If
  If d<0 Then Error 5
  v=v*16+d
 Next
 mpNumber=v
End Function

Private Function mpCode(buf As Variant,p As Long,code As Long) As Boolean
 mpCode=(buf(p)=0 And buf(p+1)=0 And buf(p+2)=1 And (buf(p+3) And 255)=code)
End Function

Function mpegIndex(path As String) As Variant
 Dim ext As String,packed As Boolean,files As Object,st As Object,h() As Byte
 Dim entries() As Long,p As Long,k As Long,frames As Long,bytes As Long,limit As Long
 ext=LCase(Right(path,4)) : packed=(ext=".mpg")
 If Not packed And ext<>".m1v" Then Exit Function
 On Error GoTo done
 files=CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
 st=files.openFileRead(ConvertToURL(path))
 If st.getLength()>300000000 Or st.getLength()<64 Then GoTo done
 limit=st.getLength()
 Do
  If packed Then
   st.seek(p)
   If st.readBytes(h(),14)<>14 Then GoTo done
   If Not mpCode(h(),0,186) Then GoTo done
   If k=0 Then
    If st.readBytes(h(),18)<>18 Then GoTo done
    If Not mpCode(h(),0,187) Then GoTo done
   End If
   If st.readBytes(h(),19)<>19 Then GoTo done
   If Not mpCode(h(),0,224) Or h(8)<>10 Then GoTo done
   bytes=(h(4) And 255)*256&+(h(5) And 255)-13
   p=st.getPosition()
  End If
  st.seek(p)
  If st.readBytes(h(),40)<>40 Then GoTo done
  If Not mpCode(h(),0,179) Or Not mpCode(h(),20,178) Or Not mpCode(h(),36,0) Then GoTo done
  If h(4)<>6 Or h(5)<>0 Or h(6)<>54 Or h(7)<>18 Then GoTo done
  If h(24)<>75 Or h(25)<>67 Or h(26)<>48 Or h(27)<>49 Then GoTo done
  If k=0 Then
   frames=mpNumber(h(),28)
   If frames<1 Or frames>7200 Then GoTo done
   ReDim entries(frames-1,1)
  End If
  If mpNumber(h(),28)<>frames Then GoTo done
  If packed And bytes<>mpNumber(h(),32) Then GoTo done
  bytes=mpNumber(h(),32)
  If bytes<64 Or bytes>32768 Or p+bytes>limit Then GoTo done
  entries(k,0)=p : entries(k,1)=bytes
  p=p+bytes : k=k+1
  If k=frames Then
   st.seek(p-4)
   If st.readBytes(h(),4)<>4 Then GoTo done
   If Not mpCode(h(),0,183) Then GoTo done
  End If
  If packed Then
   st.seek(p)
   If st.readBytes(h(),21)<>21 Then GoTo done
   If Not mpCode(h(),0,189) Or h(4)<>31 Or h(5)<>79 Or h(8)<>5 Then GoTo done
   If (h(14) And 255)<>160 Or h(18)<>0 Or h(19)<>1 Then GoTo done
   p=p+8021
  End If
 Loop While k<frames
 If packed Then
  st.seek(p)
  If st.readBytes(h(),4)<>4 Then GoTo done
  If Not mpCode(h(),0,185) Then GoTo done
  p=p+4
 End If
 If p=limit Then mpegIndex=entries()
done:
 On Error Resume Next
 st.closeInput()
End Function

' Expand a monitor picture to the 720p editing canvas. Build each distinct
' scanline once, then repeat it at pixel centers. Chroma is already 4:2:0.
Sub mpegExpand(pixels As Variant,st As Object)
 Dim lineBytes() As Byte,col(1279) As Long,x As Long,y As Long,plane As Long
 Dim w As Long,h As Long,row As Long,prev As Long
 For plane=0 To 2
  w=640 : h=360
  If plane=0 Then w=1280 : h=720
  ReDim lineBytes(w-1)
  For x=0 To w-1
   col(x)=((2*x+1)*96) \ (2*w)
  Next
  prev=-1
  For y=0 To h-1
   row=plane*5184+96*(((2*y+1)*54) \ (2*h))
   If row<>prev Then
    For x=0 To w-1
     lineBytes(x)=pixels(row+col(x)) And 255
    Next
    prev=row
   End If
   st.writeBytes(lineBytes())
  Next
 Next
End Sub
