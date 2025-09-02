<!--#include file="Admin_Common.asp"-->
<%
Const NeedCheckComeUrl = True   '是否需要检查外部访问

Const PurviewLevel_Channel = 0   '0--不检查,1检查
Const PurviewLevel_Others = ""   '其他权限
Response.Write "<html>" & vbCrLf
Response.Write "<head>" & vbCrLf
Response.Write "<meta http-equiv='Content-Type' content='text/html; charset=gb2312'>" & vbCrLf
Response.Write "<title>管理导航菜单</title>" & vbCrLf
Response.Write "<script src=""../JS/prototype.js""></script>"
Response.Write "<style>" & vbCrLf
Response.Write "body  { background:#0650D2; margin:0px; font:9pt 宋体; FONT-SIZE: 9pt;text-decoration: none;" & vbCrLf
Response.Write "	SCROLLBAR-FACE-COLOR: #2B73F1;" & vbCrLf
Response.Write "	SCROLLBAR-HIGHLIGHT-COLOR: #0650D2;" & vbCrLf
Response.Write "	SCROLLBAR-SHADOW-COLOR: #449AE8;" & vbCrLf
Response.Write "	SCROLLBAR-3DLIGHT-COLOR: #449AE8;" & vbCrLf
Response.Write "	SCROLLBAR-ARROW-COLOR: #02338A;" & vbCrLf
Response.Write "	SCROLLBAR-TRACK-COLOR: #0650D2;" & vbCrLf
Response.Write "	SCROLLBAR-DARKSHADOW-COLOR: #0650D2;}" & vbCrLf
Response.Write "table  { border:0px; }" & vbCrLf
Response.Write "td  { font:normal 12px 宋体; }" & vbCrLf
Response.Write "img  { vertical-align:bottom; border:0px; }" & vbCrLf
Response.Write "a  { font:normal 12px 宋体;　color:#000000; text-decoration: none;}" & vbCrLf
Response.Write "a:link {color:#000000;text-decoration: none;}" & vbCrLf
Response.Write "a:hover  { color:#000000;}" & vbCrLf
Response.Write ".sec_menu  { border-left:1px solid #FFFFFF;border-bottom:1px solid #FFFFFF; overflow:hidden; background:#D4ECF5;text-align: right;}" & vbCrLf
Response.Write ".menu_title  { }" & vbCrLf
Response.Write ".menu_title span  { position:relative; top:2px; left:15px; color:#0F42A6; font-weight:bold; }" & vbCrLf
Response.Write ".menu_title2  { }" & vbCrLf
Response.Write ".menu_title2 span  { position:relative; top:2px; left:15px; color:#cc0000; font-weight:bold; }" & vbCrLf
Response.Write ".Glow /*　标题文字发光效果定义，白字深蓝底 */" & vbCrLf
Response.Write "{" & vbCrLf
Response.Write "FILTER: Glow(Color=#ffffff, Strength=1) dropshadow(Color=#ffffff, OffX=0, OffY=1,);" & vbCrLf
Response.Write "}" & vbCrLf
Response.Write "</style>" & vbCrLf
Response.Write "</head>" & vbCrLf
Response.Write "<BODY leftmargin='0' topmargin='0' marginheight='0' marginwidth='0'>" & vbCrLf
Response.Write "<table width=180 border='0' align=center cellpadding=0 cellspacing=0>" & vbCrLf
Response.Write "  <tr>" & vbCrLf
Response.Write "    <td height=44 valign=top><img src='Images/title.gif'></td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "</table>" & vbCrLf
Response.Write "<table cellpadding=0 cellspacing=0 width=180 align=center>" & vbCrLf
Response.Write "  <tr>" & vbCrLf
Response.Write "    <td onMouseOver=""this.className='menu_title2';"" onMouseOut=""this.className='menu_title';"" background='Images/title_bg_quit.gif' id='menuTitle0' height=""10""></td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "  <tr>" & vbCrLf
Response.Write "    <td height=97 background='Images/title_bg_admin.gif' style='display:' id='submenu0'><div style='width:180'>" & vbCrLf
Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
Response.Write "          <tr>" & vbCrLf
Response.Write "            <td height=25>您的用户名："& AdminName &"</td>" & vbCrLf
Response.Write "          </tr>" & vbCrLf
Response.Write "          <tr>" & vbCrLf
Response.Write "            <td height=25 class='menu_title'><a href='Admin_Index.asp' target='main'><b>管理首页</b></a> | <a href='Admin_Login.asp?Action=Logout' target='_top'><b>退出</b></a></td></tr>" & vbCrLf
Response.Write "        </table>" & vbCrLf
Response.Write "      </div>" & vbCrLf
Response.Write "        <div  style='width:167'>" & vbCrLf
Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
Response.Write "            <tr>" & vbCrLf
Response.Write "              <td height=20 ></td>" & vbCrLf
Response.Write "            </tr>" & vbCrLf
Response.Write "          </table>" & vbCrLf
Response.Write "      </div></td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "</table>" & vbCrLf
'''网站设置
Dim arrPurview(14),SitePurviewPassed,PurviewIndex
arrPurview(0) = CheckPurview_Other(AdminPurview_Others, "SiteConfig")
arrPurview(1) = CheckPurview_Other(AdminPurview_Others, "AD")
arrPurview(2) = CheckPurview_Other(AdminPurview_Others, "FriendSite")
arrPurview(3) = CheckPurview_Other(AdminPurview_Others, "Announce")
arrPurview(4) = CheckPurview_Other(AdminPurview_Others, "Vote")
arrPurview(5) = CheckPurview_Other(AdminPurview_Others, "Admin")
arrPurview(6) = CheckPurview_Other(AdminPurview_Others, "User")
arrPurview(7) = CheckPurview_Other(AdminPurview_Others, "Order")
arrPurview(8) = CheckPurview_Other(AdminPurview_Others, "Gbook")
arrPurview(9) = CheckPurview_Other(AdminPurview_Others, "Job")
arrPurview(10) = CheckPurview_Other(AdminPurview_Others, "DataBase")
arrPurview(11) = CheckPurview_Other(AdminPurview_Others, "CreateHTML")
arrPurview(12) = CheckPurview_Other(AdminPurview_Others, "Nav")
arrPurview(13) = CheckPurview_Other(AdminPurview_Others, "Keywords")

Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
Response.Write "  <tr>" & vbCrLf
Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/Admin_left_01.gif' onclick=""new Element.toggle('SubSiteConfig')"" style='cursor:hand;'><span class=glow>系统设置中心</span></td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "  <tr>" & vbCrLf
Response.Write "    <td style='display:none' align='right' id='SubSiteConfig'><div class=sec_menu style='width:165'>" & vbCrLf
Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
If (arrPurview(0) = true or AdminPurview=1) and FoundInArr(Modules,"SiteConfig", ",") Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href=Admin_SiteConfig.asp target=main>网站信息配置</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
End If
If (arrPurview(5) = true or AdminPurview=1) and FoundInArr(Modules,"Admin", ",") Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href=Admin_Admin.asp target=main>系统用户管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
End If
If (arrPurview(1) = true or AdminPurview=1) and FoundInArr(Modules,"AD", ",")  Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href=Admin_Advertisement.asp target=main>网站广告管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
end if
If (arrPurview(2) = true or AdminPurview=1) and FoundInArr(Modules,"FriendSite", ",") Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href=Admin_FriendSite.asp target=main>友情链接管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
end if
If (arrPurview(3) = true or AdminPurview=1) and FoundInArr(Modules,"Announce", ",") Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href=Admin_Announce.asp target=main>网站公告管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
end if
If (arrPurview(4) = true or AdminPurview=1) and FoundInArr(Modules,"Vote", ",") Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href=Admin_Vote.asp target=main>网站调查管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
end if
if AdminPurview=1 then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href='Admin_Skin.asp' target=main>网站风格管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
End if
Response.Write "          <tr>" & vbCrLf
Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
Response.Write "            <td height=20><a href='Admin_UploadFile.asp?UploadDir="& UploadDir &"' target=main>上传文件管理</a></td>" & vbCrLf
Response.Write "          </tr>" & vbCrLf
If (arrPurview(12) = true or AdminPurview=1) and FoundInArr(Modules,"Nav", ",") Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href='Admin_menu.asp' target=main>导航目录管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
End If
If (arrPurview(13) = true or AdminPurview=1) and FoundInArr(Modules,"Keywords", ",") Then
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href='Admin_Keylink.asp' target=main>站内关键词管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
End If
Response.Write "        </table>" & vbCrLf
Response.Write "      </div>" & vbCrLf
Response.Write "        <div style='width:167'>" & vbCrLf
Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
Response.Write "            <tr>" & vbCrLf
Response.Write "              <td height=5></td>" & vbCrLf
Response.Write "            </tr>" & vbCrLf
Response.Write "          </table>" & vbCrLf
Response.Write "      </div></td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "</table>" & vbCrLf
if AdminPurview_Info<>"" or AdminPurview=1 then
	Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
	Response.Write "  <tr>" & vbCrLf
	Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/admin_left_0.gif' onclick=""new Element.toggle('SubInfoSys')"" style='cursor:hand;'><span class=glow>单页文档管理</span></td>" & vbCrLf
	Response.Write "  </tr>" & vbCrLf
	Response.Write "  <tr>" & vbCrLf
	Response.Write "    <td style='display:none' align='right' id='SubInfoSys'><div class=sec_menu style='width:165'>" & vbCrLf
	Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
	if FoundInArr(AdminPurview_Info,"info_Add", ",") or AdminPurview=1 then
		Response.Write "          <tr>" & vbCrLf
		Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
		Response.Write "            <td height=20><a href='Admin_Info.asp?Action=Add' target=main>添加文档</a></td>" & vbCrLf
		Response.Write "          </tr>" & vbCrLf
	end if
	Response.Write "          <tr>" & vbCrLf
	Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
	Response.Write "            <td height=20><a href=Admin_Info.asp target=main>单页文档管理</a></td>" & vbCrLf
	Response.Write "          </tr>" & vbCrLf
	Response.Write "        </table>" & vbCrLf
	Response.Write "      </div>" & vbCrLf
	Response.Write "        <div  style='width:167'>" & vbCrLf
	Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
	Response.Write "            <tr>" & vbCrLf
	Response.Write "              <td height=5></td>" & vbCrLf
	Response.Write "            </tr>" & vbCrLf
	Response.Write "          </table>" & vbCrLf
	Response.Write "      </div></td>" & vbCrLf
	Response.Write "  </tr>" & vbCrLf
	Response.Write "</table>" & vbCrLf
end if
Dim sqlChannel, rsChannel,strHtmlLink
Dim P_view,P_Add,P_Del,P_Class
sqlChannel = "select * from PW_Channel order by OrderID asc"
Set rsChannel = Conn.Execute(sqlChannel)
Do While Not rsChannel.EOF
	If rsChannel("Disabled") = False Then
		ChannelID = rsChannel("ChannelID")
		ChannelName = Trim(rsChannel("ChannelName"))
		ChannelShortName = Trim(rsChannel("ChannelShortName"))
		Select Case rsChannel("ModuleType")
		Case 1
			ModuleName = "Article"
		Case 2
			ModuleName = "Soft"
		Case 3
			ModuleName = "Product"
		Case 4
			ModuleName = "Photo"
		End Select
		P_view = purview_ChannelItem(AdminPurview_Channel,"0",ChannelID) '浏览
		P_Add = purview_ChannelItem(AdminPurview_Channel,"1",ChannelID) '添加
		P_Del = purview_ChannelItem(AdminPurview_Channel,"3",ChannelID) '删除
		P_Class = purview_ChannelItem(AdminPurview_Channel,"4",ChannelID) '分类
		if P_view=True or AdminPurview=1 then P_view=True
		if P_Add=True or AdminPurview=1 then P_Add=True
		if P_Del=True or AdminPurview=1 then P_Del=True
		if P_Class=True or AdminPurview=1 then P_Class=True
		if P_view = True then
			Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
			Response.Write "  <tr>" & vbCrLf
			Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/admin_left_"& ModuleName &".gif' onclick=""new Element.toggle('SubChannel"& ChannelID &"')"" style='cursor:hand;'><span class=glow>"& ChannelName &"</span></td>" & vbCrLf
			Response.Write "  </tr>" & vbCrLf
			Response.Write "  <tr>" & vbCrLf
			Response.Write "    <td style='display:none' align='right' id='SubChannel"& ChannelID &"'><div class=sec_menu style='width:165'>" & vbCrLf
			Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
			if P_Class = True and FoundInArr(rsChannel("FieldShow"), "ClassID", ",") then
				Response.Write "          <tr>" & vbCrLf
				Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
				Response.Write "            <td height=20><a href='Admin_Class.asp?ChannelID=" & ChannelID & "' target=main>栏目管理</a></td>" & vbCrLf
				Response.Write "          </tr>" & vbCrLf
			end if
			if P_Add = True then
				Response.Write "          <tr>" & vbCrLf
				Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
				Response.Write "            <td height=20><a href='Admin_" & ModuleName & ".asp?ChannelID=" & ChannelID & "&Action=Add' target=main>添加" & ChannelShortName & "</a></td>" & vbCrLf
				Response.Write "          </tr>" & vbCrLf
				
			end if
			if P_view = True then
				Response.Write "          <tr>" & vbCrLf
				Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
				Response.Write "            <td height=20><a href='Admin_" & ModuleName & ".asp?ChannelID=" & ChannelID & "&Action=Manage' target=main>" & ChannelShortName & "管理</a></td>" & vbCrLf
				Response.Write "          </tr>" & vbCrLf
			end if
			if rsChannel("IsComment") then
				Response.Write "          <tr>" & vbCrLf
				Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
				Response.Write "            <td height=20><a href='Admin_Comment.asp?ChannelID=" & ChannelID & "' target=main>" & ChannelShortName & "评论管理</a></td>" & vbCrLf
				Response.Write "          </tr>" & vbCrLf
			End if
			
			if P_Del = True then
				Response.Write "          <tr>" & vbCrLf
				Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
				Response.Write "            <td height=20><a href='Admin_" & ModuleName & ".asp?ChannelID=" & ChannelID & "&Action=Manage&ManageType=Recyclebin' target=main>" & ChannelShortName & "回收站管理</a></td>" & vbCrLf
				Response.Write "          </tr>" & vbCrLf
			End if
			strHtmlLink = strHtmlLink & "<tr height='20'><td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td><td><a href='Admin_CreateHTML.asp?ChannelID=" & ChannelID & "' target=main>" & ChannelName & "生成管理</a>"
			Response.Write "        </table>" & vbCrLf
			Response.Write "      </div>" & vbCrLf
			Response.Write "        <div  style='width:167'>" & vbCrLf
			Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
			Response.Write "            <tr>" & vbCrLf
			Response.Write "              <td height=5></td>" & vbCrLf
			Response.Write "            </tr>" & vbCrLf
			Response.Write "          </table>" & vbCrLf
			Response.Write "      </div></td>" & vbCrLf
			Response.Write "  </tr>" & vbCrLf
			Response.Write "</table>" & vbCrLf
		end if
    End If
    rsChannel.MoveNext
Loop
rsChannel.Close
Set rsChannel = Nothing


if (arrPurview(6)=true or AdminPurview=1) and FoundInArr(Modules,"User", ",") then
    Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/Admin_left_11.gif'  onclick=""new Element.toggle('SubUser')"" style='cursor:hand;'><span class=glow>会员管理</span></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td style='display:none' align='right' id='SubUser'><div class=sec_menu style='width:165'>" & vbCrLf
    Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_User.asp target=main>会员管理</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_UserGroup.asp target=main>会员组管理</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "        </table>" & vbCrLf
    Response.Write "      </div>" & vbCrLf
    Response.Write "        <div  style='width:167'>" & vbCrLf
    Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "            <tr>" & vbCrLf
    Response.Write "              <td height=5></td>" & vbCrLf
    Response.Write "            </tr>" & vbCrLf
    Response.Write "          </table>" & vbCrLf
    Response.Write "      </div></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "</table>" & vbCrLf
end if

if (arrPurview(11)=true or AdminPurview=1) and FoundInArr(Modules,"CreateHTML", ",") then
    Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/Admin_left_9.gif' onclick=""new Element.toggle('SubCreateHtml')"" style='cursor:hand;'><span class=glow>网站生成管理</span></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td style='display:none' align='right' id='SubCreateHtml'><div class=sec_menu style='width:165'>" & vbCrLf
    Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td><a href='Admin_CreateSiteIndex.asp' target='main'>生成网站首页</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
	Response.Write strHtmlLink
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td><a href='Admin_CreateSitemap.asp' target='main'>生成网站地图</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "        </table>" & vbCrLf
    Response.Write "      </div>" & vbCrLf
    Response.Write "        <div  style='width:167'>" & vbCrLf
    Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "            <tr>" & vbCrLf
    Response.Write "              <td height=5></td>" & vbCrLf
    Response.Write "            </tr>" & vbCrLf
    Response.Write "          </table>" & vbCrLf
    Response.Write "      </div></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "</table>" & vbCrLf
End if

if (arrPurview(8)=true or AdminPurview=1) and FoundInArr(Modules,"Gbook", ",") then
    Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/Admin_left_10.gif' onclick=""new Element.toggle('SubGbook')"" style='cursor:hand;'><span class=glow>留言板管理</span></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td style='display:none' align='right' id='SubGbook'><div class=sec_menu style='width:165'>" & vbCrLf
    Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_GuestBook.asp?Passed=All target=main>留言板管理</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_GuestBook.asp?Passed=False target=main>留言审核</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "        </table>" & vbCrLf
    Response.Write "      </div>" & vbCrLf
    Response.Write "        <div  style='width:167'>" & vbCrLf
    Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "            <tr>" & vbCrLf
    Response.Write "              <td height=5></td>" & vbCrLf
    Response.Write "            </tr>" & vbCrLf
    Response.Write "          </table>" & vbCrLf
    Response.Write "      </div></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "</table>" & vbCrLf
End if

if (arrPurview(9)=true or AdminPurview=1) and FoundInArr(Modules,"JobSys", ",") then
    Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/admin_left_8.gif' onclick=""new Element.toggle('SubJob')"" style='cursor:hand;'><span class=glow>人才招聘管理</span></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td style='display:none' align='right' id='SubJob'><div class=sec_menu style='width:165'>" & vbCrLf
    Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=""Admin_Job.asp?Action=Add"" target=main>发布招聘</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_Job.asp target=main>招聘管理</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=""admin_AcceptJob.asp"" target=main>应聘管理</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "        </table>" & vbCrLf
    Response.Write "      </div>" & vbCrLf
    Response.Write "        <div  style='width:167'>" & vbCrLf
    Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "            <tr>" & vbCrLf
    Response.Write "              <td height=5></td>" & vbCrLf
    Response.Write "            </tr>" & vbCrLf
    Response.Write "          </table>" & vbCrLf
    Response.Write "      </div></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "</table>" & vbCrLf
End if

if (arrPurview(10)=true or AdminPurview=1) and FoundInArr(Modules,"DataBase", ",") then
    Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/Admin_left_03.gif' onclick=""new Element.toggle('SubDatabase')"" style='cursor:hand;'><span class=glow>数据库管理</span></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "  <tr>" & vbCrLf
    Response.Write "    <td style='display:none' align='right' id='SubDatabase'><div class=sec_menu style='width:165'>" & vbCrLf
    Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_Database.asp?Action=Backup target=main>备份数据库</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_Database.asp?Action=Restore target=main>恢复数据库</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_Database.asp?Action=Compact target=main>压缩数据库</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "          <tr>" & vbCrLf
    Response.Write "            <td height=20 width='5%'><img src='images/bullet.gif' width='15' height='15' /></td>" & vbCrLf
    Response.Write "            <td height=20><a href=Admin_Database.asp?Action=SpaceSize target=main>系统空间占用</a></td>" & vbCrLf
    Response.Write "          </tr>" & vbCrLf
    Response.Write "        </table>" & vbCrLf
    Response.Write "      </div>" & vbCrLf
    Response.Write "        <div  style='width:167'>" & vbCrLf
    Response.Write "          <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
    Response.Write "            <tr>" & vbCrLf
    Response.Write "              <td height=5></td>" & vbCrLf
    Response.Write "            </tr>" & vbCrLf
    Response.Write "          </table>" & vbCrLf
    Response.Write "      </div></td>" & vbCrLf
    Response.Write "  </tr>" & vbCrLf
    Response.Write "</table>" & vbCrLf
End if


Response.Write "<table cellpadding=0 cellspacing=0 width=167 align=center>" & vbCrLf
Response.Write "  <tr>" & vbCrLf
Response.Write "    <td height=28 class=menu_title onmouseover=this.className='menu_title2'; onmouseout=this.className='menu_title'; background='Images/Admin_left_04.gif' id=menuTitle208><span>系统信息</span> </td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "  <tr>" & vbCrLf
Response.Write "    <td align='right'><div class=sec_menu style='width:165'>" & vbCrLf
Response.Write "        <table cellpadding=0 cellspacing=0 align=center width=150>" & vbCrLf
Response.Write "          <tr>" & vbCrLf
Response.Write "            <td height=20><br>" & vbCrLf
Response.Write "              版权所有：&nbsp;<a href='http://www.07fly.com' target=_blank>零起飞网络</a><br>" & vbCrLf
Response.Write "              设计制作：&nbsp;<a href='http://www.07fly.com' target=_blank>07FLY</a><BR>" & vbCrLf
Response.Write "              技术支持：&nbsp;<a href='http://www.07fly.com' target=_blank>07FLY</a><br>" & vbCrLf
Response.Write "              <br>" & vbCrLf
Response.Write "            </td>" & vbCrLf
Response.Write "          </tr>" & vbCrLf
Response.Write "        </table>" & vbCrLf
Response.Write "    </div></td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "</table>" & vbCrLf
Response.Write "</body>" & vbCrLf
Response.Write "</html>" & vbCrLf

Call CloseConn

%>