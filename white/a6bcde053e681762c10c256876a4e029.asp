<!--#include file="Admin_Common.asp"-->
<%
Const NeedCheckComeUrl = True   '是否需要检查外部访问
Const PurviewLevel_Others = ""   '其他权限
Const PurviewLevel_Channel = 0   '0--不检查

Call CloseConn()
Response.Write "<html>" & vbCrLf
Response.Write "<head>" & vbCrLf
Response.Write "<title>顶部管理导航菜单</title>" & vbCrLf
Response.Write "<meta http-equiv='Content-Type' content='text/html; charset=gb2312'>" & vbCrLf
Response.Write "<style type='text/css'>" & vbCrLf
Response.Write "body  { background:#0650D2; margin:0px; padding:0px; font:9pt 宋体; FONT-SIZE: 9pt;text-decoration: none;" & vbCrLf
Response.Write "	SCROLLBAR-FACE-COLOR: #2B73F1;" & vbCrLf
Response.Write "	SCROLLBAR-HIGHLIGHT-COLOR: #0650D2;" & vbCrLf
Response.Write "	SCROLLBAR-SHADOW-COLOR: #449AE8;" & vbCrLf
Response.Write "	SCROLLBAR-3DLIGHT-COLOR: #449AE8;" & vbCrLf
Response.Write "	SCROLLBAR-ARROW-COLOR: #02338A;" & vbCrLf
Response.Write "	SCROLLBAR-TRACK-COLOR: #0650D2;" & vbCrLf
Response.Write "	SCROLLBAR-DARKSHADOW-COLOR: #0650D2;}" & vbCrLf
Response.Write "a:link { color:#ffffff;text-decoration:none}" & vbCrLf
Response.Write "a:hover {color:#ffffff;}" & vbCrLf
Response.Write "a:visited {color:#f0f0f0;text-decoration:none}" & vbCrLf
Response.Write ".spa {FONT-SIZE: 9pt; FILTER: Glow(Color=#0F42A6, Strength=2) dropshadow(Color=#0F42A6, OffX=2, OffY=1,); COLOR: #8AADE9; FONT-FAMILY: '宋体'; padding-right:5px;}" & vbCrLf
Response.Write "img {filter:Alpha(opacity:100); chroma(color=#FFFFFF)}" & vbCrLf
Response.Write "</style>" & vbCrLf
Response.Write "<script src=""../JS/time.js""></script>"
Response.Write "<base target='main'>" & vbCrLf
Response.Write "<script language='JavaScript' type='text/JavaScript'>" & vbCrLf
Response.Write "function preloadImg(src) {" & vbCrLf
Response.Write "  var img=new Image();" & vbCrLf
Response.Write "  img.src=src" & vbCrLf
Response.Write "}" & vbCrLf
Response.Write "preloadImg('Images/admin_top_open.gif');" & vbCrLf
Response.Write "" & vbCrLf
Response.Write "var displayBar=true;" & vbCrLf
Response.Write "function switchBar(obj) {" & vbCrLf
Response.Write "  if (displayBar) {" & vbCrLf
Response.Write "    parent.frame.cols='0,*';" & vbCrLf
Response.Write "    displayBar=false;" & vbCrLf
Response.Write "    obj.src='Images/admin_top_open.gif';" & vbCrLf
Response.Write "    obj.title='打开左边管理导航菜单';" & vbCrLf
Response.Write "  } else {" & vbCrLf
Response.Write "    parent.frame.cols='200,*';" & vbCrLf
Response.Write "    displayBar=true;" & vbCrLf
Response.Write "    obj.src='Images/admin_top_close.gif';" & vbCrLf
Response.Write "    obj.title='关闭左边管理导航菜单';" & vbCrLf
Response.Write "  }" & vbCrLf
Response.Write "}" & vbCrLf
Response.Write "</script>" & vbCrLf
Response.Write "</head>" & vbCrLf
Response.Write "" & vbCrLf
Response.Write "<body background='Images/admin_top_bg.gif' leftmargin='0' topmargin='0'>" & vbCrLf
Response.Write "<table width='100%' border='0' cellpadding='0' cellspacing='0'>" & vbCrLf
Response.Write "  <tr valign='middle'>" & vbCrLf
Response.Write "    <td width=36><img onclick='switchBar(this)' src='Images/admin_top_close.gif' title='关闭左边管理导航菜单' style='cursor:hand'></td>" & vbCrLf
Response.Write "    <td width=92><a href='Admin_ModifyPwd.asp'><img src='Images/top_modPass.gif' border='0'></a></td>" & vbCrLf
Response.Write "    <td width=92><a href='Admin_Help.asp'><img src='Images/top_help.gif' border='0'></a></td>" & vbCrLf
Response.Write "    <td align='right' class='spa' background='Images/admin_top_bg.gif'><div id='st'></div>&nbsp;"& SiteName &" 版权所有"
if AdminPurview=1 then
	Response.write "&nbsp;<a href='Admin_Channel.asp' target='main'>栏目管理</a>"
end if
Response.Write "    </td>" & vbCrLf
Response.Write "  </tr>" & vbCrLf
Response.Write "</table>" & vbCrLf
Response.Write "</body>" & vbCrLf
Response.Write "</html>" & vbCrLf
%>