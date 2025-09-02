<!--#include file="setup.asp"-->
<!--#include file="check.asp"-->
<!--#include file="include/cls_AdminFile.asp"-->
<%
Response.Buffer = True 
Response.Expires = -1
Response.ExpiresAbsolute = Now() - 1 
Response.Expires = 0 
Response.CacheControl = "no-cache" 
'=====================================================================
' 软件名称：新云网站管理系统
' 当前版本：NewAsp Site Management System Version 3.0
' 文件名称：Admin_selFile.asp
' 更新日期：2006-11-20
' 官方网站：新云网络(www.newasp.net www.newasp.net) QQ：94022511
'=====================================================================
' Copyright 2003-2007 newasp.net - All Rights Reserved.
' newasp is a trademark of newasp.net
'=====================================================================
NewCloud.ShowSelectFile
Set NewCloud = Nothing
CloseConn
%>