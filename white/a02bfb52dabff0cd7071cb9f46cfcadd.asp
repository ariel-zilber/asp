<!--#include file="setup.asp"-->
<!--#include file="check.asp"-->
<%
'=====================================================================
' 软件名称：新云网站管理系统
' 当前版本：NewAsp Site Management System Version 3.0
' 文件名称：admin_main.asp
' 更新日期：2006-12-20
' 官方网站：新云网络(www.newasp.net www.newasp.cn) QQ：94022511
'=====================================================================
' Copyright 2003-2007 newasp.net - All Rights Reserved.
' newasp is a trademark of newasp.net
'=====================================================================
Dim theInstalledObjects(4)
theInstalledObjects(0) = "ADODB.Stream"
theInstalledObjects(1) = "Scripting.FileSystemObject"
theInstalledObjects(2) = "adodb.connection"

theInstalledObjects(3) = "JMail.SMTPMail"
theInstalledObjects(4) = "CDONTS.NewMail"

%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.01 Transitional//EN">
<meta http-equiv="Content-Type" content="text/html;charset=gb2312"/>
<title>管理页面</title>
<link rel="stylesheet" href="images/css/admin_style_<%=AdminSkin%>.css" type="text/css" media="all" />
<body leftmargin="0" bottommargin="0" rightmargin="0" topmargin="5" marginheight="0" marginwidth="0" bgcolor="#DDEEFF">
<table class="tableBorder" cellspacing="1" cellpadding="2" width="96%" align="center" border="0">
	<tr>
		<th colspan="2" height="25" align="left">系统信息统计</th>
	</tr>
	<tr>
		<td class="BodyTitle" colspan="2" height="23" align="left"><%
On Error Resume Next
If AdminDataCount = 1 Then
	Response.Write "<b>系统信息统计</b> "
	Response.Write "今日软件下载：<font color=""red""><b>"
	If IsSqlDataBase = 1 Then
		SQL = "SELECT SUM(DayHits) FROM NC_SoftList WHERE isAccept>0 And Datediff(d,HitsTime,getdate())=0"
	Else
		SQL = "SELECT SUM(DayHits) FROM NC_SoftList WHERE isAccept>0 And Datediff('d',HitsTime,Now())=0"
	End If
	Set Rs = Newasp.Execute(SQL)
	If Rs.BOF And Rs.EOF Then
		Response.Write 0
	Else
		Response.Write Newasp.CheckNumeric(Rs(0))
	End If
	Set Rs = Nothing
	Response.Write "</b></font> 次　"
	Response.Write "今日浏览：<font color=""red""><b>"
	If IsSqlDataBase = 1 Then
		SQL = "SELECT SUM(DayHits) FROM NC_Article WHERE isAccept>0 And Datediff(d,HitsTime,getdate())=0"
	Else
		SQL = "SELECT SUM(DayHits) FROM NC_Article WHERE isAccept>0 And Datediff('d',HitsTime,Now())=0"
	End If
	Set Rs = Newasp.Execute(SQL)
	If Rs.BOF And Rs.EOF Then
		Response.Write 0
	Else
		Response.Write Newasp.CheckNumeric(Rs(0))
	End If
	Set Rs = Nothing
	Response.Write "</b></font> 次　"
	Response.Write "今日观看：<font color=""red""><b>"
	If IsSqlDataBase = 1 Then
		SQL = "SELECT SUM(DayHits) FROM NC_FlashList WHERE isAccept>0 And Datediff(d,HitsTime,getdate())=0"
	Else
		SQL = "SELECT SUM(DayHits) FROM NC_FlashList WHERE isAccept>0 And Datediff('d',HitsTime,Now())=0"
	End If
	Set Rs = Newasp.Execute(SQL)
	If Rs.BOF And Rs.EOF Then
		Response.Write 0
	Else
		Response.Write Newasp.CheckNumeric(Rs(0))
	End If
	Set Rs = Nothing
	Response.Write "</b></font> 次　"
	Response.Write "当前在线：<font color=""red""><b>"
	If IsSqlDataBase = 1 Then
		SQL = "SELECT COUNT(id) FROM NC_Online WHERE DateDIff(s,lastTime,GetDate()) < 20*60"
	Else
		SQL = "SELECT COUNT(id) FROM NC_Online WHERE DateDIff('s',lastTime,Now()) < 20*60"
	End If
	Set Rs = Newasp.Execute(SQL)
	If Rs.BOF And Rs.EOF Then
		Response.Write 0
	Else
		Response.Write Newasp.CheckNumeric(Rs(0))
	End If
	Set Rs = Nothing
	Response.Write "</b></font> 人　"
End If
%></td>
	</tr>
	<tr>
		<td class="TableRow1" width="50%" height="23">服务器类型：<%=Request.ServerVariables("OS")%>(IP:<%=Request.ServerVariables("LOCAL_ADDR")%>)</td>
		<td class="TableRow1" width="50%">脚本解释引擎：<%=ScriptEngine & "/"& ScriptEngineMajorVersion &"."&ScriptEngineMinorVersion&"."& ScriptEngineBuildVersion %></td>
	</tr>
	<tr>
		<td class="TableRow2" width="50%" height="23">站点物理路径：<%=Request.ServerVariables("APPL_PHYSICAL_PATH")%></td>
		<td class="TableRow2" width="50%">ADO无组件上传： <%If Not IsObjInstalled(theInstalledObjects(0)) Then%><font color="#ff0066"><strong>&times;</strong></font><%else%><strong>&radic;</strong><%end if%></td>
	</tr>
	<tr>
		<td class="TableRow1" width="50%" height="23">FSO文本读写：<%If Not IsObjInstalled(theInstalledObjects(1)) Then%><font color="#ff0066"><strong>&times;</strong></font><%else%><strong>&radic;</strong><%end if%></td>
		<td class="TableRow1" width="50%">数据库使用：<%If Not IsObjInstalled(theInstalledObjects(2)) Then%><font color="#ff0066"><strong>&times;</strong></font><%else%><strong style="color: blue"><%If IsSqlDataBase = 1 Then%>MS SQL<%else%>ACCESS<%end if%></strong><%end if%></td>
	</tr>
	<tr>
		<td class="TableRow2" width="50%" height="23">Jmail组件支持：<%If Not IsObjInstalled(theInstalledObjects(3)) Then%><font color="#ff0066"><strong>&times;</strong></font><%else%><strong>&radic;</strong><%end if%></td>
		<td class="TableRow2" width="50%">CDONTS组件支持：<%If Not IsObjInstalled(theInstalledObjects(4)) Then%><font color="#ff0066"><strong>&times;</strong></font><%else%><strong>&radic;</strong><%end if%></td>
	</tr>
	<tr>
		<td class="TableRow1" colspan="2" height="25"><strong>快捷操作选项：</strong> <a href="admin_config.asp">网站基本设置</a>&nbsp; <a href="CleanCache.asp">重建系统缓存</a>&nbsp; <a href="admin_user.asp">会员管理</a>&nbsp; <a href="admin_online.asp">在线人数统计</a>&nbsp; <a href="admin_template.asp">模板样式总管理</a>&nbsp; <a href="admin_setting.asp">后台设置</a><br/>
		<a href="admin_database.asp?action=BackupData"><font color="red">数据定期备份：</font></a>请注意定期做好数据备份，数据的定期备份可最大限度的保障您网站数据的安全</td>
	</tr>
	<tr>
		<td class="TableRow2" colspan="2" id="newaspservice"><script language="JavaScript" type="text/javascript" src="http://www.newasp.net/pack/service.js"></script></td>
	</tr>
</table>
<br/>
<table class="tableBorder" cellspacing="1" cellpadding="3" width="100%" align="center" border="0">
	<tr>
		<th colspan="2" height="25" align="left">网站管理系统说明</th>
	</tr>
	<tr>
		<td class="TableRow1" width="60" height="23">高级管理员</td>
		<td class="TableRow1" style="line-height: 150%">拥有所有权限。<br />
		第一次使用时请到<font color="#ff0000">用户管理</font>-<a target="main" href="admin_password.asp"><font color="#ff0000">管理员密码修改</font></a>重新设置管理密码</td>
	</tr>
	<tr>
		<td class="TableRow2" height="23">普通管理员</td>
		<td class="TableRow2" style="line-height: 150%">需要高级管理员给予权限。<br />
		注:<a href="admin_master.asp"><font color="#ff0000">在管理员管理－设置权限!</font></a></td>
	</tr>
	<tr>
		<td class="TableRow1" height="23">使用设置</td>
		<td class="TableRow1" style="line-height: 150%">第一次使用<font color="#ff0000">新云</font>网站管理系统<br />
		点击左边管理导航菜单中的&ldquo;<a href="admin_config.asp"><font color="#ff0000">常规设置-基本设置</font></a>&rdquo;<br />
		对你的网站信息和一些网站配置参数进行配置。</td>
	</tr>
</table>
<br/>
<table class="tableBorder" cellspacing="1" cellpadding="3" width="96%" align="center" border="0">
	<tr>
		<th colspan="2" height="25" align="left">网站管理系统版本</th>
	</tr>
	<tr>
		<td class="TableRow1" width="60" height="23">当前版本</td>
		<td class="TableRow1" style="line-height: 150%"><strong style="color: blue">新云网站内容管理系统 <%=Newasp.ThisEdition%></strong><br /></td>
	</tr>
	<tr>
		<td class="TableRow2" height="23">版权声明</td>
		<td class="TableRow2" style="line-height: 150%">　1、本软件为共享软件,未经书面授权，不得向任何第三方提供本软件系统;<br />
		　2、用户自由选择是否使用,在使用中出现任何问题和由此造成的一切损失作者将不承担任何责任;<br />
		　3、您可以对本系统进行修改和美化，但必须保留完整的版权信息; <br />
		　4、本软件受中华人民共和国《著作权法》《计算机软件保护条例》等相关法律、法规保护，作者保留一切权利。　</td>
	</tr>
</table>
<br/>
<table class="tableBorder" cellspacing="1" cellpadding="3" width="96%" align="center" border="0">
	<tr>
		<th colspan="2" height="25" align="left">网站管理系统开发</th>
	</tr>
	<tr>
		<td class="TableRow1" width="60" height="23">程序制作</td>
		<td class="TableRow1">武汉市新云网络</td>
	</tr>
	<tr>
		<td class="TableRow2" height="23">联系方式</td>
		<td class="TableRow2">E_mail：newasp@163.com&nbsp;&nbsp;&nbsp;&nbsp;QQ：94022511&nbsp;&nbsp;94022589<br />
		电话：027-85777659&nbsp;&nbsp;&nbsp;&nbsp;手机：013971626572<br />
		<b>说明：</b><font color="red">以上联系方式，只用于售前咨询，不提供技术支持</font></td>
	</tr>
	<tr>
		<td class="TableRow1" height="23">程序主页</td>
		<td class="TableRow1"><a target="_blank" href="http://www.newasp.net/">www.newasp.net</a>　　 <a target="_blank" href="http://www.newasp.cn/">www.newasp.cn </a></td>
	</tr>
</table>
<%
If CInt(Newasp.VersionID) <> 3 Then
	Newasp.Execute("UPDATE NC_Config SET VersionID=3")
End If
Admin_footer
CloseConn
%>
