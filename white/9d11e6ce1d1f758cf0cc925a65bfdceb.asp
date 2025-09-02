<!--#include file="config.asp"-->
<!--#include file="check.asp"-->
<!--#include file="head.inc"-->
<%
Call InnerLocation("用户帮助")

ErrMsg = ErrMsg + "<li>对不起！您没有查看本页的权限，如有什么问题请联系管理员。</li>"
Founderr = True
If Founderr = True Then
	Call Returnerr(ErrMsg)
End If
%>
<!--#include file="foot.inc"-->