<!--#include file="Sys_Start.asp"-->
<!--#include file="Include/PW_FSO.asp"-->
<!--#include file="Include/PW_Channel.asp"-->
<!--#include file="Include/PW_Class.asp"-->
<!--#include file="include/PW_models_front.asp"-->
<!--#include file="Include/PW_Common_Manage.asp"-->
<!--#include file="Include/PW_Common_Front.asp"-->
<%
ChannelID = 0
If PE_Clng(Sitestate) = 0 then
	Response.Write Closemsg
	Response.End()
Else
	if UseCreateHTML > 0 then
		Response.Redirect "Index.html"
	Else
		strHtml = ReadFileContent(Template_Dir &"index.html")
		Call ReplaceCommonLabel
		Call GetModelFront_Html
		strHtml = PE_Replace(strHtml, "{$pagetitle}", sitename)
		Response.Write strHtml
	End if
End if

Call CloseConn
%>