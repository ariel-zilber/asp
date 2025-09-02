<!--#include file="../Sys_Start.asp"-->
<!--#include file="../include/PW_FSO.asp"-->
<!--#include file="../include/PW_Channel.asp"-->
<!--#include file="../include/PW_Class.asp"-->
<!--#include file="../include/PW_Common_Front.asp"-->
<!--#include file="../include/PW_models_front.asp"-->
<%
strHtml = ReadFileContent(Template_Dir &"plus/flink.html")

Call ReplaceCommonLabel
Call GetModelFront_Html
strHtml = PE_Replace(strHtml, "{$pagetitle}", "友情链接_"sitename)
strHtml = PE_Replace(strHtml,"{$location}",strNavPath & "&nbsp;" & strNavLink & "&nbsp;友情链接")
Response.Write strHtml
Call CloseConn

%>