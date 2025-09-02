<!--#include file="../Sys_Start.asp"-->
<!--#include file="../include/PW_FSO.asp"-->
<!--#include file="../include/PW_Channel.asp"-->
<!--#include file="../include/PW_Class.asp"-->
<!--#include file="../include/PW_Common_Front.asp"-->
<!--#include file="../include/PW_models_front.asp"-->
<%
PageTitle = "网站公告列表"
strFileName = "AnnounceList.asp"
strHtml = ReadFileContent(Template_Dir &"plus/announcelist.html")
Call ReplaceCommonLabel
Call GetModelFront_Html

strHtml = PE_Replace(strHtml, "{$pagetitle}", "网站公告_"&sitename)
strHtml = PE_Replace(strHtml, "{$location}",strNavPath & "&nbsp;" & strNavLink & "&nbsp;网站公告")

If InStr(strHtml, "{$showpage}") > 0 Then strHTML = PE_Replace(strHTML, "{$showpage}", ShowPage(strFileName, totalPut, MaxPerPage, CurrentPage, True, True, "个公告", False))
If InStr(strHtml, "{$showpage_en}") > 0 Then strHTML = PE_Replace(strHTML, "{$showpage_en}", ShowPage_en(strFileName, totalPut, MaxPerPage, CurrentPage, True, True, "个公告", False))

Response.Write strHTML
Call CloseConn
%>