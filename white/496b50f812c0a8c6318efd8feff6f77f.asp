<!--#include file="Admin_commonC.asp"-->
<%
Const NeedCheckComeUrl = True   '是否需要检查外部访问
Const PurviewLevel_Channel = 1   '0--不检查，1 检查
Const PurviewLevel_Others = ""   '其他权限

Response.Write "<html><head><title>生成网站首页</title>" & vbCrLf
Response.Write "<meta http-equiv='Content-Type' content='text/html; charset=gb2312'>" & vbCrLf
Response.Write "<link href='Admin_Style.css' rel='stylesheet' type='text/css'>" & vbCrLf
Response.Write "</head>" & vbCrLf
Response.Write "<body leftmargin='2' topmargin='0' marginwidth='0' marginheight='0'>" & vbCrLf
Response.Write "正在生成网站首页（index.html）……"

strHtml = ReadFileContent(Template_Dir &"Index.html")
Call ReplaceCommonLabel
Call GetModelFront_Html
strHtml = PE_Replace(strHtml, "{$pagetitle}", sitename)
Call WriteToFile(InstallDir & "index.html", strHTML)
Response.Write "……………………生成网站首页成功！" & vbCrLf
Response.Write "</body></html>"
Call CloseConn
%>