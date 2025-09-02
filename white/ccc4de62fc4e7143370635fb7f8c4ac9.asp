<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<!--#include virtual="/Inc/AspBox/Cls_AB.asp" -->
<%
'Response.Charset="UTF-8"
'Response.CodePage=65001

AB.Use "Http"
AB.Http.CharSet = "UTF-8"
AB.Http.AjaxAgent()
%>