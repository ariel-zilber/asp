<!--#include file="inc/AspBox/Cls_AB.asp" -->
<%
AB.Use "jsLib"
Dim jsLib : Set jsLib = AB.jsLib.New
jsLib.Inc("md5.js")
Dim jso : Set jso = jsLib.Object
Dim str : str = ""

ab.c.printcn jso.md5("123456") '@return: e10adc3949ba59abbe56e057f20f883e
ab.c.printcn jso.md5("123456", 32) '@return: e10adc3949ba59abbe56e057f20f883e
ab.c.printcn jso.md5("123456", 16) '@return: 49ba59abbe56e057
%>