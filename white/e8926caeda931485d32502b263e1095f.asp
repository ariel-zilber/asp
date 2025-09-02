<!--#include file="../conn.asp"-->
<!--#include file="../inc/const.asp"-->
<%
Dim Rs, LinkID, LinkUrl
If Not IsNumeric(Request("id")) Then
	Response.Write"错误的系统参数!"
	Response.End
Else
	LinkID = Newasp.ChkNumeric(Request.Querystring("id"))
End If
If Trim(Request("url")) <> "" Then
	LinkUrl = Newasp.CheckStr(Trim(Request.Querystring("url")))
Else
	Response.Redirect("../")
End If
Newasp.Execute ("update NC_Link Set LinkHist = LinkHist + 1 where LinkID = "& LinkID)
Response.Redirect(LinkUrl)
%>