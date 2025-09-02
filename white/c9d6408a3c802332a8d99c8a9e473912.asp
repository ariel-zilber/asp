<!--#include file="setup.asp"-->
<!--#include file="check.asp"-->
<%
AdminSkin = Newasp.ChkNumeric(Request.Querystring("skin"))
Response.Cookies("newasp_admin_skin") = 0

Select Case AdminSkin
Case 1
	Response.Cookies("newasp_admin_skin") = 1
Case 2
	Response.Cookies("newasp_admin_skin") = 2
Case 3
	Response.Cookies("newasp_admin_skin") = 3
Case 4
	Response.Cookies("newasp_admin_skin") = 4
Case 5
	Response.Cookies("newasp_admin_skin") = 5
Case Else
	Response.Cookies("newasp_admin_skin") = DefaultAdminSkin
End Select
Response.Redirect ("admin_index.asp")
%>