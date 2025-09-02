<!--#include file="setup.asp"-->
<%
'清除COOKIES中管理员身份的验证信息.
Session.Abandon
Session("AdminName") = ""
Session("AdminPass") = ""
Session("AdminGrade") = ""
Session("Adminflag") = ""
Session("AdminStatus") = ""
Session("AdminID") = ""
Session("validate") = ""
Session("AdminRandomCode") = ""
Response.Cookies(Admin_Cookies_Name) = ""
Response.Redirect ("../")
%>
