<%@  language="VBScript" codepage="65001" %>
<%
Netid = trim(request("Netid"))
response.write "cas获取Netid成功, 值为: "&Netid
%>