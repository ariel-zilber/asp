<!-- 网上订票 -->
<!--#include file="top.asp"-->
<%
str="insert into myorder (fromcity,tocity,ordernumber,ondate,name,gender,phone,email,address,memo) values('"&server.htmlencode(request.Form("fromcity"))&"','"&server.htmlencode(request.Form("tocity"))&"','"&server.htmlencode(request.Form("ordername"))&"','"&server.htmlencode(request.Form("ondate"))&"','"&server.htmlencode(request.Form("name"))&"','"&server.htmlencode(request.Form("gender"))&"','"&server.htmlencode(request.Form("phone"))&"','"&server.htmlencode(request.Form("email"))&"','"&server.htmlencode(request.Form("address"))&"','"&server.htmlencode(request.Form("memo"))&"')"

'response.write(str)
Set rs=conn.execute(str)











%>


 订票信息已记录,请等待回复或电话联系处理情况.
<!--#include file="bottom.asp"-->