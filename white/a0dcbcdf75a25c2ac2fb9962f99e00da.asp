<!-- 公告详细 -->
<!--#include file="top.asp"-->
<%

set rs=conn.execute("select  * from bulletin where id="&request.querystring("id"))

response.write("<BR><CENTER><H3>"&rs("cont1")&"</H3></CENTER>")
response.write("<hr>")
response.write("<CENTER>发布日期："&rs("date1")&"</CENTER>")
response.write("&nbsp;&nbsp;"&Replace(rs("detail"), Chr(13), "<br>&nbsp;&nbsp;" ))

%>
<!--#include file="bottom.asp"-->