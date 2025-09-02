<!-- 乘机常识 -->
<!--#include file="top.asp"-->

<%

id=request.querystring("id")

If id>"" Then 
set rs=conn.execute("select  * from common where id="&id)
response.write("<CENTER><h3>"&rs("title")&"</h3></CENTER><BR>")
response.write("<hr><CENTER>"&rs("date1")&"</CENTER><BR>")
response.write(replace(Server.HtmlEncode(rs("content")),chr(13)&chr(10),"<BR>")&"<BR>")


else
set rs=conn.execute("select  * from common order by date1 desc")
response.write("<ul>")
do while not rs.eof
response.write("<li><a href=common.asp?id="&rs("id")&">"&rs("title")&" <font color='#000000'>("&Server.HtmlEncode(rs("date1"))&")</a></li></font>")
rs.movenext
loop
response.write("</ul>")

End If


%>


<!--#include file ="bottom.asp"-->