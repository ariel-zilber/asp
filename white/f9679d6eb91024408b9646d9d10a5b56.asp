
<%
set rs=conn.execute("select  * from bulletin order by date1 desc")

response.write("<ul>")
do while not rs.eof
response.write("<li><a href=notice.asp?id="&rs("id")&">"&rs("cont1")&" <font color='#000000'>("&rs("date1")&")</a></li></font>")
rs.movenext
loop
response.write("</ul>")

%>

