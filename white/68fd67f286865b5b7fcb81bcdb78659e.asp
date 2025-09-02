<%
Set rs=conn.execute("select * from myorder")
k=0
Do While Not rs.eof
k=k+1
response.write("<BR>"&k&"&nbsp;<A HREF='dele.asp?id="&rs("id")&"'>删除</A><BR>")
response.write("出发城市："&rs("fromcity") &"<BR>")  
response.write("目的城市： "&rs("tocity")&"<BR>" )    
response.write("订票数量： "&rs("ordernumber") &"<BR>")  
response.write("登机日期： "&rs("ondate") &"<BR>")    
response.write("姓名：   "&rs("name") &"<BR>")  
response.write("称谓 * "&rs("gender") &"<BR>")  
response.write("电话号码：  "&rs("phone")&"<BR>" )   
response.write("电子邮件："&rs("email")&"<BR>")  
response.write("送票地址：  "&rs("address") &"<BR>")   
response.write("备注：    "&rs("memo") &"<BR>")  


rs.movenext
loop


%>