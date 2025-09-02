<!--修改价目表 -->
<!--#include file="top.asp"-->

<H3><CENTER>修改价目表</CENTER></H3><BR>
<HR>
<%
If request.Form("update")="1" Then

str="update pricelist set local='"&request.Form("local")&_
          "',foreign='"&request.Form("foreign")&_
		  "',transfly='"&request.Form("transfly")&_
		  "',ondate='"&request.Form("ondate")&"'"




'response.write(str)

set rs=conn.execute(str)

response.write("<BR><B>修改成功！</B>")

End If 
%>

<%
Set rs=conn.execute("select * from pricelist")
%>
<FORM METHOD=POST ACTION="">
<INPUT TYPE="hidden" NAME="update" value="1">
国内航班：<BR><TEXTAREA NAME="local" ROWS="20" COLS="80" ><%=rs("local")%></TEXTAREA><BR>

国际航班：<BR><TEXTAREA NAME="foreign" ROWS="20" COLS="80" ><%=rs("foreign")%></TEXTAREA><BR>

中转航班：<BR><TEXTAREA NAME="transfly" ROWS="20" COLS="80" v><%=rs("transfly")%></TEXTAREA><BR>

最后更改时间：<INPUT TYPE="text" NAME="ondate" value="<%response.write(Now())%>"><BR>

<INPUT TYPE="submit" value="提交">

</FORM>

<TEXTAREA NAME="" ROWS="" COLS=""></TEXTAREA>
<!--#include file="bottom.asp"-->