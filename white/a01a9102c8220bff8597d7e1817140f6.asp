<!-- noticeadd.asp -->
<!--#include file="top.asp"-->

<H3><CENTER>添加最新公告</CENTER></H3><BR>
<FORM METHOD=POST ACTION="">
	标题：<INPUT TYPE="text" NAME="title" size=60><BR>
内容：<BR><TEXTAREA NAME="detail" ROWS="20" COLS="80"></TEXTAREA><BR>
<INPUT TYPE="submit" value="提交">

</FORM>


<%
If request.Form("title")>"" Then

str="insert into bulletin (cont1,detail,date1) values('"&request.Form("title")&"','"&server.htmlencode(request.Form("detail"))&"','"&now()&"')"

set rs=conn.execute(str)

response.write("<BR><B>添加成功！</B>")

End If 
%>
<!--#include file="bottom.asp"-->