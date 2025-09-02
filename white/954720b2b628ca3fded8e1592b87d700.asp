<!-- 公司介绍 -->

<!--#include file="top.asp"-->

<%
Set rs=conn.execute("delete * from myorder where id="&request.querystring("id"))
%>
删除成功！！<BR>
<A HREF="hujing.asp">返回管理</A>

<!--#include file="bottom.asp"-->