<!--#include file="../config.asp"-->
<%
'''jianbook 数据库连接
''' ==================================================================
''' 版权所有 http://www.9416.cn
''' ------------------------------------------------------------------
''' 此程序为免费开源版，个人可免费自由使用，不得作为商业用途，不可以修改再次发布！
''' ------------------------------------------------------------------
''' 个人使用需要保留版权，如需去除版权请联系作者购买。
''' ==================================================================


set conn=server.CreateObject("adodb.connection")
conn.open"Provider=Microsoft.Jet.OLEDB.4.0;Jet OLEDB:Database Password=jianbook9416;Data Source="&server.mappath(webroot&path&datadbname)

set rst=server.CreateObject("adodb.recordset")
set rs=server.CreateObject("adodb.recordset")
set rs1=server.CreateObject("adodb.recordset")



%>
