<!--#include file="sql.asp"-->
<!--#include file="ip.asp"-->
<!--#include file="md5.asp"-->
<!--#include file="fun.asp"-->
<%
'''jianbook 主要文件
''' ==================================================================
''' 版权所有 http://www.9416.cn
''' ------------------------------------------------------------------
''' 此程序为免费开源版，个人可免费自由使用，不得作为商业用途，不可以修改再次发布！
''' ------------------------------------------------------------------
''' 个人使用需要保留版权，如需去除版权请联系作者购买。
''' ==================================================================
Response.Buffer=True


response.cookies("memory").expires = Date()+60
response.cookies("admin").expires = Date()+10
response.cookies("user").expires = Date()+10
response.cookies("guest").expires = Date()+30

dim jianbook_version:jianbook_version="3.5"







%>
