<!--#include file="CommonCode.asp"-->
<%
MaxPerPage = MaxPerPage_Channel
strFileName = ChannelUrl_ASPFile & "/Index.asp"
Call PW_Content.GetHTML_Index
Call GetModelFront_Html()
Response.Write strHtml
Set PW_Content = Nothing

Call CloseConn

%>
