<!--#include file="CommonCode.asp"-->
<%
'**************************************************************

ClassID = PE_CLng(GetValue("ClassID"))
If ClassID = 0 Then
    FoundErr = True
    ErrMsg = ErrMsg & "<li>ÇëÖ¸¶¨À¸Ä¿ID£¡</li>"
Else
    Call GetClass
End If
If FoundErr = True Then
    Call WriteErrMsg(ErrMsg, ComeUrl)
    Response.End
End If

strFileName = ChannelUrl_ASPFile & "/list.asp?ClassID=" & ClassID
Call PW_Content.GetHtml_Class
Call GetModelFront_Html()
Response.Write strHtml
Set PW_Content = Nothing
Call CloseConn
%>
