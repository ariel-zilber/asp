<!--#include file="../Sys_Start.asp"-->
<!--#include file="ChannelConfig.asp"-->
<!--#include file="../include/PW_FSO.asp"-->
<!--#include file="../include/PW_Channel.asp"-->
<!--#include file="../include/PW_Class.asp"-->
<!--#include file="../include/PW_Common_Front.asp"-->
<!--#include file="../include/PW_models_front.asp"-->
<%
'**************************************************************


Dim PW_Content
Set PW_Content = New Photo
PW_Content.Init

If FoundErr = True Then
    Call WriteErrMsg(ErrMsg, ComeUrl)
    Response.End
End If
%>
