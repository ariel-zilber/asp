<!--#include file="PW_Article.asp"-->
<!--#include file="PW_Soft.asp"-->
<!--#include file="PW_Product.asp"-->
<!--#include file="PW_Photo.asp"-->
<%
Function GetModelFront_Html()
    Dim PW_Content
    Set PW_Content = New Article
    strHtml = PW_Content.GetCustomFromTemplate(strHtml)
    Set PW_Content = Nothing
	
    Set PW_Content = New Soft
    strHtml = PW_Content.GetCustomFromTemplate(strHtml)
    Set PW_Content = Nothing
	
    Set PW_Content = New Product
    strHtml = PW_Content.GetCustomFromTemplate(strHtml)
    Set PW_Content = Nothing
	
    Set PW_Content = New Photo
    strHtml = PW_Content.GetCustomFromTemplate(strHtml)
    Set PW_Content = Nothing
End Function 
%>