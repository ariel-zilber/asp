<!--#include file="Des.asp"--> 

<%

Dim str
str = "NULL"
Dim des
Set des = new DesClass

With des
	.Key = "4945b18d799d440b937de2f254a1813d"
	.IV = "" 'cbc mode only
	.Mode = "ECB"
	.Padding = "pkcs5"
	.Encoding = "UTF-8"
	Response.Write .Encode(str) & "<br>"
	Response.Write .Decode(.Encode(str)) & "<br>"
	Response.Write .Decode("1e4be4ae8b3a0f1d063f671c66ac23bb9b094de74b6d244e9f591cb5e687211d") & "<br>"
End With

%>