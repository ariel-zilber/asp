<!--#include file="setup.asp"-->
<%
Admin_header
%>
<br>
<table border="0" cellspacing="1" cellpadding="5" class=tableBorder align=center style="width:90%">
<tr><th height="24"><%=Newasp.SiteName%> --- ¹ÜÀí°ïÖú</th></tr>
<tr><td width="100%" class=class=Forumrow >
<script>
document.write(opener.txtRun.value)
</script>
</td></tr>
<tr>
<td height="22" align=center class=FORUMROWHIGHLIGHT>
<input type="button" name="close" value="[¹Ø  ±Õ]" onclick="window.close()" class=Button>
</td>
</tr>
</table>
<%
Admin_footer
CloseConn
%>