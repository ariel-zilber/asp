<%
Sub ShowTr_Class()
    Response.Write "          <tr class='tdbg'>"
    Response.Write "            <td width='120' align='right' class='tdbg5'>所属栏目：</td>"
    Response.Write "            <td>"
    Response.Write "              <select name='ClassID'>" & GetClass_Option(1, ClassID) & "</select>"
    Response.Write "              &nbsp;&nbsp;&nbsp;&nbsp;<font color='#FF0000'><strong>注意：</strong></font>"
    Response.Write "              <font color='#0000FF'>不能指定为外部栏目</font>"
    Response.Write "            </td>"
    Response.Write "          </tr>"
End Sub


%>