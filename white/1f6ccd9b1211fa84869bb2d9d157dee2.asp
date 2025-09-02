<%@LANGUAGE="VBSCRIPT" CODEPAGE="65001"%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>Powered by 9416.cn</title>


<!--#include file="../inc/conn.asp"-->

<script type="text/javascript" src="../ui/jquery.js"></script>
 <link rel="stylesheet" href="../ui/layui/css/layui.css" type="text/css"  />

<script type="text/javascript" src="../ui/layui/layui.js"></script>

<script type="text/javascript" src="../ui/pc.js"></script>

</head>


<body>


  
  
   <div class="mec_div" style="padding-top:0px; padding-bottom:20px;padding-left:20px;padding-right:20px;">
     <div class="layui-tab layui-tab-brief">
<ul class="layui-tab-title site-demo-title">
      <li ><a href="info.asp">基本资料</a></li>
     <li ><a href="set.asp">设置</a></li>
    <li class="layui-this"><a href="email.asp">邮箱</a></li>
    <li ><a href="type_list.asp">分类</a></li>
     <li ><a href="skin.asp">皮肤</a></li>
     <li ><a href="version.asp">授权</a></li>
  </ul>
  </div>
   
 <%jianbook.qxmsg()

sql="select * from [info]"
  rs.open sql,conn,3,3%>
        <form id="eform" name="form1" class="layui-form"  method="post" action="?act=add&id=<%=request("id")%>">
  	   <table width="100%" border="0" cellspacing="0" cellpadding="0"  >
    
     
    
    <tr>
      <td height="50">发布通知管理员</td>
      <td> <input type="checkbox"  <%if rs("ismail")=1 then%>checked="checked"<%end if%> name="ismail" lay-skin="switch" lay-filter="switchTest" value="1" lay-text="开启|关闭"></td>
      <td>回复通知用户</td>
      <td><input type="checkbox"  <%if rs("ismailu")=1 then%>checked="checked"<%end if%> name="ismailu" lay-skin="switch" lay-filter="switchTest" value="1" lay-text="开启|关闭"></td>
      
    </tr>
    
      <tr>
      <td height="50">注册验证</td>
      <td colspan="3"><input type="checkbox"  <%if rs("regmall")=1 then%>checked="checked"<%end if%> name="regmall" lay-skin="switch" lay-filter="switchTest" value="1" lay-text="开启|关闭">
</td>
    </tr>
    
    <tr>
      <td height="50">Smtp服务器</td>
      <td colspan="3"><input name="smtp" type="text" class="layui-input"  style="width:300px" lay-verify="required" value="<%=rs("smtp")%>" placeholder=""  /></td>
    </tr>
    <tr>
      <td height="50">邮箱账户</td>
      <td colspan="3"><input name="mailuser" type="text" class="layui-input"  style="width:300px" lay-verify="required" value="<%=rs("mailuser")%>" /></td>
    </tr>
    <tr>
      <td>授权码</td>
      <td colspan="3"><input name="mailpass" type="password" class="layui-input"  style="width:300px" lay-verify="required" value="<%=rs("mailpass")%>" /></td>
    </tr>
    <tr>
      <td height="50">接收邮箱</td>
      <td colspan="3"><input name="mailreceive" type="text" class="layui-input"  style="width:300px" lay-verify="required" value="<%=rs("mailreceive")%>" /></td>
    </tr>
 
     
    
    
       
        <tr>
          <td height="50"></td>
          <td colspan="3"><input type="button" class="layui-btn" value="保存资料" lay-submit="lay-submit"  lay-filter="set_email" /></td>
         </tr>
       </table>
 
  </form>
    
 <%rs.close%>
 
	
</div> 
 

		

</body>

</html>
