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


</head>


<body>


  
   <div class="mec_div" style="padding-top:0px; padding-bottom:20px;padding-left:20px;padding-right:20px;">
     <div class="layui-tab layui-tab-brief">
<ul class="layui-tab-title site-demo-title">
    <li class="layui-this"><a href="info.asp">基本资料</a></li>
     <li ><a href="set.asp">设置</a></li>
    <li ><a href="email.asp">邮箱</a></li>
    <li ><a href="type_list.asp">分类</a></li>
   <li ><a href="skin.asp">皮肤</a></li>
     <li ><a href="version.asp">授权</a></li>
  </ul>
  </div>
 <%jianbook.qxmsg()
sql="select * from [info]"
  rs.open sql,conn,3,3%>
        <form id="form1" name="form1" class="layui-form"  method="post" action="?act=add&id=<%=request("id")%>">
  	   <table width="100%" border="0" cellspacing="0" cellpadding="0"  >
    <tr>
      <td width="100" height="50">网站标题</td>
      <td><input name="title" type="text" class="layui-input"   lay-verify="required" value="<%=rs("title")%>" /></td>
    </tr>
     
    
    <tr>
      <td height="50">关键字</td>
      <td><input name="key" type="text" class="layui-input"   lay-verify="required" value="<%=rs("keyword")%>" placeholder="" /></td>
    </tr>
    <tr>
      <td height="50">描述</td>
      <td><textarea name="dsc" type="text" class="layui-textarea"   lay-verify="required"  /><%=rs("dsc")%></textarea>
      </td>
    </tr>
     <tr>
      <td height="50">在线QQ</td>
      <td><input name="qq" type="text" class="layui-input"   lay-verify="required" value="<%=rs("qq")%>" placeholder="" /></td>
    </tr>
 
    <tr>
      <td height="50">微信二维码</td>
      <td> <div class="layui-upload">

  <input name="wx" type="text" class="layui-input fileurl" value="<%=rs("wx")%>" style="width:300px; float:left"  />
  
  <input type="button" name="button"  value="上传文件" class="layui-btn uploads"   />
  </div></td>
      
    </tr>
    <tr>
      <td height="50">背景音乐</td>
      <td><div class="layui-upload">

  <input name="bgmusic" type="text" class="layui-input fileurl" value="<%=rs("bgmusic")%>" style="width:300px; float:left"  />
  
  <input type="button" name="button"  value="上传文件" class="layui-btn files"   />
  </div></td>
    </tr>
    <%if (jianbook.verification()) then%> <tr>
      <td height="50">版权</td>
      <td><input name="cor" type="text" class="layui-input"   lay-verify="required" value="<%=rs("cor")%>" placeholder="" /></td>
    </tr>
    <%end if%>
           <tr>
      <td height="50">描述<br />(关键词用|分开)</td>
      <td><textarea name="filter_key" type="text" class="layui-textarea"   lay-verify="required"  /><%=rs("filter_key")%></textarea>
      </td>
    </tr>
        <tr>
          <td height="50"></td>
          <td><input type="submit" class="layui-btn" value="保存资料" lay-submit="lay-submit" /></td>
         </tr>
     
       </table>
 
  </form>
    
 
 
	
</div> 
 

<%

  if request("act")="add" then
  jianbook.demomsg()


rs("title")=request("title")
rs("keyword")=request("key")
rs("dsc")=request("dsc")
rs("qq")=request("qq")
'rs("logo")=request("logo")
'rs("logo_other")=request("logo_other")
rs("wx")=request("wx")
rs("bgmusic")=request("bgmusic")
rs("cor")=request("cor")
rs("filter_key")=request("filter_key")
        rs.update
		rs.close
	
jianbook.mgbox "保存成功","info.asp"
end if
	

 
 
%>


<script type="text/javascript" src="../ui/pc.js"></script>		

</body>

</html>
