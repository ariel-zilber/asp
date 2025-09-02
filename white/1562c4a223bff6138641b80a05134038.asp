<%
'================================================================
'=   文件名称：index.asp                                        =
'=   实现功能：提交订单页面                                     =
'=   作者主页：http://www.miaoqiyuan.cn/                        =
'=   最新版本：https://gitee.com/mqycn/WechatASP                =
'=   联系邮箱：mqycn@126.com                                    =
'================================================================
%>
<!--#include file="header.asp"-->
<div class="container">
  <div class="panel panel-primary">
    <div class="panel-heading">
      <b>提交订单</b>
    </div>
    <div class="panel-body">
      <form class="form-horizontal" action="save.asp" method="post">
        <div class="form-group">
          <label for="o_title" class="col-sm-2 control-label">订单标题</label>
          <div class="col-sm-10">
            <input type="text" class="form-control" id="o_title" name="o_title" placeholder="请输入订单标题，不能超过20个字符">
          </div>
        </div>
        <div class="form-group">
          <label for="o_body" class="col-sm-2 control-label">订单描述</label>
          <div class="col-sm-10">
            <textarea type="text" class="form-control" id="o_body" name="o_body" placeholder="请输入订单描述，不能超过50个字符"></textarea>
          </div>
        </div>
        <div class="form-group">
          <label for="o_money" class="col-sm-2 control-label">订单金额</label>
          <div class="col-sm-10">
            <div class="input-group">
              <span class="input-group-addon">
                <span class="glyphicon glyphicon-yen"></span>
              </span>
              <input type="text" class="form-control" id="o_money" name="o_money" placeholder="请输入金额">
              <span class="input-group-addon">
                <b>元</b>
              </span>
            </div>
          </div>
        </div>
        <div class="form-group">
          <label for="o_money" class="col-sm-2 control-label">支付方式</label>
          <div class="col-sm-10">
            <div class="radio">
              <label>
                <input type="radio" id="o_paytype" name="o_paytype" value="weixin" checked> 微信支付 （测试订单金额请填写0.01，恕不退款）
              </label>
            </div>
          </div>
        </div>
        <div class="form-group">
          <div class="col-sm-offset-2 col-sm-10">
            <button type="submit" class="btn btn-danger">PC支付 - 完全免费</button>
            <a class="btn btn-primary" href="https://gitee.com/mqycn/WechatASP/">手机浏览器(H5) 支付 - 捐赠158元</a>
            <a class="btn btn-primary" href="https://gitee.com/mqycn/WechatASP/">微信内部(JSSDK)支付 - 捐赠168元</a>
            <a class="btn btn-primary" href="https://gitee.com/mqycn/WechatASP/">小程序支付 - 捐赠188元</a>
          </div>
        </div>
      </form>
    </div>
  </div>
</div>
<!--#include file="footer.asp"-->
