# 微信客户跟进助手

![WeChat Follow-up](showcase/cover.svg)

[English](README.en.md) · [架构、开发与路线图](DEVELOPMENT.md) · [自动测试](https://github.com/wenjun-uni/wechat-followup/actions/workflows/checks.yml) · [发布版本](https://github.com/wenjun-uni/wechat-followup/releases)

一个离线运行的客户跟进工作台。把表格导入浏览器，核对重复记录和字段映射，按联系人记录申请进度、备注和后续沟通。页面不连接微信，不会自动添加好友或发送消息。

## 直接使用

下载并解压整个仓库，在近期版本的 Chrome 或 Edge 中打开 `index.html`。保留同一目录下的 `xlsx.js` 和 `app.js`。日常使用无需安装 Python、Node.js 或浏览器扩展。

1. 在导入框粘贴以下演示数据。演示编号只用于检查页面，请勿搜索或联系。
2. 点击“预览并去重”，核对列名，再选择“确认导入”。三条记录应保留两位联系人。
3. 选中其中一条演示记录，试用状态切换、撤销和备注功能。
4. 导出 Excel，在单独的浏览器配置中导入，核对状态和记录是否保留。

```csv
微信号,姓名,公司
demo_user_a,示例一,示例公司
demo_user_a,重复行,示例公司
demo_user_b,示例二,示例公司
```

## 导入与跟进

支持普通 `.xlsx`、`.csv`、`.txt` 以及从表格直接粘贴。微信号和手机号至少填一项，可选择工作表、表头位置和列映射。重复项保留首条及已保存的进度。格式检查无法确认账号真实存在。

可以为默认验证语设置 `{姓名}`、`{公司}`、`{来源}` 占位符。联系人自己的验证语优先。请在微信中自行核实身份、征得同意并完成联系。对明确拒绝的人使用“勿打扰”状态。

## 生成单文件版

在仓库根目录使用 Python 3.9 或更高版本运行以下命令。脚本只使用标准库。

```sh
python3 build.py
```

打开生成的 `dist/index.html`，重复上面的导入与导出步骤即可验收。单文件版内嵌两份脚本，不包含浏览器中保存的名单。

## 数据与备份

记录保存在当前浏览器的本地存储中，未加密。移动文件、切换浏览器、使用隐私模式或清除缓存都可能使原记录无法读取。建议在自用设备上操作，每次迁移前导出备份。导出的表格含所有联系人与跟进内容，请勿提交到公开仓库。

## 相关项目

[Contact Sheet Review](https://github.com/wenjun-uni/contact-sheet-review) · [Xunmao](https://github.com/wenjun-uni/xunmao) · [作品目录](https://github.com/wenjun-uni/wenjun-uni)

## 许可范围

本项目的原创代码采用 [MIT 许可](LICENSE)。上游代码、第三方数据、素材和商标分别遵循原有条款。
