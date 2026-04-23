# Douban Books Exporter

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
![Python](https://img.shields.io/badge/Python-3.10%2B-blue)
![Platform](https://img.shields.io/badge/Platform-macOS%20%2B%20Chrome-lightgrey)

将豆瓣“读过”图书列表导出为 `xlsx`，并尽量完整保留书目信息。

默认导出字段：

1. 书名
2. ISBN
3. 作者
4. 译者
5. 出版社
6. 出品方/出版公司
7. 豆瓣评分
8. 读完时间
9. 我的评价
10. 豆瓣链接

## 项目特点

- 直接导出为 `xlsx`
- `ISBN` 按文本写入，避免 Excel 显示成科学计数法
- 支持中文进度提示，运行过程更直观
- 基于本机 Chrome 登录态抓取自己的完整阅读记录
- 对缺失字段采取保守策略：没有就留空，不编造

## 使用前请先确认

1. 目前只支持 Chrome 浏览器
2. 需要先在 Chrome 中登录自己的豆瓣账号
3. 运行脚本时，Chrome 中的豆瓣登录态需要仍然有效

> 这不是一个匿名公开页采集工具的简单封装。
> 这个项目的核心使用场景，是导出“你自己账号下的完整阅读记录”。

## `user_id` 获取方式

请按下面步骤获取自己的豆瓣 `user_id`：

1. 登录豆瓣
2. 点击右上角你的账号名称
3. 在下拉菜单中点击“个人主页”
4. 打开后会进入类似下面的网址：

```text
https://www.douban.com/people/xxxxxx/?_i=yyyyyy
```

其中：

- `people/` 后面的 `xxxxxx`，就是你的 `user_id`
- 例如上面这个地址中，`user_id` 就是 `xxxxxx`

## 运行环境

- Python 3.10+
- macOS
- Google Chrome

当前版本基于 macOS + Chrome 的本机登录态方式实现并验证通过。

## 安装

先克隆仓库并进入项目目录：

```bash
git clone git@github.com:adonisly/douban_books_exporter.git
cd douban_books_exporter
```

创建虚拟环境并安装 Python 依赖：

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

然后安装 Playwright 所需浏览器组件：

```bash
python -m playwright install chromium
```

不要跳过这一步。大多数机器默认并没有安装 Playwright 运行所需组件。

## 快速开始

确保你已经：

1. 在 Chrome 中登录自己的豆瓣
2. 获取到了自己的 `user_id`
3. 完成了依赖安装

然后直接运行：

```bash
source .venv/bin/activate
python douban_books_export.py --user <你的user_id>
```

例如：

```bash
python douban_books_export.py --user spookfox
```

## 输出结果

程序默认会生成一个 `xlsx` 文件，路径类似：

```text
outputs/<user_id>/<user_id>_books_195.xlsx
```

说明：

- 文件名中的数字，表示本次实际导出的图书数量
- 工作表名固定为 `Books`
- `ISBN` 会按文本保存，打开 Excel 时不会变成科学计数法

## 仓库文件说明

- [douban_books_export.py](douban_books_export.py)：主程序
- [requirements.txt](requirements.txt)：Python 依赖
- [README.md](README.md)：项目说明
- [CHANGELOG.md](CHANGELOG.md)：更新记录
- [CONTRIBUTING.md](CONTRIBUTING.md)：贡献说明
- [LICENSE](LICENSE)：开源许可证

## 常用命令

导出自己的阅读记录：

```bash
python douban_books_export.py --user <你的user_id>
```

同时导出 `csv`：

```bash
python douban_books_export.py --user <你的user_id> --also-csv
```

指定输出文件路径：

```bash
python douban_books_export.py --user <你的user_id> --output ./my_books.xlsx
```

只抓前 20 本做测试：

```bash
python douban_books_export.py --user <你的user_id> --limit 20
```

忽略缓存重新抓取：

```bash
python douban_books_export.py --user <你的user_id> --refresh
```

## 运行时会看到什么

程序运行过程中会输出中文提示，包括：

- 是否成功读取 Chrome 登录态
- 当前正在抓取第几页书单
- 当前图书详情抓取进度
- 是否正在进行作者补全
- 最终 Excel 文件的保存位置

## 数据策略

这个项目尽量保证信息真实，不做凭空补写。

- 如果豆瓣页面本身没有 `ISBN`，就留空
- 如果豆瓣页面只有“统一书号”，不会强行当作 `ISBN`
- 如果豆瓣页面没有作者、译者、评分等字段，也会留空
- 只有在“ISBN 精确命中”且“书名也能匹配”时，才会做保守作者补全

## 常见问题

### 为什么有些 ISBN 是空的？

常见原因：

- 豆瓣页面本身没有 `ISBN`
- 页面只有“统一书号”
- 条目信息异常、不完整，或页面内容缺失

程序不会编造 `ISBN`。

### 为什么有些豆瓣评分是空的？

因为豆瓣页面本身没有显示评分。

### 如果运行时遇到限流或抓取不稳定怎么办？

可以先重试一次：

```bash
python douban_books_export.py --user <你的user_id> --refresh
```

如果还是不稳定，建议：

- 确认 Chrome 中的豆瓣登录态仍然有效
- 不要在短时间内高频重复抓取

## 开发与贡献

如果你想改进这个项目，可以先阅读：

- [CONTRIBUTING.md](CONTRIBUTING.md)
- [CHANGELOG.md](CHANGELOG.md)

## License

本项目使用 [MIT License](LICENSE)。
