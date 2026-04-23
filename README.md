# 豆瓣阅读记录导出工具

将豆瓣“读过”的图书列表导出为 `xlsx`，并尽量保留完整书目信息。

导出字段包括：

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

## 重点说明

1. 目前只支持使用 Chrome 浏览器。
2. 需要你先在 Chrome 中登录自己的豆瓣账号。
3. 程序会读取本机 Chrome 里的豆瓣登录态来抓取你的完整阅读记录。
4. 默认输出为 `xlsx`，并且会把 `ISBN` 按文本写入，避免 Excel 显示成科学计数法。

## `user_id` 获取方式

请按下面步骤获取你自己的豆瓣 `user_id`：

1. 登录豆瓣
2. 点击右上角你的账号名称
3. 在下拉菜单中点击“个人主页”
4. 打开后会进入类似下面的网址：

```text
https://www.douban.com/people/xxxxxx/?_i=yyyyyy
```

其中：

- `people/` 后面的 `xxxxxx`，就是你的 `user_id`
- 例如上面这个地址里，`user_id` 就是 `xxxxxx`

## 运行环境

- Python 3.10+
- Chrome
- macOS

说明：

- 当前这套方式是基于本机 Chrome 登录态实现的。
- 目前按 macOS + Chrome 这一组合验证通过。

## 安装

先克隆仓库并进入项目目录，然后执行：

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

安装完 Python 依赖后，再安装 Playwright 浏览器运行组件：

```bash
python -m playwright install chromium
```

不要跳过这一步。大多数机器默认并没有安装 Playwright 所需组件。

## 使用方法

先确保：

1. 你已经在 Chrome 中登录自己的豆瓣
2. Chrome 登录态仍然有效
3. 你已经拿到了自己的 `user_id`

然后运行：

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

文件名中的数字表示本次实际导出的图书数量。

工作表名固定为：

```text
Books
```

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

## 运行过程说明

程序运行时会在终端中显示中文进度信息，包括：

- 是否成功读取 Chrome 登录态
- 正在抓取第几页书单
- 当前图书详情抓取进度
- 是否正在补全作者信息
- Excel 文件的生成位置

## 数据说明

- 如果豆瓣页面本身没有 `ISBN`，程序会留空，不会编造。
- 如果豆瓣页面本身没有作者、译者、评分等字段，程序也会留空。
- 对极少数“豆瓣缺作者但 ISBN 明确存在”的情况，程序会做保守补全。
- 只有在“ISBN 精确命中”且“书名也能匹配”时，才会补作者。

## 常见问题

### 为什么有些 ISBN 是空的？

常见原因：

- 豆瓣页面本身没有 `ISBN`
- 页面只有“统一书号”
- 条目异常、删除或信息不完整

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
- 不要短时间内高频重复抓取
