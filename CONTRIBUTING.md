# Contributing

感谢你愿意改进这个项目。

## 在开始之前

请先确认以下几点：

1. 当前项目主要面向 macOS + Chrome 环境
2. 代码逻辑依赖本机 Chrome 中的豆瓣登录态
3. 项目对数据真实性要求较高，不能为了“补齐”而编造字段

## 开发原则

- 优先保证导出结果真实
- 如果豆瓣页面没有字段，就留空
- 不要把“统一书号”强行写成 `ISBN`
- 不要为了好看而牺牲可复现性
- 遇到反爬或限流问题时，优先采用更保守的访问策略

## 本地开发

创建虚拟环境并安装依赖：

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python -m playwright install chromium
```

运行示例：

```bash
python douban_books_export.py --user <your_user_id> --limit 20
```

建议先使用 `--limit` 做小规模验证，再跑完整导出。

## 提交建议

- 保持 README 与实际行为一致
- 如果修改了输出字段或命令行参数，请同步更新 README
- 如果修改了用户可见行为，请同步更新 CHANGELOG
- 不要提交缓存、导出结果、虚拟环境或本地测试文件

## Issue / PR 建议

适合提交的问题包括：

- 导出字段错误
- 某些页面结构变化导致解析失败
- 登录态读取失败
- Excel 输出格式问题
- 进度提示或用户体验问题

如果提交 PR，建议在描述中说明：

1. 改动目标
2. 改动范围
3. 如何验证
4. 是否影响导出结果格式
