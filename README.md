# Word 审阅

Windows 桌面浮窗，配合本机 Word 或 WPS 文字及已登录的 Codex 使用。详见[使用说明](使用说明.md)和[更新记录](CHANGELOG.md)。

## 取回版本

在 GitHub 的 Releases 页面选择版本，下载 ZIP，解压后双击「Word 审阅.exe」。恢复旧程序不会回退文档内容。发布包不含文档、对话、审阅记录或登录凭据。公开仓库和 GitHub 账号名可被访问，已下载副本及平台缓存也无法由本程序收回。

## 首次使用

Windows 免安装包已包含 Python 和程序依赖。运行 EXE 时无需 Git、GitHub CLI 或开发环境。请使用自己的 Windows 账号、Word 或 WPS 文字、Codex 登录和本地对话。

- 启动时检测桌面端自带的 Codex 命令行及常见独立安装位置。缺失时可在「环境设置」中点击「安装 Codex」，通过 Windows 包管理器安装官方桌面端，必要时转到 Microsoft Store。完成账号登录并打开原对话后，点「重新检测」。
- 优先读取手动指定的位置，其次是 CODEX_HOME，再使用当前用户的 .codex 目录，支持目录联接。可以选择 Codex 主目录或 sessions 文件夹。程序仅将设置应用到本软件启动的子进程。
- 新用户记录保存在 %LOCALAPPDATA%\WordReview\审阅记录。可用 WORD_REVIEW_DATA 覆盖。自定义 CLI 路径可用 WORD_REVIEW_CODEX_EXE 指向可信的 codex.exe。设置仅存本机。切换电脑不会复制账号或对话历史。

## 发布一个更新

发布授权及额外屏蔽词只保存在本机 Git 配置中。发布脚本只允许当前已绑定仓库，校验内容、构建压缩包和程序内嵌文件，并拒绝发现的个人目录、邮箱、密钥等标记。发布前仍应人工复核公开内容。Git 历史重写不能保证平台缓存及他人已下载副本消失。

1. 修改程序，在 CHANGELOG.md 顶部添加新版本标题（如 ## v1.5.1）和本次说明。前一版的标签和附件保留。
2. 运行 `python release.py prepare`。脚本检查收录清单，运行离线测试，打包，创建本地提交和标签。发布 ZIP 保存在 releases 下。只有清单中的文件可进入构建。
3. 验证后双击「发布到GitHub.cmd」或运行 `python release.py publish`。发布失败可以重试，脚本会核对远程版本和附件。

## 开发环境

使用 Windows、Python 3.13、Git 和 GitHub CLI。在本机安装构建依赖用 `python -m pip install -r requirements-build.txt`。打包使用系统临时目录，可用 WORD_REVIEW_BUILD_TEMP 指定。单独启动源码用 `python review.py`。构建过程使用临时目录内的白名单文件，不收集工作区中的其他资料。新增程序模块时需同步检查 release.py 与 .gitignore。
