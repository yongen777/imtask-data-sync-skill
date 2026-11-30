# IMTask 自动取数 Skill

让 WorkBuddy 把业务报表定时整理并上传到 IMTask 的统一数据接入工作区。

1. **下载并导入。** 在 GitHub 仓库页面选「Code → Download ZIP」，解压后在 WorkBuddy 导入包含 SKILL.md 的文件夹。
2. **保存个人上传令牌。** 在 IMTask 管理后台生成「个人上传令牌」，双击解压目录中的 [双击配置令牌.bat](双击配置令牌.bat)。数据源键留空直接按回车，粘贴令牌后再按回车保存。粘贴时屏幕不显示属正常，同一台电脑通常只需配置一次。
3. **交给 WorkBuddy 配置定时任务。** 发给 WorkBuddy 数据源键、IMTask 服务地址、报表来源、所需字段和执行时间。WorkBuddy 会生成取数、清洗、上传脚本并注册 Windows 定时任务。
