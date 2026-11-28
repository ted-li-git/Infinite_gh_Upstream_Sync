# InfiniteGithubUpstreamSync（IfGhUS）

把任意 GitHub 仓库设为「上游」，按设定间隔自动拉取并覆盖同步到本地：**同名文件以远程为准覆盖，远程新增的复制过来，本地独有的文件保留不删**。支持私有仓库（Token）、代理/镜像加速、指定分支、子目录过滤、镜像模式，以及托盘常驻、开机自启、排除规则、GUI 设置与自动更新。

---

## 快速开始

1. 把本目录**整个**放到任意位置（路径可含中文）。
2. 双击 `双击启动同步.bat`，选 **1**。
3. 按提示输入：
   - 上游仓库地址，必须形如 `https://github.com/用户名/仓库名`
   - 同步间隔（分钟，必须为正整数）
4. 之后托盘常驻、开机自启，无需再开命令行。

> 首次运行会生成 `sync-upstream.config.json` 保存配置；想重新配置，删掉它再运行即可。

## 环境要求

| 项 | 要求 |
|---|---|
| 系统 | Windows 10 / 11 |
| PowerShell | 5.1（系统自带） |
| Git | 已安装且在 PATH 中（`git --version` 可验证） |
| 网络 | 能访问 github.com（受限时可配置代理或镜像） |
| 权限 | 无需管理员（自启写入 HKCU） |

## 文件说明

| 文件 | 作用 |
|---|---|
| `InfiniteGithubUpstreamSync.ps1` | 主程序：同步内核、控制台菜单、托盘、自启、自更新 |
| `InfiniteGithubUpstreamSync-GUI.ps1` | 图形界面（与命令行功能一致） |
| `双击启动同步.bat` | 双击入口（打开控制台菜单） |
| `InfiniteGithubUpstreamSync.ico` | 托盘图标 |
| `sync-upstream.config.json` | 运行配置（首次询问后生成） |
| `sync-upstream.log` | 同步日志 |
| `InfiniteGithubUpstreamSync-error.log` | 后台异常日志（正常时不存在） |
| `.sync-backup\` | 被覆盖文件的自动备份（保留最近 10 次） |
| `.ifghus-manifest.json` | 上次同步的上游文件清单（镜像模式判断删除用，删掉也无害） |

## 控制台菜单

| 序号 | 功能 |
|---|---|
| 1 | 启动托盘 + 开启开机自启 |
| 2 | 查看状态（进程、自启、仓库、间隔、最近日志） |
| 3 | 停止托盘 + 取消开机自启 |
| 4 | 立即同步一次 |
| 5 | 查看实时日志 |
| 6 | 退出托盘（保留开机自启） |
| 7 | 管理排除规则 |
| 8 | 打开 GUI 设置窗口 |
| 9 | 检测更新（上游提交 / 本工具新版） |
| 10 | 更新本工具到最新版 |
| 0 | 关闭菜单 |

## 托盘右键

| 菜单项 | 作用 |
|---|---|
| 立即同步一次 | 立刻同步并给出气泡结果 |
| 查看状态 | 仓库、间隔、下次时间、最近一条日志 |
| 检测更新 | 上游是否有新提交 / 工具是否有新版 |
| 查看实时日志 | 新开窗口滚动显示日志 |
| 回到控制台 | 打开 `双击启动同步.bat` 的菜单 |
| 退出 | 关闭托盘 |

双击托盘图标 = 查看实时日志。

图标右下角有状态角标：**黄** = 正在同步，**绿** = 上次同步成功，**红** = 上次同步失败（失败后按 1 → 5 → 15 分钟自动退避重试）。

## GUI

托盘右键「回到控制台」选 8，或命令行 `.\InfiniteGithubUpstreamSync.ps1 -Menu` 后选 8 打开。含：仓库地址、Token、分支、代理、镜像、同步间隔设置，排除规则列表（可从资源管理器多选文件），立即同步，启动/停止托盘，自启开关，实时状态与日志，检测更新 / 更新到最新版。

## 高级配置

以下字段写在 `sync-upstream.config.json`，前四项可直接在 GUI 里改：

| 字段 | 作用 | 默认 |
|---|---|---|
| `Token` | 私有仓库的 GitHub PAT（公开仓库留空）。通过 `-c http.<url>.extraheader` 临时注入，不会写进 remote 地址 | 空 |
| `Proxy` | 给 git 用的代理，如 `http://127.0.0.1:7890` | 空 |
| `Mirror` | clone 用的镜像前缀，如 `https://ghproxy.net/` | 空 |
| `Branch` | 要同步的分支，留空则用仓库默认分支 | 空 |
| `IncludePaths` | 只同步这些子路径（数组），如 `["docs","src/assets"]` | 全部 |
| `MaxFileSizeMB` | 跳过超过该体积的文件，0 表示不限制 | 0 |
| `MirrorMode` | `true` 时上游已删除的文件也从本地删除（仍先进备份） | `false` |
| `ConfirmBeforeSync` | `true` 时托盘同步前弹确认框，显示将覆盖/新增/删除多少个文件 | `false` |

示例：

```json
{
  "RepoUrl": "https://github.com/user/repo",
  "IntervalMinutes": 720,
  "Excludes": ["node_modules", "*.log"],
  "Token": "",
  "Proxy": "http://127.0.0.1:7890",
  "Mirror": "https://ghproxy.net/",
  "Branch": "main",
  "IncludePaths": [],
  "MaxFileSizeMB": 50,
  "MirrorMode": false,
  "ConfirmBeforeSync": false
}
```

> 缓存目录在 `%LOCALAPPDATA%\InfiniteGithubUpstreamSync\cache\`，按仓库地址区分；旧版放在 `%TEMP%` 的缓存会自动迁移过来。

## 排除规则

命中的上游文件**不覆盖、不新增**，本地原样保留。写在 `sync-upstream.config.json` 的 `Excludes` 数组，支持通配：

| 写法 | 效果 |
|---|---|
| `node_modules` | 任何同名目录整体跳过 |
| `*.log` | 按文件名通配 |
| `build\*` | 按路径通配 |

管理入口：控制台菜单 7，或 GUI 的排除规则列表。同步统计会显示「排除 N 个」。

## 同步规则

| 情况 | 行为 |
|---|---|
| 同名文件内容不同 | 以远程为准覆盖，旧文件自动备份 |
| 远程新增文件 | 复制到本地 |
| 本地独有文件 | 完全不动 |
| 命中排除规则 | 跳过 |
| 内容相同 | 跳过，不写盘 |

## 自动更新

工具从内置更新源读取最新 tag，与当前版本比较后按需更新：下载 → 语法校验 → 备份到 `.sync-script-backup\` → 替换 → 重启托盘（失败自动回滚）。更新后本地版本号自动跟随 tag。

## 版本与发布

版本号形如 `X.Y.Z`。每次 push 到 `main`，[`tag-release.yml`](.github/workflows/tag-release.yml) 会：

1. 取现有最大 tag，按十进制进位递增：`Z+1`；Z 满 10 → Z 归 0、`Y+1`；Y 满 10 → Y、Z 归 0、`X+1`
2. 把新版本号写回两个 `.ps1` 的 `$ToolVersion`
3. 提交（带 `[skip ci]`，避免循环触发）、打 tag、发布 release

因此**发版不需要手动改版本号**，push 即可。

## 常见问题

| 现象 | 处理 |
|---|---|
| 双击 bat 提示找不到 PowerShell / 中文乱码 | bat 为纯 ASCII + CRLF，请保持原文件编码，不要用编辑器另存为 UTF-8 |
| 同步失败 | 右键托盘 → 查看实时日志；确认 Git 已安装、仓库地址可访问 |
| 想换仓库或间隔 | 删除 `sync-upstream.config.json`，重新运行菜单 1 |
| 想彻底卸载 | 菜单 3（停止 + 取消自启），再删除本目录 |
| 托盘图标不见了 | 点任务栏 `^` 展开隐藏图标 |
| 私有仓库同步失败 | 在 GUI（或配置里 `Token`）填 GitHub PAT，需具备该仓库的读取权限 |
| 连不上 GitHub | 配置 `Proxy`，或把 `Mirror` 设为 `https://ghproxy.net/` |
| 只想同步某个子目录 | 配置 `IncludePaths`，如 `["docs"]` |
| 上游删了文件但本地还在 | 把 `MirrorMode` 设为 `true`（默认关闭，避免误删本地文件） |
| 日志越来越大 | 超过 1MB 会自动轮转为 `sync-upstream.log.1`，只保留一份 |

## License

见 [LICENSE](./LICENSE)。
