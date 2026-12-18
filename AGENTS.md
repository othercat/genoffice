# GenOffice

## 常识

### Device roles and continuity

Richard keeps the same MBP14 at work and at home. It controls all GenOffice work.

| Device | Location | Role |
| --- | --- | --- |
| MBP14 | Office and home | Sole Codex and development host. Keep the original Git checkout here. Edit, compile, build, package and run Git here. It can also run GenOffice locally. |
| MBP16 | Office | macOS execution machine controlled from MBP14. No Codex installed. |
| M4 Mac mini | Home | macOS execution machine controlled from MBP14. No Codex installed. |
| RTX 3060 PC | Home | Windows execution machine for tasks Richard assigns to it, coordinated from MBP14. |

When Richard says he is going home to continue on the M4, keep the current Codex conversation, work order and checkout on MBP14. Only the execution target changes. The same applies when switching back to MBP16 or selecting the 3060. Do not ask Richard to start another chat, copy a handoff prompt, install Codex or clone the repository on a worker.

For remote work, verify the selected machine, account, connectivity and task authorization from MBP14. Send only the required compatible build and approved task materials. Run, debug and verify on the selected machine and identify it in the results. A change of location grants no new access or deployment permissions.

### Task output directories

Keep generated task folders under `~/Workspace/<project-name>/` on each machine. For GenOffice use `~/Workspace/genoffice/<task-id>/`, for example `~/Workspace/genoffice/TASK-01/`. This includes generated samples, project workspaces, runtime bundles, isolated profiles, logs, and acceptance evidence. Never create a task folder directly in the user's home directory (`~/`). Keep the existing source checkout in place.

### Local macOS deployment

For a normal deployment to MBP14 or MBP16, install the packaged GenOffice application at `~/Applications/GenOffice.app` under the target user's account. Resolve the home directory on each Mac. Build once in the existing source checkout, stage under `~/Workspace/genoffice/Deployment/<revision>/`, verify the bundle identity, signature and checksums, and keep a verified rollback copy before replacing an existing installation. Preserve the user profile and documents. Never interrupt a session with unsaved edits.

Keep file associations separate from installation, upgrades and launch. Register supported types for Open With at Alternate rank. Do not change a user's preferred apps during normal deployment. Change only the requested Office or PDF types after Richard explicitly requests that MCP action, or when he has separately enabled a setting for those types. Record previous handlers and verify actual opening paths on each target. A one-time request does not opt in later deployments.

## 每个新任务先清理项目产物

1. 每次开始本项目的新任务，第一步就是盘点当前工作机的项目产物。实际清理范围取本页已登记的长期授权或对应工单的当次批准。先查 Git 工作区、同一数据卷的可用空间、当前工单及各设备最近一次部署回执。MBP14 用 `df -k` 和 `du -sk` 核对占用，确认具体路径、版本、用途及使用状态。重点查构建展开目录、临时验证副本、退役发行件和部署留下的旧应用。
2. 按「项目操作授权」当次清掉已确认可重建、已被有效版本取代且无设备或工单继续使用的内容。批量清理前在当前工单列明具体路径、预计目录占用和保留的回退件，然后执行。对归属、唯一副本或回退用途有疑问的项目单独问 Richard，其余项继续处理。
3. 保留每个实际参与平台或设备仍在用的发行件、已验收的可用回退版，以及当前待部署候选。保全文档与源码、工作区改动、签名身份、冻结依赖和离线重建物料、工单库与附件、客户原件及验收回执。退役发行件保留版本清单和 SHA-256，并更新原单的恢复入口。
4. 清理后用同卷 `df -k` 记录前后可用空间，核对保留安装件及回退件的摘要或签名，确认原单及附件仍可读。同一任务连续发版时，成品和清单验证后即可清理该轮已用完的构建展开目录。部署验收后再清理失去回退用途的旧副本。

## 当前开工入口


## 构建与验收

### PPT 单实例操作

直接使用目标机上已部署且正在运行的 GenOffice，通过现有 GUI 打开、编辑和验收 PPT。操作前核对应用路径、主进程和窗口，复用当前实例，保留已打开的文档和未保存的修改。不得另起开发版、临时副本或无界面实例，也不得用会另起实例的 `slides render` 或 `--headless-export` 代替 GUI 验收。

### 构建与交付

源码、编译和构建均在需求方电脑的 GitHub 原工作树。Richard 指定工作机时，在该设备部署和验收已构建产物。

本项目的 Ego Lite 调试遵循全局设备约定。访问同一个 M4 工作区时，MBP14 端使用独立的调试 Space，M4 本机和其他设备在 Richard 当前可见的 Space 中新开 Tab 并切到该 Tab。

每阶段交付资料。核对相对链接、静态图、视频和来源摘要，并从目标私库读回提交。验收报告必须区分实际执行、自动化测试、Ego Lite 实测和 Codex 自述。

## 项目操作授权

### Local app destination

Richard chose `~/Applications/GenOffice.app` on MBP14 and MBP16 as the default destination on 2026-12-14. This convention applies to requested GenOffice deployments. Use the project's existing macOS packager and Apple verification and copying tools on MBP14, with the registered Thunderbolt SSH route for delivery of built artifacts and checksum verification on MBP16. Limit installation writes to the app bundle and versioned project staging and rollback files. The separate MCP request for Office and PDF defaults on 2026-12-14 is valid for that operation only. It grants no recurring permission to change system preferences.

### 家庭 M4 素材与管理连接


### 既有工单长期授权与历史记录


## Unity项目配置

请关闭当前 Unity 项目启动时的 Unity／Made with Unity 品牌启动画面。

使用官方编辑器设置：
UnityEditor.PlayerSettings.SplashScreen.show = false;

不要多开实例
