# FileForge（文件工坊）— 活总览

> 新开会话先读本文件。**「文档索引」是唯一入口**：先按意图查表，再进对应文档；不要从 docs/ 目录凭文件名猜。
> 本文件只做指针与状态，不承载正文；单条目 ≤5 行，膨胀即搬 docs/ 归档。

## 当前任务

- [OK] 121/121 全量集成完毕（item 20，2026-12-02）：8 PR 全合入 main，316 tests，GitHub 已改名 **MRQC-st/fileforge**，EXE 冒烟通过。
- [WAIT] worktree 残目录清理（afanc/blobfish/mackerel/brant/ling）——删除类操作，**待业主确认后执行**；ling/dist/ 内有 FileForge.exe 产物，清理前先确认已拷出。
- [WAIT] 本机 LibreOffice 未装：格式转换族 LO 通道功能装 LO 后即解锁（装一次即可，无代码改动）。
- [候选] OFD 转换 / DWG 输入：无成熟开源方案，仅在有真实需求时评估。

## 文档索引（我要… → 看这个）

| 我要… | 看这个 |
|---|---|
| 项目定位 / 架构 / 目录树 / 文档分工 | `docs/00-项目总览.md` |
| 进度 / 里程碑 / 遗留看板 | `docs/01-开发进度.md` |
| 逆向来源 / 功能对照 / 诚实边界 | `docs/02-逆向集成档案.md` |
| 最近变更 / DEC 决策锚点 | `docs/99-变更日志.md`（看尾部） |
| 安装 / 使用 / 功能分类概览 | `README.md` |
| 面向用户的版本发布记录 | 根目录 `CHANGELOG.md` |
| wodeabc 逆向原始清单 / 集成总方案 / 各批 spec | `.local/reverse-reference/`（不入 git；源件在 model-reverse/docs/） |

## 关联项目

| 项目 | 关系 | 指针 |
|---|---|---|
| model-reverse | 兄弟项目：逆向方法论与工作区先例；本项目逆向产物的原始出处 | `D:/projects/model-reverse/AGENTS.md` |
| wodeabc（我的ABC软件工具箱 6.66.7） | 逆向对象（仅作外部参考，未复制其代码/资源） | 官网更新记录页 |

## 硬约束

- 免费开源栈；**不搬 wodeabc 代码/资源**（只对照功能行为自研实现）；凭据/身份证件不入库。
- `.local/` 不入 git；`pymupdf==1.24.11` 钉死；新依赖先查 py3.8 轮子。
- 合并门槛：CI py3.8/3.12 双绿 + 本地 pytest 复跑；API TLS 抖动期走 git 本地 merge 通道（DEC-FF-003）。
