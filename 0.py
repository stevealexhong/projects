#!/usr/bin/env python3
"""
以本地为蓝本，完整同步（强制推送）到 GitHub 远程仓库。

用法示例：
    python sync_git.py                          # 当前目录，推送到 origin/main
    python sync_git.py D:\myproject             # 指定项目目录
    python sync_git.py ./proj --branch master   # 指定分支
    python sync_git.py ./proj --url https://github.com/用户/仓库.git
    python sync_git.py ./proj --force-with-lease
    python sync_git.py ./proj -y                # 跳过确认
"""

import argparse
import subprocess
import sys
from pathlib import Path


def run_git(args, cwd, check=True, capture=True):
    """运行 git 命令，返回 CompletedProcess。"""
    cmd = ["git"] + args
    result = subprocess.run(
        cmd,
        cwd=cwd,
        capture_output=capture,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if check and result.returncode != 0:
        err = (result.stderr or "").strip()
        raise RuntimeError(f"命令失败: {' '.join(cmd)}\n{err}")
    return result


def ensure_identity(repo_dir):
    """检查 git 用户信息，未配置时给出提示。"""
    name = run_git(["config", "user.name"], repo_dir, check=False).stdout.strip()
    email = run_git(["config", "user.email"], repo_dir, check=False).stdout.strip()
    if not name or not email:
        print("提示: 未配置 git 用户信息，若提交失败请先执行：", file=sys.stderr)
        print('  git config --global user.name "你的名字"', file=sys.stderr)
        print('  git config --global user.email "你的邮箱"', file=sys.stderr)


def main():
    parser = argparse.ArgumentParser(description="以本地为蓝本强制同步到远程 Git 仓库")
    parser.add_argument("repo", nargs="?", default=".", help="本地项目目录（默认当前目录）")
    parser.add_argument("--remote", default="origin", help="远程名称（默认 origin）")
    parser.add_argument("--branch", default=None, help="目标分支名（默认取当前分支）")
    parser.add_argument("--url", default=None, help="远程地址（未配置远程时使用）")
    parser.add_argument("--message", default="以本地为蓝本同步", help="提交信息")
    parser.add_argument(
        "--force-with-lease",
        action="store_true",
        help="用 --force-with-lease 代替 --force（更谨慎）",
    )
    parser.add_argument("-y", "--yes", action="store_true", help="跳过确认")
    args = parser.parse_args()

    repo_dir = Path(args.repo).resolve()
    if not repo_dir.is_dir():
        print(f"目录不存在: {repo_dir}", file=sys.stderr)
        return 1

    # 1. 确保是 git 仓库
    if not (repo_dir / ".git").exists():
        print(f"[1/5] 初始化 git 仓库: {repo_dir}")
        run_git(["init"], repo_dir)
    else:
        print(f"[1/5] 已是 git 仓库: {repo_dir}")

    # 2. 确保远程存在
    remotes = run_git(["remote"], repo_dir).stdout.split()
    if args.remote not in remotes:
        if not args.url:
            print(
                f"远程 '{args.remote}' 未配置，请通过 --url 提供仓库地址。",
                file=sys.stderr,
            )
            return 1
        print(f"[2/5] 添加远程 {args.remote} -> {args.url}")
        run_git(["remote", "add", args.remote, args.url], repo_dir)
    else:
        print(f"[2/5] 远程 '{args.remote}' 已配置")

    # 3. 暂存并提交所有改动
    print("[3/5] 暂存所有改动...")
    run_git(["add", "-A"], repo_dir)
    status = run_git(["status", "--porcelain"], repo_dir).stdout.strip()
    if status:
        ensure_identity(repo_dir)
        print("       提交改动...")
        run_git(["commit", "-m", args.message], repo_dir)
    else:
        print("       没有需要提交的改动")

    # 4. 确定分支名
    if args.branch:
        branch = args.branch
    else:
        branch = run_git(["branch", "--show-current"], repo_dir).stdout.strip()
        if not branch:
            # 首次 init 且无提交时，分支可能为空
            branch = "main"
            run_git(["symbolic-ref", "HEAD", f"refs/heads/{branch}"], repo_dir)

    print(f"[4/5] 目标分支: {branch}")

    # 5. 确认并推送
    push_flag = "--force-with-lease" if args.force_with_lease else "--force"
    if not args.yes:
        print(f"\n即将执行: git push {args.remote} {branch} {push_flag}")
        print("远程提交历史和独有文件将被覆盖/删除，此操作不可撤销。")
        answer = input("确认继续? [y/N] ").strip().lower()
        if answer not in ("y", "yes"):
            print("已取消。")
            return 0

    print("[5/5] 推送中...")
    run_git(["push", args.remote, branch, push_flag], repo_dir, capture=False)
    print("完成。")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except RuntimeError as e:
        print(f"\n错误: {e}", file=sys.stderr)
        sys.exit(1)
    except KeyboardInterrupt:
        print("\n已中断。", file=sys.stderr)
        sys.exit(130)
