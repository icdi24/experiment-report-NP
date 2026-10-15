# -*- coding: utf-8 -*-
"""
runner.py — 编译并运行源码，把真实输出写成 UTF-8 文本。
支持 java / python / c / cpp / go。输出的编码统一转成 UTF-8，免得后面渲染出乱码。

用法：
  python runner.py --lang java   --src Cone.java          --out cone_out.txt
  python runner.py --lang java   --src Main.java --main Main --jvm-args "-Xmx1g" --out o.txt
  python runner.py --lang python --src a.py               --out o.txt
  python runner.py --lang cpp    --src a.cpp              --out o.txt
  python runner.py ... --stdin input.txt       # 需要从键盘读数据时
"""
import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile

TIMEOUT = 300


def decode(b: bytes) -> str:
    for enc in ("utf-8", "gbk", "cp936"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            continue
    return b.decode("utf-8", "replace")


def find_jdk(explicit=None):
    """返回 (javac, java) 路径。"""
    if explicit:
        return (os.path.join(explicit, "bin", "javac.exe") if os.name == "nt" else os.path.join(explicit, "bin", "javac"),
                os.path.join(explicit, "bin", "java.exe") if os.name == "nt" else os.path.join(explicit, "bin", "java"))
    jh = os.environ.get("JAVA_HOME")
    if jh:
        ext = ".exe" if os.name == "nt" else ""
        c, j = os.path.join(jh, "bin", "javac" + ext), os.path.join(jh, "bin", "java" + ext)
        if os.path.exists(c):
            return c, j
    # 兜底：PATH
    return "javac", "java"


def _run(cmd, cwd, stdin_data=None, timeout=TIMEOUT):
    p = subprocess.run(cmd, cwd=cwd, input=stdin_data,
                       stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=timeout)
    return p.returncode, decode(p.stdout)


def run_java(src, workdir, main, jvm_args, stdin_data, jdk=None, timeout=TIMEOUT):
    javac, java = find_jdk(jdk)
    os.makedirs(workdir, exist_ok=True)
    src_dir = os.path.dirname(os.path.abspath(src))
    # 递归复制源码树下所有 .java，保持相对目录结构（支持 package 布局）
    for root, _dirs, files in os.walk(src_dir):
        for fn in files:
            if fn.endswith(".java"):
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, src_dir)
                dst = os.path.join(workdir, rel)
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                shutil.copy2(full, dst)
    js = []
    for root, _dirs, files in os.walk(workdir):
        for fn in files:
            if fn.endswith(".java"):
                js.append(os.path.relpath(os.path.join(root, fn), workdir))
    # -d . 让带 package 的类输出到正确的目录树
    rc, out = _run([javac, "-encoding", "UTF-8", "-d", "."] + js, workdir, timeout=timeout)
    if rc != 0:
        return rc, "【编译失败】\n" + out
    cls = main or os.path.splitext(os.path.basename(src))[0]
    args = [java, "-Dfile.encoding=UTF-8", "-Dstdout.encoding=UTF-8", "-Dstderr.encoding=UTF-8"]
    if jvm_args:
        args += jvm_args.split()
    args += ["-cp", ".", cls]
    return _run(args, workdir, stdin_data, timeout)


def run_c_cpp(src, workdir, lang, stdin_data):
    os.makedirs(workdir, exist_ok=True)
    exe = os.path.join(workdir, "a.out.exe" if os.name == "nt" else "a.out")
    cc = "g++" if lang == "cpp" else "gcc"
    rc, out = _run([cc, os.path.abspath(src), "-o", exe], workdir)
    if rc != 0:
        return rc, "【编译失败】\n" + out
    return _run([exe], workdir, stdin_data)


def run_go(src, workdir, stdin_data):
    return _run(["go", "run", os.path.abspath(src)], os.path.dirname(os.path.abspath(src)) or ".", stdin_data)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lang", required=True, choices=["java", "python", "c", "cpp", "go"])
    ap.add_argument("--src", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--workdir", default=None)
    ap.add_argument("--main", default=None, help="java 主类名")
    ap.add_argument("--jvm-args", default="")
    ap.add_argument("--jdk", default=None, help="JDK 根目录（含 bin/）")
    ap.add_argument("--stdin", default=None)
    ap.add_argument("--timeout", type=int, default=TIMEOUT, help="编译/运行超时秒数")
    a = ap.parse_args()

    workdir = a.workdir or tempfile.mkdtemp(prefix="exprun_")
    stdin_data = None
    if a.stdin:
        stdin_data = open(a.stdin, "rb").read()

    if a.lang == "java":
        rc, out = run_java(a.src, workdir, a.main, a.jvm_args, stdin_data, a.jdk, timeout=a.timeout)
    elif a.lang == "python":
        rc, out = _run([sys.executable, os.path.abspath(a.src)], os.path.dirname(os.path.abspath(a.src)) or ".", stdin_data, timeout=a.timeout)
    elif a.lang in ("c", "cpp"):
        rc, out = run_c_cpp(a.src, workdir, a.lang, stdin_data)
    else:
        rc, out = run_go(a.src, workdir, stdin_data)

    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(out)
    print(f"exit={rc} -> {a.out}")
    if rc != 0:
        print("!! 运行/编译未成功，请检查 " + a.out)
        sys.exit(rc if rc > 0 else 1)


if __name__ == "__main__":
    main()
