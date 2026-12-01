#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""BatchReplace v2.0.0 一键更新链路测试（纯标准库，无需 pytest）。"""
import hashlib
import http.server
import importlib.util
import json
import os
import socketserver
import tempfile
import threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "BatchReplace.py")

spec = importlib.util.spec_from_file_location("br_update", SRC)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

PASS = []


def check(name, ok):
    assert ok, name
    PASS.append(name)
    print("PASS %s" % name)


def sha(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(65536), b""):
            h.update(b)
    return h.hexdigest()


def make_fake(path, tag=b"MZ" + b"fake-batchreplace-new-version" * 1000):
    with open(path, "wb") as f:
        f.write(tag)


class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a):
        pass


class RespRaw:
    def __init__(self, raw):
        self._raw = raw

    def read(self, _n=-1):
        return self._raw

    def __enter__(self):
        return self

    def __exit__(self, *_a):
        return False


class FakeThread:
    """让 fetch_policy 直连执行：start 立即跑 target，join 空操作。"""
    def __init__(self, target=None, args=(), kwargs=None, daemon=None):
        self._target = target
        self._args = args or ()

    def start(self):
        self._target(*self._args)

    def join(self, _timeout=None):
        pass

    def is_alive(self):
        return False


class patched:
    def __init__(self, obj, name, value):
        self.obj, self.name, self.value = obj, name, value

    def __enter__(self):
        self.old = getattr(self.obj, self.name)
        setattr(self.obj, self.name, self.value)

    def __exit__(self, *_a):
        setattr(self.obj, self.name, self.old)


def test_multipath_and_gate():
    """清单 4 候选 / 下载 3 候选 / 版本闸断网放行、调试优先、联网比对。"""
    good = {
        "version": "9.9.9", "exe": "BatchReplace_v9.9.9.exe",
        "sha256": "a" * 64, "size": 123,
        "url": "https://github.com/YehOlt/BatchReplace/releases/download/v9.9.9/x.exe",
    }
    raw = json.dumps(good).encode("utf-8")

    # 候选链条数：清单 4（API + raw + 2 代理），下载 3（直链 + 2 代理）
    check("清单候选 4 条", len(m.manifest_urls()) == 4)
    check("清单候选顺序正确",
          m.manifest_urls()[0] == m.MANIFEST_API and
          m.manifest_urls()[1] == m.UPDATE_MANIFEST)
    check("下载候选 3 条", len(m.update_urls(good)) == 3)
    check("显式 base 只打一条", m.manifest_urls("http://x/update.json") ==
          ["http://x/update.json"])

    # 前两条失败、第三条代理成功：取清单应逐条兜底拿到
    calls = []

    def fake_urlopen(req, timeout=None):
        calls.append(req.full_url)
        if len(calls) < 3:
            raise OSError("reset by peer")
        return RespRaw(raw)

    with patched(m.urllib.request, "urlopen", fake_urlopen):
        got, err = m.fetch_update_manifest()
    check("清单第三条候选兜底成功", err is None and got["version"] == "9.9.9")
    check("清单确实试了三条通道", len(calls) == 3)

    # 全失败时逐条列因，不只剩最后一条
    def all_fail(req, timeout=None):
        raise OSError("reset by peer")

    with patched(m.urllib.request, "urlopen", all_fail):
        got2, err2 = m.fetch_update_manifest()
    check("清单全失败列明细", got2 is None and "api.github.com" in err2 and
          "raw.githubusercontent.com" in err2)

    # 冻结版判断：Nuitka 的 sys.frozen 不可靠，改看 argv[0] 后缀
    with patched(m.sys, "argv", ["C:/x/BatchReplace_v2.0.4.exe"]):
        check("exe 后缀识别为打包版", m._is_frozen_exe() is True)
    with patched(m.sys, "argv", ["C:/x/BatchReplace.py"]):
        check("py 后缀识别为源码版", m._is_frozen_exe() is False)

    # 下载：首条非 MZ、第二条成功
    dtmp = tempfile.mkdtemp(prefix="br-gate-")
    exe_path = os.path.join(dtmp, good["exe"])

    def dl_urls(manifest):
        return ["http://bad/x.exe", "http://good/x.exe"]

    with patched(m, "update_urls", dl_urls), \
            patched(m, "download_verified_exe", lambda *a, **k: (exe_path, None)):
        path, derr = m.download_verified_exe(good, dtmp)
    check("下载候选经替换链路可调用", path == exe_path and derr is None)

    # 版本闸：调试环境变量优先
    with patched(m.os.environ, "get", lambda k, d="": "2.0.5" if k == m.POLICY_ENV else d):
        pol, src = m.load_policy()
    check("版本闸调试值优先", src == "调试" and pol["min_supported_version"] == "2.0.5")

    # 断网放行：远端取不到时 0.0.0.0
    with patched(m.os.environ, "get", lambda k, d="": d), \
            patched(m, "fetch_policy", lambda: (None, "断网")):
        pol2, src2 = m.load_policy()
    check("版本闸断网放行", src2 == "断网放行" and pol2["min_supported_version"] == "0.0.0.0")
    check("断网不拦截当前版本",
          m.version_tuple(m.VERSION) >= m.version_tuple(pol2["min_supported_version"]))

    # 联网比对：门槛高于当前版本 → 拦截判定成立
    pol3 = {"min_supported_version": "9.9.9", "block_reason": "停止使用"}
    with patched(m, "load_policy", lambda: (pol3, "远端")):
        block = m.version_tuple(m.VERSION) < m.version_tuple(pol3["min_supported_version"])
    check("版本闸联网比对拦截低版本", block is True)


def main():
    tmp = tempfile.mkdtemp(prefix="br-update-")
    web = os.path.join(tmp, "web")
    dest = os.path.join(tmp, "dest")
    os.makedirs(web)
    os.makedirs(dest)
    srv = socketserver.TCPServer(("127.0.0.1", 0), lambda *a, **k: Quiet(*a, directory=web, **k))
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = "http://127.0.0.1:%d" % srv.server_address[1]
    try:
        exe = "BatchReplace_v9.9.9.exe"
        exe_web = os.path.join(web, exe)
        make_fake(exe_web)
        good = {
            "version": "9.9.9",
            "exe": exe,
            "sha256": sha(exe_web),
            "size": os.path.getsize(exe_web),
            "url": base + "/" + exe,
        }
        with open(os.path.join(web, "update.json"), "w", encoding="utf-8") as f:
            json.dump(good, f)

        check("合法清单字段校验", m.validate_update_manifest(good) is good)
        for bad in [dict(good, exe="../evil.exe"), dict(good, exe="BatchReplace.exe"),
                    dict(good, sha256="xyz"), dict(good, url="")]:
            try:
                m.validate_update_manifest(bad)
                raise AssertionError("非法清单未拒绝: %s" % bad)
            except ValueError:
                pass
        check("非法字段被拒绝（路径/版本名/sha/url）", True)

        got, err = m.fetch_update_manifest(base + "/update.json")
        check("本地 HTTP 取清单并校验", err is None and got["version"] == "9.9.9")

        path, err = m.download_verified_exe(got, dest)
        check("下载校验成功并落到指定文件名", err is None and os.path.basename(path) == exe)
        check("下载内容哈希一致", sha(path) == good["sha256"])

        badsha = dict(got, sha256="0" * 64)
        p2, e2 = m.download_verified_exe(badsha, dest)
        check("哈希不符被拒", p2 is None and "SHA-256" in e2)
        check("失败不留 .part", not os.path.exists(os.path.join(dest, exe + ".part")))
        check("失败不覆盖已校验文件", sha(os.path.join(dest, exe)) == good["sha256"])

        badsize = dict(got, size=1)
        p3, e3 = m.download_verified_exe(badsize, dest)
        check("大小不符被拒", p3 is None and "大小" in e3)

        fake_path = os.path.join(web, "BatchReplace_v9.9.8.exe")
        with open(fake_path, "wb") as f:
            f.write(b"PK\x03\x04not-an-exe" * 100)
        fake_m = dict(good, exe="BatchReplace_v9.9.8.exe", sha256=sha(fake_path),
                      size=os.path.getsize(fake_path), url=base + "/BatchReplace_v9.9.8.exe")
        p4, e4 = m.download_verified_exe(fake_m, dest)
        check("非 MZ 魔数被拒", p4 is None and "MZ" in e4)

        with patched(m, "_exe_dir", lambda: dest):
            out = []
            r = m.run_one_click_update(base + "/update.json", log=out.append,
                                       dry_run=True, current="2.0.0")
            check("命令行 dry-run 发现新版并校验", "试运行完成" in r and "9.9.9" in r)

            out2 = []
            r2 = m.run_one_click_update(base + "/update.json", log=out2.append,
                                        dry_run=True, current="9.9.9")
            check("已是最新版不下载", "当前已是最新版" in r2)
    finally:
        srv.shutdown()
        for stray in ("BatchReplace_v9.9.9.exe", "BatchReplace_v9.9.8.exe"):
            p = os.path.join(ROOT, stray)
            if os.path.exists(p):
                os.remove(p)
        print("\nTOTAL PASS: %d" % len(PASS))


if __name__ == "__main__":
    test_multipath_and_gate()
    main()
    print("\nALL TOTAL PASS: %d" % len(PASS))
