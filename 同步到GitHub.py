# -*- coding: utf-8 -*-
"""用 GitHub REST API 上传/更新文件（github.com:443 被墙时 git push 不通的替代方案）

用法：
    set GH_TOKEN=ghp_xxx
    python 同步到GitHub.py                       # 上传默认清单
    python 同步到GitHub.py README.md x.py        # 上传指定文件（相对仓库根）
"""
import base64
import os
import sys
import urllib.parse

import requests

OWNER = '278156715man'
REPO = '3d-lecai'
BRANCH = 'main'
BASE = os.path.dirname(os.path.abspath(__file__))
TOKEN = os.environ.get('GH_TOKEN', '').strip()

DEFAULT_FILES = [
    'README.md',
    'requirements.txt',
    os.path.join('胆码合尾跨度程序合并', '乐彩3D三合一网页版.py'),
]

API = 'https://api.github.com/repos/%s/%s/contents/%%s' % (OWNER, REPO)


def upload(rel, message):
    path = rel.replace('\\', '/')
    url = API % urllib.parse.quote(path)
    headers = {'Authorization': 'token ' + TOKEN, 'User-Agent': 'lecai-sync'}
    sha = None
    r = requests.get(url, headers=headers, params={'ref': BRANCH}, timeout=30)
    if r.status_code == 200:
        sha = r.json().get('sha')
    elif r.status_code != 404:
        print('  %-40s 读取失败 %s %s' % (path, r.status_code, r.text[:120]))
        return False

    local = os.path.join(BASE, rel)
    if not os.path.exists(local):
        print('  %-40s 本地不存在，跳过' % path)
        return False

    body = {'message': message, 'branch': BRANCH,
            'content': base64.b64encode(open(local, 'rb').read()).decode()}
    if sha:
        body['sha'] = sha
    r2 = requests.put(url, headers=headers, json=body, timeout=90)
    if r2.status_code in (200, 201):
        c = (r2.json().get('commit') or {}).get('sha', '')[:7]
        print('  %-40s OK  %s' % (path, c))
        return True
    print('  %-40s 失败 %s %s' % (path, r2.status_code, r2.text[:160]))
    return False


def main():
    if not TOKEN:
        print('请先设置环境变量 GH_TOKEN（GitHub 访问令牌）')
        return 1
    files = sys.argv[1:] or DEFAULT_FILES
    msg = '同步：' + '、'.join(os.path.basename(f) for f in files)
    ok = 0
    for f in files:
        if upload(f, msg):
            ok += 1
    print('完成 %d/%d' % (ok, len(files)))
    return 0 if ok == len(files) else 1


if __name__ == '__main__':
    sys.exit(main())