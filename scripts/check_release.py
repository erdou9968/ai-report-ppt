# -*- coding: utf-8 -*-
"""发布前自检脚本：扫描仓库中的二进制 PPT、敏感信息与超大文件。

用法：python scripts/check_release.py [仓库根目录，默认当前目录]
退出码：0 表示全部通过；1 表示发现阻断项。
"""
import os
import sys

FORBIDDEN_EXTS = {'.pptx', '.ppt'}
TEXT_EXTS = {'.md', '.py', '.ps1', '.txt', '.json', '.yml', '.yaml', '.toml', '.ini', '.csv'}
MAX_FILE_BYTES = 5 * 1024 * 1024  # 5 MB

SENSITIVE_KEYWORDS = [
    '刘梓烨',
    '刘二豆',
    '硕士264',
    '水利与智能工程学院',
    '贺兰山东麓',
    r'D:\刘梓烨',
    r'C:\Users\Lenovo',
    '@qq.com',
    '郑炜超',
    '郑老师',
    '王朝元',
    '张天柱',
    '贺冬仙',
    '宋卫堂',
    '赵淑梅',
    '马浚诚',
    '卢海凤',
    '司哺春',
    '蒋伟忠',
    '彭老师',
    '余怡颖',
    '淘宝-想搞设计',
]


def check_repo(root_dir):
    root_dir = os.path.abspath(root_dir)
    self_path = os.path.abspath(__file__)
    errors = []
    warnings = []
    file_count = 0
    total_bytes = 0

    for cur, dirs, files in os.walk(root_dir):
        dirs[:] = [d for d in dirs if d not in {'.git', '__pycache__', '.venv'}]
        for fn in files:
            full = os.path.join(cur, fn)
            rel = os.path.relpath(full, root_dir)
            ext = os.path.splitext(fn)[1].lower()
            size = os.path.getsize(full)
            file_count += 1
            total_bytes += size

            # 1. Check forbidden PPT files
            if ext in FORBIDDEN_EXTS:
                errors.append(f'[FORBIDDEN PPT] {rel}')

            # 2. Check oversized files
            if size > MAX_FILE_BYTES:
                warnings.append(f'[LARGE FILE > 5MB] {rel} ({size / (1024*1024):.2f} MB)')

            # 3. Check sensitive keywords in text files (skip self)
            if ext in TEXT_EXTS and os.path.abspath(full) != self_path:
                try:
                    with open(full, 'r', encoding='utf-8', errors='ignore') as f:
                        content = f.read()
                except Exception as e:
                    warnings.append(f'[READ ERROR] {rel}: {e}')
                    continue
                hits = [kw for kw in SENSITIVE_KEYWORDS if kw in content]
                if hits:
                    errors.append(f'[SENSITIVE HIT] {rel} -> {", ".join(hits)}')

    print(f'Scanned {file_count} files ({total_bytes / (1024*1024):.2f} MB) in {root_dir}')
    if warnings:
        print('\nWarnings:')
        for w in warnings:
            print(' ', w)
    if errors:
        print('\nERRORS FOUND:')
        for e in errors:
            print(' ', e)
        return 1

    print('CHECK PASSED: 0 errors, 0 forbidden PPT files, 0 sensitive keyword hits.')
    return 0


if __name__ == '__main__':
    target = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    sys.exit(check_repo(target))
