#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU 报告脚本执行器

安全执行 LLM 生成的 Python 脚本，生成 .docx 文件。

用法:
    python scripts/run_report.py /path/to/generated_script.py [output_dir]

功能:
    - 接收脚本路径作为参数
    - 安全执行（subprocess + 超时保护 60s）
    - 捕获 stdout/stderr
    - 返回执行结果
    - UTF-8 编码处理
"""

import subprocess
import sys
import os
import json
from pathlib import Path


def document_state(directory):
    state = {}
    for file in Path(directory).glob('*.docx'):
        try:
            info = file.stat()
        except FileNotFoundError:
            continue
        if file.is_file():
            state[str(file)] = (info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns)
    return state


def run_script(script_path: str, output_dir: str = None, timeout: int = 60) -> dict:
    """安全执行 Python 脚本。

    Args:
        script_path: 脚本文件路径
        output_dir: 输出目录（可选，脚本将在此目录下执行）
        timeout: 超时时间（秒），默认 60

    Returns:
        dict: {
            'success': bool,
            'returncode': int,
            'stdout': str,
            'stderr': str,
            'output_files': list[str],  # 生成的 .docx 文件路径
        }
    """
    # 验证脚本路径
    if not os.path.isfile(script_path):
        return {
            'success': False,
            'returncode': -1,
            'stdout': '',
            'stderr': f'脚本文件不存在: {script_path}',
            'output_files': [],
        }

    # 确定工作目录
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
        work_dir = output_dir
    else:
        work_dir = os.path.dirname(os.path.abspath(script_path))

    try:
        existing_docs = document_state(work_dir)
        # 使用 subprocess 执行脚本
        result = subprocess.run(
            [sys.executable, os.path.abspath(script_path)],
            capture_output=True,
            timeout=timeout,
            cwd=work_dir,
            encoding='utf-8',
            errors='replace',  # 遇到编码错误时替换而非崩溃
            env={
                **os.environ,
                'PYTHONIOENCODING': 'utf-8',
                'CSU_REPORT_ROOT': str(Path(__file__).resolve().parents[3]),
            },
        )

        current_docs = document_state(work_dir)
        new_docs = sorted(file for file, info in current_docs.items() if existing_docs.get(file) != info)

        return {
            'success': result.returncode == 0,
            'returncode': result.returncode,
            'stdout': result.stdout,
            'stderr': result.stderr,
            'output_files': new_docs,
        }

    except subprocess.TimeoutExpired:
        return {
            'success': False,
            'returncode': -2,
            'stdout': '',
            'stderr': f'脚本执行超时（{timeout}秒）',
            'output_files': [],
        }
    except Exception as e:
        return {
            'success': False,
            'returncode': -3,
            'stdout': '',
            'stderr': f'执行出错: {str(e)}',
            'output_files': [],
        }


def main():
    """命令行入口。"""
    if len(sys.argv) < 2:
        print('用法: python scripts/run_report.py <script_path> [output_dir]')
        print()
        print('参数:')
        print('  script_path  要执行的 Python 脚本路径')
        print('  output_dir   输出目录（可选，默认为脚本所在目录）')
        sys.exit(1)

    script_path = sys.argv[1]
    output_dir = sys.argv[2] if len(sys.argv) > 2 else None

    result = run_script(script_path, output_dir)

    # 输出结果
    if result['stdout']:
        print(result['stdout'])

    if result['success']:
        print(f'执行成功')
        if result['output_files']:
            print(f'生成文件:')
            for f in result['output_files']:
                print(f'  {f}')
    else:
        print(f'执行失败 (返回码: {result["returncode"]})')
        if result['stderr']:
            print(f'错误信息:')
            print(result['stderr'])

    # 以 JSON 格式输出结果到 stdout（方便 LLM 解析）
    print('\n--- RESULT ---')
    print(json.dumps(result, ensure_ascii=False, indent=2))

    sys.exit(0 if result['success'] else 1)


if __name__ == '__main__':
    main()
