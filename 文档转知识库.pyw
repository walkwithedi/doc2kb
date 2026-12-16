# -*- coding: utf-8 -*-
"""Windows double-click entry of doc2kb: starts the browser interface (doc2kb_web.py) without a console.

Keep it in the doc2kb folder; put a shortcut on the desktop instead of a copy.
"""
import os
import sys

HERE = os.path.dirname(os.path.realpath(__file__))
sys.path.insert(0, HERE)
try:
    import doc2kb_web
except ImportError as e:
    import ctypes
    ctypes.windll.user32.MessageBoxW(
        None, '%s not found (%s). Keep 文档转知识库.pyw in the doc2kb folder and put a shortcut elsewhere.\n'
        '找不到 %s。请把「文档转知识库.pyw」留在 doc2kb 目录里，用快捷方式放到别处，不要单独复制。'
        % (os.path.join(HERE, 'doc2kb_web.py'), e, os.path.join(HERE, 'doc2kb_web.py')), 'doc2kb', 0x10)
    raise SystemExit(1)

sys.exit(doc2kb_web.main([]))
