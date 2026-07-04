import sys, os
sys.path.insert(0, r'C:\Users\17839\.cache\codex-runtimes\codex-primary-runtime\dependencies\python')
from docx import Document

# Use the actual path
path = r'E:\wps\1168072350\WPS云盘\课程设计'
# List files
print('Looking for .doc files...')
for f in os.listdir(path):
    print(repr(f))
