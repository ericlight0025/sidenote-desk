import hashlib
import os
import shutil
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from doc_annotator.service import AnnotationService  # noqa: E402
from doc_annotator.store import AnnotationStore  # noqa: E402


def sha256_file(path):
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def write_bytes(path, data):
    with open(path, "wb") as fh:
        fh.write(data)


class TempDirCase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="sidenotes-test-")
        self.docs = os.path.join(self.tmp, "docs")
        self.data = os.path.join(self.tmp, "data")
        os.makedirs(self.docs)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def path(self, name):
        return os.path.join(self.docs, name)

    def new_service(self):
        """模擬關閉後重新開啟程式：每次都建立新的 store 並從磁碟讀取。"""
        store = AnnotationStore(self.data)
        store.load()
        return AnnotationService(store)
