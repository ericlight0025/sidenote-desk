"""重新產生範例假文件：python -m samples.make_samples"""
import os

from samples.fakedocs import write_samples

if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    for p in write_samples(os.path.join(here, "files")):
        print(p)
