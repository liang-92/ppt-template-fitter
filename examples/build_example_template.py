"""Build the example template + figure used by the examples and the selftest.

示例，不是真实模板：用 python-pptx 自带模板做底，改两个版式名字（"封面"、
"正文页"）来验证"按名字+占位符类型匹配，索引只作兜底"这条规则。

    python examples/build_example_template.py --out-dir /tmp/ppt-template-fitter-examples

The default output is a fresh directory under the system temp directory, never
the package root: the package may only contain UTF-8 text files.
"""

import argparse
import os
import tempfile

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from pptx import Presentation
from pptx.util import Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))


def build_figure(path):
    rng = np.random.default_rng(9)
    figure, axes = plt.subplots(1, 2, figsize=(8, 3.2))
    x = np.linspace(0, 8, 80)
    axes[0].plot(x, np.sin(x), label="batch A")
    axes[0].plot(x, np.cos(x) * 0.6, label="batch B")
    axes[0].set_xlabel("time (h)")
    axes[0].set_ylabel("signal")
    axes[0].legend(frameon=False, fontsize=8)
    axes[1].bar(np.arange(5), rng.normal(1.0, 0.2, 5))
    axes[1].set_xlabel("group")
    axes[1].set_ylabel("fold change")
    figure.tight_layout()
    figure.savefig(path, dpi=200)
    plt.close(figure)
    return path


def build_template(path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    for layout in prs.slide_layouts:
        if layout.name == "Title Slide":
            layout.name = "封面"
        elif layout.name == "Title and Content":
            layout.name = "正文页"
    # theme fonts are read from theme1.xml; leave the default Calibri/Latin pair
    prs.save(path)
    return path


def build_examples(out_dir):
    os.makedirs(out_dir, exist_ok=True)
    template = build_template(os.path.join(out_dir, "template_example.pptx"))
    figure = build_figure(os.path.join(out_dir, "figure_example.png"))
    return template, figure


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="build the example template and figure outside the package")
    parser.add_argument("--out-dir", default=None,
                        help="output directory; default is a fresh directory under the system temp directory")
    args = parser.parse_args()
    target = args.out_dir or tempfile.mkdtemp(prefix="ppt-template-fitter-examples-")
    template, figure = build_examples(target)
    print(template)
    print(figure)