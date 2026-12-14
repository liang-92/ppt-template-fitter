"""Build the example template + figure used by the examples and the selftest.

示例，不是真实模板：用 python-pptx 自带模板做底，改两个版式名字（"封面"、
"正文页"）来验证"按名字+占位符类型匹配，索引只作兜底"这条规则。

    python examples/build_example_template.py
"""

import os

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


if __name__ == "__main__":
    template = build_template(os.path.join(HERE, "template_example.pptx"))
    figure = build_figure(os.path.join(HERE, "figure_example.png"))
    print(template)
    print(figure)