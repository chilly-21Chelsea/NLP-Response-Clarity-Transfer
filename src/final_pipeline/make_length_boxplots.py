from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import seaborn as sns

from final_pipeline.common import PROJECT_ROOT


def main() -> None:
    input_path = PROJECT_ROOT / "data" / "processed" / "qevasion_train.parquet"
    output_path = PROJECT_ROOT / "document_work" / "template_assets" / "qevasion_length_boxplots.png"
    frame = pd.read_parquet(input_path)
    frame["question_length"] = frame["text_a"].fillna("").str.len()
    frame["answer_length"] = frame["text_b"].fillna("").str.len()
    label_order = ["Clear Reply", "Ambivalent", "Clear Non-Reply"]

    sns.set_theme(style="whitegrid", font="Microsoft YaHei", rc={"axes.unicode_minus": False})
    figure, axes = plt.subplots(1, 2, figsize=(11.0, 4.5))
    sns.boxplot(
        data=frame,
        x="label",
        y="question_length",
        order=label_order,
        showfliers=False,
        ax=axes[0],
    )
    axes[0].set_title("不同清晰度标签下的问题长度分布")
    axes[0].set_xlabel("")
    axes[0].set_ylabel("字符数")
    axes[0].tick_params(axis="x", rotation=12)

    sns.boxplot(
        data=frame,
        x="label",
        y="answer_length",
        order=label_order,
        showfliers=False,
        ax=axes[1],
    )
    axes[1].set_title("不同清晰度标签下的回答长度分布")
    axes[1].set_xlabel("")
    axes[1].set_ylabel("字符数")
    axes[1].tick_params(axis="x", rotation=12)
    plt.tight_layout()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    plt.savefig(output_path, dpi=190, bbox_inches="tight")
    plt.close()
    print(output_path)


if __name__ == "__main__":
    main()
