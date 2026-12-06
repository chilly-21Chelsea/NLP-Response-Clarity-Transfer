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

    raw_train = pd.read_csv(
        PROJECT_ROOT / "data" / "qevasion" / "train_clean.csv",
        encoding="utf-8-sig",
    )
    raw_test = pd.read_csv(
        PROJECT_ROOT / "data" / "qevasion" / "test_clean.csv",
        encoding="utf-8-sig",
    )
    overview_path = (
        PROJECT_ROOT / "document_work" / "template_assets" / "qevasion_eda_overview.png"
    )
    figure, axes = plt.subplots(1, 3, figsize=(14.0, 4.3))

    split_counts = pd.Series({"train": len(raw_train), "test": len(raw_test)})
    split_counts.plot(kind="bar", ax=axes[0], color=["#4C78A8", "#F58518"])
    axes[0].set_title("样本数")
    axes[0].set_xlabel("")
    axes[0].set_ylabel("count")
    axes[0].tick_params(axis="x", rotation=0)

    missing_fields = ["question", "interview_answer", "clarity_label"]
    train_missing = [raw_train[column].isna().mean() * 100 for column in missing_fields]
    test_missing = [raw_test[column].isna().mean() * 100 for column in missing_fields]
    positions = range(len(missing_fields))
    axes[1].bar([x - 0.18 for x in positions], train_missing, width=0.36, label="train")
    axes[1].bar([x + 0.18 for x in positions], test_missing, width=0.36, label="test")
    axes[1].set_xticks(list(positions), missing_fields, rotation=15)
    axes[1].set_ylim(0, 105)
    axes[1].set_title("关键字段缺失比例")
    axes[1].set_ylabel("%")
    axes[1].legend()

    president_counts = raw_train["president"].fillna("").value_counts()
    president_counts.plot(kind="bar", ax=axes[2], color="#54A24B")
    axes[2].set_title("训练集 president 样本量")
    axes[2].set_xlabel("")
    axes[2].set_ylabel("count")
    axes[2].tick_params(axis="x", rotation=18)

    plt.tight_layout()
    overview_path.parent.mkdir(parents=True, exist_ok=True)
    plt.savefig(overview_path, dpi=190, bbox_inches="tight")
    plt.close()
    print(output_path)
    print(overview_path)


if __name__ == "__main__":
    main()
