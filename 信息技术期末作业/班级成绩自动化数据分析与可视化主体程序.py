import os
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

# 解决图表中文乱码
plt.rcParams["font.family"] = ["SimHei", "WenQuanYi Micro Hei", "Heiti TC"]
plt.rcParams["axes.unicode_minus"] = False

# ===================== 配置区：修改这里可更换你的成绩文件路径 =====================
input_excel_path = "score_input.xlsx"  # 待读取的原始成绩表格
score_column_name = "考试分数"         # Excel里存储分数的列名，和你表格保持一致

# ===================== 1. 读取外部Excel / 无文件则生成模拟50人数据 =====================
if os.path.exists(input_excel_path):
    # 读取外部表格数据
    df_score = pd.read_excel(input_excel_path)
    print(f"成功读取外部文件：{input_excel_path}")
    student_count = len(df_score)
    # 校验分数列是否存在
    if score_column_name not in df_score.columns:
        raise Exception(f"表格中未找到【{score_column_name}】列，请修改代码里score_column_name匹配你的表格")
    # 过滤0-100合法分数
    df_score = df_score[(df_score[score_column_name] >= 0) & (df_score[score_column_name] <= 100)].copy()
    print(f"有效成绩人数：{len(df_score)}，剔除超出0-100非法分数后剩余{len(df_score)}人")
else:
    # 文件不存在
    print(f"未找到输入文件 {input_excel_path}")

# 添加排名列
df_score["分数排名"] = df_score[score_column_name].rank(method="min", ascending=False).astype(int)
score_data = df_score[score_column_name]

# ===================== 2. 批量计算全部数据分析指标 =====================
avg_score = score_data.mean()
max_score = score_data.max()
min_score = score_data.min()
median_score = score_data.median()
total_score = score_data.sum()
std_score = score_data.std()
var_score = score_data.var()

# 分段人数统计
fail_num = len(score_data[(score_data >= 0) & (score_data < 60)])
pass_num = len(score_data[(score_data >= 60) & (score_data < 80)])
good_num = len(score_data[(score_data >= 80) & (score_data < 90)])
excellent_num = len(score_data[(score_data >= 90) & (score_data <= 100)])

# 占比
fail_rate = fail_num / len(score_data)
pass_total_rate = (pass_num + good_num + excellent_num) / len(score_data)
excellent_rate = excellent_num / len(score_data)

# ===================== 3. 构造分析汇总表，用于导出Excel =====================
df_total_analysis = pd.DataFrame([
    ["有效学生总人数", len(score_data)],
    ["班级总分", total_score],
    ["平均分", round(avg_score, 2)],
    ["最高分", max_score],
    ["最低分", min_score],
    ["分数中位数", median_score],
    ["方差", round(var_score, 2)],
    ["标准差", round(std_score, 2)],
    ["整体及格率", f"{pass_total_rate:.2%}"]
], columns=["统计指标", "结果数值"])

df_frequency = pd.DataFrame([
    ["不及格(0-59)", fail_num, f"{fail_rate:.2%}"],
    ["及格(60-79)", pass_num, ""],
    ["良好(80-89)", good_num, ""],
    ["优秀(90-100)", excellent_num, f"{excellent_rate:.2%}"]
], columns=["分数区间", "人数", "区间占比"])

# ===================== 4. 导出全部分析结果到Excel（多工作表） =====================
output_excel = "班级成绩完整分析报告.xlsx"
with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
    df_score.to_excel(writer, sheet_name="学生成绩明细(含排名)", index=False)
    df_total_analysis.to_excel(writer, sheet_name="综合统计指标", index=False)
    df_frequency.to_excel(writer, sheet_name="分数分段频率统计", index=False)
print(f"\n✅ 分析报告已导出：{output_excel}")

# ===================== 5. 控制台打印文字版分析报告 =====================
print("\n" + "=" * 65)
print("                班级考试成绩数据分析报告")
print("=" * 65)
print(f"全部学生分数明细：\n{df_score.to_string(index=False)}")
print("-" * 65)
print(f"有效总人数：{len(score_data)}")
print(f"班级总分：{total_score}")
print(f"平均分：{avg_score:.2f}")
print(f"最高分：{max_score}")
print(f"最低分：{min_score}")
print(f"分数中位数：{median_score}")
print(f"分数标准差：{std_score:.2f}")
print(f"分数方差：{var_score:.2f}")
print("-" * 65)
print("分数分段频率统计：")
print(f"不及格(0-59)：{fail_num}人，占比{fail_rate:.2%}")
print(f"及格(60-79)：{pass_num}人")
print(f"良好(80-89)：{good_num}人")
print(f"优秀(90-100)：{excellent_num}人，占比{excellent_rate:.2%}")
print(f"整体及格率：{pass_total_rate:.2%}")
print("=" * 65)

# ===================== 6. 绘制可视化图表：频率直方图+分段柱状图 =====================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(16, 6))

# 左图：分数频率分布直方图
ax1.hist(score_data, bins=12, color="#4287f5", edgecolor="black", alpha=0.8)
ax1.axvline(avg_score, color="red", linestyle="--", linewidth=2, label=f"平均分:{avg_score:.2f}")
ax1.set_title("班级考试分数频率分布直方图", fontsize=14)
ax1.set_xlabel("考试分数", fontsize=12)
ax1.set_ylabel("对应人数（频率）", fontsize=12)
ax1.legend()
ax1.grid(alpha=0.3)

# 右图：成绩分段柱状图
stage_names = ["不及格0-59", "及格60-79", "良好80-89", "优秀90-100"]
stage_counts = [fail_num, pass_num, good_num, excellent_num]
bar_colors = ["#f54242", "#f5b042", "#42d4f5", "#42f577"]
ax2.bar(stage_names, stage_counts, color=bar_colors, edgecolor="black")
for index, value in enumerate(stage_counts):
    ax2.text(index, value + 0.3, str(value), ha="center", fontsize=11)
ax2.set_title("成绩分段人数统计柱状图", fontsize=14)
ax2.set_xlabel("成绩等级分段", fontsize=12)
ax2.set_ylabel("学生人数", fontsize=12)
ax2.grid(axis="y", alpha=0.3)

plt.tight_layout()
plt.savefig("班级成绩可视化图表.png", dpi=300, bbox_inches="tight")
plt.show()

print("\n✅ 可视化图表已保存：班级成绩可视化图表.png")
print("程序全部执行完成！")
