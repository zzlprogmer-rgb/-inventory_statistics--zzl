import streamlit as st
import pandas as pd
import numpy as np

st.set_page_config(page_title="产品库存盘点工具（金重区间匹配）", layout="wide")
st.title("📦 产品库存盘点工具（支持金重区间匹配）")
st.markdown("""
上传两个 Excel 文件：
1. **库存明细表**：必须包含以下列：
   - `饰品分类`（培育类 / 钻饰类 / K金类）
   - `货号`（唯一标识）
   - `设计款号`、`款号`（两个款号字段）
   - `主成色`
   - `主石重`（培育类和钻饰类使用）
   - `金重`（数值，K金类使用）

2. **查询任务表**：指定要查询的条件，包含列：
   - `设计款号`（必填，即使某些模式不使用）
   - `款名`（产品名称，必填）
   - `款号`（若使用款号模式则必填，在“设计款号+主成色+金重范围”模式下也必填）
   - `模式`：可选 `仅设计款号`、`仅款号`、`设计款号+主成色`、`设计款号+主成色+金重范围`
   - `主成色`（当模式需要时必填）
   - `金重`（当模式为 `设计款号+主成色+金重范围` 时必填，数值，目标金重）
   - `金重范围`（当模式为 `设计款号+主成色+金重范围` 时必填，数值，允许误差）

注意：
- `仅设计款号`和`仅款号`模式统计该款号下的总库存，不再区分主成色和规格。
- `设计款号+主成色`模式会分别统计培育类、钻饰类（按主石重分组）和K金类（不分组，仅总库存）。
- `设计款号+主成色+金重范围`模式只统计K金类，并根据提供的`金重`和`金重范围`，筛选金重在 `[金重 - 范围, 金重 + 范围]` 内的产品，规格显示为“金重±范围”。**在此模式下，输出结果的“款号”列将直接使用任务表中的“款号”字段值。**

**输出说明**：每个任务至少输出一行，无库存时库存显示为0，并保留查询条件中的设计款号、款名、主成色、规格信息。输出字段顺序为：款号、款名、设计款号、主成色、规格、库存、任务序号。
""")

# 文件上传区域
col1, col2 = st.columns(2)
with col1:
    inventory_file = st.file_uploader("上传库存明细表", type=["xlsx", "xls"], key="inv")
with col2:
    task_file = st.file_uploader("上传查询任务表", type=["xlsx", "xls"], key="task")

if inventory_file is not None and task_file is not None:
    # 读取库存数据
    df_inv = pd.read_excel(inventory_file, sheet_name=0, dtype=str)
    st.subheader("库存明细预览")
    st.dataframe(df_inv.head(10))

    # 检查库存表必要列
    required_inv_cols = ["饰品分类", "货号", "设计款号", "款号", "主成色", "主石重", "金重"]
    missing_inv = [col for col in required_inv_cols if col not in df_inv.columns]
    if missing_inv:
        st.error(f"库存明细表缺少必要列：{missing_inv}")
        st.stop()

    # 清洗库存数据
    df_inv = df_inv.dropna(subset=["货号", "设计款号", "款号"], how="all").copy()
    df_inv = df_inv.where(pd.notnull(df_inv), None)

    # 将金重转换为数值，无法转换的设为 NaN
    df_inv["金重"] = pd.to_numeric(df_inv["金重"], errors="coerce")

    # 读取任务表
    df_task = pd.read_excel(task_file, sheet_name=0, dtype=str)
    st.subheader("查询任务预览")
    st.dataframe(df_task.head(10))

    # 检查任务表必要列
    required_task_cols = ["设计款号", "款名", "模式"]
    missing_task = [col for col in required_task_cols if col not in df_task.columns]
    if missing_task:
        st.error(f"查询任务表缺少必要列：{missing_task}")
        st.stop()

    # 定义合法模式
    valid_modes = ["仅设计款号", "仅款号", "设计款号+主成色", "设计款号+主成色+金重范围"]
    invalid_modes = df_task[~df_task["模式"].isin(valid_modes)]
    if not invalid_modes.empty:
        st.error(f"任务表中存在非法模式值：{invalid_modes['模式'].unique().tolist()}")
        st.stop()

    # 开始批量处理
    results = []

    for idx, row in df_task.iterrows():
        task_no = idx + 1
        mode = row["模式"].strip()
        design_no = str(row["设计款号"]).strip() if pd.notna(row.get("设计款号")) else ""   # 获取设计款号
        product_name = str(row["款名"]).strip()   # 获取款名

        # 根据模式确定使用的款号字段和参数
        if mode == "仅设计款号":
            if "设计款号" not in df_task.columns or pd.isna(row.get("设计款号")):
                st.warning(f"任务{task_no} 模式为「仅设计款号」但缺少设计款号，跳过")
                continue
            style_field = "设计款号"
            style_value = str(row["设计款号"]).strip()
            main_color = None
            target_weight = None
            tolerance = None
            output_style_no = style_value  # 输出款号使用此值
        elif mode == "仅款号":
            if "款号" not in df_task.columns or pd.isna(row.get("款号")):
                st.warning(f"任务{task_no} 模式为「仅款号」但缺少款号，跳过")
                continue
            style_field = "款号"
            style_value = str(row["款号"]).strip()
            main_color = None
            target_weight = None
            tolerance = None
            output_style_no = style_value
        elif mode == "设计款号+主成色":
            if "设计款号" not in df_task.columns or pd.isna(row.get("设计款号")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色」但缺少设计款号，跳过")
                continue
            if "主成色" not in df_task.columns or pd.isna(row.get("主成色")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色」但缺少主成色，跳过")
                continue
            style_field = "设计款号"
            style_value = str(row["设计款号"]).strip()
            main_color = str(row["主成色"]).strip()
            target_weight = None
            tolerance = None
            output_style_no = style_value
        elif mode == "设计款号+主成色+金重范围":
            if "设计款号" not in df_task.columns or pd.isna(row.get("设计款号")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少设计款号，跳过")
                continue
            if "主成色" not in df_task.columns or pd.isna(row.get("主成色")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少主成色，跳过")
                continue
            if "金重" not in df_task.columns or pd.isna(row.get("金重")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少金重列，跳过")
                continue
            if "金重范围" not in df_task.columns or pd.isna(row.get("金重范围")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少金重范围列，跳过")
                continue
            # 检查款号列是否存在且不为空（因为此模式下输出款号需从此读取）
            if "款号" not in df_task.columns or pd.isna(row.get("款号")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少款号列，跳过")
                continue
            try:
                target_weight = float(row["金重"])
                tolerance = float(row["金重范围"])
            except ValueError:
                st.warning(f"任务{task_no} 金重或金重范围无法转换为数值，跳过")
                continue
            style_field = "设计款号"
            style_value = str(row["设计款号"]).strip()
            main_color = str(row["主成色"]).strip()
            # 从任务表读取款号作为输出款号
            output_style_no = str(row["款号"]).strip()
        else:
            continue  # 不会发生

        # 初始过滤：根据款号字段匹配
        filtered = df_inv[df_inv[style_field] == style_value].copy()
        # 应用主成色过滤（如果有）
        if main_color:
            filtered = filtered[filtered["主成色"] == main_color]

        # 根据模式进行分组
        if mode in ["仅设计款号", "仅款号"]:
            if filtered.empty:
                grouped = pd.DataFrame()
            else:
                grouped = filtered.groupby(["饰品分类"]).agg(库存=("货号", "count")).reset_index()
                grouped["设计款号"] = design_no
                grouped["款号"] = output_style_no  # 使用确定的输出款号
                grouped["款名"] = product_name
                grouped["主成色"] = None
                grouped["规格"] = None

        elif mode == "设计款号+主成色":
            if filtered.empty:
                grouped = pd.DataFrame()
            else:
                # 分别处理培育类、钻饰类和K金类
                cult = filtered[filtered["饰品分类"] == "培育类"]
                drill = filtered[filtered["饰品分类"] == "钻饰类"]  # 新增钻饰类
                kgold = filtered[filtered["饰品分类"] == "K金类"]

                cult_group = pd.DataFrame()
                drill_group = pd.DataFrame()  # 新增钻饰类分组
                kgold_group = pd.DataFrame()

                if not cult.empty:
                    cult_group = cult.groupby(["主成色", "主石重"], as_index=False).agg(
                        库存=("货号", "count")
                    )
                    cult_group["饰品分类"] = "培育类"
                    cult_group["设计款号"] = design_no
                    cult_group["款号"] = output_style_no  # 使用确定的输出款号
                    cult_group["款名"] = product_name
                    cult_group.rename(columns={"主石重": "规格"}, inplace=True)

                if not drill.empty:
                    drill_group = drill.groupby(["主成色", "主石重"], as_index=False).agg(
                        库存=("货号", "count")
                    )
                    drill_group["饰品分类"] = "钻饰类"
                    drill_group["设计款号"] = design_no
                    drill_group["款号"] = output_style_no  # 使用确定的输出款号
                    drill_group["款名"] = product_name
                    drill_group.rename(columns={"主石重": "规格"}, inplace=True)

                if not kgold.empty:
                    kgold_group = pd.DataFrame({
                        "饰品分类": ["K金类"],
                        "设计款号": [design_no],
                        "款号": [output_style_no],  # 使用确定的输出款号
                        "款名": [product_name],
                        "主成色": [main_color],
                        "规格": [None],
                        "库存": [len(kgold)]
                    })

                # 合并所有分组
                grouped = pd.concat([cult_group, drill_group, kgold_group], ignore_index=True)
                grouped = grouped[["饰品分类", "设计款号", "款号", "款名", "主成色", "规格", "库存"]]

        elif mode == "设计款号+主成色+金重范围":
            if filtered.empty:
                grouped = pd.DataFrame()
            else:
                # 只处理K金类
                filtered = filtered[filtered["饰品分类"] == "K金类"]
                if filtered.empty:
                    grouped = pd.DataFrame()
                else:
                    lower = target_weight - tolerance
                    upper = target_weight + tolerance
                    mask = (filtered["金重"] >= lower) & (filtered["金重"] <= upper)
                    matched = filtered[mask].copy()
                    if matched.empty:
                        grouped = pd.DataFrame()
                    else:
                        grouped = pd.DataFrame({
                            "饰品分类": ["K金类"],
                            "设计款号": [design_no],
                            "款号": [output_style_no],  # 使用从任务表读取的款号
                            "款名": [product_name],
                            "主成色": [main_color],
                            "规格": [f"{target_weight}±{tolerance}"],
                            "库存": [len(matched)]
                        })

        # 如果 grouped 为空，构造一个空库存行
        if grouped.empty:
            empty_row = {
                "饰品分类": None,
                "设计款号": design_no,
                "款号": output_style_no,  # 使用确定的输出款号
                "款名": product_name,
                "主成色": main_color if main_color is not None else None,
                "规格": (f"{target_weight}±{tolerance}" if target_weight is not None and tolerance is not None else None),
                "库存": 0
            }
            grouped = pd.DataFrame([empty_row])

        grouped.insert(0, "任务序号", task_no)
        results.append(grouped)

    # 合并所有结果
    if results:
        final_df = pd.concat(results, ignore_index=True)
        # 调整列顺序：款号、款名、设计款号、主成色、规格、库存、任务序号（移除饰品分类）
        final_df = final_df[["款号", "款名", "设计款号", "主成色", "规格", "库存", "任务序号"]]

        st.subheader("📋 批量盘点结果")
        st.dataframe(final_df, use_container_width=True)

        # 下载按钮
        csv = final_df.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="下载结果 (CSV)",
            data=csv,
            file_name="库存统计表.csv",
            mime="text/csv"
        )
    else:
        st.info("所有任务均未匹配到任何产品。")

elif inventory_file is None:
    st.info("请先上传库存明细表。")
else:
    st.info("请上传查询任务表。")