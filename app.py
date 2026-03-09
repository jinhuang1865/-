import streamlit as st
import pandas as pd
import os
from datetime import datetime

# 配置页面
st.set_page_config(page_title="同事名单收集", page_icon="📋", layout="wide")

# 数据文件路径
DATA_FILE = "submissions.csv"
TEMPLATE_FILE = "template.xlsx"
EXPORT_PASSWORD = "907"  # 导出密码

# 初始化CSV文件
if not os.path.exists(DATA_FILE):
    df = pd.DataFrame(columns=[
        "工号", "姓名", "二级部门", "岗位名称", "序列", 
        "第一学历类型", "第一学历", "毕业院校", "提交时间"
    ])
    df.to_csv(DATA_FILE, index=False, encoding="utf-8-sig")

# 页面标题
st.title("📋 同事名单收集")
st.markdown("---")

# 标签页：下载模板 | 上传名单 | 查看/导出
tab1, tab2, tab3 = st.tabs(["📥 下载模板", "📤 上传名单", "👀 查看/导出"])

# ========== 标签1：下载模板 ==========
with tab1:
    st.header("📥 Excel 模板下载")
    st.markdown("请下载下方模板，填写完成后上传")
    
    # 创建模板DataFrame
    template_data = pd.DataFrame({
        "工号": [""],
        "姓名": [""],
        "二级部门": [""],
        "岗位名称": [""],
        "序列": [""],
        "第一学历类型": [""],
        "第一学历": [""],
        "毕业院校": [""]
    })
    
    # 保存模板文件
    template_data.to_excel(TEMPLATE_FILE, index=False)
    
    with open(TEMPLATE_FILE, "rb") as f:
        st.download_button(
            label="⬇️ 点击下载 Excel 模板",
            data=f,
            file_name="同事名单模板.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    
    st.info("💡 提示：请按模板格式填写，标 * 为必填项")

# ========== 标签2：上传名单 ==========
with tab2:
    st.header("📤 上传名单")
    
    uploaded_file = st.file_uploader("请选择填写好的 Excel 文件", type=["xlsx", "xls"])
    
    if uploaded_file is not None:
        try:
            # 读取上传的Excel
            df_upload = pd.read_excel(uploaded_file)
            
            # 检查必要的列
            required_cols = ["工号", "姓名", "二级部门", "岗位名称", "序列", 
                           "第一学历类型", "第一学历", "毕业院校"]
            
            missing_cols = [col for col in required_cols if col not in df_upload.columns]
            
            if missing_cols:
                st.error(f"❌ 模板列不完整，缺少：{', '.join(missing_cols)}")
            else:
                # 添加提交时间
                df_upload["提交时间"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                
                # 显示上传的数据预览
                st.success("✅ 文件上传成功！以下是您提交的信息：")
                st.dataframe(df_upload, use_container_width=True)
                
                # 保存到CSV（去重：按工号去重，保留最新）
                df_existing = pd.read_csv(DATA_FILE, encoding="utf-8-sig")
                
                # 合并数据
                df_combined = pd.concat([df_existing, df_upload], ignore_index=True)
                
                # 按工号去重，保留最后一条（最新的）
                df_combined = df_combined.drop_duplicates(subset=["工号"], keep="last")
                
                # 保存
                df_combined.to_csv(DATA_FILE, index=False, encoding="utf-8-sig")
                
                st.balloons()
                st.rerun()
                
        except Exception as e:
            st.error(f"❌ 读取文件失败：{str(e)}")

# ========== 标签3：查看/导出 ==========
with tab3:
    st.header("👀 查看与导出")
    
    # 需要先输入密码
    view_password = st.text_input("🔑 请输入查看密码", type="password", key="view_password")
    
    if view_password != EXPORT_PASSWORD:
        st.warning("🔐 请输入正确密码查看数据")
    else:
        # 密码正确，显示数据
        # 读取所有提交数据
        df_all = pd.read_csv(DATA_FILE, encoding="utf-8-sig")
        
        if len(df_all) == 0:
            st.warning("⚠️ 暂无提交记录")
        else:
            # 统计信息
            col1, col2, col3 = st.columns(3)
            col1.metric("总提交人数", len(df_all))
            col2.metric("涉及部门数", df_all["二级部门"].nunique())
            col3.metric("最新提交", df_all["提交时间"].max())
            
            st.markdown("---")
            
            # 搜索过滤
            search_name = st.text_input("🔍 按姓名搜索", "")
            if search_name:
                df_all = df_all[df_all["姓名"].str.contains(search_name, na=False)]
            
            # 可视化表格展示
            st.dataframe(df_all, use_container_width=True, height=400)
            
            # 导出功能
            st.markdown("---")
            st.subheader("📦 导出全部数据")
            
            col_pass, col_btn = st.columns([2, 1])
            with col_pass:
                password_input = st.text_input("请输入导出密码", type="password")
            with col_btn:
                st.write("")  # 对齐
                st.write("") 
                if st.button("🔓 导出 Excel"):
                    if password_input == EXPORT_PASSWORD:
                        df_all.to_excel("全部名单汇总.xlsx", index=False)
                        with open("全部名单汇总.xlsx", "rb") as f:
                            st.download_button(
                                label="⬇️ 下载汇总Excel",
                                data=f,
                                file_name="全部名单汇总.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            )
                    else:
                        st.error("❌ 密码错误！")

# 侧边栏说明
with st.sidebar:
    st.title("📌 使用说明")
    st.markdown("""
    **步骤：**
    1. 下载模板
    2. 填写 Excel
    3. 上传提交
    4. 查看记录
    """)
