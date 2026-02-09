import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
import io
import qrcode
import random
import string
from PIL import Image

# --- 1. 初始化系统数据库 ---
def init_system():
    if 'users_db' not in st.session_state:
        st.session_state.users_db = pd.DataFrame([
            {"用户名": "admin", "密码": "123", "姓名": "管理员", "角色": "管理员"},
            {"用户名": "user1", "密码": "123", "姓名": "张员工", "角色": "普通员工"}
        ])
    if 'secret_db' not in st.session_state:
        st.session_state.secret_db = pd.DataFrame(columns=[
            "秘点编号", "载体编号", "信息名称", "载体名称", "申请人", "审批人", 
            "得分", "密级", "保密措施", "保密起期", "保密止期", "存证状态", "审批状态"
        ])
    if 'loan_db' not in st.session_state:
        st.session_state.loan_db = pd.DataFrame(columns=[
            "单号", "秘点编号", "信息名称", "借阅人", "状态", "借阅时间", "预计归还", "实际归还时间"
        ])
    if 'flow_logs' not in st.session_state:
        st.session_state.flow_logs = pd.DataFrame(columns=["秘点编号", "时间", "操作员", "环节", "详情"])

init_system()

# --- 2. 辅助工具函数 ---
def add_log(sid, action, detail):
    new_log = {
        "秘点编号": sid, "时间": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "操作员": st.session_state.user_info['姓名'], "环节": action, "详情": detail
    }
    st.session_state.flow_logs = pd.concat([st.session_state.flow_logs, pd.DataFrame([new_log])], ignore_index=True)

def to_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    return output.getvalue()

def generate_sid(prefix="TS"):
    """在线编号生成工具"""
    date_str = datetime.now().strftime("%Y%m%d")
    random_str = ''.join(random.choices(string.ascii_uppercase + string.digits, k=4))
    return f"{prefix}-{date_str}-{random_str}"

# --- 3. 登录逻辑 ---
if 'logged_in' not in st.session_state:
    st.session_state.logged_in = False

if not st.session_state.logged_in:
    st.title("🛡️ 商密全生命周期数字化平台")
    with st.form("login"):
        u = st.text_input("用户名")
        p = st.text_input("密码", type="password")
        if st.form_submit_button("进入系统"):
            match = st.session_state.users_db[(st.session_state.users_db["用户名"] == u) & (st.session_state.users_db["密码"] == p)]
            if not match.empty:
                st.session_state.logged_in = True
                st.session_state.user_info = match.iloc[0].to_dict()
                st.rerun()
            else: st.error("用户名或密码错误")
    st.stop()

# --- 4. 导航 ---
user = st.session_state.user_info
st.sidebar.title(f"👤 {user['姓名']}")
menu = st.sidebar.radio("功能模块", ["资产盘点与申请", "流程审批中心", "数字化台账(存证)", "借阅与归还管理", "标识生成与溯源", "历史审计(检索)"])

if st.sidebar.button("登出"):
    st.session_state.logged_in = False
    st.rerun()

# --- 5. 业务模块 ---

# A. 资产盘点与定密申请
if menu == "资产盘点与申请":
    st.header("🔍 资产盘点与量化定密申请")
    
    with st.expander("🛠️ 秘点编号生成工具", expanded=True):
        col_gen1, col_gen2 = st.columns([2,1])
        prefix = col_gen1.text_input("编号前缀", value="TS")
        if col_gen2.button("生成新编号"):
            st.session_state.temp_sid = generate_sid(prefix)
        curr_sid = st.text_input("当前生成的编号", value=st.session_state.get('temp_sid', "请点击生成"))

    with st.form("apply_form"):
        c1, c2 = st.columns(2)
        s_name = c1.text_input("秘点名称")
        c_name = c1.text_input("载体名称")
        c_id = c2.text_input("载体编号")
        
        st.write("---")
        st.subheader("量化评分 (C-I-L-D模型)")
        sc1, sc2, sc3, sc4 = st.columns(4)
        c_v = sc1.slider("优势(C)", 1, 5, 3)
        i_v = sc2.slider("投入(I)", 1, 5, 3)
        l_v = sc3.slider("后果(L)", 1, 5, 3)
        d_v = sc4.slider("难度(D)", 1, 5, 3)
        
        score = (c_v*0.3 + i_v*0.2 + l_v*0.3 + d_v*0.2) * 20
        # 预设逻辑
        if score >= 85: r_lv, r_ms, r_yr = "核心商密(一级)", "强加密+物理隔离+专项协议", 10
        elif score >= 65: r_lv, r_ms, r_yr = "重要商密(二级)", "授权访问+水印+审计", 5
        else: r_lv, r_ms, r_yr = "一般商密(三级)", "签署保密条款+标识", 3
        
        st.markdown(f"**量化得分：{score} | 建议等级：{r_lv} | 建议年限：{r_yr}年**")
        
        f_lv = st.selectbox("确定拟定密级", ["核心商密(一级)", "重要商密(二级)", "一般商密(三级)"], index=["核心商密(一级)", "重要商密(二级)", "一般商密(三级)"].index(r_lv))
        f_ms = st.text_area("确定保密措施", value=r_ms)
        f_yr = st.number_input("确定保密年限", value=r_yr)
        
        if st.form_submit_button("提交定密申请"):
            if s_name and curr_sid != "请点击生成":
                new_s = {
                    "秘点编号": curr_sid, "载体编号": c_id, "信息名称": s_name, "载体名称": c_name,
                    "申请人": user['姓名'], "审批人": "待审", "得分": score, "密级": f_lv, 
                    "保密措施": f_ms, "保密起期": datetime.now().strftime("%Y-%m-%d"),
                    "保密止期": (datetime.now() + timedelta(days=f_yr*365)).strftime("%Y-%m-%d"),
                    "存证状态": "待存证", "审批状态": "待审批"
                }
                st.session_state.secret_db = pd.concat([st.session_state.secret_db, pd.DataFrame([new_s])], ignore_index=True)
                add_log(curr_sid, "定密申请", f"名称:{s_name}, 等级:{f_lv}")
                st.success(f"申请已提交！编号: {curr_sid}")
            else: st.error("请确保秘点名称已填写并已生成编号")

# B. 流程审批中心
elif menu == "流程审批中心":
    st.header("⚖️ 流程审批中心")
    pending = st.session_state.secret_db[st.session_state.secret_db["审批状态"] == "待审批"]
    if pending.empty:
        st.info("当前无待审批项目")
    else:
        for idx, row in pending.iterrows():
            with st.expander(f"审批：{row['信息名称']} ({row['秘点编号']})"):
                u_lv = st.selectbox("审定密级", ["核心商密(一级)", "重要商密(二级)", "一般商密(三级)"], index=["核心商密(一级)", "重要商密(二级)", "一般商密(三级)"].index(row['密级']), key=f"lv_{idx}")
                u_ms = st.text_area("审定措施", value=row['保密措施'], key=f"ms_{idx}")
                u_yr = st.number_input("审定年限", value=int((pd.to_datetime(row['保密止期'])-pd.to_datetime(row['保密起期'])).days/365), key=f"yr_{idx}")
                
                c1, c2 = st.columns(2)
                if c1.button("✅ 批准", key=f"ok_{idx}"):
                    st.session_state.secret_db.at[idx, "审批状态"] = "已通过"
                    st.session_state.secret_db.at[idx, "审批人"] = user['姓名']
                    st.session_state.secret_db.at[idx, "密级"] = u_lv
                    st.session_state.secret_db.at[idx, "保密措施"] = u_ms
                    st.session_state.secret_db.at[idx, "保密止期"] = (datetime.now() + timedelta(days=u_yr*365)).strftime("%Y-%m-%d")
                    add_log(row['秘点编号'], "审批通过", f"审定人:{user['姓名']}")
                    st.rerun()
                if c2.button("❌ 驳回", key=f"rj_{idx}"):
                    st.session_state.secret_db.drop(idx, inplace=True)
                    st.rerun()

# C. 数字化台账与存证
elif menu == "数字化台账(存证)":
    st.header("📊 数字化管理台账 (全要素)")
    approved = st.session_state.secret_db[st.session_state.secret_db["审批状态"] == "已通过"]
    
    if not approved.empty:
        col_cz1, col_cz2 = st.columns([3,1])
        sel_sid = col_cz1.selectbox("选择秘点进行存证操作", approved["秘点编号"])
        if col_cz2.button("执行司法存证"):
            st.session_state.secret_db.loc[st.session_state.secret_db["秘点编号"]==sel_sid, "存证状态"] = "已存证(区块链)"
            add_log(sel_sid, "完成存证", "完成第三方电子存证固化")
            st.rerun()

    st.dataframe(st.session_state.secret_db, use_container_width=True)
    st.download_button("📥 导出全要素台账", to_excel(st.session_state.secret_db), "商密台账.xlsx")

# D. 借阅与归还管理
elif menu == "借阅与归还管理":
    st.header("📂 秘点借阅与归还全流程")
    t1, t2 = st.tabs(["借阅申请", "借阅记录与归还确认"])
    
    with t1:
        valid = st.session_state.secret_db[st.session_state.secret_db["审批状态"] == "已通过"]
        with st.form("loan_apply"):
            l_s = st.selectbox("选择秘点", valid["信息名称"] if not valid.empty else ["无"])
            l_u = st.text_input("用途")
            l_d = st.number_input("天数", 1, 30, 7)
            if st.form_submit_button("提交借阅申请"):
                s_code = valid[valid["信息名称"] == l_s]["秘点编号"].values[0]
                new_l = {
                    "单号": f"LN-{datetime.now().strftime('%H%M%S')}", "秘点编号": s_code,
                    "信息名称": l_s, "借阅人": user['姓名'], "用途": l_u, "状态": "已借出",
                    "借阅时间": datetime.now().strftime("%Y-%m-%d"),
                    "预计归还": (datetime.now() + timedelta(days=l_d)).strftime("%Y-%m-%d"), "实际归还时间": "-"
                }
                st.session_state.loan_db = pd.concat([st.session_state.loan_db, pd.DataFrame([new_l])], ignore_index=True)
                add_log(s_code, "秘点借出", f"借阅人:{user['姓名']}")
                st.success("借出成功")

    with t2:
        for idx, row in st.session_state.loan_db.iterrows():
            with st.expander(f"单据: {row['单号']} | 秘点: {row['信息名称']} ({row['状态']})"):
                if row['状态'] == "已借出":
                    if st.button("确认归还", key=f"ret_{idx}"):
                        st.session_state.loan_db.at[idx, "状态"] = "已归还"
                        st.session_state.loan_db.at[idx, "实际归还时间"] = datetime.now().strftime("%Y-%m-%d %H:%M")
                        add_log(row['秘点编号'], "秘点归还", "载体回库成功")
                        st.rerun()
        st.dataframe(st.session_state.loan_db, use_container_width=True)
        st.download_button("📥 导出借阅记录", to_excel(st.session_state.loan_db), "借阅归还记录.xlsx")

# E. 标识生成与溯源
elif menu == "标识生成与溯源":
    st.header("🖨️ 标识生成与二维码溯源")
    approved = st.session_state.secret_db[st.session_state.secret_db["审批状态"] == "已通过"]
    if approved.empty: st.info("无数据")
    else:
        sel_n = st.selectbox("选择秘点", approved["信息名称"])
        s_data = approved[approved["信息名称"] == sel_n].iloc[0]
        
        col_p1, col_p2 = st.columns(2)
        with col_p1:
            st.markdown(f"""
            <div style="border: 2px solid red; padding: 10px; border-radius: 5px;">
                <h3 style="color: red; text-align: center; margin: 0;">商业秘密标识</h3>
                <hr>
                <p><b>编号:</b> {s_data['秘点编号']}</p>
                <p><b>载体:</b> {s_data['载体编号']}</p>
                <p><b>密级:</b> {s_data['密级']}</p>
                <p><b>有效期:</b> {s_data['保密止期']}</p>
            </div>
            """, unsafe_allow_html=True)
        
        with col_p2:
            logs = st.session_state.flow_logs[st.session_state.flow_logs["秘点编号"] == s_data['秘点编号']]
            qr_txt = f"【商密档案】\n编号: {s_data['秘点编号']}\n等级: {s_data['密级']}\n载体: {s_data['载体编号']}\n最新环节: {logs['环节'].iloc[-1] if not logs.empty else '定密完成'}\n扫码时间: {datetime.now().strftime('%m-%d %H:%M')}"
            
            qr = qrcode.QRCode(version=1, box_size=10, border=4)
            qr.add_data(qr_txt)
            qr.make(fit=True)
            img = qr.make_image(fill_color="black", back_color="white")
            
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            st.image(buf.getvalue(), caption="微信扫码核对记录")
            st.download_button("下载此二维码", buf.getvalue(), f"QR_{s_data['秘点编号']}.png")

# F. 历史审计与模糊搜索
elif menu == "历史审计(检索)":
    st.header("📜 历史流转审计 (模糊检索)")
    
    search_q = st.text_input("🔍 输入编号或环节关键词进行搜索", placeholder="输入编号的部分数字或文字...")
    
    logs = st.session_state.flow_logs
    if search_q:
        # 模糊匹配：编号、环节、详情中包含关键词即可
        mask = logs["秘点编号"].str.contains(search_q, na=False, case=False) | \
               logs["环节"].str.contains(search_q, na=False, case=False)
        display_logs = logs[mask]
    else:
        display_logs = logs
        
    st.dataframe(display_logs, use_container_width=True)
    st.download_button("📥 导出审计日志", to_excel(display_logs), "审计日志.xlsx")