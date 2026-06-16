# 工艺文件自动生成系统

## 一键部署到 Streamlit Cloud（免费）

### 1. 准备工作
- GitHub 账号（没有就去 github.com 免费注册）
- 本项目代码

### 2. 上传到 GitHub
1. 登录 GitHub
2. 新建仓库，命名如 `process-app`（选 Public）
3. 把整个 `process_app` 文件夹里的文件上传到仓库根目录
4. 确认文件列表：
   ```
   app.py
   process_engine.py
   requirements.txt
   工艺模板.xls
   .streamlit/config.toml
   ```

### 3. 部署
1. 打开 streamlit.io/cloud
2. 用 GitHub 账号登录
3. 点击 "New app"
4. 选择仓库 `process-app`
5. Main file path: `app.py`
6. 点击 "Deploy!"

### 4. 使用
- 部署完成后系统自动分配一个网址
- 把网址发给同事，手机/电脑浏览器打开就能用
- 上传 PDF 图纸 → 自动生成工艺 Excel 文件 → 下载

### 注意事项
- 免费版有内存限制，单次不要超过 50 份图纸
- 建议上传包含文字层的 PDF（非扫描图片型）
- 工艺模板格式自动保留，不用手动调整

### 后续
- 如需自定义域名：Streamlit Cloud 支持绑定自定义域名
- 如需部署到公司内网：联系IT部门提供服务器即可迁移
