from flask import Flask, render_template, request, redirect, url_for, send_from_directory, flash
import os
import shutil
from werkzeug.utils import secure_filename
from datetime import datetime, timedelta
import pandas as pd
import re


# 自定义函数：处理成日销表
def process_data(daily_data, model_table, product_data, output_file_path):

    # 读取日销报表
    df_detail = pd.read_excel(daily_data)
    #读取模板
    df_sales = pd.read_excel(model_table, sheet_name='导入数据')
    # 读取产品线
    df_goods = pd.read_excel(product_data)

    #设置行列全显示
    pd.set_option('display.max_columns', None)
    pd.set_option('display.max_rows', None)

    df_sales.drop(index=0, inplace=True)#删除第一行
    df_detail = df_detail[df_detail['商品ID'] != '合计'] #删除合计行
    # 成交金额为0的不要
    df_detail = df_detail[df_detail['成交金额'] != 0]

    df_sales['SKU'] = df_detail['商品ID']
    df_sales['销量'] = df_detail['成交商品件数']
    df_sales['销售额'] = df_detail['成交金额']
    df_sales['成交均价'] = df_detail['件单价']
    df_sales['转化率'] = df_detail['成交转化率']
    df_sales['详情页跳出率'] = df_detail['详情页跳出率']
    df_sales['点击率'] = df_detail['搜索点击率']
    df_sales['访客数'] = df_detail['访客数']
    df_sales['浏览量'] = df_detail['浏览量']
    df_sales['商品关注数'] = df_detail['商品关注数']
    df_sales['加购件数'] = df_detail['加购商品件数']
    df_sales['加购人数'] = df_detail['加购人数']
    df_sales['成交客户数'] = df_detail['成交客户数']

    merge_df = pd.merge(df_sales, df_goods, how = 'left', left_on= 'SKU', right_on='sku')
    merge_df['国际条形码'] = merge_df['69码']
    merge_df['品类_x'] = merge_df['品类_y']
    merge_df['型号_x'] = merge_df['型号_y']
    merge_df['出厂价_x'] = merge_df['出厂价_y']

    merge_df = merge_df.iloc[:, :21]

    # 获取今日日期
    today = datetime.today()
    # 计算前一日（timedelta(days=1) 表示时间间隔1天）
    yesterday = today - timedelta(days=1)
    yesterday = yesterday.strftime("%Y/%#m/%#d") #用%#来去除前导零
    merge_df['日期'] = yesterday

    merge_df = merge_df.iloc[:len(df_detail['商品ID'])]
    merge_df = merge_df.rename(columns={'品类_x':'品类', '型号_x':'型号', '出厂价_x':'出厂价'})
    merge_df.to_excel(output_file_path, index=False, header=True)



# 初始化Flask应用
app = Flask(__name__)

app.config['SECRET_KEY'] = 'your-secret-key-here'
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
app.config['OUTPUT_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'outputs')
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024  # 32MB上传限制

# 确保目录存在
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

# 允许的文件类型
ALLOWED_EXTENSIONS = {'xlsx', 'xls', 'csv'}


# 检查文件是否允许上传
def allowed_file(filename):

    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def extract_date_from_filename(filename):
    """
    从文件名中提取日期（支持多种常见日期格式）
    返回格式：YYYYMMDD（如20231231）
    """
    # 移除文件扩展名
    name_without_ext = os.path.splitext(filename)[0]

    # 按下划线分割文件名成多个部分
    parts = name_without_ext.split('_')

    # 遍历所有部分，寻找8位数字且符合日期规则的部分
    for part in parts:
        # 检查是否为8位数字
        if len(part) == 8 and part.isdigit():
            # 进一步验证日期合法性（确保年/月/日在合理范围内）
            year = part[:4]
            month = part[4:6]
            day = part[6:]

            # 简单验证：年在2000-2100之间，月在1-12之间，日在1-31之间
            if (2000 <= int(year) <= 2100 and
                    1 <= int(month) <= 12 and
                    1 <= int(day) <= 31):
                return part  # 返回找到的日期部分

    # 如果没有找到日期，返回None
    return None

@app.route('/', methods=['GET', 'POST'])
def index():
    """主页面：文件上传和处理"""
    if request.method == 'POST':
        # 获取三个文件
        daily_file = request.files.get('daily_data')  # 日销数据
        model_file = request.files.get('model_table')  # 模板文件
        product_file = request.files.get('product_data')  # 产品线文件

        # 检查是否所有文件都已上传
        if not all([daily_file, model_file, product_file]):
            flash('请上传所有三个文件')
            return redirect(request.url)

        # 检查文件名是否为空
        if daily_file.filename == '' or model_file.filename == '' or product_file.filename == '':
            flash('文件名不能为空')
            return redirect(request.url)

        # 检查文件类型
        if not (allowed_file(daily_file.filename) and allowed_file(model_file.filename) and allowed_file(product_file.filename)):
            flash(f'文件类型不允许，仅支持：{", ".join(ALLOWED_EXTENSIONS)}')
            return redirect(request.url)

        try:
            # 保存上传的文件
            filenames = []
            file_paths = []
            for file in [daily_file, model_file, product_file]:
                filename = secure_filename(file.filename)
                # 添加时间戳避免重名
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"{timestamp}_{filename}"
                file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file.save(file_path)
                filenames.append(filename)
                file_paths.append(file_path)

            # 从日销数据文件名提取日期
            daily_filename = secure_filename(daily_file.filename)
            extracted_date = extract_date_from_filename(daily_filename)

            # 准备输出文件名
            if extracted_date:
                # 使用提取的日期命名输出文件
                output_filename = f"京东玖隆POP日销报表{extracted_date}.xlsx"
                flash(f'成功从日销数据文件名提取日期: {extracted_date}')
            else:
                # 如果提取失败，使用当前日期作为备选
                current_date = datetime.now().strftime("%Y%m%d")
                output_filename = f"京东玖隆POP日销报表{current_date}.xlsx"
                flash(f'无法从日销数据文件名提取日期，使用当前日期: {current_date}')

            output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)


            # 调用用户自定义函数处理数据
            # 参数顺序：daily_data, model_table, product_data, output_file_path
            process_data(file_paths[0], file_paths[1], file_paths[2], output_path)

            # 清理临时上传文件（可选）
            for path in file_paths:
                 os.remove(path)

            flash('文件处理成功！点击下方链接下载结果')
            return render_template('index.html', output_file=output_filename)

        except Exception as e:
            flash(f'处理文件时出错：{str(e)}')
            return redirect(request.url)

    # GET请求：显示上传表单
    return render_template('index.html')


@app.route('/download/<filename>')
def download_file(filename):
    """下载处理后的文件"""
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename, as_attachment=True)


@app.route('/about', methods=['GET', 'POST'])
def about():
    return render_template('about.html')


if __name__ == '__main__':
    app.run(debug=True)