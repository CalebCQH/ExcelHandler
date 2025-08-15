from flask import Flask, request, send_file, make_response
from flask_cors import CORS  # 引入 CORS
import pandas as pd
import io
from datetime import datetime
from urllib.parse import quote

app = Flask(__name__)
CORS(app)  # 启用 CORS

def process_attendance(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    time_cols = [c for c in df.columns if '打卡' in c or '时间' in c or 'time' in c.lower()]
    if time_cols:
        tcol = time_cols[0]
        df['打卡时间_raw'] = df[tcol]
        try:
            df['打卡时间'] = pd.to_datetime(df[tcol])
            df['打卡日期'] = df['打卡时间'].dt.date
            df['打卡时分'] = df['打卡时间'].dt.strftime('%H:%M:%S')
        except Exception:
            df['打卡时间'] = df[tcol]
    return df

@app.route('/process', methods=['POST'])
def process_file():
    if 'file' not in request.files:
        return '没有文件', 400
    f = request.files['file']
    try:
        df = pd.read_excel(f)
    except Exception as e:
        return f'读取 Excel 失败: {e}', 400

    out_df = process_attendance(df)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        out_df.to_excel(writer, index=False, sheet_name='Sheet1')
    output.seek(0)

    filename = f'量一_处理结果_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    quoted = quote(filename)

    # 发送文件：download_name 用 ASCII，避免服务器编码报错
    resp = make_response(send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='result.xlsx'  # 纯 ASCII
    ))

    # 同时提供 RFC 5987 的 UTF-8 文件名，让浏览器显示中文
    # 注意：整条 header 只包含 ASCII（中文已百分号编码）
    resp.headers['Content-Disposition'] = f"attachment; filename=result.xlsx; filename*=UTF-8''{quoted}"

    # 自定义头也必须是 ASCII！不要放中文
    resp.headers['X-Output-Filename'] = 'result.xlsx'          # 简单方案（ASCII）

    return resp

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
