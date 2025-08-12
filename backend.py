from flask import Flask, request, send_file, make_response
import pandas as pd
import io
from datetime import datetime

app = Flask(__name__)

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
    response = make_response(send_file(output,
                                       mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                                       as_attachment=True,
                                       download_name=filename))
    response.headers['X-Output-Filename'] = filename
    return response

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)