# File: api/index.py
# Đây là mã nguồn cho một dịch vụ web nhỏ (API) sử dụng framework Flask.
# Nhiệm vụ của nó là nhận một đoạn văn bản và trả về một file Word .docx.

from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
import subprocess
import os
import tempfile

# Khởi tạo ứng dụng Flask
app = Flask(__name__)
# Cho phép các trang web khác (như giao diện của chúng ta) có thể gọi đến dịch vụ này
CORS(app)

@app.route('/convert', methods=['POST'])
def convert_to_docx():
    """
    Đây là điểm cuối (endpoint) chính của dịch vụ.
    Nó lắng nghe các yêu cầu POST tại địa chỉ /convert.
    """
    try:
        # Lấy dữ liệu văn bản từ yêu cầu gửi lên
        data = request.get_json()
        if 'text' not in data:
            return jsonify({"error": "Missing 'text' in request body"}), 400
        
        input_text = data['text']

        # Tạo một file tạm thời để lưu văn bản đầu vào
        with tempfile.NamedTemporaryFile(mode='w+', delete=False, suffix='.txt', encoding='utf-8') as temp_input_file:
            temp_input_file.write(input_text)
            temp_input_path = temp_input_file.name

        # Tạo một file tạm thời cho file Word đầu ra
        with tempfile.NamedTemporaryFile(mode='w+b', delete=False, suffix='.docx') as temp_output_file:
            temp_output_path = temp_output_file.name

        # Chạy lệnh Pandoc để thực hiện chuyển đổi
        # Lệnh này sẽ đọc từ file input và ghi kết quả vào file output
        subprocess.run(
            ['pandoc', temp_input_path, '-o', temp_output_path],
            check=True
        )

        # Gửi file Word kết quả về cho người dùng để tải xuống
        return send_file(
            temp_output_path,
            as_attachment=True,
            download_name='de_thi.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    except subprocess.CalledProcessError as e:
        # Bắt lỗi nếu Pandoc chạy không thành công
        return jsonify({"error": "Pandoc conversion failed", "details": str(e)}), 500
    except Exception as e:
        # Bắt các lỗi khác có thể xảy ra
        return jsonify({"error": "An unexpected error occurred", "details": str(e)}), 500
    finally:
        # Luôn dọn dẹp các file tạm sau khi hoàn tất
        if 'temp_input_path' in locals() and os.path.exists(temp_input_path):
            os.remove(temp_input_path)
        if 'temp_output_path' in locals() and os.path.exists(temp_output_path):
            os.remove(temp_output_path)

# Dòng này cần thiết để chạy trên các nền tảng serverless như Vercel
if __name__ == "__main__":
    app.run(debug=True)
