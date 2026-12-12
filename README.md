# Dữ liệu lịch sử: pipeline và giao diện

Sơ đồ liên kết (mỗi mũi tên là một lệnh import hoặc dùng chung dữ liệu):

    config.py  <-- nguồn sự thật duy nhất: tệp Excel, cột, quy tắc mô tả, nguồn tin cậy, thư mục sao lưu
       ^
       |-- validator.py   kiểm duyệt (dùng config)
       |-- retriever.py   tìm trang tin cậy (dùng config)
       |-- llm.py         client Gemini / FakeClient
       |-- prompts.py
       |
    agent.py      cập nhật ô trong dòng đã có      (config, prompts, retriever, validator, llm)
    discover.py   thêm dòng mới                    (như agent.py, mượn find_header của agent.py)
    server.py     giao diện web: chạy discover.py bằng nhiều nhà cung cấp, phát sự kiện /events,
                  đọc Excel thật qua /api/files, /api/data/{khóa}, /download/{khóa}, /download-all
    static/index.html   giao diện 3D, nói chuyện với server.py

Chạy:

    python agent.py --sheet all --limit 5          # cập nhật ô
    python discover.py --group all --limit 25      # thêm mục mới
    uvicorn server:app --port 8000                 # giao diện, mở http://localhost:8000

Giao diện cần các tệp trong data/: nhan_vat.xlsx, su_kien.xlsx, ban_do.xlsx, tran_chien.xlsx, dia_danh.xlsx
(và data/reference/phuong_xa_sau_sap_nhap.csv để kiểm tra địa chỉ).
