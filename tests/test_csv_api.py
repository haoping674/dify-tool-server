from fastapi.testclient import TestClient

from app.main import app

client = TestClient(app)


def test_csv_file_and_row_crud():
    create_response = client.post(
        "/api/v1/csv/files",
        json={
            "filename": "equipment report",
            "headers": ["設備", "狀態", "次數"],
            "rows": [["CDA-01", "正常", 3], ["CDA-02", "告警", 5]],
        },
    )
    assert create_response.status_code == 200
    created = create_response.json()
    file_id = created["file_id"]
    assert created["filename"] == "equipment_report.csv"
    assert created["download_url"] == f"/api/v1/csv/files/{file_id}/download"

    list_response = client.get("/api/v1/csv/files")
    assert list_response.status_code == 200
    assert any(item["file_id"] == file_id for item in list_response.json())

    read_response = client.get(f"/api/v1/csv/files/{file_id}/rows?start_row=2&limit=1")
    assert read_response.status_code == 200
    assert read_response.json() == {
        "file_id": file_id,
        "start_row": 2,
        "total_rows": 3,
        "rows": [["CDA-01", "正常", "3"]],
    }

    append_response = client.post(
        f"/api/v1/csv/files/{file_id}/rows",
        json={"values": ["CDA-03", True, None]},
    )
    assert append_response.status_code == 200
    assert append_response.json()["row_index"] == 4

    update_response = client.put(
        f"/api/v1/csv/files/{file_id}/rows/3",
        json={"values": ["CDA-02", "已復歸", 0]},
    )
    assert update_response.status_code == 200

    delete_row_response = client.delete(f"/api/v1/csv/files/{file_id}/rows/2")
    assert delete_row_response.status_code == 200

    final_rows = client.get(f"/api/v1/csv/files/{file_id}/rows").json()["rows"]
    assert final_rows == [
        ["設備", "狀態", "次數"],
        ["CDA-02", "已復歸", "0"],
        ["CDA-03", "true", ""],
    ]

    download_response = client.get(f"/api/v1/csv/files/{file_id}/download")
    assert download_response.status_code == 200
    assert download_response.content.startswith(b"\xef\xbb\xbf")
    assert "設備,狀態,次數" in download_response.content.decode("utf-8-sig")

    delete_response = client.delete(f"/api/v1/csv/files/{file_id}")
    assert delete_response.status_code == 200
    assert client.get(f"/api/v1/csv/files/{file_id}/rows").status_code == 404


def test_upload_csv_and_preserve_multiline_cell():
    raw = "name,note\nJoseph,\"line 1\nline 2\"\n".encode()
    response = client.post(
        "/api/v1/csv/files/upload",
        files={"file": ("notes.csv", raw, "text/csv")},
    )
    assert response.status_code == 200
    file_id = response.json()["file_id"]

    rows = client.get(f"/api/v1/csv/files/{file_id}/rows").json()["rows"]
    assert rows == [["name", "note"], ["Joseph", "line 1\nline 2"]]
    assert client.delete(f"/api/v1/csv/files/{file_id}").status_code == 200


def test_csv_validation_errors():
    invalid_upload = client.post(
        "/api/v1/csv/files/upload",
        files={"file": ("data.txt", b"a,b\n1,2\n", "text/plain")},
    )
    assert invalid_upload.status_code == 400

    create_response = client.post("/api/v1/csv/files", json={"rows": [["a", "b"]]})
    file_id = create_response.json()["file_id"]

    assert client.get(f"/api/v1/csv/files/{file_id}/rows?start_row=0").status_code == 400
    assert client.put(f"/api/v1/csv/files/{file_id}/rows/99", json={"values": []}).status_code == 404
    assert client.post(f"/api/v1/csv/files/{file_id}/rows", json={"values": [{"nested": True}]}).status_code == 400
    assert client.delete(f"/api/v1/csv/files/{file_id}").status_code == 200
