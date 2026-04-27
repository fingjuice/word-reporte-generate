import json
import os
import uuid
import sys
from datetime import timedelta

from docx import Document
from minio import Minio


class MyAgentTool:
    TEMPLATE_BASE_DIR = "/home/cuichenxu/libo/dataiku-dss/skills/shared-skills/word-reporte-generate/template"
    TEMPLATE_FALLBACK_DIR = "/home/cuichenxu/libo/dataiku-dss/skills/shared-skills/word-reporte-generate/templates"

    MINIO_CONF = {
        "endpoint": "10.26.40.75:8443",
        "access_key": "f7K2ENcChdvHjPVHGuQQ",
        "secret_key": "faBeOglTD9YxBrAqf39A0v9L0QOSQ0eS9YY9x5yu",
        "bucket_name": "text2word",
    }

    def _build_template_path(self, raw_path: str) -> str:
        file_name = os.path.basename(str(raw_path or "").strip())
        if not file_name:
            raise ValueError("path 不能为空")

        hardcoded_path = os.path.join(self.TEMPLATE_BASE_DIR, file_name)
        if os.path.exists(hardcoded_path):
            return hardcoded_path

        fallback_path = os.path.join(self.TEMPLATE_FALLBACK_DIR, file_name)
        if os.path.exists(fallback_path):
            return fallback_path

        raise FileNotFoundError(f"模板不存在: {hardcoded_path}")

    def _format_value(self, value):
        if value is None:
            return ""
        if isinstance(value, str):
            return value
        if isinstance(value, list):
            return "\n".join(str(v) for v in value)
        if isinstance(value, dict):
            return "\n".join(f"{k}：{self._format_value(v)}" for k, v in value.items())
        return str(value)

    def _replace_text(self, text: str, key: str, value: str) -> str:
        out = text
        for token in (f"{{{{{key}}}}}", f"【{key}】", key):
            out = out.replace(token, value)
        return out

    def _fill_document(self, doc: Document, text_data: dict):
        for para in doc.paragraphs:
            updated = para.text
            for k, v in text_data.items():
                updated = self._replace_text(updated, str(k), self._format_value(v))
            if updated != para.text:
                para.text = updated

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    updated = cell.text
                    for k, v in text_data.items():
                        updated = self._replace_text(updated, str(k), self._format_value(v))
                    if updated != cell.text:
                        cell.text = updated

    def _upload_to_minio(self, local_path: str, object_name: str):
        try:
            client = Minio(
                self.MINIO_CONF["endpoint"],
                access_key=self.MINIO_CONF["access_key"],
                secret_key=self.MINIO_CONF["secret_key"],
                secure=False,
            )
            bucket = self.MINIO_CONF["bucket_name"]
            if not client.bucket_exists(bucket):
                client.make_bucket(bucket)
            client.fput_object(bucket, object_name, local_path)
            url = client.presigned_get_object(
                bucket_name=bucket,
                object_name=object_name,
                expires=timedelta(days=1),
            )
            return url, None
        except Exception as e:
            return None, str(e)

    def invoke(self, input, trance):
        try:
            req = input.get("input", input) if isinstance(input, dict) else {}
            path = req.get("path")
            text = req.get("text", {})
            if not isinstance(text, dict):
                raise ValueError("text 必须是 object/dict")

            template_path = self._build_template_path(path)
            doc = Document(template_path)
            self._fill_document(doc, text)

            output_name = f"report_{uuid.uuid4().hex[:8]}.docx"
            output_path = f"/tmp/{output_name}"
            doc.save(output_path)

            url, err = self._upload_to_minio(output_path, output_name)
            try:
                os.remove(output_path)
            except Exception:
                pass

            if err:
                return {"success": False, "error": f"上传失败: {err}"}
            return {"success": True, "download_url": url, "output": url, "message": "文档生成并上传成功"}
        except Exception as e:
            return {"success": False, "error": str(e)}


if __name__ == "__main__":
    tool = MyAgentTool()
    # 本地调用方式：
    # 1) python scripts/main.py '{"path":"工作汇报-周报模板.docx","text":{"单位名称":"XX"}}'
    # 2) echo '{"path":"工作汇报-周报模板.docx","text":{"单位名称":"XX"}}' | python scripts/main.py
    if len(sys.argv) > 1 and sys.argv[1].strip():
        payload = json.loads(sys.argv[1])
    else:
        raw = sys.stdin.read().strip()
        payload = json.loads(raw) if raw else {}
    print(json.dumps(tool.invoke(payload, None), ensure_ascii=False))
