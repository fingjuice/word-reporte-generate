import sys, os, json, uuid
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

class SmartReporterTool:
    def __init__(self):
        # 预留 MinIO 配置接口
        self.minio_conf = {            
            "endpoint": "10.26.40.75:8443",
            "access_key": "f7K2ENcChdvHjPVHGuQQ",
            "secret_key": "faBeOglTD9YxBrAqf39A0v9L0QOSQ0eS9YY9x5yu",
            "bucket_name": "text2word"}

    def template_retriever(self, report_type):
        """Skill 1: 模板检索逻辑"""
        try:
            kb_path = os.path.join("knowledge_base", "template_map.json")
            with open(kb_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
            for t in config["templates"]:
                if t["type"] == report_type or any(tag in report_type for tag in t["tags"]):
                    return t
            return {"error": "未找到匹配模板"}
        except Exception as e:
            return {"error": str(e)}

    def word_document_generator(self, folder_full_id, path, text):
        """Skill 2: 文档生成逻辑"""
        try:
            if not os.path.exists(path):
                return {"success": False, "error": f"模板文件未找到: {path}"}
            
            doc = Document(path)
            self._fill_headers(doc, text)
            self._fill_body(doc, text)
            
            output_name = f"report_{uuid.uuid4().hex[:8]}.docx"
            doc.save(output_name)
            return {"success": True, "download_url": f"local://{output_name}"}
        except Exception as e:
            return {"success": False, "error": str(e)}

    def _fill_headers(self, doc, text):
        target = "单位名称 作者"
        content = text.get(target, f"{text.get('单位名称', 'XX单位')} {text.get('作者', 'XX')}")
        for p in doc.paragraphs:
            if target in p.text:
                p.text = p.text.replace(target, content).replace("（", "").replace("）", "")
                self._apply_style(p)

    def _fill_body(self, doc, text):
        for p in doc.paragraphs:
            for k, v in text.items():
                if k in p.text:
                    # 查找“正文内容”占位符并替换
                    idx = self._get_para_index(doc, p)
                    if idx != -1 and idx + 1 < len(doc.paragraphs):
                        target_p = doc.paragraphs[idx+1]
                        if "正文内容" in target_p.text:
                            target_p.text = str(v)
                            self._apply_style(target_p)

    def _apply_style(self, p):
        for run in p.runs:
            run.font.name = '仿宋'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
            run.font.size = Pt(16)

    def _get_para_index(self, doc, p):
        for i, para in enumerate(doc.paragraphs):
            if para == p: return i
        return -1

if __name__ == "__main__":
    # 模拟命令行调用
    if len(sys.argv) > 1:
        tool_name = sys.argv[1]
        params = json.loads(sys.stdin.read())
        reporter = SmartReporterTool()
        if tool_name == "template_retriever":
            print(json.dumps(reporter.template_retriever(**params)))
        elif tool_name == "word_document_generator":
            print(json.dumps(reporter.word_document_generator(**params)))
