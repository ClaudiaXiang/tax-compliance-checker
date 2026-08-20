import os
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import JSONResponse, HTMLResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
import io
import re
from typing import Optional
from dashscope import Generation
from docx import Document
import PyPDF2
import openpyxl
import csv

app = FastAPI(title="企业财报智能合规检查系统")

# 跨域配置
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# API Key
DASHSCOPE_API_KEY = "sk-ws-H.EEHELXP.Ha3J.MEUCIQDmq4-ydf-nzfzW7Jfyio4vnAhXMmdyXnggdeZgoTBAKAIgR2a1RSczLnr4FC904vg5FQ9C6hb_LqZFeS4d81keoFM"

# 数据模型
class CheckRequest(BaseModel):
    company_name: str
    industry: str
    revenue: float
    cost: float
    profit: float
    declared_tax: float
    tax_payable: float

# 合规检查器
class ComplianceChecker:
    def __init__(self):
        self.corporate_tax_rate = 0.25
        self.vat_rates = {"制造业": 0.13, "零售业": 0.13, "服务业": 0.06, "科技": 0.13, "房地产": 0.09}

    def check(self, company_name, industry, revenue, cost, profit, declared_tax, tax_payable):
        issues = []
        score = 100

        calc_profit = revenue - cost
        if abs(calc_profit - profit) > max(revenue * 0.01, 1):
            issues.append(f"⚠️ 数据逻辑异常：收入({revenue}) - 成本({cost}) = {calc_profit:.2f}，与申报利润({profit})不符")
            score -= 20

        if tax_payable > 0:
            diff = abs(tax_payable - declared_tax)
            if diff > tax_payable * 0.05:
                issues.append(f"⚠️ 税务申报风险：应纳税{tax_payable:.2f}万，申报{declared_tax:.2f}万，差异{diff:.2f}万")
                score -= 15

        if revenue > 0:
            cost_ratio = cost / revenue
            if cost_ratio < 0.1:
                issues.append(f"⚠️ 成本率过低({cost_ratio:.2%})，可能存在少计成本风险")
                score -= 12
            elif cost_ratio > 0.95:
                issues.append(f"⚠️ 成本率过高({cost_ratio:.2%})，利润空间极小")
                score -= 12

        risk = "LOW" if score >= 85 else ("MEDIUM" if score >= 70 else "HIGH")
        suggestions = self._get_ai_suggestions(company_name, industry, revenue, cost, profit, issues)

        return {
            "company_name": company_name,
            "industry": industry,
            "risk_level": risk,
            "score": score,
            "issues": issues if issues else ["✓ 未发现明显风险"],
            "suggestions": suggestions,
            "tax_payable": round(tax_payable, 2),
            "declared_tax": round(declared_tax, 2),
            "vat_rate": self.vat_rates.get(industry, 0.13),
            "revenue": round(revenue, 2),
            "cost": round(cost, 2),
            "profit": round(profit, 2)
        }

    def _get_ai_suggestions(self, name, ind, rev, cost, prof, issues):
        try:
            text = "\n".join(issues) if issues else "财务数据健康"
            prompt = f"""你是一位资深税务顾问。
企业：{name} ({ind})
数据：收入{rev}万，成本{cost}万，利润{prof}万。
诊断：{text}
请给出3条具体、专业的改进建议。每条建议一行。"""

            resp = Generation.call(
                api_key=DASHSCOPE_API_KEY,
                model="qwen-plus",
                messages=[{"role": "user", "content": prompt}],
                max_tokens=500
            )
            if resp.status_code == 200:
                lines = [l.strip() for l in resp.output.text.split('\n') if l.strip() and len(l.strip()) > 5]
                return lines[:3]
            return ["建议咨询专业税务顾问"]
        except Exception as e:
            print(f"AI Error: {e}")
            return ["AI服务暂时不可用，建议人工咨询"]

checker = ComplianceChecker()

# ============ API 端点 ============

@app.post("/api/check-json")
async def check_json(data: CheckRequest):
    """手动输入检查"""
    result = checker.check(
        data.company_name,
        data.industry,
        data.revenue,
        data.cost,
        data.profit,
        data.declared_tax,
        data.tax_payable
    )
    return result

@app.post("/api/upload-file")
async def upload_file(
    file: UploadFile = File(...),
    company_name: str = Form("未知公司")
):
    """文件上传检查 - 支持 CSV, Excel, Word, PDF"""
    try:
        contents = await file.read()
        filename = file.filename.lower()
        
        if filename.endswith('.csv'):
            result = parse_csv(contents, company_name)
        elif filename.endswith(('.xlsx', '.xls')):
            result = parse_excel(contents, company_name)
        elif filename.endswith('.docx'):
            result = parse_word(contents, company_name)
        elif filename.endswith('.pdf'):
            result = parse_pdf(contents, company_name)
        else:
            raise HTTPException(400, f"不支持的格式: {filename}")

        if "error" in result:
            raise HTTPException(400, result["error"])
        
        result["upload_success"] = True
        return result
    except Exception as e:
        raise HTTPException(500, f"文件处理失败: {str(e)}")

# ============ 解析函数 ============

def parse_csv(data: bytes, company_name: str):
    try:
        text = data.decode('utf-8', errors='ignore')
        lines = [l.strip() for l in text.split('\n') if l.strip()]
        if len(lines) < 2:
            return {"error": "CSV内容不足"}
        
        headers = [h.strip() for h in lines[0].split(',')]
        values = [v.strip() for v in lines[1].split(',')]
        d = {headers[i]: float(values[i]) for i in range(min(len(headers), len(values)))}
        return extract_and_check(d, company_name)
    except Exception as e:
        return {"error": f"CSV解析失败: {str(e)}"}

def parse_excel(data: bytes, company_name: str):
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data))
        ws = wb.active
        d = {}
        for row in ws.iter_rows(min_row=1, max_row=10, values_only=True):
            if row[0] and isinstance(row[0], str):
                key = row[0].strip()
                val = row[1]
                if val is not None:
                    try:
                        d[key] = float(val)
                    except:
                        pass
        if not d:
            return {"error": "Excel中未找到有效数据"}
        return extract_and_check(d, company_name)
    except Exception as e:
        return {"error": f"Excel解析失败: {str(e)}"}

def parse_word(data: bytes, company_name: str):
    try:
        doc = Document(io.BytesIO(data))
        d = {}
        for table in doc.tables:
            for row in table.rows:
                if len(row.cells) >= 2:
                    k = row.cells[0].text.strip()
                    v = row.cells[1].text.strip()
                    if k and v:
                        try:
                            d[k] = float(v)
                        except:
                            pass
        if not d:
            return {"error": "Word中未找到财务数据表格"}
        return extract_and_check(d, company_name)
    except Exception as e:
        return {"error": f"Word解析失败: {str(e)}"}

def parse_pdf(data: bytes, company_name: str):
    try:
        reader = PyPDF2.PdfReader(io.BytesIO(data))
        text = ""
        for page in reader.pages:
            extracted = page.extract_text()
            if extracted:
                text += extracted
        
        if not text:
            return {"error": "PDF无法提取文本（可能是扫描版）"}

        d = {}
        lines = text.split('\n')
        for line in lines:
            if '收入' in line:
                nums = re.findall(r'\d+\.?\d*', line)
                if nums:
                    d['收入'] = float(nums[-1])
            elif '成本' in line:
                nums = re.findall(r'\d+\.?\d*', line)
                if nums:
                    d['成本'] = float(nums[-1])
            elif '利润' in line:
                nums = re.findall(r'\d+\.?\d*', line)
                if nums:
                    d['利润'] = float(nums[-1])
        
        if '收入' not in d:
            return {"error": "PDF中未找到'收入'相关数据"}
        return extract_and_check(d, company_name)
    except Exception as e:
        return {"error": f"PDF解析失败: {str(e)}"}

def extract_and_check(d: dict, company_name: str):
    try:
        ind = d.get('行业', d.get('industry', '其他'))
        rev = d.get('收入', d.get('revenue', 0))
        cost = d.get('成本', d.get('cost', 0))
        prof = d.get('利润', d.get('profit', rev - cost))
        tax = prof * 0.25
        
        result = checker.check(company_name, str(ind), rev, cost, prof, tax, tax)
        result['extracted_data'] = {
            'industry': str(ind),
            'revenue': rev,
            'cost': cost,
            'profit': prof,
            'tax_payable': tax
        }
        return result
    except Exception as e:
        return {"error": f"数据提取失败: {str(e)}"}

# ============ 静态页面 ============
@app.get("/", response_class=HTMLResponse)
async def get_index():
    try:
        with open("index.html", "r", encoding="utf-8") as f:
            return f.read()
    except:
        return HTMLResponse("<h1>请将 index.html 放在同一目录下</h1>")

@app.get("/legal-basis", response_class=HTMLResponse)
async def get_legal():
    html = """
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>法律依据</title>
    <style>
        body{font-family:sans-serif;background:#FFFCF5;min-height:100vh;padding:20px;margin:0;}
        .box{max-width:800px;margin:0 auto;background:#FFFFFF;padding:40px;border-radius:15px;box-shadow:0 20px 60px rgba(0,0,0,0.25);}
        .header{background:#C8102E;color:white;padding:30px 40px;text-align:center;border-radius:15px 15px 0 0;margin:-40px -40px 30px -40px;}
        .header h1{margin:0;font-size:28px;}
        .header p{margin:5px 0 0 0;opacity:0.9;font-size:14px;}
        .item{border-left:4px solid #C8102E;background:#FFFCF8;padding:15px 20px;margin:20px 0;border-radius:5px;}
        .item h3{margin:0 0 8px 0;color:#C8102E;}
        .item p{margin:5px 0;color:#555;}
        a{color:#C8102E;text-decoration:none;font-weight:600;}
        a:hover{text-decoration:underline;}
        .btn{background:#C8102E;color:#fff;padding:10px 30px;border:none;border-radius:5px;cursor:pointer;font-size:16px;}
        .btn:hover{background:#A0152A;}
        .disclaimer{margin-top:30px;padding-top:20px;border-top:2px solid #eee;color:#999;font-size:14px;text-align:center;}
    </style>
</head>
<body>
    <div class="box">
        <div class="header">
            <h1>📋 法律依据</h1>
            <p>本系统所使用的税收政策与法律文件</p>
        </div>
        <div class="item">
            <h3>📜 中华人民共和国增值税法</h3>
            <p>2026年1月1日施行</p>
            <a href="https://fgk.chinatax.gov.cn/zcfgk/c100009/c5237365/content.html" target="_blank">查看原文 →</a>
        </div>
        <div class="item">
            <h3>📜 中华人民共和国企业所得税法</h3>
            <p>2018年修正</p>
            <a href="https://fgk.chinatax.gov.cn/zcfgk/c100009/c5193018/content.html" target="_blank">查看原文 →</a>
        </div>
        <div class="item" style="border-left-color:#999;">
            <h3 style="color:#999;">⚠️ 免责声明</h3>
            <p>本系统基于公开法律文件开发，仅供参考，不构成专业税务建议。</p>
        </div>
        <button class="btn" onclick="window.location.href='/'">返回首页</button>
        <div class="disclaimer">© 2026 企业财报智能合规检查系统 · 仅供学习研究使用</div>
    </div>
</body>
</html>
    """
    return HTMLResponse(html)

@app.post("/api/chat")
async def chat(request: dict):
    """AI对话接口"""
    try:
        context = request.get("context", {})
        question = request.get("question", "")
        
        if not question:
            return {"error": "请输入问题"}
        
        # 构建提示词
        prompt = f"""你是一位专业的税务顾问，正在为以下企业提供咨询服务：

企业名称：{context.get('company_name', '未知')}
行业：{context.get('industry', '未知')}
营业收入：{context.get('revenue', 0)}万元
营业成本：{context.get('cost', 0)}万元
利润：{context.get('profit', 0)}万元

用户的问题：{question}

请基于以上企业数据和税务专业知识，给出清晰、专业、有建设性的回答。回答应简洁明了，不超过500字。"""

        response = Generation.call(
            api_key=DASHSCOPE_API_KEY,
            model="qwen-plus",
            messages=[{"role": "user", "content": prompt}],
            max_tokens=600
        )

        if response.status_code == 200:
            return {"answer": response.output.text}
        else:
            return {"error": "AI服务暂时不可用，请稍后重试"}

    except Exception as e:
        print(f"Chat Error: {e}")
        return {"error": str(e)}
    
if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run(app, host="0.0.0.0", port=port)