from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
import pandas as pd
import json
from typing import List, Dict, Any
import io

app = FastAPI(title="企业财报智能合规检查系统")

# 跨域配置
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# 数据模型
class FinancialData(BaseModel):
    company_name: str
    industry: str
    revenue: float
    cost: float
    profit: float
    declared_tax: float
    tax_payable: float

class ComplianceResult(BaseModel):
    risk_level: str
    issues: List[str]
    score: float
    suggestions: List[str]

# 合规检查引擎
class ComplianceChecker:
    def __init__(self):
        self.industry_margins = {
            "制造业": 0.15,
            "零售业": 0.08,
            "服务业": 0.12,
            "科技": 0.25,
            "房地产": 0.20
        }
    
    def check(self, data: FinancialData) -> ComplianceResult:
        issues = []
        score = 100
        
        # 检查1：数据逻辑一致性
        calculated_profit = data.revenue - data.cost
        if abs(calculated_profit - data.profit) > data.revenue * 0.01:
            issues.append(f"数据异常：收入-成本与利润不匹配 (计算值: {calculated_profit:.2f}万, 申报值: {data.profit:.2f}万)")
            score -= 20
        
        # 检查2：税务申报合规
        tax_diff = abs(data.tax_payable - data.declared_tax)
        if tax_diff > data.tax_payable * 0.05:
            issues.append(f"税务风险：应纳税与申报税差异较大 (差异: {tax_diff:.2f}万)")
            score -= 15
        
        # 检查3：利润率合理性
        if data.revenue > 0:
            profit_margin = data.profit / data.revenue
            expected_margin = self.industry_margins.get(data.industry, 0.15)
            
            if profit_margin < expected_margin * 0.5:
                issues.append(f"预警：利润率异常低于行业平均 ({profit_margin:.2%} vs {expected_margin:.2%})")
                score -= 15
            elif profit_margin > expected_margin * 2:
                issues.append(f"预警：利润率异常高于行业平均 ({profit_margin:.2%} vs {expected_margin:.2%})")
                score -= 10
        
        # 检查4：成本合理性
        if data.revenue > 0:
            cost_ratio = data.cost / data.revenue
            if cost_ratio < 0.2 or cost_ratio > 0.9:
                issues.append(f"异常：成本率不合理 ({cost_ratio:.2%})")
                score -= 10
        
        # 确定风险等级
        if score >= 90:
            risk_level = "LOW"
        elif score >= 70:
            risk_level = "MEDIUM"
        else:
            risk_level = "HIGH"
        
        # 生成建议
        suggestions = self._generate_suggestions(data, issues)
        
        return ComplianceResult(
            risk_level=risk_level,
            issues=issues if issues else ["未发现明显风险"],
            score=score,
            suggestions=suggestions
        )
    
    def _generate_suggestions(self, data: FinancialData, issues: List[str]) -> List[str]:
        suggestions = []
        
        if not issues or issues[0] == "未发现明显风险":
            suggestions.append("✓ 财务数据健康，继续保持合规管理")
        else:
            if "数据异常" in str(issues):
                suggestions.append("📋 检查财务凭证，确保收入、成本数据完整")
            if "税务风险" in str(issues):
                suggestions.append("📊 建议进行税务调整申报或咨询税务顾问")
            if "利润率异常" in str(issues):
                suggestions.append("💡 分析利润率异常原因，优化成本结构")
            if "成本率" in str(issues):
                suggestions.append("🔍 审查成本构成，确保分类准确")
        
        return suggestions

# 初始化检查器
checker = ComplianceChecker()

# API端点
@app.post("/api/check")
async def check_compliance(file: UploadFile = File(...)):
    """接收Excel文件并进行合规检查"""
    try:
        # 读取上传的文件
        contents = await file.read()
        df = pd.read_excel(io.BytesIO(contents))
        
        # 处理数据
        results = []
        for idx, row in df.iterrows():
            data = FinancialData(
                company_name=str(row.get('公司名称', f'企业{idx+1}')),
                industry=str(row.get('行业', '其他')),
                revenue=float(row.get('收入', 0)),
                cost=float(row.get('成本', 0)),
                profit=float(row.get('利润', 0)),
                declared_tax=float(row.get('申报税', 0)),
                tax_payable=float(row.get('应纳税', 0))
            )
            
            result = checker.check(data)
            results.append({
                "company_name": data.company_name,
                "risk_level": result.risk_level,
                "score": result.score,
                "issues": result.issues,
                "suggestions": result.suggestions
            })
        
        return JSONResponse({
            "success": True,
            "data": results,
            "total": len(results)
        })
    
    except Exception as e:
        return JSONResponse(
            status_code=400,
            content={"success": False, "error": str(e)}
        )

@app.post("/api/check-json")
async def check_compliance_json(data: FinancialData):
    """接收JSON数据并进行合规检查"""
    result = checker.check(data)
    return {
        "company_name": data.company_name,
        "risk_level": result.risk_level,
        "score": result.score,
        "issues": result.issues,
        "suggestions": result.suggestions
    }

@app.get("/")
async def root():
    return {"message": "企业财报智能合规检查系统已就绪"}

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)