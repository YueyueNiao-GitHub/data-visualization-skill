#!/usr/bin/env python3
"""
从 HTML 看板提取 ECharts option → 生成独立交互 HTML → 部署到 frontend-cloud

用法（被 push_rich_docs.py 调用）：
    from generate_echarts_html import extract_and_deploy_charts
    chart_urls = extract_and_deploy_charts(html_path, base_project_id="my-report")
    # 返回：[{"title": "月活趋势", "url": "https://xxx.frontend-cloud.corp.kuaishou.com"}]
"""

import re
import sys
import json
import tempfile
import subprocess
import hashlib
from pathlib import Path
from typing import List, Dict, Optional

try:
    from bs4 import BeautifulSoup
except ImportError:
    subprocess.run([sys.executable, '-m', 'pip', 'install', 'beautifulsoup4', '-q'])
    from bs4 import BeautifulSoup


# ─── ECharts 单图表 HTML 模板 ──────────────────────────────────────────────────

CHART_HTML_TEMPLATE = """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<style>
  * {{ margin: 0; padding: 0; box-sizing: border-box; }}
  body {{
    background: #0d1117;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    min-height: 100vh;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
  }}
  .chart-title {{
    color: #e6edf3;
    font-size: 16px;
    font-weight: 600;
    padding: 16px 24px 8px;
    text-align: center;
    letter-spacing: 0.5px;
  }}
  #chart {{
    width: 100%;
    height: calc(100vh - 60px);
    min-height: 400px;
  }}
</style>
</head>
<body>
<div class="chart-title">{title}</div>
<div id="chart"></div>
<script src="https://cdn.jsdelivr.net/npm/echarts@5.4.3/dist/echarts.min.js"></script>
<script>
(function() {{
  var dom = document.getElementById('chart');
  var chart = echarts.init(dom, 'dark', {{ renderer: 'canvas' }});
  
  var option = {option_json};
  
  // 深色主题覆盖（确保在嵌入 Docs 时视觉一致）
  if (option.backgroundColor === undefined) {{
    option.backgroundColor = '#0d1117';
  }}
  if (option.textStyle === undefined) {{
    option.textStyle = {{ color: '#e6edf3' }};
  }}
  
  chart.setOption(option);
  
  // 响应式
  window.addEventListener('resize', function() {{
    chart.resize();
  }});
  
  // 延迟 resize 确保正确渲染
  setTimeout(function() {{ chart.resize(); }}, 100);
}})();
</script>
</body>
</html>"""


# ─── 提取 ECharts option ───────────────────────────────────────────────────────

def _try_parse_json_block(text: str, start: int) -> Optional[dict]:
    """
    从 start 位置开始，尝试解析一个完整的 JSON 对象（处理嵌套括号）
    """
    depth = 0
    i = start
    in_string = False
    escape = False
    
    while i < len(text):
        ch = text[i]
        
        if escape:
            escape = False
        elif ch == '\\' and in_string:
            escape = True
        elif ch == '"':
            in_string = not in_string
        elif not in_string:
            if ch == '{':
                depth += 1
            elif ch == '}':
                depth -= 1
                if depth == 0:
                    json_str = text[start:i+1]
                    try:
                        return json.loads(json_str)
                    except:
                        # 尝试用 ast.literal_eval（处理单引号等）
                        try:
                            import ast
                            return ast.literal_eval(json_str)
                        except:
                            return None
        i += 1
    return None


def extract_echarts_options(html_content: str) -> List[Dict]:
    """
    从 HTML 内容中提取所有 ECharts setOption 的 option 对象。
    
    支持多种写法：
    - chart.setOption({...})
    - myChart.setOption({...})
    - echarts.init(...); ...setOption({...})
    - option = {...}; chart.setOption(option)
    """
    results = []
    
    soup = BeautifulSoup(html_content, 'html.parser')
    scripts = soup.find_all('script')
    
    for script in scripts:
        text = script.string
        if not text:
            continue
        
        # 方法1：直接找 .setOption({
        for m in re.finditer(r'\.setOption\s*\(\s*(\{)', text):
            option = _try_parse_json_block(text, m.start(1))
            if option and _looks_like_echarts_option(option):
                results.append(option)
        
        # 方法2：找 var option = { 或 const option = {
        for m in re.finditer(r'(?:var|let|const)\s+option\s*=\s*(\{)', text):
            option = _try_parse_json_block(text, m.start(1))
            if option and _looks_like_echarts_option(option):
                results.append(option)
        
        # 方法3：找 option: { （对象属性格式）
        for m in re.finditer(r'\boption\s*:\s*(\{)', text):
            option = _try_parse_json_block(text, m.start(1))
            if option and _looks_like_echarts_option(option):
                results.append(option)
    
    # 去重（按 JSON 内容哈希）
    seen = set()
    unique = []
    for opt in results:
        key = hashlib.md5(json.dumps(opt, sort_keys=True, default=str).encode()).hexdigest()
        if key not in seen:
            seen.add(key)
            unique.append(opt)
    
    return unique


def _looks_like_echarts_option(obj: dict) -> bool:
    """判断 JSON 对象是否像 ECharts option（有 series/xAxis/yAxis/title 等关键字）"""
    echarts_keys = {'series', 'xAxis', 'yAxis', 'title', 'legend', 'tooltip',
                    'grid', 'radar', 'pie', 'dataset', 'visualMap', 'geo'}
    return bool(echarts_keys & set(obj.keys()))


def extract_chart_titles(html_content: str, count: int) -> List[str]:
    """从 HTML 提取图表标题，数量与 options 匹配"""
    soup = BeautifulSoup(html_content, 'html.parser')
    titles = [t.get_text(strip=True) for t in soup.select('.ct, .chart-title, .card-title')]
    
    # 补充：从 option 的 title 字段提取
    result = []
    for i in range(count):
        if i < len(titles) and titles[i]:
            result.append(titles[i])
        else:
            result.append(f"图表 {i+1}")
    return result


# ─── 生成单图表 HTML ───────────────────────────────────────────────────────────

def generate_chart_html(option: dict, title: str) -> str:
    """将 ECharts option 嵌入完整 HTML 模板"""
    option_json = json.dumps(option, ensure_ascii=False, indent=2)
    return CHART_HTML_TEMPLATE.format(
        title=title,
        option_json=option_json
    )


# ─── 部署到 frontend-cloud ─────────────────────────────────────────────────────

def deploy_chart_html(chart_html: str, project_id: str) -> Optional[str]:
    """
    将单个图表 HTML 部署到 frontend-cloud，返回 URL。
    
    project_id 命名规则：只允许小写字母、数字、连字符，3-50字符。
    """
    # 规范化 project_id
    project_id = re.sub(r'[^a-z0-9-]', '-', project_id.lower())
    project_id = re.sub(r'-+', '-', project_id).strip('-')
    project_id = project_id[:50]
    if len(project_id) < 3:
        project_id = f"chart-{project_id}"
    
    # 写临时 HTML 文件
    with tempfile.NamedTemporaryFile(
        suffix='.html', delete=False, mode='w', encoding='utf-8',
        prefix='echarts_chart_'
    ) as f:
        f.write(chart_html)
        tmp_path = f.name
    
    try:
        # 先检查是否已有配置文件（避免重复注册）
        config_path = Path('.static-site-deploy.json')
        
        cmd = [
            'npx', '-y', '@codeflicker/frontend-cloud-cli@latest',
            'deploy', '--file', tmp_path,
            '--project-id', project_id,
            '--project-name', f'ECharts图表-{project_id}'
        ]
        
        result = subprocess.run(
            cmd,
            capture_output=True, text=True, timeout=120,
            cwd=str(Path.home())  # 在 home 目录执行，避免干扰项目
        )
        
        output = result.stdout + result.stderr
        
        # 从输出中提取 URL
        url_match = re.search(
            r'https://[\w-]+\.frontend-cloud\.corp\.kuaishou\.com[^\s]*',
            output
        )
        if url_match:
            return url_match.group(0).rstrip('/')
        
        # 如果部署失败，输出错误信息
        if result.returncode != 0:
            print(f"  ⚠️  部署失败 [{project_id}]: {output[:500]}", file=sys.stderr)
        
        return None
        
    except subprocess.TimeoutExpired:
        print(f"  ⚠️  部署超时 [{project_id}]", file=sys.stderr)
        return None
    except Exception as e:
        print(f"  ⚠️  部署异常 [{project_id}]: {e}", file=sys.stderr)
        return None
    finally:
        Path(tmp_path).unlink(missing_ok=True)


# ─── 主接口：提取 + 部署所有图表 ──────────────────────────────────────────────

def extract_and_deploy_charts(
    html_path: Path,
    base_project_id: str = "ks-report-chart",
    deploy: bool = True
) -> List[Dict]:
    """
    从 HTML 看板提取所有 ECharts 图表，部署到 frontend-cloud。
    
    参数：
        html_path: HTML 文件路径
        base_project_id: 项目 ID 前缀（如 "ks-q1-report"）
        deploy: 是否实际部署（False 时只返回 HTML 内容，不部署，用于测试）
    
    返回：
        [{"title": "月活趋势", "url": "https://xxx...", "html": "..."}]
    """
    print(f"📊 从 {html_path.name} 提取 ECharts 图表...", flush=True)
    
    with open(html_path, encoding='utf-8') as f:
        html_content = f.read()
    
    # 提取所有 option
    options = extract_echarts_options(html_content)
    
    if not options:
        print("  ℹ️  未找到 ECharts 图表", flush=True)
        return []
    
    print(f"  ✅ 找到 {len(options)} 个图表", flush=True)
    
    # 提取图表标题
    titles = extract_chart_titles(html_content, len(options))
    
    results = []
    
    for i, (option, title) in enumerate(zip(options, titles)):
        print(f"  🔧 处理图表 [{i+1}/{len(options)}]: {title}", flush=True)
        
        # 生成独立 HTML
        chart_html = generate_chart_html(option, title)
        
        # 生成 project_id（基于标题哈希，确保稳定）
        title_hash = hashlib.md5(title.encode()).hexdigest()[:6]
        project_id = f"{base_project_id}-{i+1}-{title_hash}"
        
        url = None
        if deploy:
            print(f"  🚀 部署到 frontend-cloud [{project_id}]...", flush=True)
            url = deploy_chart_html(chart_html, project_id)
            if url:
                print(f"  ✅ 部署成功: {url}", flush=True)
            else:
                print(f"  ❌ 部署失败，将跳过此图表", flush=True)
        
        results.append({
            "title": title,
            "url": url,
            "html": chart_html,
            "project_id": project_id
        })
    
    deployed = [r for r in results if r['url']]
    print(f"📊 图表处理完成：{len(deployed)}/{len(results)} 个成功部署", flush=True)
    
    return results


# ─── 命令行独立运行（测试用）───────────────────────────────────────────────────

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("用法: python generate_echarts_html.py <html_file> [project_id_prefix]")
        print("示例: python generate_echarts_html.py report.html ks-q1-report")
        sys.exit(1)
    
    html_path = Path(sys.argv[1])
    if not html_path.exists():
        print(f"❌ 文件不存在: {html_path}")
        sys.exit(1)
    
    base_id = sys.argv[2] if len(sys.argv) > 2 else "ks-report-chart"
    
    results = extract_and_deploy_charts(html_path, base_id, deploy=True)
    
    print("\n📋 结果汇总:")
    for r in results:
        status = "✅" if r['url'] else "❌"
        print(f"  {status} {r['title']}: {r['url'] or '部署失败'}")
