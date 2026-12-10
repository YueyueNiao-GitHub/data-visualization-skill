#!/usr/bin/env python3
"""
智能图表推荐系统 v3.2.0
支持层级数据（树图、旭日图、堆叠图）
"""

import numpy as np


def analyze_data_features(labels, values, x_col, y_col, data_structure=None):
    """
    分析数据特征
    
    参数：
        data_structure: 'flat' (一维) | 'hierarchical' (层级) | 'multidim' (多维) | 'pure_numeric' (纯数值) | 'single_kpi' (单指标)
    """
    features = {
        'n_categories': len(labels),
        'has_negative': any(v < 0 for v in values) if values else False,
        'is_time_series': False,
        'is_sequential': False,
        'is_hierarchical': False,
        'is_part_whole': False,  # 部分-整体关系
        'is_pure_numeric': False,  # 纯数值数据
        'is_single_kpi': False,  # 单指标
        'data_structure': data_structure or 'flat',
        'value_range': max(values) - min(values) if values else 0,
        'mean_value': np.mean(values) if values else 0,
        'has_zero': any(v == 0 for v in values) if values else False,
        'all_positive': all(v >= 0 for v in values) if values else True,
    }
    
    # 检测纯数值数据
    if data_structure == 'pure_numeric':
        features['is_pure_numeric'] = True
    
    # 检测单指标数据
    if data_structure == 'single_kpi':
        features['is_single_kpi'] = True
    
    # 检测时间序列
    time_keywords = ['date', 'time', 'month', 'year', 'day', '日期', '时间', '月份', '年份']
    if any(k in x_col.lower() for k in time_keywords):
        features['is_time_series'] = True
    
    # 检测顺序维度
    sequential_keywords = ['rank', 'level', 'grade', 'stage', '等级', '阶段', '排名']
    if any(k in x_col.lower() for k in sequential_keywords):
        features['is_sequential'] = True
    
    # 检测层级维度
    hierarchical_keywords = ['category', 'type', 'class', 'group', '类别', '分类', '类型']
    if any(k in x_col.lower() for k in hierarchical_keywords):
        features['is_hierarchical'] = True
    
    # 检测部分-整体关系（层级数据的关键特征）
    if data_structure == 'hierarchical' and features['all_positive']:
        features['is_part_whole'] = True
    
    return features


def infer_analysis_goal(x_col, y_col, features):
    """推断分析目标"""
    goals = []
    
    # 单指标监控
    if features['is_single_kpi']:
        goals.append('kpi_monitoring')
        return goals  # 单指标场景，只有这一个目标
    
    # 关系分析（纯数值数据）
    if features['is_pure_numeric']:
        goals.append('relationship')
        return goals  # 纯数值数据主要看关系
    
    # 趋势分析
    if features['is_time_series']:
        goals.append('trend')
    
    # 构成分析（层级数据的核心目标）
    if features['is_part_whole'] or (features['is_hierarchical'] and features['all_positive']):
        goals.append('composition')
    
    # 对比分析（通用）
    if not features['is_part_whole']:  # 层级数据主要看构成，不是对比
        goals.append('comparison')
    
    return goals


def generate_charts_for_goal(goal, features, labels, values, x_col, y_col, parent_col=None, child_col=None):
    """为分析目标生成图表推荐"""
    n_cat = features['n_categories']
    charts = []
    
    if goal == 'trend':
        # 趋势分析 → 折线图、面积图
        charts.append({
            'type': 'line',
            'priority': 10,
            'reason': f'时间序列数据，折线图最适合展示趋势',
            'pros': ['清晰展示变化趋势', '易于识别波动', '适合预测', '多系列对比清晰'],
            'cons': ['不适合展示占比', '类别多时可能混乱'],
            'chartjs_support': True,
        })
        charts.append({
            'type': 'area',
            'priority': 9,
            'reason': f'面积图强调变化幅度和累积效果',
            'pros': ['强调变化量', '视觉冲击力强', '适合展示趋势', '填充区域显示总量'],
            'cons': ['多系列堆叠时底层系列难以观察', '不如折线图简洁'],
            'chartjs_support': True,
        })
        
    elif goal == 'composition':
        # 构成分析
        if features['data_structure'] == 'hierarchical':
            # 层级数据 → 树图、旭日图、堆叠图
            if n_cat <= 12:
                charts.append({
                    'type': 'treemap',
                    'priority': 10,
                    'reason': f'层级数据（{parent_col}/{child_col}），树图最直观展示层级和占比',
                    'pros': ['层级关系清晰', '占比一目了然', '空间利用率高', '支持大量数据'],
                    'cons': ['不适合精确数值对比', '层级过多时难以阅读', '需要 ECharts 支持'],
                    'chartjs_support': False,
                    'echarts_support': True,
                })
                charts.append({
                    'type': 'sunburst',
                    'priority': 9,
                    'reason': f'层级数据，旭日图从中心向外展示层级关系',
                    'pros': ['视觉冲击力强', '层级清晰', '适合展示占比', '交互性好'],
                    'cons': ['层级过多时拥挤', '不适合精确对比', '需要 ECharts 支持'],
                    'chartjs_support': False,
                    'echarts_support': True,
                })
                charts.append({
                    'type': 'stackedBar',
                    'priority': 9,
                    'reason': f'堆叠柱状图展示{parent_col}总量及{child_col}构成',
                    'pros': ['展示总量和构成', '易于对比不同组', 'Chart.js 原生支持'],
                    'cons': ['堆叠部分精确对比难', '不如树图直观'],
                    'chartjs_support': True,
                })
        else:
            # 一维数据 → 饼图/环形图
            if n_cat <= 3:
                charts.append({
                    'type': 'doughnut',
                    'priority': 10,
                    'reason': f'{n_cat}个类别，环形图最直观展示占比关系',
                    'pros': ['占比关系一目了然', '视觉美观', '适合少量类别'],
                    'cons': ['类别多时难以阅读', '不适合精确数值对比', '不支持负值'],
                    'chartjs_support': True,
                })
                charts.append({
                    'type': 'pie',
                    'priority': 9,
                    'reason': f'{n_cat}个类别，饼图经典的占比展示方式',
                    'pros': ['最直观的占比展示', '易于理解'],
                    'cons': ['类别多时难以区分', '不适合精确对比'],
                    'chartjs_support': True,
                })
            elif n_cat <= 6:
                charts.append({
                    'type': 'doughnut',
                    'priority': 9,
                    'reason': f'{n_cat}个类别，环形图能展示占比',
                    'pros': ['占比关系清晰', '视觉现代'],
                    'cons': ['类别多时阅读负担增加'],
                    'chartjs_support': True,
                })
            
    elif goal == 'comparison':
        # 对比分析 → 柱状图
        if n_cat <= 5:
            charts.append({
                'type': 'bar',
                'priority': 10,
                'reason': f'{n_cat}个类别，垂直柱状图清晰对比',
                'pros': ['直观对比大小', '精确展示数值', '易于阅读'],
                'cons': ['类别多时可能拥挤', '不展示占比关系'],
                'chartjs_support': True,
            })
        elif n_cat <= 12:
            charts.append({
                'type': 'horizontalBar',
                'priority': 10,
                'reason': f'{n_cat}个类别，水平柱状图适合较多类别',
                'pros': ['标签不重叠', '适合长标签', '便于排序展示'],
                'cons': ['不如垂直柱状图直观'],
                'chartjs_support': True,
            })
        else:
            charts.append({
                'type': 'bar',
                'priority': 8,
                'reason': f'{n_cat}个类别较多，柱状图需注意可读性',
                'pros': ['通用性强'],
                'cons': ['类别过多时拥挤', '建议限制显示数量'],
                'chartjs_support': True,
            })
    
    elif goal == 'relationship':
        # 关系分析 → 散点图、气泡图
        # 纯数值数据，检测维度数量
        n_dims = features.get('n_dimensions', 2)
        
        if n_dims == 2:
            charts.append({
                'type': 'scatter',
                'priority': 10,
                'reason': '2维数值数据，散点图展示变量关系',
                'pros': ['清晰展示相关性', '识别异常值', '发现数据模式'],
                'cons': ['不适合大量数据点', '需要数值类型'],
                'chartjs_support': True,
            })
        elif n_dims == 3:
            charts.append({
                'type': 'bubble',
                'priority': 10,
                'reason': '3维数值数据，气泡图通过大小展示第3维度',
                'pros': ['展示3个变量关系', '直观的多维可视化', '气泡大小映射数值'],
                'cons': ['气泡重叠影响阅读', '不适合精确对比', '数据点不宜过多'],
                'chartjs_support': True,
            })
            charts.append({
                'type': 'scatter',
                'priority': 8,
                'reason': '可退化为散点图（忽略第3维度）',
                'pros': ['简化视图', '聚焦前2维关系'],
                'cons': ['损失第3维度信息'],
                'chartjs_support': True,
            })
        elif n_dims >= 4:
            charts.append({
                'type': 'heatmap',
                'priority': 10,
                'reason': f'{n_dims}维数值数据，热力图展示相关性矩阵',
                'pros': ['一次展示多维关系', '颜色编码直观', '识别强相关变量'],
                'cons': ['需要计算相关性', '不展示原始数据', '需要 Chart.js matrix 插件'],
                'chartjs_support': True,
            })
    
    elif goal == 'kpi_monitoring':
        # KPI 监控 → 仪表盘
        charts.append({
            'type': 'gauge',
            'priority': 10,
            'reason': '单个KPI指标，仪表盘直观展示进度/完成率',
            'pros': ['视觉冲击力强', '进度一目了然', '适合实时监控', '支持目标值对比'],
            'cons': ['只能展示单个指标', '不适合多指标对比', '需要 ECharts 支持'],
            'chartjs_support': False,
            'echarts_support': True,
        })
        # 备选：卡片展示
        charts.append({
            'type': 'kpi_card',
            'priority': 8,
            'reason': 'KPI卡片简洁展示数值',
            'pros': ['极简设计', '易于集成', '无需图表库'],
            'cons': ['缺少视觉化', '不展示进度'],
            'chartjs_support': False,
        })
    
    return charts


def recommend_chart_types(data_context):
    """
    主推荐函数
    
    参数：
        data_context: dict {
            'labels': list,           # 类别标签
            'values': list,           # 数值
            'x_col': str,             # X轴列名
            'y_col': str,             # Y轴列名
            'data_structure': str,    # 'flat' | 'hierarchical' | 'multidim'
            'parent_col': str,        # 父类别列名（层级数据）
            'child_col': str,         # 子类别列名（层级数据）
        }
    
    返回：
        dict {
            'primary': dict,          # 主推荐
            'alternatives': list,     # 备选方案
            'features': dict,         # 数据特征
            'goals': list,            # 分析目标
        }
    """
    labels = data_context.get('labels', [])
    values = data_context.get('values', [])
    x_col = data_context.get('x_col', 'x')
    y_col = data_context.get('y_col', 'y')
    data_structure = data_context.get('data_structure', 'flat')
    parent_col = data_context.get('parent_col')
    child_col = data_context.get('child_col')
    n_dimensions = data_context.get('n_dimensions', 2)  # 新增：纯数值数据的维度数
    
    # 分析数据特征
    features = analyze_data_features(labels, values, x_col, y_col, data_structure)
    
    # 添加维度信息
    features['n_dimensions'] = n_dimensions
    
    # 推断分析目标
    goals = infer_analysis_goal(x_col, y_col, features)
    
    # 为每个目标生成图表
    all_charts = []
    for goal in goals:
        charts = generate_charts_for_goal(goal, features, labels, values, x_col, y_col, parent_col, child_col)
        for chart in charts:
            chart['goal'] = goal
            all_charts.append(chart)
    
    # 去重（相同类型只保留最高优先级）
    seen_types = {}
    for chart in all_charts:
        chart_type = chart['type']
        if chart_type not in seen_types or chart['priority'] > seen_types[chart_type]['priority']:
            seen_types[chart_type] = chart
    
    # 排序
    unique_charts = sorted(seen_types.values(), key=lambda x: x['priority'], reverse=True)
    
    # 返回结果
    result = {
        'primary': unique_charts[0] if unique_charts else None,
        'alternatives': unique_charts[1:3] if len(unique_charts) > 1 else [],
        'features': features,
        'goals': goals,
    }
    
    return result


if __name__ == '__main__':
    # 测试层级数据
    test_data = {
        'labels': ['Laptops', 'Phones', 'Tablets', 'Men', 'Women', 'Kids'],
        'values': [12000, 8000, 5000, 7000, 9000, 4000],
        'x_col': 'subcategory',
        'y_col': 'sales',
        'data_structure': 'hierarchical',
        'parent_col': 'category',
        'child_col': 'subcategory',
    }
    
    result = recommend_chart_types(test_data)
    
    print("=" * 80)
    print("📊 层级数据图表推荐结果")
    print("=" * 80)
    print()
    
    print(f"🥇 主推荐：{result['primary']['type']}")
    print(f"   理由：{result['primary']['reason']}")
    print(f"   优先级：{result['primary']['priority']}/10")
    print(f"   Chart.js支持：{result['primary'].get('chartjs_support', True)}")
    print(f"   ECharts支持：{result['primary'].get('echarts_support', False)}")
    print()
    
    if result['alternatives']:
        print("🔄 备选方案：")
        for i, alt in enumerate(result['alternatives'], 1):
            print(f"   {i}. {alt['type']} (优先级 {alt['priority']}/10)")
            print(f"      {alt['reason']}")
            print(f"      Chart.js: {alt.get('chartjs_support', True)}, ECharts: {alt.get('echarts_support', False)}")
        print()
    
    print(f"📊 数据特征：")
    print(f"   • 数据结构：{result['features']['data_structure']}")
    print(f"   • 类别数量：{result['features']['n_categories']}")
    print(f"   • 层级维度：{result['features']['is_hierarchical']}")
    print(f"   • 部分-整体：{result['features']['is_part_whole']}")
    print()
    print(f"🎯 分析目标：{result['goals']}")
