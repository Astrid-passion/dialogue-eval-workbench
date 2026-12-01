import io
import json
import shutil
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright, expect

ROOT = Path(__file__).parent


@pytest.fixture
def page():
    with sync_playwright() as p:
        browser = p.chromium.launch(executable_path=shutil.which('chromium') or shutil.which('chromium-browser'), headless=True, args=['--no-sandbox', '--disable-dev-shm-usage'])
        page = browser.new_page(accept_downloads=True)
        page.on('dialog', lambda d: d.accept())
        page.goto((ROOT / 'index.html').as_uri())
        yield page
        browser.close()


def click(page, label):
    page.get_by_role('button', name=label, exact=True).click()


def download(page, label):
    with page.expect_download() as result:
        click(page, label)
    return Path(result.value.path()).read_bytes()


def example(page):
    click(page, '数据集')
    click(page, '载入合成示例数据')
    expect(page.locator('#datasetInfo')).to_contain_text('21 条')


def test_synthetic_example_covers_full_review_flow(page):
    example(page)
    data = page.evaluate('state.dataset')
    assert len(data['rows']) == 21
    assert len({row[0] for row in data['rows']}) == 15
    assert data['sourceRows'] == list(range(2, 23))
    assert data['mapping'] == {'session': 0, 'turn': 1, 'query': 2, 'answer': 3, 'question': 4}
    assert any(row[4] for row in data['rows'])
    assert any(not row[4] for row in data['rows'])
    assert any(row[1] == '2' for row in data['rows'])
    assert page.evaluate('state.runs.length') == 0
    click(page, '评测任务')
    page.locator('#limit').fill('21')
    click(page, '创建人工核检批次')
    expect(page.locator('#queueCount')).to_have_text('21 条符合筛选')
    click(page, '人工核检')
    expect(page.locator('#conversation')).to_contain_text('帮我安排一次短途旅行')
    expect(page.locator('#judgmentBody')).to_contain_text('尚未产生AI结果')


def settings(page):
    click(page, '评测标准')
    click(page, '评测任务')
    click(page, '快速配置 DeepSeek')
    assert page.locator('#base').input_value() == 'https://api.deepseek.com/v1'
    assert page.locator('#model').input_value() == 'deepseek-chat'
    page.locator('#base').fill('https://model.example.test/v1')
    page.locator('#model').fill('test-model')
    page.locator('#key').fill('synthetic-test-credential')


def response(verdict='no'):
    return {'verdict': verdict, 'strength': 'none' if verdict == 'no' else 'medium', 'scenario': '一般问答', 'reasons': ['正文已充分回答'], 'slots': [], 'suggested_question': '' if verdict == 'no' else '你从哪里出发？', 'rationale': '测试裁判响应'}


def test_model_request_package_roundtrip_and_excel(page):
    errors = []
    page.on('pageerror', lambda e: errors.append(str(e)))
    example(page)
    settings(page)
    requests = []

    def model(route):
        body = route.request.post_data_json
        requests.append(body)
        route.fulfill(json={'choices': [{'message': {'content': json.dumps(response(), ensure_ascii=False)}}]})

    page.route('https://model.example.test/v1/chat/completions', model)
    click(page, '评测任务')
    page.locator('#limit').fill('2')
    click(page, '创建并开始 AI 评测')
    expect(page.locator('#progress')).to_contain_text('2 / 2 AI完成', timeout=15000)
    assert len(requests) == 2
    first = json.loads(requests[0]['messages'][1]['content'])
    second = json.loads(requests[1]['messages'][1]['content'])
    assert first['history'] == []
    assert '从上海出发' not in json.dumps(first, ensure_ascii=False)
    assert len(second['history']) == 1
    click(page, '人工核检')
    page.locator('#reviewVerdict').select_option('yes')
    page.locator('#reviewNote').fill('=人工备注')
    click(page, '人工核检')
    click(page, '保存人工核检')
    click(page, '人工核检')
    click(page, '配置导出模板')
    page.get_by_label('列名 raw:2', exact=True).fill('用户问题')
    package = download(page, '下载全部评测包')
    assert b'synthetic-test-credential' not in package
    assert b'model.example.test' not in package
    saved = json.loads(package)
    assert saved['runs'][0]['items'][0]['review']['verdict'] == 'yes'
    book = load_workbook(io.BytesIO(download(page, '下载当前批次 Excel')))
    values = list(book.worksheets[0].values)
    headers = values[0]
    assert '用户问题' in headers
    assert values[1][headers.index('人工备注')] == "'=人工备注"
    assert values[3][headers.index('AI是否需要澄清')] is None
    click(page, '清空当前工作区')
    click(page, '数据集')
    page.locator('#package').set_input_files({'name': 'session.json', 'mimeType': 'application/json', 'buffer': package})
    expect(page.locator('#status')).to_contain_text('评测包已恢复')
    assert page.locator('#key').input_value() == ''
    click(page, '评测任务')
    expect(page.locator('#progress')).to_contain_text('1 已核检')
    assert len(requests) == 2
    assert errors == []
    page.reload()
    expect(page.locator('#datasetInfo')).to_have_text('尚未载入数据')


def test_multiple_manual_runs_and_bad_package_atomic(page):
    example(page)
    click(page, '评测任务')
    click(page, '创建人工核检批次')
    click(page, '人工核检')
    click(page, '保存人工核检')
    click(page, '评测标准')
    page.locator('#rubricVersion').fill('v2')
    page.locator('#rubric').fill('修改后的测试标准')
    click(page, '评测任务')
    click(page, '创建人工核检批次')
    expect(page.locator('#runs option')).to_have_count(2)
    click(page, '人工核检')
    data = download(page, '下载全部评测包')
    package = json.loads(data)
    assert [x['rubric']['version'] for x in package['runs']] == ['v1', 'v2']
    assert package['runs'][0]['items'][0]['review'] is not None
    package['runs'][1]['items'][0]['source_row'] = 999
    click(page, '数据集')
    page.locator('#package').set_input_files({'name': 'invalid.json', 'mimeType': 'application/json', 'buffer': json.dumps(package).encode()})
    expect(page.locator('#status')).to_contain_text('结果行号无效')
    expect(page.locator('#runs option')).to_have_count(2)
    package = json.loads(data)
    package['api_key'] = 'forbidden-extra-field'
    page.locator('#package').set_input_files({'name': 'invalid.json', 'mimeType': 'application/json', 'buffer': json.dumps(package).encode()})
    expect(page.locator('#status')).to_contain_text('字段不符合')
    expect(page.locator('#runs option')).to_have_count(2)


def test_upload_duplicate_turns_error_and_no_fake_result(page):
    book = Workbook()
    sheet = book.active
    sheet.append(['行为id', '搜索轮次', 'Query', '气泡内容', '曝光反问词内容'])
    sheet.append(['A', 1, '第一问', '第一答', ''])
    sheet.append(['A', 1, '重复轮次', '第二答', ''])
    sheet.append(['A', 2, '后轮条件', '后轮答案', ''])
    buf = io.BytesIO()
    book.save(buf)
    click(page, '数据集')
    page.locator('#excel').set_input_files({'name': 'sample.xlsx', 'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'buffer': buf.getvalue()})
    expect(page.locator('#datasetInfo')).to_contain_text('3 条')
    click(page, '确认字段映射')
    settings(page)
    bodies = []

    def failing_model(route):
        bodies.append(route.request.post_data_json)
        route.fulfill(status=401, json={'error': 'private upstream message must never be shown'})

    page.route('https://model.example.test/v1/chat/completions', failing_model)
    click(page, '评测任务')
    page.locator('#limit').fill('2')
    click(page, '创建并开始 AI 评测')
    expect(page.locator('#progress')).to_contain_text('2 失败', timeout=15000)
    expect(page.locator('#progress')).to_contain_text('0 / 2 AI完成')
    assert len(json.loads(bodies[1]['messages'][1]['content'])['history']) == 1
    assert '后轮条件' not in json.dumps(bodies, ensure_ascii=False)
    assert 'private upstream message' not in page.locator('body').inner_text()
    page.route('https://model.example.test/v1/chat/completions', lambda route: route.fulfill(json={'choices': [{'message': {'content': json.dumps(response())}}]}))
    click(page, '继续未完成 / 重试失败项')
    expect(page.locator('#progress')).to_contain_text('2 / 2 AI完成', timeout=15000)
    assert page.evaluate('localStorage.length') == 0
    assert page.evaluate('sessionStorage.length') == 0
    page.set_viewport_size({'width': 390, 'height': 844})
    assert page.evaluate('document.documentElement.scrollWidth <= window.innerWidth')
    page.screenshot(path=str(ROOT.parent / 'static-workbench-mobile.png'), full_page=True)


def test_original_layout_analysis_and_strategy(page):
    errors = []
    page.on('pageerror', lambda e: errors.append(str(e)))
    expect(page.locator('.sidebar .nav-item')).to_have_count(7)
    expect(page.locator('h1:visible')).to_have_text('让每一次评测导向策略改进')
    example(page)
    settings(page)
    def model(route):
        body = route.request.post_data_json
        content = '候选Prompt：根据原表第2行，优先澄清关键条件；此策略需同批重评验证。' if 'cases' in json.loads(body['messages'][1]['content']) else json.dumps(response())
        route.fulfill(json={'choices': [{'message': {'content': content}}]})
    page.route('https://model.example.test/v1/chat/completions', model)
    click(page, '评测任务')
    page.locator('#limit').fill('1')
    click(page, '创建并开始 AI 评测')
    expect(page.locator('#taskProgress')).to_contain_text('1 / 1 AI完成')
    click(page, '人工核检')
    expect(page.locator('.review-layout > section')).to_have_count(3)
    expect(page.locator('#conversation')).to_contain_text('短途旅行')
    expect(page.locator('#judgmentBody')).to_contain_text('无需澄清')
    page.locator('#reviewVerdict').select_option('yes')
    click(page, '保存人工核检')
    click(page, '归因分析')
    expect(page.locator('#disagreements')).to_contain_text('短途旅行')
    expect(page.locator('#analysisStats')).to_contain_text('人工改判')
    click(page, '策略与 Prompt')
    click(page, '根据已核检案例生成策略')
    expect(page.locator('#strategies')).to_contain_text('候选Prompt', timeout=15000)
    saved=json.loads(download(page, '下载全部评测包'))
    assert saved['runs'][0]['strategy']['text'].startswith('候选Prompt')
    click(page, '数据集')
    page.locator('#package').set_input_files({'name':'saved.json','mimeType':'application/json','buffer':json.dumps(saved).encode()})
    expect(page.locator('#status')).to_contain_text('评测包已恢复')
    click(page, '策略与 Prompt')
    expect(page.locator('#strategies')).to_contain_text('候选Prompt')
    click(page, '项目概览')
    page.set_viewport_size({'width':1440,'height':1000})
    page.screenshot(path=str(ROOT.parent/'workbench-restored-overview.png'),full_page=True)
    click(page, '人工核检')
    page.screenshot(path=str(ROOT.parent/'workbench-restored-review.png'),full_page=True)
    assert errors == []


def test_usage_guide_opens_and_closes(page):
    click(page, '使用说明')
    expect(page.locator('#guide')).to_be_visible()
    expect(page.locator('#guide')).to_contain_text('推荐使用流程')
    expect(page.locator('#guide')).to_contain_text('JSONL')
    expect(page.locator('#guide')).to_contain_text('API Key')
    page.get_by_role('button', name='关闭使用说明', exact=True).click()
    expect(page.locator('#guide')).not_to_be_visible()


def test_jsonl_connection_regression_and_prompt_comparison(page):
    jsonl = ('{"session":"s1","turn":1,"query":"帮我安排旅行","answer":"可以考虑苏州或杭州 <AskBack>你从哪里出发？</AskBack>"}\n{"session":"s1","turn":2,"query":"从上海出发","answer":"可以考虑苏州。","askback":""}\n').encode()
    click(page, '数据集')
    page.locator('#jsonl').set_input_files({'name': 'cases.jsonl', 'mimeType': 'application/jsonl', 'buffer': jsonl})
    expect(page.locator('#datasetInfo')).to_contain_text('2 条')
    click(page, '评测任务')
    click(page, '快速配置 DeepSeek')
    page.locator('#base').fill('https://model.example.test/v1')
    page.locator('#model').fill('test-model')
    page.locator('#key').fill('synthetic-test-credential')
    page.route('https://model.example.test/v1/models', lambda route: route.fulfill(json={'data': [{'id': 'test-model'}]}))
    page.route('https://model.example.test/v1/chat/completions', lambda route: route.fulfill(json={'choices': [{'message': {'content': json.dumps(response())}}]}))
    click(page, '测试连接')
    expect(page.locator('#connectionState')).to_contain_text('连接成功')
    page.locator('#limit').fill('2')
    click(page, '创建并开始 AI 评测')
    expect(page.locator('#taskProgress')).to_contain_text('2 / 2 AI完成', timeout=15000)
    click(page, '保存当前批次为回归集')
    expect(page.locator('#regressionSummary')).to_contain_text('2 条样本')
    page.locator('#comparisonPanel summary').click()
    page.locator('#baselinePrompt').fill('基线 Prompt')
    page.locator('#candidatePrompt').fill('候选 Prompt：优先识别关键条件')
    click(page, '运行基线 / 候选对比')
    expect(page.locator('#comparisonSummary')).to_contain_text('样本：2')
    saved = json.loads(download(page, '下载全部评测包'))
    assert len(saved['regressionSets']) == 1
    assert saved['runs'][0]['comparison']['candidatePrompt'] == '候选 Prompt：优先识别关键条件'
    assert b'synthetic-test-credential' not in json.dumps(saved, ensure_ascii=False).encode()


def test_quality_run_package_and_excel(page):
    example(page)
    settings(page)
    requests = []

    def model(route):
        body = route.request.post_data_json
        requests.append(body)
        scores = {
            'askback_clarify': {'score': 0, 'reason': '要求用户补充条件'},
            'askback_repeat': {'score': 1, 'reason': '带来新信息'},
        }
        route.fulfill(json={'choices': [{'message': {'content': json.dumps(scores, ensure_ascii=False)}}]})

    page.route('https://model.example.test/v1/chat/completions', model)
    page.locator('#limit').fill('4')
    click(page, '创建并评测反问质量')
    expect(page.locator('#qualityProgress')).to_contain_text('2 / 2 已完成', timeout=15000)
    expect(page.locator('#qualityProgress')).to_contain_text('2 缺反问')
    assert len(requests) == 2
    assert json.loads(requests[0]['messages'][1]['content'])['history'] == []
    assert json.loads(requests[1]['messages'][1]['content'])['history'] == []
    assert '从上海出发' not in json.dumps(requests[0], ensure_ascii=False)
    assert page.evaluate('state.runs.length') == 0
    expect(page.locator('#qualitySummary')).to_contain_text('激发式反问')
    page.locator('#qualityFilter').select_option('askback_clarify:0')
    expect(page.locator('#qualityResults button')).to_have_count(2)
    page.locator('#qualityResults button').first.click()
    expect(page.locator('#qualityDetail')).to_contain_text('要求用户补充条件')
    book = load_workbook(io.BytesIO(download(page, '下载质量结果 Excel')))
    assert book.sheetnames == ['结果', '汇总']
    assert 'askback_format_score' in next(book.worksheets[0].values)
    package = download(page, '下载全部评测包')
    assert b'synthetic-test-credential' not in package
    assert b'model.example.test' not in package
    saved = json.loads(package)
    assert saved['qualityRuns'][0]['items'][0]['result']['askback_clarify']['score'] == 0
    click(page, '清空当前工作区')
    click(page, '数据集')
    page.locator('#package').set_input_files({'name': 'quality.json', 'mimeType': 'application/json', 'buffer': package})
    expect(page.locator('#qualityProgress')).to_contain_text('2 / 2 已完成')
    assert page.locator('#key').input_value() == ''
    legacy = saved.copy()
    del legacy['qualityRuns']
    page.locator('#package').set_input_files({'name': 'legacy.json', 'mimeType': 'application/json', 'buffer': json.dumps(legacy).encode()})
    expect(page.locator('#status')).to_contain_text('评测包已恢复')
    assert page.evaluate('state.qualityRuns.length') == 0


def test_quality_scene_and_failure_retry(page):
    example(page)
    settings(page)
    page.locator('#qualityScene').select_option('baikan-online')
    expect(page.locator('#qualityDimensions')).to_contain_text('反问相关性 (0~2)')
    page.locator('#limit').fill('1')
    page.route('https://model.example.test/v1/chat/completions', lambda route: route.fulfill(status=401, json={'error': 'do not reveal upstream details'}))
    click(page, '创建并评测反问质量')
    expect(page.locator('#qualityProgress')).to_contain_text('1 失败', timeout=15000)
    assert page.evaluate('state.qualityRuns[0].items[0].result') is None
    assert 'do not reveal upstream details' not in page.locator('body').inner_text()
    scores = {key: {'score': 2 if key == 'askback_related' else 1, 'reason': '测试理由'} for key in
              ['askback_repeat', 'answer_mislead', 'askback_related', 'askback_unpopular', 'askback_truth']}
    page.unroute('https://model.example.test/v1/chat/completions')
    page.route('https://model.example.test/v1/chat/completions', lambda route: route.fulfill(json={'choices': [{'message': {'content': json.dumps(scores)}}]}))
    click(page, '继续 / 重试质量批次')
    expect(page.locator('#qualityProgress')).to_contain_text('1 / 1 已完成', timeout=15000)
    assert page.evaluate('state.qualityRuns[0].items[0].result.askback_related.score') == 2
    assert page.evaluate('localStorage.length') == 0
    assert page.evaluate('sessionStorage.length') == 0
