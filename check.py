import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path

from deck import Presentation, digest, geometry, pdf_lib, save


def norm(s):
    return ''.join(unicodedata.normalize('NFKC', s).split()).replace('−','-')


LABEL = re.compile(r'(?i)(图|表|\bfig(?:ure)?\.?|\btable)\s*((?:[sS]?\d+(?:[.\-]\d+)*(?:\s*\([a-z]\)|[a-z])?|[A-Z])(?=!|[^a-z0-9]|$))')


def labels(s):
    result = set()
    for kind, code in LABEL.findall(s):
        key = '表' if kind.lower() in ('表','table') else '图'
        result.add(key + norm(code).lower().replace('(','').replace(')',''))
    return result


def numbers(s):
    text = unicodedata.normalize('NFKC', LABEL.sub(' ', s)).replace('−','-')
    tokens = re.findall(r'[+\-]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?(?:\s*(?:[μmnk]?(?:mol|g|m|L)(?:\s*/\s*(?:[μmnk]?(?:mol|g|m|L|s)|min|h))+|%|‰|°C|[μmknMG]?Hz|[μmkn]?g|[μmkn]?m|[μmn]?s|[μmn]?L|[kM]?Pa|[mμ]?V|[mμ]?A|[kmM]?W|秒|小时|毫秒|分钟|人|例)(?![a-zA-Z]))?', text)
    return [norm(v) for v in tokens]


def excerpt(ref):
    path = Path(ref['file'])
    page = ref['page']
    if page < 1 or not ref['loc'].strip() or not ref['quote'].strip():
        raise ValueError('查无明确定位或原句')
    if path.suffix.lower() == '.pdf':
        with pdf_lib().open(str(path)) as doc:
            return doc[page-1].get_text()
    return path.read_text(encoding='utf-8-sig').split('\f')[page-1]


def texts(shapes):
    for s in shapes:
        if s.has_text_frame and s.text.strip():
            yield s.text
        if s.has_table:
            for row in s.table.rows:
                for c in row.cells:
                    if c.text.strip():
                        yield c.text
        if hasattr(s, 'shapes'):
            yield from texts(s.shapes)


def export(src, folder):
    exe = shutil.which('soffice') or shutil.which('libreoffice')
    if exe:
        with tempfile.TemporaryDirectory() as tmp:
            version = subprocess.check_output([exe,'--version'], timeout=12, text=True).strip()
            subprocess.run([exe, '-env:UserInstallation='+Path(tmp).as_uri(), '--headless', '--convert-to', 'pdf',
                            '--outdir', str(folder), str(src)], timeout=100, check=True)
            return version
    if sys.platform == 'win32':
        import win32com.client
        app = win32com.client.Dispatch('PowerPoint.Application')
        deck = app.Presentations.Open(str(src.resolve()), True, False, False)
        try:
            deck.SaveAs(str((folder / src.with_suffix('.pdf').name).resolve()), 32)
            return 'PowerPoint '+app.Version
        finally:
            deck.Close()
    raise RuntimeError('没有可用的 Office 渲染器')


def check(plan, out):
    src = out / (plan['name']+'.pptx')
    prs = Presentation(str(src))
    errors = []
    report = dict(case_id=plan['case_id'], sha256=digest(src), issues=errors, render='未完成', visual='需逐页目检', previews={})
    evidence = json.loads((out/'evidence.json').read_text(encoding='utf-8'))
    if evidence['output_hash'] != report['sha256'] or evidence['base_hash'] != digest(plan['base']):
        errors.append('演示或模板与证据版本不符，需重新建立映射')
    if evidence['plan_hash'] != hashlib.sha256(json.dumps(plan,sort_keys=True).encode()).hexdigest():
        errors.append('计划版本不一致')
    for path, original in evidence['sources'].items():
        if not Path(path).is_file() or digest(path) != original:
            errors.append(['来源缺失或版本改变',path])
    for page in evidence['slides']:
        if page['diff'].get('unexpected'):
            errors.append([page['page'],'未授权对象变化',page['diff']['unexpected']])
    if len(prs.slides) != plan['count']:
        errors.append('源稿页数错误')
    report['outline'] = [s['title'] for s in evidence['slides']]
    if 'required_roles' in plan and plan['required_roles'] != [s.get('role') for s in plan['slides']]:
        errors.append('页面角色或顺序与规定不符')
    for path, meta in evidence['origins'].items():
        if not Path(path).is_file() or digest(path) != meta['sha256']:
            errors.append(['迁移起始稿缺失或版本改变', path])
    pages = []
    for n, (sl, spec) in enumerate(zip(prs.slides,plan['slides']), 1):
        content = list(texts(sl.shapes))
        pages.append(content.copy())
        note = sl.notes_slide.notes_text_frame.text if sl.has_notes_slide and sl.notes_slide.notes_text_frame else ''
        if not content or sl._element.get('show') in ('0','false'):
            errors.append([n,'空白或隐藏'])
        if not note.strip() or norm(note) in norm(''.join(content)):
            errors.append([n,'备注缺失或复述'])
        for key in ('role','claim','uncertainty'):
            if not spec.get(key):
                errors.append([n,'页级信息缺失',key])
        for phrase in spec.get('must_show',[]):
            if not norm(phrase) or not any(norm(phrase) in norm(t) for t in content):
                errors.append([n,'必显内容缺失',phrase])
        if any(not ref.get('supports') for ref in spec['refs']):
            errors.append([n,'引用缺少支持内容'])
        support = []
        cited = set()
        for ref in spec['refs']:
            try:
                original = excerpt(ref)
                if norm(ref['quote']) not in norm(original):
                    errors.append([n, '原句与来源页不符',ref['loc']])
                else:
                    support.extend(numbers(ref['quote']))
                    located = labels(ref['loc'])
                    quoted = labels(ref['quote'])
                    if located - labels(original) or (quoted and located and not quoted.intersection(located)):
                        errors.append([n,'来源图表编号待核',ref['loc']])
                    cited.update(quoted | (located & labels(original)))
            except Exception as exc:
                errors.append([n, '来源无法确认',str(exc)])
        slide_code = set()
        for t in content + [note]:
            slide_code.update(labels(t))
        timing = evidence['rehearsal'][n-1]
        if timing['slack'] < 0:
            errors.append([n,'预计讲稿超时',-timing['slack']])
        for qa in spec.get('qa', []):
            idx = qa.get('ref')
            if type(idx) is not int or not 1 <= idx <= len(spec['refs']) or not all(qa.get(k) for k in ('q','a','limit')):
                errors.append([n,'问答缺项或引用越界'])
            elif set(numbers(qa['a'])) - set(numbers(spec['refs'][idx-1]['quote'])):
                errors.append([n,'问答量值缺少对应证据',qa['q']])
        boxes = spec.get('boxes', [])
        for box, shape in zip(boxes,list(sl.shapes)[-len(boxes):]):
            if 'chart' not in box:
                continue
            cfg = box['chart']
            names, values = zip(*cfg['rows'])
            if not shape.has_chart:
                errors.append([n,'原生图表缺失'])
                continue
            chart = shape.chart
            if (tuple(c.label for c in chart.plots[0].categories) != names or
                    tuple(chart.series[0].values) != tuple(map(float,values)) or
                    chart.series[0].name != f"{cfg['label']} ({cfg['unit'].strip()})"):
                errors.append([n,'图表组别、顺序、单位或值不符'])
            title = f"{cfg['label']} ({cfg['unit'].strip()})"
            if not chart.value_axis.has_title or chart.value_axis.axis_title.text_frame.text != title:
                errors.append([n,'图表纵轴标题或单位不符'])
            pages[n-1].extend([*names,*values,cfg['unit'].strip(),cfg['label']])
            source = spec['refs'][cfg['ref']-1]
            for value in values:
                if norm(value+cfg['unit']) not in norm(source['quote']):
                    errors.append([n,'图表量值与单位缺少证据',value])
            if labels(source['loc']) - set().union(*(labels(t) for t in content)):
                errors.append([n,'图表编号未在正文出现'])
        for binding in spec.get('bindings', []):
            if binding.get('target') == 'chart':
                index = binding.get('chart', 1)
                charts = [sh for sh in sl.shapes if sh.has_chart]
                if type(index) is not int or not 1 <= index <= len(charts):
                    errors.append([n,'图表绑定序号越界'])
                    continue
                shape = charts[index-1]
                chart = shape.chart
                ref = binding.get('ref')
                if type(ref) is not int or not 1 <= ref <= len(spec['refs']):
                    errors.append([n,'组值引用越界'])
                    continue
                quote = norm(spec['refs'][ref-1]['quote'])
                cfg = next((o.get('chart_source') for o in evidence['slides'][n-1]['objects'] if o['id']==shape.shape_id),None)
                group, value, unit = (binding.get(k,'') for k in ('group','value','unit'))
                expected = norm(f'{group} {value} {unit}')
                categories = [c.label for c in getattr(chart.plots[0],'categories',[])]
                valid = (group and unit and isinstance(value,str) and re.fullmatch(r'-?\d+(?:\.\d+)?',value)
                         and categories.count(group)==1 and len(chart.series)==1
                         and chart.series[0].name.endswith(f'({unit})')
                         and chart.series[0].values[categories.index(group)]==float(value))
                if cfg:
                    valid = valid and ref==cfg['ref'] and [group,value] in cfg['rows'] and unit==cfg['unit'].strip()
                if not valid or expected != norm(binding.get('pair','')) or expected not in quote:
                    errors.append([n,'图表组别与数值配对不符',binding.get('pair')])
                continue
            if type(binding.get('ref')) is not int or not 1 <= binding['ref'] <= len(spec['refs']):
                errors.append([n,'组值引用越界'])
                continue
            expected = norm(binding['pair'])
            quote = norm(spec['refs'][binding['ref']-1]['quote'])
            tables = [sh for sh in sl.shapes if sh.has_table]
            if 'table' in binding or (tables and binding.get('target') != 'text'):
                index = binding.get('table',1)
                rows = tables[index-1].table.rows if type(index) is int and 1 <= index <= len(tables) else []
                actual = [norm(''.join(c.text for c in row.cells)) for i,row in enumerate(rows,1)
                          if binding.get('row',i)==i]
                matched = expected in actual
            else:
                matched = any(expected in norm(sh.text) for sh in sl.shapes if sh.has_text_frame)
            if not expected or expected not in quote or not matched:
                errors.append([n,'组别与数值配对不符',binding['pair']])
        if not cited and slide_code:
            errors.append([n,'含论文图表标签的页面没有带标签定位的来源'])
        for code in sorted(slide_code - cited):
            errors.append([n,'图表编号缺少对应证据',code])
        for t in content:
            for val in numbers(t):
                if val not in support:
                    errors.append([n,'逐字核验数字或单位',val])
        for val in numbers(note):
            if val not in support:
                errors.append([n,'备注数字或单位缺少证据',val])
        bounds = []
        for s in sl.shapes:
            if not (s.has_table or s.has_chart or s.has_text_frame and s.text.strip() or int(s.shape_type)==13):
                continue
            x,y,w,h = geometry(s,prs)
            if None in (x,y,w,h) or min(x,y)<0 or min(w,h)<=0 or max(x+w,y+h)>1.0001:
                errors.append([n,'尺寸或边界异常',s.name])
                continue
            if int(s.shape_type)==13 and w*h >= .90:
                errors.append([n,'整页图片需确认可编辑性和背景用途',s.name])
            for name,a,b,c,d in bounds:
                dx = min(a+c,x+w)-max(a,x)
                dy = min(b+d,y+h)-max(b,y)
                if dx > .003 and dy > .003 and dx*dy > .02*min(w*h,c*d):
                    errors.append([n,'对象重叠待核',name,s.name])
            bounds.append((s.name,x,y,w,h))
    try:
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            report['renderer'] = export(src,folder)
            pdf = folder / src.with_suffix('.pdf').name
            with pdf_lib().open(str(pdf)) as doc:
                if len(doc) != len(prs.slides):
                    errors.append('导出页数错误')
                fonts = set()
                for n, pg in enumerate(doc,1):
                    raw = pg.get_text()
                    text = norm(raw)
                    for line in raw.splitlines()+[prs.slides[n-1].notes_slide.notes_text_frame.text if prs.slides[n-1].has_notes_slide and prs.slides[n-1].notes_slide.notes_text_frame else '']:
                        if re.search(r'(?i)click\s+to\s+(add|edit)|lorem\s+ipsum|单击此处添加|点击此处输入|在此输入标题|\{\{[^{}]+\}\}',line):
                            errors.append([n,'疑似模板残留',line[:70]])
                    if '�' in raw or '\x00' in raw:
                        errors.append([n,'导出存在缺字或编码异常'])
                    for t in pages[n-1]:
                        for line in t.splitlines():
                            if norm(line) not in text:
                                errors.append([n,'导出缺字或顺序待核',line[:70]])
                    fonts.update(f[3] for f in pg.get_fonts())
                    preview = out / f'page-{n:02}.png'
                    pg.get_pixmap(matrix=pdf_lib().Matrix(1.35,1.35)).save(str(preview))
                    report['previews'][preview.name] = digest(preview)
                report['fonts'] = sorted(fonts)
            shutil.copyfile(pdf, out / pdf.name)
            report.update(render='已实际导出', pdf_sha256=digest(pdf))
    except Exception as exc:
        errors.append(['渲染或回读失败',str(exc)])
    report['review_pages'] = sorted({e[0] for e in errors if isinstance(e,list) and isinstance(e[0],int)})
    save(out/'checks.json',report)
    print(json.dumps(report, ensure_ascii=False))
    return int(bool(errors))


def contract_errors(case, result):
    errors = []
    if not isinstance(result,dict):
        return ['结果应为对象']
    if result.get('case_id') != case['case_id']:
        errors.append('case_id 不一致')
    contract = case['output_contract']
    if isinstance(contract,dict) and ('properties' in contract or contract.get('type')=='object'):
        try:
            from jsonschema.validators import validator_for
            schema = json.dumps(contract)
            if re.search(r'"\$(?:dynamicRef|recursiveRef|ref)"\s*:\s*"(?!#)',schema):
                return errors + ['存在外部引用，离线请手动核对']
            # 平台额外要求的标识不应被封闭式业务字段表排斥。
            if contract.get('additionalProperties') is False and 'case_id' not in contract.get('properties',{}):
                contract = {**contract,'properties':{**contract.get('properties',{}),'case_id':{'const':case['case_id']}}}
            validator = validator_for(contract)
            validator.check_schema(contract)
            errors.extend(f'{e.json_path}: {e.message}' for e in validator(contract).iter_errors(result))
        except Exception as exc:
            errors.append(f'合同校验未完成：{exc}')
    else:
        fields = contract.get('required',contract) if isinstance(contract,dict) else contract
        if isinstance(fields,dict):
            fields = list(fields)
        if not isinstance(fields,list) or not fields or not all(isinstance(k,str) for k in fields):
            errors.append('非标准合同，需按原件逐项人工检查')
        else:
            errors.extend('缺少字段 '+k for k in fields if k not in result)
    return errors


if __name__ == '__main__':
    if sys.argv[1]=='contract':
        case, result = [json.loads(Path(f).read_text(encoding='utf-8-sig')) for f in sys.argv[2:]]
        issues = contract_errors(case,result)
        print(json.dumps({'issues':issues},ensure_ascii=False))
        sys.exit(int(bool(issues)))
    sys.exit(check(json.loads(Path(sys.argv[1]).read_text(encoding='utf-8-sig')), Path(sys.argv[2])))
