# SUBMISSION — 学术 PPT 生成与编辑 (ppt-6ad93034) v2 防崩改版
## 好任务
一题两面：按需求生成新学术 PPT，并对已有 PPT 增删改页/改文字图表/调
版式；难点不在「能改」，而在改得可控——原稿不被破坏、未改动页与原风格
保留、重复运行不叠加，且每一步有机器可查的证据。v1 得分 70 后评审定位
丢分点：多步手串易漏、result.json 最后写、python-pptx 缺失 exit 2、
目标失配默默全局改、diff 不看图表——v2 逐项修复。
## 好作品
一条命令入口 `run_pipeline.py run --input /input --output /app/output
[--spec spec.json]`：启动先写契约完整占位 result.json（case_id+全部
output_contract 字段，兼容 fields/required/properties 等写法）→ 自动
判断生成/编辑 → inspect → 生成/编辑 → diff → audit（生成模式自动修复）
→ 最终 result.json+report.md；异常仍契约完整、exit 0。python-pptx 缺失
或崩溃时纯 stdlib OOXML 引擎兜底生成与编辑（原生文本/表格/图表含嵌入
工作簿/图片/备注，模板母版保留，无模板用内置学术母版）。编辑只重写被
指向的 slide part，未改页字节级不变，diff 用全要素指纹（文本+备注+
图表数值+图片+背景+几何+字体）证明；目标 title_contains 失配预检中止
绝不全局误改；after_slide:0、跨 run 替换、复制页图表克隆隔离、op_id
幂等、原稿 sha256 不覆盖、原子保存。无 spec 时从 task/材料抽取生成、
从明确措辞派生编辑 ops 保底交付。
## 好效果
合成全流程验证（本机无 python-pptx，纯 stdlib 路径）：生成 9 页（议程/
原生图表/表格/参考文献/备注）→ 编辑 10 页（定向替换/改题/插页/改表/
改图/页脚，未改页字节不变、diff unchanged 证明、原稿 hash 不变）→
LibreOffice 实测两 deck 均正常打开转换（9/10 页，图表渲染）；同 spec
重跑全部跳过；负例全过：坏目标预检中止不写文件、空输入/坏 case.json
（salvage case_id）/损坏 deck 均交付契约完整 result.json。未在平台真实
案例运行，如实标注。
