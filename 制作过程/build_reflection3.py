# -*- coding: utf-8 -*-
import os
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx_kit2 import *
from docx_kit2 import _fmt_run, _cell_par
BASE=os.path.dirname(os.path.abspath(__file__)); ASSETS=os.path.join(BASE,'assets'); ROOT=os.path.dirname(BASE)
OUT=os.path.join(ROOT,'交付文件','与AI合作完成本作品的反思.docx')

def cover(doc):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1
    p.add_run().add_picture(os.path.join(ASSETS,'cover_reflection.png'),width=Cm(16.9))

def summary(doc):
    P(doc,'00　/　THE SHORT VERSION',style='Kicker2',page_break_before=True,after=2)
    P(doc,'不是一次改稿，\n是五次把方向掰回来。',size=31,bold=True,color=INK,ea=EA_HEAD,ascii_name=ASCII_HEAD,after=3,line=1.18,char_spacing=-.55)
    P(doc,'这一轮从“同质产品太多，重新来”开始，到“不要数学”“文科方向”“视频要有实机演示，声音参考国家级纪录片”“还要画拓扑架构图”。每次都不是润色，是改问题。',
      size=11.0,color='4D4338',after=7,line=1.55)
    rows=[
      ['①','“同质产品太多，重新来。”','“下一阶”是新的名字、新的叙事。','承认它仍在“AI辅导/分步提示”的红海；“不服”另起一个问题。'],
      ['②','“不要数学。”','我们是“数学退一阶”的产品。','放弃全部样例、脚本与原型；不换皮复用。'],
      ['③','“文科方向。”','文科只是换个学科例子。','落到高中语文“思辨性阅读与表达”：练的是被反对后的回应、修订。'],
      ['④','“视频要有实机演示，声音参考国家级纪录片。”','用动态字卡和快节奏电子节拍讲概念。','做可点击的 HTML 原型；影片中段14.5秒实机录屏；慢速男声、原创低弦配乐、留白。'],
      ['⑤','“还要画拓扑架构图。”','只有系统文字和功能列表。','画一个模型、三道闸门；学生端不直连模型；标清原型与目标态。'],
    ]
    table(doc,['#','用户说','我们此前以为','实际改了什么'],rows,widths=[.55,3.3,4.35,8.7],fs=7.7,hs=8.0,
          align_center=[True,False,False,False],after=4,margin=50)
    callout(doc,'一个主要教训',
            '把“命名不同于”误认成“品类不同”，是产品自嗨最常见的起点。用户退回的不是设计，是问题本身。',
            fill=INK,accent=RED,title_color=RED,body_color=CREAM,title_size=9.2,body_size=10.7,after=3)
    P(doc,'读完这一页，若只带走一句：**AI 可以帮助我们做快，但“这个方向值不值得做”是人和用户共同作出的否决。**',
      size=9.6,color='4D4338',after=0)

def sec1(doc):
    H1(doc,1,'同质化批评：换问题，不是换包装',kicker='01　/　WHY “下一阶” FAILED THE MARKET TEST',deck='我们一度以为“退一阶，再回原题”已经足够具体。用户一句“同质化产品太多”，把它推回了红海。')
    P(doc,'“下一阶”不是没有努力。它从公开访谈出发，落到了“学生卡住时 AI 只出一道更小的问题”，还做成了 Word、30秒片和原型。我们甚至认真论证过：它不同于搜题，不同于精准学，不同于对话导师。',
      after=4,align='justify')
    P(doc,'但用户的判断更简单：**同质产品太多。** 这句话让我们重新检查：一个用户第一次看到它时，会把它归入哪一类？答案很可能是：还是一个“AI 辅导我做题”的产品。换一套词，不等于换一个类别。',
      after=4,align='justify')
    P(doc,'一个坦白：之前我们列了竞品表，但列完后急着说“我们不一样”。真正的自检应该更早做——**如果我们把名字抹掉，把它的流程给一个熟悉教育产品的人看，他会说这是新品类吗？** 如果不会，就还没有走出来。',
      after=4,align='justify')
    P(doc,'于是我们不再在“退一阶”上优化，而是换一个问题：**有没有一种 AI，不在学生做不出题的时候帮他；而是在他“写出自己想法”之后，认真反对他？**',
      align='justify',after=3)
    callout(doc,'“重新来”不是“把方案写长一点”。','它的真实含义是：承认沉没成本，把已经完成的 Word、视频、样例都留在前作里，另开一个目录，从第一个问题重问。',
            fill=RED,accent=INK,title_color=INK,body_color=INK,title_size=9.7,body_size=10.4,after=3)
    P(doc,'所以我们保留了《反讲台》和《下一阶》两份前作，没有覆盖；第三案另开目录“不服_AI教育第三方案”。**保留前作不是留念，是让被否定的东西还看得见，避免下一次又绕回去。**',size=9.2,color=MUTED,after=0)

def sec2(doc):
    H1(doc,2,'“不要数学”：不是换一道例题',kicker='02　/　FROM MATH TO HUMANITIES',deck='把一个数学老师换成语文老师，不等于换了产品。我们被迫重新问：文科学生是怎样才会“写不出来”的？')
    P(doc,'第二案里的“全等三角形”很好用：有明确的公共段、有错误的“必要条件”，逻辑能画成步骤。但用户一句“不要数学”，把整个学习场景拆掉了。**这不是换素材，而是换一个更根本的认知任务。**',after=4,align='justify')
    P(doc,'我们重新去找文科的课堂和真实语言。看到的不是“步骤不会”，而是——陈琦笔下的高中生说“我写出来最后被说成观点幼稚”；吴金花看到的是“观点+例子”的平面堆砌、用词绝对、缺乏思辨；余党绪说思辨是“边阅读边评断，边接受边质疑”；程元说“站到自己的对立面，再给结论划边界”。',
      after=4,align='justify')
    P(doc,'数学里，卡点可以定位成“第几步”；文科里，真正的卡点更常是**评价威胁、论证跳跃、把话说绝对、只会举例不会限定**。这两类卡点不能共用同一个“下一阶”。',
      after=4,align='justify')
    P(doc,'所以，“文科方向”不是退而求其次，而是把这个产品带到了它更适合的地方：**思辨性写作本来就是“被不同意见逼着把自己的话说准”的活动。** 如果这个产品在数学里像“提示”，在语文里，它可以是一件更自然的事——“有人认真地不同意我”。',
      after=3,align='justify')
    P(doc,'于是，名字从程序性的“下一阶”换成了带立场的“**不服**”。产品从 “AI 帮你退一步” 变成 ”AI 和你对面的那一个人”。**先换问题，再换名字。**',size=9.2,color=MUTED,after=0)

def sec3(doc):
    H1(doc,3,'文科给我们的礼物：评价威胁',kicker='03　/　THE REAL PROBLEM IS FEAR',deck='“我写出来最后被说成观点幼稚。”这一句，是我们做“不服”的真正起点。')
    P(doc,'陈琦的文章里，一个高一男生因为怕被评价，把一整张纸反复擦改到只剩空白。他不是没有观点，而是觉得落笔就会暴露自己。这个场景改变了我们的输入输出：不是“给更好的反馈”，而是“如何让被反对变得安全”。',
      after=4,align='justify')
    P(doc,'我们把这条经验翻译成界面：**不评分，不排名，不否人，只反对论证。** AI 的反对信必须引用学生原句、只挑一个缺口、语气克制；学生可以承认、反驳或限定，三种都不是投降；教师只看到去标识的聚合。',
      after=4,align='justify')
    P(doc,'“退—进—合”对我们也很重要：学生不是只会“反驳到赢”，而是可以**先承认对方有道理，再指出局限，最后得出更周全的结论**。于是，原型里的三个按钮不是“同意/不同意”，而是“我接受这一点 / 我想反驳 / 我只能限定”。',
      after=4,align='justify')
    callout(doc,'我们给产品的第一句约束','反对一个论证，不否定一个人。\n反对信是写给“那句话”的，不是写给“你这个人”的。',
            fill=INK,accent=RED,title_color=RED,body_color=CREAM,title_size=9.3,body_size=10.0,after=4)
    P(doc,'这不是一句漂亮话。它决定了：没有分数；没有“观点幼稚”这类标签；没有公开排名；教师先审；学生可以撤回。**如果一个交互会把学生逼得更不敢写，它再聪明也没有用。**',
      size=9.2,color=MUTED,after=0)

def sec4(doc):
    H1(doc,4,'实机演示：让“真的会动”上镜',kicker='04　/　FROM MOTION GRAPHICS TO A REAL PROTOTYPE',deck='用户说：“视频要有实机演示。”这句话，比“加几个界面截图”难得多——我们得先动手做一个。')
    P(doc,'前两次，我们的概念片主要是“字卡+图形动效”：画面漂亮，却没有一个真的系统可供操作。那有点像用宣传册证明产品存在。用户提出实机演示后，我们必须先做一个能点的原型。',
      after=4,align='justify')
    P(doc,'于是有了 `dishui_demo.html`：可以编辑文本，点“交给反对者”，看到一封反对信；可以选三种回应姿态、输入回应、提交；能看到原句与修订并列；点“教师端”，能看到聚合柱状图。它不是静态 mockup，状态真的会变。',
      after=4,align='justify')
    picture(doc,os.path.join(ASSETS,'demo_response.png'),15.8,
            caption='图 01　实际的可操作原型：学生在异议信右侧选择“我只能限定”，并写下回应。',
            source='注：当前原型为预置案例，不调用实时大模型；画面中的按钮与状态切换真实可用。')
    P(doc,'接着是影片的14.5秒“实机录屏”：脚本用鼠标轨迹、按钮点击、逐字输入驱动同一个 HTML，逐帧截屏 435 帧。问题也在这一步暴露：页面里一个函数作用域写错，最初截图只显示第一屏；拓扑图的连线还因为 SVG 坐标原点错了而全部漂移。**因为真的要点，它就会坏；坏了才能修。**',
      after=4,align='justify')
    P(doc,'我们保留了“预置案例”的透明：不把预置的反对信说成实时大模型；不在界面里写“AI 已理解你的论证”。原型标“可操作原型/预置案例”，影片中段一直能看到这行字。**实机演示，不等于假装已经上线。**',
      after=3,align='justify')

def sec5(doc):
    H1(doc,5,'纪录片声线：克制是一种判断',kicker='05　/　SOUND AS TONE, NOT DECORATION',deck='“声音参考国家级纪录片。”我们把它理解成三件事：慢下来、少说一点、让内容先走。')
    P(doc,'第一版概念片用女声、语速偏快、有电子节拍。这套语音能讲清信息，但气质更像创业路演。纪录片式的旁白不是“声音更低”那么简单：**它要克制、可信、留白，信息在停顿里生长。**',
      after=4,align='justify')
    P(doc,'我们换成慢速低音男声（合成声：zh-CN-YunyangNeural，降速、降音高），全片5句旁白，长度为30秒留出句间空白。配乐也重做：D 小调低弦长音、少量钢琴动机、镜头切点有低频脉冲，无鼓点、无电子八音盒、无综艺转场音；全部用 numpy 合成，没有用任何纪录片原声或版权音乐。',
      after=4,align='justify')
    P(doc,'这反过来约束了镜头：**慢的配音不能配打鸡血的剪辑。** 影片的开头只放一个学生的自述，接着是标题；12.2 秒后，才是原型。我们没有在镜头里堆“AI 赋能”，而是让 UI 自己走完“写→反→应→改”。',
      after=4,align='justify')
    callout(doc,'一个反例：声音不是万能滤镜',
            '即使声音做得像纪录片，如果画面里没有实机、没有证据、没有限制，那只是更高级的装腔。我们不只要声音升级：还要实机录入、真实引语、模拟数据明示。',
            fill=INK,accent=RED,title_color=RED,body_color=CREAM,title_size=9.3,body_size=9.5,after=4)
    P(doc,'最后，影片仍然只有30秒。它无法验证学习效果，也不假装能。它的任务是让人看懂“这个产品到底是什么”，然后回到文档里看证据、机制和边界。',
      size=9.2,color=MUTED,after=0)

def sec6(doc):
    H1(doc,6,'拓扑架构图：把边界画成闸门',kicker='06　/　ARCHITECTURE IS A BOUNDARY, NOT A POSTER',deck='用户还要“拓扑架构图”。我们没把它画成炫技的技术鱼骨图，而是画成权限图：什么可以到学生眼前，必须经过谁。')
    P(doc,'图中只有一种模型，三道闸门：① 模型只允许起草候选异议；② 校验器检查原句引用、只挑一个缺口、不给外部事实、必须留一个可回应的问题；③ 教师审核后，异议才可见。学生端不直连模型，不开放自由聊天，不采集人脸和语音。',
      after=4,align='justify')
    P(doc,'画图的过程逼着我们把“嘴上说的边界”写成“系统里谁拦谁”：学生浏览器不能把文本直接送到模型；编排器只把教师批准的议题包和文本送去；模型输出的是候选 JSON，不是给学生看的最终信；教师没有点“接受”，它就不进入课堂。',
      after=4,align='justify')
    P(doc,'我们也画上了“原型=仅有UI，无后端”；不然这张图会被误解成“已上线系统”。**架构图最值得画的不是未来的复杂，而是现在的边界：哪条线没有通，哪道闸还没有人。**',
      after=4,align='justify')
    callout(doc,'如果图只能说明一件事',
            '它不是“AI 能做什么”的宣传图，是“AI 不能绕过什么”的工程约束。\n模型是候选，不是判决；学生看不到未审核的反对信。',
            fill=CREAM,accent=RED,title_color=RED,body_color=INK,title_size=9.3,body_size=9.6,after=4)
    P(doc,'用户后来又要“继续”。我们继续加的不是另一个页面，而是把拓扑图中的 P1/P2 写成了下一步计划：先做纸面/Wizard-of-Oz，再接受控模型；先要 2 位老师各 15 分钟能写完一封，再谈自动化。',
      size=9.2,color=MUTED,after=0)

def sec7(doc):
    H1(doc,7,'六次批判性修改：我们砍掉了什么',kicker='07　/　WHAT WE CUT',deck='这一轮真正改变作品的，不是“又加了什么”，而是“敢删什么”。')
    rows=[
     ['1','把“下一阶”当作一个新产品继续打磨；解释它和搜题/题库不同。','用户：“同质产品太多，重新来。”','承认它仍在 AI 辅导的红海；另起“反对者”的问题。'],
     ['2','沿用数学“全等三角形”样例，把“下一阶”换成“反驳提示”。','用户：“不要数学。”','删去整个数学场景，重找文科证据。'],
     ['3','用泛泛的“文科思辨训练”做产品。','用户：“文科方向。”+ 陈琦笔下的评价威胁。','聚焦高中语文议论文段：一封异议信，三个回应姿态，改一句。'],
     ['4','用动态字卡+图形动画做概念片，把 UI 静态截图放进去。','用户：“视频要有实机演示。”','做可点击 HTML 原型；影片中14.5秒逐帧录屏，真实点击和输入。'],
     ['5','沿用女声 TTS + 电子节拍，觉得“只要讲清楚就好”。','用户：“声音参考国家级纪录片。”','慢速男声、5句旁白、留白、原创低弦/钢琴；无版权素材；实机优先。'],
     ['6','只写系统层级和功能清单，没有图。','用户：“还要画拓扑架构图。”','画一个模型、三道闸门；标清“原型仅界面闭环，目标态未上线”。'],
    ]
    table(doc,['#','我们原本要做／已经做的','哪一句按了刹车','改成了什么'],rows,
          widths=[.55,5.1,4.25,7.0],fs=7.55,hs=8.0,align_center=[True,False,False,False],after=4,margin=52)
    P(doc,'除了表里的六次，还有技术返工：原型的 `showFinal` 在对象里引用了一个后定义的变量，页面载入就报 ReferenceError；拓扑图的 SVG 用的 viewBox 与绝对坐标错位，箭头全歪。我们修完、重录原型的435帧、重拍拓扑。**这提醒我们：AI 生成的“看起来能跑”，必须自己点过、录过、查过。**',
      size=9.1,color='4D4338',after=3,align='justify')
    callout(doc,'对 AI 的一个清醒认识','它很快，也会很快地生成“像是对的”的东西。用户每一句否定，都是在替我们把一种“太快”的惯性踩住。',
            fill=INK,accent=RED,title_color=RED,body_color=CREAM,title_size=9.2,body_size=9.5,after=0)

def sec8(doc):
    H1(doc,8,'分工、未完成与下一次',kicker='08　/　BOUNDARIES AND WHAT REMAINS',deck='这次，AI 花了大量时间在“做”；但真正决定作品的，是用户一次次说“不”。')
    table(doc,['AI 主要做了什么','人／用户主要做了什么','不能让渡的'],[[
        '找公开的语文教育文章原话、做可追溯台账；起草方案和反思；画图、写前端、合成音频、逐帧渲染和排版。',
        '决定“同质化不行”；说“不要数学”“文科方向”；要求实机演示、纪录片声线、拓扑图；选维果茨基—赞科夫；否掉“正确废话”。',
        '方向、边界、审美取舍、证据真实性，以及“这个产品是否值得继续”。AI 可以提供选项，不能替用户承担判断。']],
      widths=[5.8,6.1,5.0],fs=8.0,hs=8.4,align_center=[False,False,False],after=4,margin=60)
    P(doc,'一个具体的“AI 不是合作者全部”的证据：在“下一阶”上，AI 很擅长把一个已经确定的方向写完整、画漂亮、剪顺滑；但当用户说“同质产品太多”时，AI 并不能靠更多的原文拼出一个新方向。**方向感来自被用户打回后，重新承认自己的旧答案不够好。**',
      after=4,align='justify')
    H2(doc,'还没做的')
    for t in ['没有做自己的教师、学生一手访谈；所有引文均来自公开文章。',
              '没有真实课堂试点，所以没有人敢说“提升了”，本稿也未说。',
              '没有调用真实大模型。所谓“反对信”是预置样例；“教师端”数字是模拟。',
              '没有教师可用性测试：只做了可点原型，还没请老师试过。',
              '没有处理正式进校的数据授权与伦理审查；现在只是设计边界。']:
        B(doc,t,size=9.1,after=2)
    H2(doc,'给下一轮、也给同学的六条建议')
    for i,t in enumerate([
      '先找真实的人：别先用“赋能/思辨/Top10”等词把问题糊住。',
      '不要拿“有研究”当证据；没有原话、日期、链接，就当没有说过。',
      '用 AI 当反方：让它挑漏洞、提反例；不要让它替你选方向。',
      '如果概念片只有字卡和配乐，你还没证明东西存在；先做能点的版本。',
      '声音、画风、架构图都不是装饰；它们要么来自判断，要么就是遮掩。',
      '把没做到的事写出来。没有课堂，就没资格说有效。'],1):
        P(doc,f'{i:02d}　　'+t,size=9.6,after=2.5,line=1.5)
    callout(doc,'结语','这一次，用户没有给我们一个更好的答案。\n用户只说了“不”。\n我们最后拿出的“不服”，就是对“不”的一次回应。',
            fill=RED,accent=INK,title_color=INK,body_color=INK,title_size=11.2,body_size=12.2,after=4)
    P(doc,'坏了，AI没绷住　·　2026 年 12 月',size=9,color=MUTED,align='right',after=0)

def build():
    doc=setup_doc('重来：与AI合作完成《不服》的反思','AI教育课程作品，第三方案，高中语文·思辨性写作；协作反思',
                  header_right='与 AI 合作完成本作品的反思  /  第三案',brand='不服 / THE OBJECTION')
    cover(doc); summary(doc); sec1(doc); sec2(doc); sec3(doc); sec4(doc); sec5(doc); sec6(doc); sec7(doc); sec8(doc)
    normalize_document(doc); os.makedirs(os.path.dirname(OUT),exist_ok=True); doc.save(OUT); print(OUT); return OUT

if __name__=='__main__': build()
