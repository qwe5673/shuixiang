(() => {
  'use strict';

  const guides = {
    video: {
      title: '视频描述（Caption）怎么写',
      steps: [
        ['景别构图', '写画幅、景别和机位。如「斜俯远景」，再写主体在前景、中景或背景的位置。'],
        ['运镜', '用背景参照判断固定取景、横摇或跟拍。主体变大时，先区分镜头接近和主体自身移动。'],
        ['主体动作', '先写主体和方向，再写动作的先后顺序、接触关系与可辨认的局部。'],
        ['场景光影', '写环境层次、亮区和阴影；能从画面判断时再注明光照方向。'],
        ['质感色调', '写主色、饱和度、明暗层次及表面纹理，用画面上的细节作依据。'],
        ['动态细节', '用时间点写入画、遮挡、切镜或动作转换，注明片末是否仍在继续。'],
      ],
      example: '航拍斜俯远景先交代雪谷、弯道与暗色水带，约 1.9 秒硬切至冰壁。红衣在浅青冰面上形成色彩锚点，约 4.24 秒深色攀登者开始由左上边缘入画。',
      note: '听到与画面有关的对话或声音时，可以补一句。看不清的细节可以省略。',
    },
    caption: {
      title: '看图写描述',
      lead: '先写画面主要是什么，再补环境和能看清的细节。',
      steps: [
        ['主体', '谁或什么？补上数量、颜色、姿态和位置。'],
        ['场景', '主体在哪里？背景有什么？'],
        ['构图与光线', '画面从哪里看？光从哪边来？只补看得清的。'],
        ['风格', '更像照片、插画，还是水彩画？有把握再写。'],
      ],
      example: '蓝绿色水面上是一座红色悬索桥，桥面从左下向右侧远岸延伸。日光照亮桥塔，水上留下斜向阴影。',
      note: '文字清晰时可照录。人物身份、品牌或地点看不清时可以省略。',
    },
    mismatch: {
      title: '图文一致性怎么评',
      lead: '先读提示词，再在图片里逐项找对应内容。',
      steps: [
        ['主体', '人物或物体对吗？数量、颜色和动作对吗？'],
        ['场景与风格', '背景、时间、光线和画风符合要求吗？'],
      ],
      example: '提示词要求裸地前景，照片前景有积雪和人群。可以写「前景为雪地，且有一排观众」。',
      note: '5 分表示要求都符合。低于 5 分时，写清少了什么、哪里不对。',
    },
    defect: {
      title: '画面质量怎么看',
      lead: '先看整张图，再放大检查细节。',
      steps: [
        ['整体', '主体是否清楚？有没有模糊、破损或突兀的接缝？'],
        ['局部', '手脚、物体边缘和文字有没有明显变形或乱码？'],
      ],
      example: '照片右侧水汽遮住喷柱。框选后可写「区域 1：近处水汽与远处喷柱叠在一起，主体轮廓辨认困难」。',
      note: '3 分及以下或已框选时，写清问题在哪、具体长什么样。',
    },
    reason: {
      title: '多张图怎么排序',
      lead: '用同一套标准比较每张图，先对提示词，再看画面质量。',
      steps: [
        ['符合要求', '谁把主体、数量、动作和场景表现得更准确？'],
        ['画面质量', '符合程度接近时，看清晰度和明显缺陷。'],
      ],
      example: 'B 的喷柱突出且前景无明显人群，A 也有喷柱但较远并被水汽遮挡，C 是没有喷柱的市集，所以排 B > A > C。',
    },
  };

  const openGuides = new Set();
  document.addEventListener('toggle', ({target}) => {
    if (!target.isConnected || !target.matches?.('details[data-writing-help]')) return;
    const key = target.dataset.writingHelp;
    if (target.open) openGuides.add(key);
    else openGuides.delete(key);
  }, true);

  function markup(type, { whole = true } = {}) {
    const guide = guides[type];
    const lead = type === 'video'
      ? (whole ? '按下面六项概括整段画面，动作和镜头变化按发生顺序写。'
        : '按下面六项记录选中的起止时间内能观察到的内容。')
      : guide.lead;
    const example = type === 'video' && !whole
      ? '水下斜俯中景，右侧沙地参照物基本不动。0–5 秒灰褐色游鱼沿轴向接近，鱼头在取景中的尺度增大，尾部左右摆动，下方暗影随之向画幅下部移动。'
      : guide.example;
    const current = document.querySelector('details[data-writing-help="' + type + '"]');
    const opened = current?.open ?? openGuides.has(type);
    const expanded = current?.querySelector('.writing-guide-example')?.open;
    return `<details class="writing-guide" data-writing-help="${type}"${opened ? ' open' : ''}>
      <summary class="guide-summary" id="guide-title-${type}">
        <strong>${guide.title}</strong><span class="guide-toggle"></span>
        <span class="guide-keywords">${guide.steps.map(([label]) => label).join(' · ')}</span>
      </summary>
      <div class="guide-body">
      <p id="guide-lead-${type}">${lead}</p>
      <dl class="writing-guide-steps">${guide.steps.map(([label, tip]) => `<div><dt>${label}</dt><dd>${tip}</dd></div>`).join('')}</dl>
      <details class="writing-guide-example"${expanded ? ' open' : ''}>
        <summary>看一条写法示例</summary>
        <p>${example}</p>
        ${guide.note ? `<p class="muted">${guide.note}</p>` : ''}
      </details>
      </div>
    </details>`;
  }

  window.FramewordsWritingGuide = { markup };
})();
