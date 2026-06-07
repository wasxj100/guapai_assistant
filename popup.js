document.getElementById("insertBtn").addEventListener("click", async () => {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });

  await chrome.scripting.executeScript({
    target: { tabId: tab.id },
    func: autoAddAndFill, // 这个函数现在是 async 了
  });
});

// 延时工具函数
function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

// 核心：把 autoAddAndFill 改成 async 函数！
async function autoAddAndFill() {
  // 循环点击增加按钮 4 次
  for (let i = 0; i < 4; i++) {
    const addBtn = document.querySelector(".form-demo-container>div:nth-child(4) div.aqsc-collapse-toolgroup > button:nth-child(1)");

    if (addBtn) {
      addBtn.click();
      console.log("已点击第" + (i + 1) + "次新增");
      await sleep(500); // 等待DOM渲染！关键修复
    } else {
      console.log('找不到增加按钮');
      break;
    }
  }

  // 全部新增完，再统一找 input
  await sleep(300);

  const tbodylist = document.querySelectorAll(".form-demo-container>div:nth-child(4) tbody");
  const tbodyDom = tbodylist[0];

  // 递归查找所有 input
  function deepFindInput(el) {
    let res = [];
    for (const child of el.children) {
      if (child.tagName === 'INPUT') {
        res.push(child);
      }
      if (child.children.length) {
        res.push(...deepFindInput(child));
      }
    }
    return res;
  }

  const inputList = deepFindInput(tbodyDom);
  console.log('成功拿到input', inputList);

  if (inputList.length >= 16) {
    inputList[1].value = '人的失误';
    inputList[2].value = '1.操作人精神状态良好。 2.操作中，禁止进行其他活动；操作任务周围无影响工作安全性的危险因素。';
    inputList[3].value = '低风险';

    inputList[5].value = '走错间隔';
    inputList[6].value = '1.明确操作目的，正确填写、审核操作命令票。 2.操作时看清设备名称、编号、位置和状态。';
    inputList[7].value = '低风险';

    inputList[9].value = '人员触电';
    inputList[10].value = '1.操作时戴绝缘手套。 2.勿接触相邻带电间隔。';
    inputList[11].value = '低风险';

    inputList[13].value = '通讯不畅';
    inputList[14].value = '1.保证通讯畅通。';
    inputList[15].value = '低风险';

    // 触发 Vue 数据更新（必须加！）
    inputList.forEach(input => {
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new Event('change', { bubbles: true }));
    });
  }
}