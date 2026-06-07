const ADD_COUNT = 4;
const INPUT_TEXT = "填入内容";

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function autoAddAndFill() {
  // 循环点击增加按钮4次
  for(let i = 0; i < ADD_COUNT; i++){
    const addBtn = document.querySelector("div.form-demo-container>div:nth-child(4) div.aqsc-collapse-toolgroup>button:first-of-type");
    // const addBtn = document.querySelector('//*[@id="app"]/div/div[2]/section/div/div[1]/div/div[2]/div[4]/div/div[1]/div[2]/button[1]');
    console.log("bbb");
    if(addBtn){
      addBtn.click();
      console.log("已点击第"+(i+1)+"次新增");
      await sleep(300);
    }
    
  }

  // 后面接你输入框填充逻辑，替换自己input选择器
  // const inputs = document.querySelectorAll("你的输入框选择器");
  // inputs.forEach(input=>{
  //   input.value = INPUT_TEXT;
  //   input.dispatchEvent(new Event('input', {bubbles:true}));
  //   input.dispatchEvent(new Event('change', {bubbles:true}));
  // })
}
// window.autoAddAndFill = autoAddAndFill;