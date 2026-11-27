// 这是一个 Home Pages 自定义组件示例：极简动态时钟与问候语
module.exports = {
  // 1. 组件唯一标识（建议小写字母与中划线，不能与内置组件重复）
  kind: "user-clock-demo",
  // 2. 在“添加组件”面板中显示的名称与描述
  name: "示例时钟与问候",
  description: "展示动态走动的当前时间与温馨问候语（自定义组件示例）",
  // 3. Lucide 图标名称（如 clock, sparkles, cloud-sun 等）与强调色
  icon: "clock",
  accent: "#6366f1",
  // 4. 默认网格尺寸 (w: 1-12 列, h: 行数)
  defaultSize: { w: 4, h: 3 },

  // 5. 默认配置项
  defaultConfig() {
    return {
      greeting: "欢迎使用 Home Pages",
      showSeconds: true
    };
  },

  // 6. 卡片渲染函数
  render(body, ctx) {
    body.empty();
    const container = body.createDiv({ cls: "user-clock-card" });
    container.style.display = "flex";
    container.style.flexDirection = "column";
    container.style.justifyContent = "center";
    container.style.alignItems = "center";
    container.style.height = "100%";
    container.style.gap = "6px";

    const greetingEl = container.createDiv({ text: ctx.config.greeting });
    greetingEl.style.fontSize = "13px";
    greetingEl.style.color = "var(--text-muted)";

    const timeEl = container.createDiv();
    timeEl.style.fontSize = "26px";
    timeEl.style.fontWeight = "bold";
    timeEl.style.fontFamily = "var(--font-monospace)";
    timeEl.style.letterSpacing = "0.05em";

    const updateTime = () => {
      const d = new Date();
      const hours = String(d.getHours()).padStart(2, "0");
      const minutes = String(d.getMinutes()).padStart(2, "0");
      const seconds = String(d.getSeconds()).padStart(2, "0");
      timeEl.setText(ctx.config.showSeconds ? `${hours}:${minutes}:${seconds}` : `${hours}:${minutes}`);
    };
    updateTime();

    // 注册定时器（卡片重绘或组件卸载时会自动注销，防止内存泄漏）
    ctx.registerInterval(updateTime, 1000);

    // 在标题栏右上角加一个操作按钮（点击随机更换问候语）
    ctx.addHeaderAction("sparkles", "刷新问候", () => {
      const greetings = ["今天也要元气满满！", "保持专注，创造价值", "千里之行，始于足下", "享受当下的宁静与思考"];
      const next = greetings[Math.floor(Math.random() * greetings.length)];
      void ctx.saveConfig({ greeting: next });
      ctx.rerender();
    });
  },

  // 7. 卡片右上角齿轮设置面板（可选）
  renderSettings(container, ctx) {
    const { Setting } = obsidian;

    new Setting(container)
      .setName("问候语")
      .setDesc("卡片上方显示的文本")
      .addText((text) =>
        text.setValue(ctx.config.greeting).onChange((val) => ctx.update({ greeting: val }))
      );

    new Setting(container)
      .setName("显示秒数")
      .setDesc("是否在时钟末尾显示秒数")
      .addToggle((toggle) =>
        toggle.setValue(ctx.config.showSeconds).onChange((val) => ctx.update({ showSeconds: val }))
      );
  }
};
