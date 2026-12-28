Component({
  data: {
    selected: 0,
    theme: 'light',
    list: [
      { pagePath: '/pages/overview/overview', text: '总览' },
      { pagePath: '/pages/ranking/ranking', text: '排行榜' },
      { pagePath: '/pages/categories/categories', text: '分类' },
      { pagePath: '/pages/reading/reading', text: '阅读' }
    ]
  },
  lifetimes: {
    attached() { this.refresh(); }
  },
  pageLifetimes: {
    show() { this.refresh(); }
  },
  methods: {
    refresh() {
      // 底部留白已写死在 index.wxss 的 padding-bottom:13px，不再动态计算：
      // 上一版按 safeArea 算出的 padBottom 在真机/模拟器实际落到 0 或旧值，
      // 文字被 Home 黑条压住（2026-12-25 截图量测）。
      let selected = this.data.selected;
      try {
        const pages = getCurrentPages();
        const route = pages.length ? '/' + pages[pages.length - 1].route : '';
        const idx = this.data.list.findIndex(t => t.pagePath === route);
        if (idx >= 0) selected = idx;
      } catch (e) {}
      let theme = 'light';
      try { theme = getApp().globalData.theme || 'light'; } catch (e) {}
      this.setData({ selected, theme });
    },
    switchTab(e) {
      const { path } = e.currentTarget.dataset;
      // 不用 selected 守卫：各页 tabBar 实例的 selected 可能停留在初始 0
      // （attached 时 getCurrentPages 尚为上一页），守卫会把「回总览」拦掉。
      // 点当前页 switchTab 到自身无害。各页 onShow 另行同步 selected 显示。
      wx.switchTab({ url: path });
    }
  }
});
