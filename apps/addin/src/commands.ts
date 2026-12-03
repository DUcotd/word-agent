/**
 * 功能区命令入口。
 *
 * **这里目前不需要做任何事**——先别急着加代码，读完再决定。
 *
 * 两个功能区按钮在 manifest 里都是声明式的 `<Action xsi:type="ShowTaskpane">`：
 * 由 Word 自己打开对应的 SourceLocation，不经过 JavaScript。
 * 也就是说命令页根本不会被调用。
 *
 * 之前这里有 `Office.actions.associate("actionShowTaskpane", …)` 和
 * `Office.actions.associate("actionOpenDiagnostics", …)` 两个注册——
 * 而 manifest 里没有任何 `<Action xsi:type="ExecuteFunction">` 引用它们。
 * 两个函数永远不会被调用，只会让读代码的人以为按钮走的是 JS 逻辑，
 * 从而在"给诊断按钮加个跳转"时改错地方（之前就有人在隐藏页里改
 * `window.location.hash`，以为能切换已经打开的任务窗格——那是不可能的）。
 *
 * 如果将来需要 JS 驱动的按钮：
 * 1. 在 manifest 里加 `<Action xsi:type="ExecuteFunction"><FunctionName>xxx</FunctionName></Action>`；
 * 2. 在这里 `Office.actions.associate("xxx", …)`；
 * 3. `__tests__` 里的守卫会检查两边名字是否对得上。
 *
 * 命令页运行在隐藏的浏览器上下文里，**没有 UI**：
 * 任何需要反馈给用户的操作都不能放在这里。
 */

// 必须保留 Office.onReady：Office.js 要求命令页在就绪后至少注册一个处理器，
// 否则某些版本的 Word 会在控制台报 "no handler" 警告。空实现即可。
Office.onReady(() => {
  /* 没有需要注册的命令。见文件头说明。 */
});
