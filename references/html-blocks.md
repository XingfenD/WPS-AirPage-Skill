# 富文本与原生 HTML 块写入指南

向 AirPage / 智能文档 / kdocs 写入可预览的富文本 HTML 页面、动态 SVG 与交互图示（原生 HTML 块，不是 HTML 代码块）时阅读本文。

## 关键事实

1. **HTML 代码块 ≠ HTML 块**
   - `codeBlock (lang: 21)` 只展示源码，不支持 HTML 预览。
   - 真正的「HTML 块」是 `paragraph` 内嵌单个 `WPSDocument`（`wpsDocumentType: "html"`、`viewType: "attachmentPreviewView"`、`status: "UPLOAD_SUCCESS"`），编辑器内渲染为 `iframe.doc-preview-iframe`。
2. **写入路径（REST + WS）**：REST 上传附件（`content_type: "text/html"`）与 `block.insert` 建附件卡 → 编辑器页面内用协同 WS 发一条 `setAttrs` 把节点升级为预览态并写入 `width/height`。
   - REST 只认导出态属性（`viewType: 4`，附件卡）；预览态属性是编辑器运行时属性，只能通过 WS OT 提交写入。
3. **HTML 块内支持内联 JS 与弹窗交互**
   - `iframe.doc-preview-iframe` 的 `sandbox` 为 `allow-scripts allow-same-origin allow-popups allow-forms allow-presentation`，CSP `script-src` 放行 `'unsafe-inline' 'unsafe-eval'`。
   - SVG 节点弹窗栈、悬停联动、Tab/筛选等均可在 HTML 块内完整运行；弹窗作用域限于各自 iframe（点右上角「浮窗预览」可全屏）。

## 依赖路径

| 资源 | 路径 |
|------|------|
| 鉴权凭据（`cookie` + `csrf`） | `~/.claude/secrets/wps365.json` |
| 持久化浏览器 profile | `~/.claude/secrets/wps-airpage-profile/` |
| AirPage CLI 与 Client | `<skill>/scripts/{cli,client,credentials,attachment,utils}.js` |
| Playwright 运行时 | `<skill>/node_modules/playwright` |

先验凭据：`node scripts/cli.js auth`；过期则 `auth --browser` 静默刷新。

## 写入流程：REST + WS

### 1. 上传 HTML 附件

```
POST /api/v3/office/file/{fileId}/attachment/upload/address
body: { name, size, sha1, content_type: "text/html" }
→ { request: { url, method: "PUT", headers }, upload_id }

PUT {request.url}   headers: { ...request.headers, "Content-Type": "text/html" }
→ etag 响应头；对象 key 取 x-obs-save-key 或 newfilename（新版存储只返回 newfilename）

POST /api/v3/office/file/{fileId}/attachment/upload/complete
body: { upload_id, params: { etag, key } }
→ { attachment_id }
```

### 2. 取文档当前版本

```
POST /api/v3/office/file/{fileId}/open/otl    body: {}
→ { version }   // 后续 outline.exec 的 versionFrom
```

### 3. REST 插入附件卡

```js
client.insertBlocks(fileId, 'doc', index, [{
  type: 'paragraph', attrs: { align: 1 },
  content: [{
    type: 'WPSDocument',
    attrs: {
      wpsDocumentId: attachment_id,
      wpsDocumentName: name,
      wpsDocumentType: 'html',
      viewType: 4,        // 附件卡；预览态靠下一步的 WS 提交
      version: 2,
      size,
    },
  }],
}]);
```

### 4. WS 升级为预览态

1. Playwright 打开 `https://365.kdocs.cn/office/o/{fileId}`（注入 `creds.cookie` 到 `.kdocs.cn`）。
2. **滚到刚插入的块**，让虚拟滚动把它物化进编辑器状态（未物化的节点无法 setAttrs）。
3. 从编辑器状态取节点位置：
   ```js
   window.APP.OTL.view.state.doc.descendants((node, pos) => {
     if (node.type.name === 'WPSDocument' && node.attrs.wpsDocumentId === attachment_id) found = pos;
   });
   ```
4. 取 WS 子协议 token 并建连：
   ```js
   const sess = await (await fetch(`/api/v3/office/session/${fileId}/otl?first`,
     { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' })).json();
   const ws = new WebSocket(
     `wss://365.kdocs.cn/websocket/v3/region/${sess.region}?office_type=otl&file_id=${fileId}&supportBrCompress=true`,
     [sess.token]   // 必须作为 Sec-WebSocket-Protocol，否则握手 1006
   );
   ```
5. 握手 + 提交：
   ```js
   ws.send(JSON.stringify({ cmd: 'session.open', args: {
     connid, open_args: { password:'', readonly:false, modifyPassword:'', sync:false,
                          startVersion: version, endVersion: version, autoSlim:true, connRenderMode:0 },
     conn_type: 0 }, sequence: 0 }));   // 等 event: session.open

   const link = `https://365.kdocs.cn/office/w/${linkId}?sub_file_id=${attachment_id}&attachment_store_type=upload_ks3&disablePlugins&readonly`;
   const attrs = {
     uuid, userId, wpsDocumentName: name, wpsDocumentType: 'html',
     viewType: 'attachmentPreviewView', status: 'UPLOAD_SUCCESS',
     size, storageVersion: 1, wpsDocumentId: attachment_id, wpsDocumentLink: link,
     width: 740, height: 460, align: '', zoom: '',
   };
   ws.send(JSON.stringify({ cmd: 'outline.exec', args: { versionFrom: version, commits: [{
     id: random80, type: 'WPS_DOCUMENT_CMD.UPDATE_ATTACHMENTS', basicType: 'element',
     userID, realUserID: userID, clientID,
     steps: [{ stepType: 'setAttrs', pos, attrs, size: 1, extend: false, updateBlame: false, ids: { id: random5 } }],
     inverts: [], time: Date.now(), params: {}, mirror: null,
     meta: { notAddToHistory: true, redo: null },
   }], clientID, telepointers: { type: 'node' }, sequence: 0 }, sequence: 0, seq: 0 }));
   // 等 event: outline_apply_success；用 result.versionTo 更新 version 再发下一条
   ```
6. **尺寸调整**：同一会话发 `WPS_DOCUMENT_CMD.RESIZE`，步骤同上，`attrs` 为节点当前属性 + 目标 `width/height`。
7. 回读验证：`POST /open/otl`，确认节点 `viewType: "attachmentPreviewView"` 且 `width/height` 已持久化。

## 自包含 HTML 打包

对依赖外部 CSS/JS 的本地页面（动态挂载 SVG、弹窗栈、交互控件）：

- 用 Playwright 打开源页面，提取每个 `<figure>` / 图示容器的最终 DOM。
- 保留交互属性（`data-node`、`data-concept`），内联浅色主题 CSS、弹窗壳 DOM、完整依赖 JS（按源页面 `<script>` 顺序，内联前把 `</script>` 转义为 `<\/script`），末尾调用初始化函数。
- iframe 矮框弹窗自适应：
  ```css
  .modal-backdrop { padding: 10px !important; }
  .popup-card { max-height: calc(100vh - 20px) !important; overflow-y: auto !important; }
  ```
- 上传前用 Playwright 以 `viewport: { width: 738, height: 50 }` 打开每个文件自检：`pageerror` 为 0、点击 `[data-node]/[data-concept]` 能挂载 `.popup-card`，并记录真实内容高度。

## 关键参数速查

| 项 | 实测值 / 约束 |
|----|--------------|
| 上传请求 | `POST /attachment/upload/address` 带 `content_type: "text/html"`；`PUT` OBS 带 `Content-Type: text/html` |
| 对象 key | `etag` 响应头 + `x-obs-save-key` **或** `newfilename`（新版存储返回后者） |
| 版本号 | `POST /api/v3/office/file/{fileId}/open/otl` → `version`；不要用 `session.open` 返回的 `latest_revision` |
| WS 地址 | `wss://365.kdocs.cn/websocket/v3/region/{region}?office_type=otl&file_id={fileId}&supportBrCompress=true` |
| WS 子协议 | `POST /api/v3/office/session/{fileId}/otl?first` → `token`，作为 `Sec-WebSocket-Protocol` |
| 预览态 attrs | `viewType: "attachmentPreviewView"`、`status: "UPLOAD_SUCCESS"`、`wpsDocumentLink`、`storageVersion: 1`、`width/height`（数字） |
| 链接格式 | `https://365.kdocs.cn/office/w/{linkId}?sub_file_id={attachment_id}&attachment_store_type=upload_ks3&disablePlugins&readonly` |
| OT 提交类型 | `WPS_DOCUMENT_CMD.UPDATE_ATTACHMENTS`（升级预览）、`WPS_DOCUMENT_CMD.RESIZE`（尺寸） |
| 原生 HTML 块预览容器 | 内宽 `738px`、标题栏 `42px`、默认总高 `600px` |
| HTML 块体积 | 单文件实测 ~410KB 上传稳定 |
| `block.update` | `params` 必须是数组 `[{ operation, blockId, ... }]` |
| 校验写入结果 | 一律用 `block.query ["doc"]` 或 `open/otl`，不要用 `outline`（有索引延迟） |

## 常见踩坑

- **Invalid Version (-132)**：`outline.exec` 的 `versionFrom` 必须等于 `open/otl` 的 `version`；`session.open` 的 `latest_revision` 是缓存值。
- **Apply step failed (-151)**：目标 `WPSDocument` 节点未物化（虚拟滚动未加载）或 `pos` 不属于当前节点。先滚到该块，再从 `APP.OTL.view.state.doc` 实时取 `pos`。
- **WS 握手 1006**：缺少 `Sec-WebSocket-Protocol`；token 只能来自 `/office/session/{fileId}/otl?first`。
- **`pos` 过期**：结构性编辑会移动后续节点位置；每发一条 setAttrs 前重新读节点 `pos`。
- **内联脚本漏依赖**：上传前本地自检 `pageerror === 0` 且弹窗可打开。
