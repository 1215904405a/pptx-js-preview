# pptx-js-preview

纯前端 PPTX 解析与预览插件。文件只在浏览器本地处理，不上传服务器。

当前阶段聚焦**高还原预览**：形状、文本、图片、表格、图表、SmartArt、渐变和常见 DrawingML 效果。底层渲染引擎选用 [`@aiden0z/pptx-renderer`](https://github.com/aiden0z/pptx-renderer)（Apache-2.0），它会把 OOXML 解析成 HTML/SVG DOM，文本可选中，结构还原度明显高于早期的 `pptx-preview` / PPTXjs 方案。

## 本地使用

```bash
cd pptx_js
npm install
npm run make:sample
npm run dev
```

浏览器打开提示的本地地址后，可以：

- 自动加载 `public/samples/demo.pptx`
- 点击选择本地 `.pptx`
- 把文件拖进预览区

## 安装

```bash
npm install pptx-js-preview
```

仓库地址：https://github.com/1215904405a/pptx-js-preview

## 作为插件接入

```ts
import { PptxPreview } from 'pptx-js-preview';

const preview = new PptxPreview('#viewer', {
  locale: 'zh',
  mode: 'slide',
});

await preview.load(file); // File / Blob / ArrayBuffer / URL
```

也可以使用自定义元素：

```html
<pptx-preview src="./demo.pptx" locale="zh"></pptx-preview>
<script type="module" src="./dist/pptx-js.js"></script>
```

## 解析 API

预览之外，也可以只拿结构化模型：

```ts
import { parsePptx } from 'pptx-js-preview';

const presentation = await parsePptx(file);
console.log(presentation.slides.length, presentation.width, presentation.height);
```

## 打包与后续发布

```bash
npm run build
```

产物在 `dist/`：

- `pptx-js.js`：ESM，可用打包器或 `<script type="module">` 引入
- `pptx-js.css`：样式（JS 入口也会自动注入）
- `index.d.ts`：类型

后续发布到 GitHub 时，把源码和 `dist/` 一起提交即可。若还要发 npm，再执行 `npm publish`。

## 可选：EMF / SmartArt 回退图

部分 PPTX 会把 SmartArt 或矢量图存成 EMF，并内嵌 PDF 预览。需要更高还原时安装 `pdfjs-dist`，并传入资源地址：

```ts
const preview = new PptxPreview('#viewer', {
  pdfjs: {
    moduleUrl: '/vendor/pdfjs/pdf.min.mjs',
    workerUrl: '/vendor/pdfjs/pdf.worker.min.mjs',
  },
});
```

本地演示会自动把这两个文件复制到 `public/vendor/pdfjs/`。

## 当前边界

预览优先，暂不包含编辑、动画播放和幻灯片切换效果。以下能力取决于源文件和底层引擎：完整 3D、任意 EMF/WMF 矢量重绘、OLE 对象执行。复杂模板的还原度会低于普通办公文稿。

## License

Apache-2.0。第三方组件见 `NOTICE`。
