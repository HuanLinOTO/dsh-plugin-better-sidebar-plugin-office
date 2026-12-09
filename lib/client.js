window.__ModuleLoader__.load({
	id: "@huanlin/dsh-plugin-better-sidebar-plugin-office",
	factory: (require) => {
		var module = { exports: {} };
		var exports = module.exports;
		Object.defineProperty(exports, Symbol.toStringTag, { value: "Module" });
		let react = require("react");
		let react_jsx_runtime = require("react/jsx-runtime");
		// src/client/lazy-office.tsx
		/**
		* Lazy Office chunk wrapper: mirrors better-sidebar's `lazyChunkComponent` /
		* `LazyChunkView` contract (loading placeholder while the chunk script
		* arrives, readable error instead of a blank pane) but loads the chunk
		* through the DSH client-module loader's `require.async` rather than a
		* plugin-owned `/sidebar/bundle` route.
		*
		* The descriptor contract is `component: (props) => ReactNode`, and
		* better-sidebar renders descriptors both by calling them and through
		* `createElement`; the returned wrapper therefore contains no hooks. All
		* state lives in {@link LazyOfficeView}, which the wrapper creates.
		*/
		/**
		* Package-local chunk specifiers. The build emits each one as
		* `lib/client.<name>.js`; the loader fetches it from
		* `/plugins/<pkg>/client.<name>.js?rev=<rev>` on first use.
		*/
		const CHUNK_SPECS = {
			docx: "./client.docx.js",
			xlsx: "./client.xlsx.js",
			pptx: "./client.pptx.js"
		};
		/** Load one package-local chunk through the factory's asynchronous require. */
		function loadOfficeChunk(name) {
			return require.async(CHUNK_SPECS[name]);
		}
		function LazyOfficeView({ load, pick, viewerProps }) {
			const [state, setState] = (0, react.useState)({ status: "loading" });
			(0, react.useEffect)(() => {
				let cancelled = false;
				setState({ status: "loading" });
				load().then((mod) => {
					if (cancelled) return;
					const Component = pick(mod);
					if (Component === void 0) {
						setState({
							status: "error",
							message: "the Office viewer chunk did not export its component"
						});
						return;
					}
					setState({
						status: "ready",
						Component
					});
				}).catch((error) => {
					if (cancelled) return;
					setState({
						status: "error",
						message: error instanceof Error ? error.message : String(error)
					});
				});
				return () => {
					cancelled = true;
				};
			}, [load, pick]);
			const { css, t } = viewerProps;
			if (state.status === "loading") return /* @__PURE__ */ (0, react_jsx_runtime.jsx)("div", {
				className: css.editorPlaceholder,
				children: t("loading")
			});
			if (state.status === "error") return /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("div", {
				className: css.editorBinary,
				children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)("span", {
					className: css.editorBinaryNotice,
					children: state.message
				}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)("a", {
					className: css.editorDownloadLink,
					href: viewerProps.downloadUrl,
					download: true,
					children: t("downloadToView")
				})]
			});
			return (0, react.createElement)(state.Component, viewerProps);
		}
		/**
		* Build a descriptor-compatible lazy wrapper around one chunk component.
		* @param load - module-level loader; a source `import()` the build turns into
		*   `require.async('./client.<name>.js')`.
		* @param pick - module-level selector for the chunk's renderer component.
		*/
		function lazyOfficeComponent(load, pick) {
			return (props) => (0, react.createElement)(LazyOfficeView, {
				load,
				pick,
				viewerProps: props
			});
		}
		// src/client/icons.tsx
		/** Word viewer glyph: a document frame with a "W". */
		const IconDocxOutline16 = ({ size = 16, className }) => /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("svg", {
			width: size,
			height: size,
			className,
			viewBox: "0 0 16 16",
			fill: "none",
			xmlns: "http://www.w3.org/2000/svg",
			children: [
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)("path", {
					d: "M3.5 1.5h6.5L13.5 5v9.5h-10z",
					stroke: "currentColor",
					strokeWidth: "1.5",
					strokeLinejoin: "round"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)("path", {
					d: "M9.5 1.5V5h4",
					stroke: "currentColor",
					strokeWidth: "1.5",
					strokeLinejoin: "round"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)("path", {
					d: "M6.2 13.4 7.4 10l1.2 3.4M7.4 10.6l-.35-1.1c-.2-.62.2-1.25.85-1.25h.2c.65 0 1.05.63.85 1.25l-.35 1.1",
					stroke: "currentColor",
					strokeWidth: "1.25",
					strokeLinecap: "round",
					strokeLinejoin: "round"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)("path", {
					d: "M8.75 10.6 9.2 9.4",
					stroke: "currentColor",
					strokeWidth: "1.25",
					strokeLinecap: "round"
				})
			]
		});
		/** Excel viewer glyph: a spreadsheet grid. */
		const IconXlsxOutline16 = ({ size = 16, className }) => /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("svg", {
			width: size,
			height: size,
			className,
			viewBox: "0 0 16 16",
			fill: "none",
			xmlns: "http://www.w3.org/2000/svg",
			children: [
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)("rect", {
					x: "1.5",
					y: "2",
					width: "13",
					height: "12",
					rx: "2",
					stroke: "currentColor",
					strokeWidth: "1.5"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)("path", {
					d: "M1.5 6h13M1.5 9.5h13M6 6v8M10.5 6v8",
					stroke: "currentColor",
					strokeWidth: "1.25"
				}),
				/* @__PURE__ */ (0, react_jsx_runtime.jsx)("path", {
					d: "m3.8 13.2 2-3M5.8 13.2l-2-3",
					stroke: "currentColor",
					strokeWidth: "1.25",
					strokeLinecap: "round"
				})
			]
		});
		/** PowerPoint viewer glyph: a chart with rising bars. */
		const IconPptxOutline16 = ({ size = 16, className }) => /* @__PURE__ */ (0, react_jsx_runtime.jsxs)("svg", {
			width: size,
			height: size,
			className,
			viewBox: "0 0 16 16",
			fill: "none",
			xmlns: "http://www.w3.org/2000/svg",
			children: [/* @__PURE__ */ (0, react_jsx_runtime.jsx)("rect", {
				x: "1.5",
				y: "2.5",
				width: "13",
				height: "11",
				rx: "2",
				stroke: "currentColor",
				strokeWidth: "1.5"
			}), /* @__PURE__ */ (0, react_jsx_runtime.jsx)("path", {
				d: "M4 12.5v-3M7 12.5V7M10 12.5V4.5M13 12.5v-1.5",
				stroke: "currentColor",
				strokeWidth: "1.5",
				strokeLinecap: "round"
			})]
		});
		// src/client/locales.ts
		/** Locale namespace id (matches the cordis.patch.yml plugin id). */
		const NS = "dsh-better-sidebar-plugin-office";
		/** English dictionary. */
		const en = {
			loading: "Loading…",
			downloadToView: "Download to view",
			previousSlide: "Previous",
			nextSlide: "Next",
			zoom: "Zoom",
			zoomHint: "Alt + wheel",
			viewerDocx: "Word",
			viewerXlsx: "Excel",
			viewerPptx: "PowerPoint"
		};
		/** Chinese dictionary (key-set-equal to en, enforced by the type annotation). */
		const zh = {
			loading: "加载中…",
			downloadToView: "下载查看",
			previousSlide: "上一页",
			nextSlide: "下一页",
			zoom: "缩放",
			zoomHint: "Alt + 滚轮",
			viewerDocx: "Word 文档",
			viewerXlsx: "Excel 表格",
			viewerPptx: "PPT 演示"
		};
		/**
		* The DSH locale service face (mirror of `@deepseek-ai/dsh-client-locale`'s
		* LocaleRuntime — only the slice the copy needs). Attached by the apply
		* function via {@link attachLocale}; absent in standalone/test compositions,
		* where the browser language is used instead.
		*/
		let localeService;
		/**
		* The better-locale override store face (mirror of `BetterLocaleStore`'s
		* `getOverride`). Attached by the apply function via
		* {@link attachBetterLocale}; absent when dsh-plugin-better-locale is not
		* installed, in which case the zh/en chain runs unchanged.
		*/
		let betterLocaleStore;
		/** Attach (or detach, with undefined) the DSH locale service. */
		function attachLocale(service) {
			localeService = service;
		}
		/** Attach (or detach, with undefined) the better-locale override store. */
		function attachBetterLocale(store) {
			betterLocaleStore = store;
		}
		/**
		* The active locale id ('zh' | 'en'): the DSH locale service's snapshot when
		* attached, else the browser language.
		*/
		function activeLocale() {
			return localeService?.getSnapshot().active ?? (typeof navigator !== "undefined" ? navigator.language : "") ?? "en";
		}
		/** Translate a copy key in the active locale (zh → zh, else en). */
		function t(key) {
			const dshActive = localeService?.getSnapshot().active ?? "";
			const override = betterLocaleStore?.getOverride(dshActive, NS, key);
			if (override !== void 0) return override;
			return (activeLocale().toLowerCase().startsWith("zh") ? zh : en)[key];
		}
		// src/client/dictionaries.ts
		/** All override-language dictionaries for the `NS` namespace. */
		const dicts = {
			ja: {
				loading: "読み込み中…",
				downloadToView: "ダウンロードして表示",
				previousSlide: "前のスライド",
				nextSlide: "次のスライド",
				zoom: "ズーム",
				zoomHint: "Alt + ホイール",
				viewerDocx: "Word 文書",
				viewerXlsx: "Excel スプレッドシート",
				viewerPptx: "PowerPoint プレゼンテーション"
			},
			de: {
				loading: "Wird geladen…",
				downloadToView: "Zum Anzeigen herunterladen",
				previousSlide: "Vorherige Folie",
				nextSlide: "Nächste Folie",
				zoom: "Zoomen",
				zoomHint: "Alt + Mausrad",
				viewerDocx: "Word-Dokument",
				viewerXlsx: "Excel-Tabelle",
				viewerPptx: "PowerPoint-Präsentation"
			},
			fr: {
				loading: "Chargement…",
				downloadToView: "Télécharger pour afficher",
				previousSlide: "Diapositive précédente",
				nextSlide: "Diapositive suivante",
				zoom: "Zoom",
				zoomHint: "Alt + molette",
				viewerDocx: "Document Word",
				viewerXlsx: "Feuille Excel",
				viewerPptx: "Présentation PowerPoint"
			},
			pt: {
				loading: "Carregando…",
				downloadToView: "Baixar para visualizar",
				previousSlide: "Slide anterior",
				nextSlide: "Próximo slide",
				zoom: "Zoom",
				zoomHint: "Alt + roda",
				viewerDocx: "Documento Word",
				viewerXlsx: "Planilha Excel",
				viewerPptx: "Apresentação PowerPoint"
			},
			ko: {
				loading: "불러오는 중…",
				downloadToView: "다운로드하여 보기",
				previousSlide: "이전 슬라이드",
				nextSlide: "다음 슬라이드",
				zoom: "확대/축소",
				zoomHint: "Alt + 휠",
				viewerDocx: "Word 문서",
				viewerXlsx: "Excel 표",
				viewerPptx: "PowerPoint 프레젠테이션"
			},
			ar: {
				loading: "جارٍ التحميل…",
				downloadToView: "تنزيل للعرض",
				previousSlide: "الشريحة السابقة",
				nextSlide: "الشريحة التالية",
				zoom: "تكبير/تصغير",
				zoomHint: "Alt + عجلة الفأرة",
				viewerDocx: "مستند Word",
				viewerXlsx: "جدول Excel",
				viewerPptx: "عرض PowerPoint"
			},
			hi: {
				loading: "लोड हो रहा है…",
				downloadToView: "देखने के लिए डाउनलोड करें",
				previousSlide: "पिछली स्लाइड",
				nextSlide: "अगली स्लाइड",
				zoom: "ज़ूम",
				zoomHint: "Alt + स्क्रॉल व्हील",
				viewerDocx: "Word दस्तावेज़",
				viewerXlsx: "Excel स्प्रेडशीट",
				viewerPptx: "PowerPoint प्रस्तुति"
			},
			id: {
				loading: "Memuat…",
				downloadToView: "Unduh untuk melihat",
				previousSlide: "Slide sebelumnya",
				nextSlide: "Slide berikutnya",
				zoom: "Perbesar",
				zoomHint: "Alt + roda gulir",
				viewerDocx: "Dokumen Word",
				viewerXlsx: "Spreadsheet Excel",
				viewerPptx: "Presentasi PowerPoint"
			},
			tr: {
				loading: "Yükleniyor…",
				downloadToView: "Görüntülemek için indir",
				previousSlide: "Önceki slayt",
				nextSlide: "Sonraki slayt",
				zoom: "Yakınlaştır",
				zoomHint: "Alt + tekerlek",
				viewerDocx: "Word belgesi",
				viewerXlsx: "Excel tablosu",
				viewerPptx: "PowerPoint sunumu"
			},
			vi: {
				loading: "Đang tải…",
				downloadToView: "Tải xuống để xem",
				previousSlide: "Trang trước",
				nextSlide: "Trang sau",
				zoom: "Thu phóng",
				zoomHint: "Alt + con lăn",
				viewerDocx: "Tài liệu Word",
				viewerXlsx: "Bảng tính Excel",
				viewerPptx: "Bản trình bày PowerPoint"
			},
			th: {
				loading: "กำลังโหลด…",
				downloadToView: "ดาวน์โหลดเพื่อดู",
				previousSlide: "สไลด์ก่อนหน้า",
				nextSlide: "สไลด์ถัดไป",
				zoom: "ซูม",
				zoomHint: "Alt + ล้อเลื่อน",
				viewerDocx: "เอกสาร Word",
				viewerXlsx: "สเปรดชีต Excel",
				viewerPptx: "งานนำเสนอ PowerPoint"
			},
			ru: {
				loading: "Загрузка…",
				downloadToView: "Скачать для просмотра",
				previousSlide: "Предыдущий слайд",
				nextSlide: "Следующий слайд",
				zoom: "Масштаб",
				zoomHint: "Alt + колесо",
				viewerDocx: "Документ Word",
				viewerXlsx: "Таблица Excel",
				viewerPptx: "Презентация PowerPoint"
			},
			it: {
				loading: "Caricamento…",
				downloadToView: "Scarica per visualizzare",
				previousSlide: "Diapositiva precedente",
				nextSlide: "Diapositiva successiva",
				zoom: "Zoom",
				zoomHint: "Alt + rotella",
				viewerDocx: "Documento Word",
				viewerXlsx: "Foglio Excel",
				viewerPptx: "Presentazione PowerPoint"
			},
			nl: {
				loading: "Laden…",
				downloadToView: "Downloaden om te bekijken",
				previousSlide: "Vorige dia",
				nextSlide: "Volgende dia",
				zoom: "Zoomen",
				zoomHint: "Alt + muiswiel",
				viewerDocx: "Word-document",
				viewerXlsx: "Excel-werkblad",
				viewerPptx: "PowerPoint-presentatie"
			},
			sv: {
				loading: "Läser in…",
				downloadToView: "Ladda ner för att visa",
				previousSlide: "Föregående bild",
				nextSlide: "Nästa bild",
				zoom: "Zooma",
				zoomHint: "Alt + mushjul",
				viewerDocx: "Word-dokument",
				viewerXlsx: "Excel-kalkylblad",
				viewerPptx: "PowerPoint-presentation"
			},
			pl: {
				loading: "Wczytywanie…",
				downloadToView: "Pobierz, aby wyświetlić",
				previousSlide: "Poprzedni slajd",
				nextSlide: "Następny slajd",
				zoom: "Powiększenie",
				zoomHint: "Alt + kółko myszy",
				viewerDocx: "Dokument Word",
				viewerXlsx: "Arkusz Excel",
				viewerPptx: "Prezentacja PowerPoint"
			},
			"zh-HK": {
				loading: "載入中…",
				downloadToView: "下載檢視",
				previousSlide: "上一頁",
				nextSlide: "下一頁",
				zoom: "縮放",
				zoomHint: "Alt + 滾輪",
				viewerDocx: "Word 文件",
				viewerXlsx: "Excel 試算表",
				viewerPptx: "PPT 簡報"
			},
			"zh-TW": {
				loading: "載入中…",
				downloadToView: "下載檢視",
				previousSlide: "上一頁",
				nextSlide: "下一頁",
				zoom: "縮放",
				zoomHint: "Alt + 滾輪",
				viewerDocx: "Word 文件",
				viewerXlsx: "Excel 試算表",
				viewerPptx: "PPT 簡報"
			},
			"zh-MO": {
				loading: "載入中…",
				downloadToView: "下載檢視",
				previousSlide: "上一頁",
				nextSlide: "下一頁",
				zoom: "縮放",
				zoomHint: "Alt + 滾輪",
				viewerDocx: "Word 文件",
				viewerXlsx: "Excel 試算表",
				viewerPptx: "PPT 簡報"
			}
		};
		// src/client/urls.ts
		/** Absolute URL of the media route for one path (raw bytes). */
		function mediaUrl(scope, path) {
			return fileUrl(scope, path, false);
		}
		/** Absolute URL of the download route (Content-Disposition: attachment). */
		function downloadUrl(scope, path) {
			return fileUrl(scope, path, true);
		}
		/** Shared URL builder for the /sidebar/file route (media vs download). */
		function fileUrl(scope, path, download) {
			const params = new URLSearchParams({
				sessionId: scope.sessionId,
				path
			});
			if (scope.cwd !== void 0 && scope.cwd !== "") params.set("cwd", scope.cwd);
			if (download) params.set("download", "1");
			return `/sidebar/file?${params.toString()}`;
		}
		// \0dsh-css:/Users/welpher/orca/workspaces/dsh-plugin-better-sidebar-plugin-office/fix-client-lazy-chunks/src/client/office.module.css.mjs
		const css = "/* Office preview styles (extracted from dsh-better-sidebar's sidebar.9hpq9a_module.9hpq9a_css\n   when the office viewers moved into this plugin). The shared placeholder /\n   binary-fallback / download-link affordances are scoped here too so the\n   plugin is self-contained. */\n\n/* Loading / empty state shared by the docx / xlsx / pptx views. */\n.9hpq9a_editorPlaceholder {\n  flex: 1;\n  display: flex;\n  align-items: center;\n  justify-content: center;\n  font: var(--dsw-font-xxs-12);\n  color: var(--dsw-alias-label-tertiary);\n  padding: 16px;\n  text-align: center;\n}\n\n/* Error / download-only fallback: a centered notice plus a download link —\n   the user always gets the file. */\n.9hpq9a_editorBinary {\n  flex: 1;\n  display: flex;\n  flex-direction: column;\n  align-items: center;\n  justify-content: center;\n  gap: 12px;\n  padding: 24px 16px;\n  text-align: center;\n}\n\n.9hpq9a_editorBinaryNotice {\n  font: var(--dsw-font-xxs-12);\n  color: var(--dsw-alias-label-tertiary);\n}\n\n.9hpq9a_editorDownloadLink {\n  display: inline-flex;\n  align-items: center;\n  gap: 6px;\n  padding: 6px 14px;\n  border: 1px solid var(--dsw-alias-border-l2);\n  border-radius: 6px;\n  background: var(--dsw-alias-bg-layer-2);\n  color: var(--dsw-alias-label-primary);\n  font: var(--dsw-font-xxs-strong-12);\n  text-decoration: none;\n  cursor: pointer;\n  transition:\n    background var(--ds-transition-duration-slow) var(--ds-ease-in-out),\n    border-color var(--ds-transition-duration-slow) var(--ds-ease-in-out);\n}\n\n.9hpq9a_editorDownloadLink:hover {\n  background: var(--dsw-alias-interactive-bg-hover);\n  border-color: var(--dsw-alias-border-l2);\n}\n\n.9hpq9a_editorError {\n  padding: 12px 16px;\n  font: var(--dsw-font-xxs-12);\n  color: var(--dsw-alias-state-error-primary);\n}\n\n/* Word preview: the document scrolls independently while the zoom control\n   stays pinned to the bottom edge. */\n.9hpq9a_editorDocx {\n  flex: 1;\n  min-height: 0;\n  display: flex;\n  flex-direction: column;\n  background: var(--dsw-alias-bg-base);\n}\n\n.9hpq9a_editorDocxViewport {\n  flex: 1;\n  min-height: 0;\n  display: flex;\n  flex-direction: column;\n  overflow: auto;\n  background: var(--dsw-alias-bg-base);\n}\n\n/* The Word renderer renders into a wrapper div with .9hpq9a_docx className; the host\n   above scrolls while the wrapper holds the page flow. */\n.9hpq9a_editorDocxWrap {\n  flex: none;\n  padding: 16px;\n}\n\n.9hpq9a_editorDocxZoom {\n  flex: none;\n  display: flex;\n  align-items: center;\n  gap: 8px;\n  min-height: 34px;\n  padding: 4px 10px;\n  border-top: 1px solid var(--dsw-alias-border-l1);\n  background: var(--dsw-alias-bg-layer-1);\n}\n\n.9hpq9a_editorDocxZoomHint,\n.9hpq9a_editorDocxZoomValue {\n  flex: none;\n  font: var(--dsw-font-xxxs-11);\n  color: var(--dsw-alias-label-tertiary);\n}\n\n.9hpq9a_editorDocxZoomValue {\n  width: 36px;\n  text-align: right;\n}\n\n.9hpq9a_editorDocxZoomRange {\n  flex: 1;\n  min-width: 72px;\n  accent-color: var(--dsw-alias-brand-primary);\n  cursor: pointer;\n}\n\n/* Excel preview: the spreadsheet canvas fills the pane; the overlay covers it\n   while loading / on error. */\n.9hpq9a_editorXlsx {\n  position: relative;\n  flex: 1;\n  min-height: 0;\n  overflow: hidden;\n  background: var(--dsw-alias-bg-base);\n}\n\n.9hpq9a_editorSheetHost {\n  width: 100%;\n  height: 100%;\n  min-width: 0;\n  min-height: 0;\n}\n\n.9hpq9a_editorOfficeOverlay {\n  position: absolute;\n  inset: 0;\n  z-index: 2;\n  display: flex;\n  background: var(--dsw-alias-bg-base);\n}\n\n/* PPTX preview: a pinned toolbar over a scrolling slide stage. */\n.9hpq9a_editorPptx {\n  flex: 1;\n  min-height: 0;\n  display: flex;\n  flex-direction: column;\n  background: var(--dsw-alias-bg-base);\n}\n\n.9hpq9a_editorPptxToolbar {\n  flex: none;\n  display: flex;\n  align-items: center;\n  justify-content: center;\n  gap: 8px;\n  padding: 6px 8px;\n  border-bottom: 1px solid var(--dsw-alias-border-l1);\n}\n\n.9hpq9a_editorPptxToolbar .9hpq9a_editorDownloadLink {\n  margin-left: auto;\n}\n\n.9hpq9a_editorPptxButton {\n  height: 28px;\n  padding: 0 10px;\n  border: 1px solid var(--dsw-alias-border-l2);\n  border-radius: 6px;\n  background: var(--dsw-alias-bg-layer-2);\n  color: var(--dsw-alias-label-secondary);\n  font: var(--dsw-font-xxs-strong-12);\n  cursor: pointer;\n}\n\n.9hpq9a_editorPptxButton:hover:not(:disabled) {\n  background: var(--dsw-alias-interactive-bg-hover);\n  color: var(--dsw-alias-label-primary);\n}\n\n.9hpq9a_editorPptxButton:disabled {\n  opacity: 0.4;\n  cursor: default;\n}\n\n.9hpq9a_editorPptxPosition {\n  min-width: 64px;\n  text-align: center;\n  font: var(--dsw-font-xxs-12);\n  color: var(--dsw-alias-label-tertiary);\n}\n\n.9hpq9a_editorPptxStage {\n  position: relative;\n  flex: 1;\n  min-height: 0;\n  overflow: hidden;\n}\n\n.9hpq9a_editorPptxHost {\n  width: 100%;\n  height: 100%;\n  min-width: 0;\n  min-height: 0;\n  overflow: auto;\n}\n";
		const tagId = "@huanlin/dsh-plugin-better-sidebar-plugin-office/office.module.css";
		if (typeof document !== "undefined" && document.querySelector("style[data-plugin-css=" + JSON.stringify(tagId) + "]") === null) {
			const tag = document.createElement("style");
			tag.dataset.plugin = "@huanlin/dsh-plugin-better-sidebar-plugin-office";
			tag.dataset.pluginCss = tagId;
			tag.textContent = css;
			document.head.appendChild(tag);
		}
		var office_module_css_default = {
			"module": "9hpq9a_module",
			"css": "9hpq9a_css",
			"editorPlaceholder": "9hpq9a_editorPlaceholder",
			"editorBinary": "9hpq9a_editorBinary",
			"editorBinaryNotice": "9hpq9a_editorBinaryNotice",
			"editorDownloadLink": "9hpq9a_editorDownloadLink",
			"editorError": "9hpq9a_editorError",
			"editorDocx": "9hpq9a_editorDocx",
			"editorDocxViewport": "9hpq9a_editorDocxViewport",
			"docx": "9hpq9a_docx",
			"editorDocxWrap": "9hpq9a_editorDocxWrap",
			"editorDocxZoom": "9hpq9a_editorDocxZoom",
			"editorDocxZoomHint": "9hpq9a_editorDocxZoomHint",
			"editorDocxZoomValue": "9hpq9a_editorDocxZoomValue",
			"editorDocxZoomRange": "9hpq9a_editorDocxZoomRange",
			"editorXlsx": "9hpq9a_editorXlsx",
			"editorSheetHost": "9hpq9a_editorSheetHost",
			"editorOfficeOverlay": "9hpq9a_editorOfficeOverlay",
			"editorPptx": "9hpq9a_editorPptx",
			"editorPptxToolbar": "9hpq9a_editorPptxToolbar",
			"editorPptxButton": "9hpq9a_editorPptxButton",
			"editorPptxPosition": "9hpq9a_editorPptxPosition",
			"editorPptxStage": "9hpq9a_editorPptxStage",
			"editorPptxHost": "9hpq9a_editorPptxHost"
		};
		// src/client/index.tsx
		/**
		* Client half of @huanlin/dsh-plugin-better-sidebar-plugin-office: registers
		* the three Office file viewers (docx / xlsx / pptx) through better-sidebar's
		* `ctx.betterSidebar.registerFileViewer`. The descriptors are identical in
		* shape to the built-ins they replace (same viewer ids, exts, mediaUrl
		* strategy, priority 0) so existing files route the same way, and the Side
		* card settings inventory shows them with their own title + icon.
		*
		* This entry bundle holds no Office render library: each viewer's renderer
		* lives in its own package-local chunk (`lib/client.<name>.js`) and is fetched
		* by the DSH client-module loader only when a file of that type is first
		* opened. The lazy wrapper mirrors better-sidebar's `lazyChunkComponent`
		* loading/error affordances.
		*/
		/** Services required before mounting: better-sidebar's client service + the
		*  DSH locale service (the viewer copy follows its active locale). */
		const inject = ["betterSidebar", "locale"];
		/** Loaders for the three package-local chunks; each calls
		*  `require.async('./client.<name>.js')`. Module-level so the wrappers keep a
		*  stable identity across descriptor reads. */
		const loadDocx = () => loadOfficeChunk("docx");
		const loadXlsx = () => loadOfficeChunk("xlsx");
		const loadPptx = () => loadOfficeChunk("pptx");
		const LazyDocxView = lazyOfficeComponent(loadDocx, (mod) => mod.DocxView);
		const LazyXlsxView = lazyOfficeComponent(loadXlsx, (mod) => mod.XlsxView);
		const LazyPptxView = lazyOfficeComponent(loadPptx, (mod) => mod.PptxView);
		/** Compute the props every chunked viewer receives from the entry bundle. */
		function viewerProps(scope, path, title) {
			return {
				mediaUrl: mediaUrl(scope, path),
				downloadUrl: downloadUrl(scope, path),
				title,
				t,
				css: office_module_css_default
			};
		}
		/** The three Office viewer descriptors (id / exts match the former built-ins). */
		function officeViewers() {
			return [
				{
					id: "docx",
					title: () => t("viewerDocx"),
					icon: (size) => (0, react.createElement)(IconDocxOutline16, { size }),
					exts: ["docx"],
					fetchStrategy: "mediaUrl",
					component: ({ scope, path, title }) => (0, react.createElement)(LazyDocxView, viewerProps(scope, path, title))
				},
				{
					id: "xlsx",
					title: () => t("viewerXlsx"),
					icon: (size) => (0, react.createElement)(IconXlsxOutline16, { size }),
					exts: ["xlsx"],
					fetchStrategy: "mediaUrl",
					component: ({ scope, path, title }) => (0, react.createElement)(LazyXlsxView, viewerProps(scope, path, title))
				},
				{
					id: "pptx",
					title: () => t("viewerPptx"),
					icon: (size) => (0, react.createElement)(IconPptxOutline16, { size }),
					exts: ["pptx"],
					fetchStrategy: "mediaUrl",
					component: ({ scope, path, title }) => (0, react.createElement)(LazyPptxView, viewerProps(scope, path, title))
				}
			];
		}
		/**
		* Client plugin body.
		* @param ctx - the client cordis context (betterSidebar + locale services).
		*/
		function apply(ctx) {
			const locale = ctx.locale;
			attachLocale(locale);
			ctx.effect(() => locale.register(NS, {
				zh,
				en
			}), "dsh-better-sidebar-plugin-office: dictionaries");
			ctx.effect(() => {
				let dispose;
				const sync = () => {
					dispose?.();
					dispose = void 0;
					const store = ctx.get("betterLocale");
					attachBetterLocale(store);
					if (store !== void 0) dispose = store.register(NS, dicts);
				};
				sync();
				const unsubscribe = locale.subscribe(sync);
				return () => {
					unsubscribe();
					dispose?.();
					attachBetterLocale(void 0);
				};
			}, "dsh-better-sidebar-plugin-office: better-locale lazy integration");
			const betterSidebar = ctx.betterSidebar;
			if (betterSidebar === void 0) return;
			for (const viewer of officeViewers()) ctx.effect(() => betterSidebar.registerFileViewer(viewer), `dsh-better-sidebar-plugin-office: viewer ${viewer.id}`);
		}
		exports.apply = apply;
		exports.inject = inject;
		exports.officeViewers = officeViewers;
		return module.exports;
	}
});

//# sourceMappingURL=client.js.map