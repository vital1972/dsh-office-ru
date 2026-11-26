window.__ModuleLoader__.load({
	id: "dsh-office-ru",
	factory: (require) => {
		var module = { exports: {} };
		var exports = module.exports;
		Object.defineProperty(exports, Symbol.toStringTag, { value: "Module" });
		//#region \0rolldown/runtime.js
		var __create = Object.create;
		var __defProp = Object.defineProperty;
		var __getOwnPropDesc = Object.getOwnPropertyDescriptor;
		var __getOwnPropNames = Object.getOwnPropertyNames;
		var __getProtoOf = Object.getPrototypeOf;
		var __hasOwnProp = Object.prototype.hasOwnProperty;
		var __copyProps = (to, from, except, desc) => {
			if (from && typeof from === "object" || typeof from === "function") for (var keys = __getOwnPropNames(from), i = 0, n = keys.length, key; i < n; i++) {
				key = keys[i];
				if (!__hasOwnProp.call(to, key) && key !== except) __defProp(to, key, {
					get: ((k) => from[k]).bind(null, key),
					enumerable: !(desc = __getOwnPropDesc(from, key)) || desc.enumerable
				});
			}
			return to;
		};
		var __toESM = (mod, isNodeMode, target) => (target = mod != null ? __create(__getProtoOf(mod)) : {}, __copyProps(isNodeMode || !mod || !mod.__esModule || !__hasOwnProp.call(mod, "default") ? __defProp(target, "default", {
			value: mod,
			enumerable: true
		}) : target, mod));
		//#endregion
		let react = require("react");
		react = __toESM(react, 1);
		//#region lib/types/settings.js
		/**
		* Plugin settings shared by the host and the settings page: defaults and the
		* tolerant reader for the Loader entry config. No schemastery here so the
		* browser bundle stays small.
		*/
		/** The Loader entry id (settings namespace); see cordis.patch.yml. */
		const ENTRY_ID = "copylee-office";
		const DEFAULTS = {
			suite: "auto",
			silent: false,
			follow: true,
			typing: true,
			card: true,
			finalCheck: true,
			preferLive: true,
			showOnOpen: true,
			renderWidth: 1100
		};
		/** Unwrap `.volatile()` refs (`{ get() }`) and fall back to defaults for bad values. */
		function resolveConfig(raw) {
			const out = {};
			if (raw !== null && typeof raw === "object") for (const [key, value] of Object.entries(raw)) out[key] = value !== null && typeof value === "object" && typeof value.get === "function" ? value.get() : value;
			const width = out.renderWidth;
			return {
				suite: out.suite === "office" || out.suite === "wps" ? out.suite : DEFAULTS.suite,
				silent: typeof out.silent === "boolean" ? out.silent : DEFAULTS.silent,
				follow: typeof out.follow === "boolean" ? out.follow : DEFAULTS.follow,
				typing: typeof out.typing === "boolean" ? out.typing : DEFAULTS.typing,
				card: typeof out.card === "boolean" ? out.card : DEFAULTS.card,
				finalCheck: typeof out.finalCheck === "boolean" ? out.finalCheck : DEFAULTS.finalCheck,
				preferLive: typeof out.preferLive === "boolean" ? out.preferLive : DEFAULTS.preferLive,
				showOnOpen: typeof out.showOnOpen === "boolean" ? out.showOnOpen : DEFAULTS.showOnOpen,
				renderWidth: typeof width === "number" && Number.isFinite(width) ? Math.min(2e3, Math.max(600, Math.round(width))) : DEFAULTS.renderWidth
			};
		}
		//#endregion
		//#region lib/types/client/accent.js
		/**
		* The accent colour shared by the copylee DSH plugins (docs/ui-spec.md).
		*
		* One choice — terracotta orange by default, blue or black — is kept in the
		* browser under a key every plugin reads, and painted as two CSS variables on
		* `<body>`, where the Host keeps its own theme variables. A plugin's styles
		* only ever write `var(--cl-accent)` / `var(--cl-accent-ink)`, so changing the
		* colour in any plugin's settings recolours all of them at once.
		*
		* This file is identical in every plugin; change it in all of them together.
		*/
		const ACCENTS = {
			orange: {
				name: "Терракотовый",
				accent: "#D97757",
				ink: "#FFFFFF"
			},
			blue: {
				name: "Синий",
				accent: "#3D63E6",
				ink: "#FFFFFF"
			},
			black: {
				name: "Чёрный",
				accent: "var(--dsw-alias-label-primary, #1F1E1D)",
				ink: "var(--dsw-alias-bg-base, #FFFFFF)"
			}
		};
		const ACCENT_IDS = Object.keys(ACCENTS);
		const DEFAULT_ACCENT = "orange";
		/** Use these in styles; the fallbacks cover the moment before the first paint. */
		const ACCENT = `var(--cl-accent, ${ACCENTS[DEFAULT_ACCENT].accent})`;
		const ACCENT_INK = `var(--cl-accent-ink, ${ACCENTS[DEFAULT_ACCENT].ink})`;
		const KEY = "copylee.dsh.accent";
		const EVENT = "copylee-dsh-accent";
		function isAccent(value) {
			return typeof value === "string" && Object.hasOwn(ACCENTS, value);
		}
		/** The choice made in this browser, or null while none has been made. */
		function storedAccent() {
			try {
				const stored = localStorage.getItem(KEY);
				return isAccent(stored) ? stored : null;
			} catch {
				return null;
			}
		}
		function readAccent() {
			return storedAccent() ?? "orange";
		}
		function paint() {
			const colors = ACCENTS[readAccent()];
			document.body?.style.setProperty("--cl-accent", colors.accent);
			document.body?.style.setProperty("--cl-accent-ink", colors.ink);
		}
		/** Choose the accent for every plugin. */
		function writeAccent(accent) {
			try {
				localStorage.setItem(KEY, accent);
			} catch {}
			paint();
			window.dispatchEvent(new Event(EVENT));
		}
		/** Paint the current accent and keep it current. Returns the undo for plugin disposal. */
		function installAccent() {
			if (typeof document === "undefined") return () => {};
			paint();
			if (document.body === null) document.addEventListener("DOMContentLoaded", paint, { once: true });
			window.addEventListener(EVENT, paint);
			window.addEventListener("storage", paint);
			return () => {
				window.removeEventListener(EVENT, paint);
				window.removeEventListener("storage", paint);
			};
		}
		function useAccent() {
			const [accent, setAccent] = react.useState(readAccent);
			react.useEffect(() => {
				const sync = () => setAccent(readAccent());
				window.addEventListener(EVENT, sync);
				window.addEventListener("storage", sync);
				return () => {
					window.removeEventListener(EVENT, sync);
					window.removeEventListener("storage", sync);
				};
			}, []);
			return [accent, writeAccent];
		}
		/** A row of round swatches: one of them is always chosen. */
		function AccentPicker({ label = "Акцентный цвет", hint = "", names }) {
			const [accent, choose] = useAccent();
			const h = react.createElement;
			const name = (id) => names?.[id] ?? ACCENTS[id].name;
			return h("div", { style: {
				display: "flex",
				alignItems: "center",
				gap: 10,
				fontSize: 13,
				flexWrap: "wrap"
			} }, h("span", { style: { fontWeight: 500 } }, label), h("span", {
				role: "radiogroup",
				"aria-label": label,
				style: {
					display: "inline-flex",
					gap: 8
				}
			}, ...ACCENT_IDS.map((id) => h("button", {
				key: id,
				type: "button",
				role: "radio",
				"aria-checked": accent === id,
				"aria-label": name(id),
				title: name(id),
				onClick: () => choose(id),
				style: {
					width: 18,
					height: 18,
					padding: 0,
					borderRadius: "50%",
					cursor: "pointer",
					background: ACCENTS[id].accent,
					border: "2px solid var(--dsw-alias-bg-base, #fff)",
					boxShadow: accent === id ? "0 0 0 2px var(--dsw-alias-label-primary, #1F1E1D)" : "0 0 0 1px var(--dsw-alias-border-l2, rgba(127,127,127,.35))"
				}
			}))), h("span", { style: {
				fontSize: 12,
				color: "var(--dsw-alias-label-tertiary, #888)"
			} }, hint ? `${name(accent)} · ${hint}` : name(accent)));
		}
		//#endregion
		//#region lib/types/client/nav-icon.js
		/**
		* Give the "Office" row in the DSH settings navigation a document icon
		* instead of the shell's fallback gear.
		*
		* `settings.section` registrations only carry `id`, `order` and `label`; the
		* shell picks icons for built-in ids only. So the row is marked by its label
		* and CSS swaps the glyph (Lucide file-text, drawn as a currentColor mask so
		* hover / active colors still apply).
		*/
		const MARKER = "data-dsh-office-settings-nav";
		const ICON_SVG = "%3Csvg xmlns='http://www.w3.org/2000/svg' width='24' height='24' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z'/%3E%3Cpath d='M14 2v4a2 2 0 0 0 2 2h4'/%3E%3Cpath d='M10 9H8'/%3E%3Cpath d='M16 13H8'/%3E%3Cpath d='M16 17H8'/%3E%3C/svg%3E";
		const navIconCss = `
/* Older shells render the SVG directly; newer shells wrap it in a decorative span. */
[${MARKER}] > svg:first-child,
[${MARKER}] > span[aria-hidden="true"]:first-child { display: none; }
[${MARKER}]::before {
  content: '';
  flex: none;
  width: 16px;
  height: 16px;
  background: currentColor;
  -webkit-mask: url("data:image/svg+xml,${ICON_SVG}") center / contain no-repeat;
  mask: url("data:image/svg+xml,${ICON_SVG}") center / contain no-repeat;
}
`;
		/** Keep the marker on the settings-nav button labelled `label`; returns a disposer. */
		function registerNavIcon(label) {
			const style = document.createElement("style");
			style.setAttribute("data-dsh-office", "nav-icon");
			style.textContent = navIconCss;
			document.head.appendChild(style);
			let disposed = false;
			let frame = 0;
			const sync = () => {
				frame = 0;
				if (disposed) return;
				const dialogs = document.querySelectorAll("[role=\"dialog\"]");
				if (dialogs.length === 0) return;
				for (const dialog of dialogs) for (const button of dialog.querySelectorAll("nav button")) {
					const mine = button.textContent?.trim() === label;
					if (mine && !button.hasAttribute(MARKER)) button.setAttribute(MARKER, "");
					else if (!mine && button.hasAttribute(MARKER)) button.removeAttribute(MARKER);
				}
			};
			sync();
			const observer = new MutationObserver(() => {
				if (frame === 0) frame = requestAnimationFrame(sync);
			});
			observer.observe(document.body, {
				childList: true,
				subtree: true
			});
			return () => {
				disposed = true;
				if (frame !== 0) cancelAnimationFrame(frame);
				observer.disconnect();
				style.remove();
				document.querySelectorAll(`[${MARKER}]`).forEach((element) => element.removeAttribute(MARKER));
			};
		}
		//#endregion
		//#region lib/types/client/index.js
		/**
		* Browser half: the "Office" section in Settings. It reads the plugin's own
		* Loader entry through `remote.settings.describe()` and writes with
		* `remote.settings.mutate()`; every field is volatile and each change saves
		* itself. The live status (installed apps, open documents) comes from the
		* host route in ../index.ts.
		*/
		const STATUS_ROUTE = "/api/dsh-office/status";
		const APP_NAMES = {
			word: "Word",
			excel: "Excel",
			ppt: "PowerPoint"
		};
		const WPS_NAMES = {
			word: "WPS Writer",
			excel: "WPS Spreadsheets",
			ppt: "WPS Presentation"
		};
		const SUITES = [
			["auto", "Авто"],
			["office", "Microsoft Office"],
			["wps", "WPS Office"]
		];
		const WIDTHS = [
			800,
			1100,
			1400,
			1800
		];
		const h = react.createElement;
		const S = {
			page: {
				display: "grid",
				gap: 20,
				maxWidth: 880,
				paddingBottom: 32,
				color: "var(--dsw-alias-label-primary, inherit)"
			},
			title: {
				margin: 0,
				fontSize: 20,
				fontWeight: 600
			},
			subtitle: {
				margin: "6px 0 0",
				fontSize: 13,
				lineHeight: 1.6,
				color: "var(--dsw-alias-label-secondary, #666)"
			},
			card: {
				display: "grid",
				gap: 14,
				padding: 16,
				borderRadius: "var(--dsw-radius-lg, 12px)",
				border: "1px solid var(--dsw-alias-border-l2, rgba(127,127,127,.25))"
			},
			cardTitle: {
				margin: 0,
				fontSize: 15,
				fontWeight: 600
			},
			hint: {
				margin: 0,
				fontSize: 12,
				lineHeight: 1.55,
				color: "var(--dsw-alias-label-tertiary, #888)"
			},
			toggleRow: {
				display: "flex",
				gap: 12,
				alignItems: "flex-start",
				justifyContent: "space-between"
			},
			toggleText: {
				display: "grid",
				gap: 4,
				fontSize: 13,
				fontWeight: 500
			},
			error: {
				fontSize: 12,
				color: "var(--dsw-alias-state-error-primary, #d33)"
			},
			ok: {
				fontSize: 12,
				color: "var(--dsw-alias-state-success-primary, #2a2)"
			},
			statusLine: {
				display: "flex",
				gap: 8,
				alignItems: "baseline",
				fontSize: 13
			},
			dot: {
				width: 8,
				height: 8,
				borderRadius: 4,
				flex: "0 0 auto",
				alignSelf: "center"
			},
			chips: {
				display: "flex",
				gap: 8,
				flexWrap: "wrap"
			},
			secondary: {
				padding: "6px 12px",
				fontSize: 12,
				borderRadius: "var(--dsw-radius-md, 8px)",
				border: "1px solid var(--dsw-alias-border-l2, rgba(127,127,127,.3))",
				background: "transparent",
				color: "inherit",
				cursor: "pointer"
			}
		};
		function Switch({ checked, disabled, label, onChange }) {
			return h("button", {
				type: "button",
				role: "switch",
				"aria-checked": checked,
				"aria-label": label,
				disabled,
				onClick: () => onChange(!checked),
				style: {
					flex: "0 0 auto",
					width: 40,
					height: 22,
					borderRadius: 11,
					border: "none",
					padding: 2,
					cursor: disabled ? "default" : "pointer",
					background: checked ? ACCENT : "var(--dsw-alias-border-l3, rgba(127,127,127,.35))",
					opacity: disabled ? .5 : 1,
					transition: "background .15s"
				}
			}, h("span", { style: {
				display: "block",
				width: 18,
				height: 18,
				borderRadius: 9,
				background: checked ? ACCENT_INK : "#fff",
				transform: checked ? "translateX(18px)" : "none",
				transition: "transform .15s"
			} }));
		}
		function OfficeSection({ ctx }) {
			const [loaded, setLoaded] = react.useState(false);
			const [writable, setWritable] = react.useState(false);
			const [view, setView] = react.useState(void 0);
			const [settings, setSettings] = react.useState(DEFAULTS);
			const [message, setMessage] = react.useState(null);
			const [status, setStatus] = react.useState(null);
			const [checking, setChecking] = react.useState(false);
			const load = react.useCallback(async () => {
				try {
					const result = await ctx.remote.settings.describe();
					if (!result.ok) throw new Error(result.error.message);
					const found = result.value.namespaces.find((item) => item.ns === ENTRY_ID);
					setWritable(result.value.writable);
					setView(found);
					setSettings(resolveConfig(found?.value));
				} catch (error) {
					setMessage({
						kind: "error",
						text: `Не удалось прочитать настройки: ${error.message}`
					});
				} finally {
					setLoaded(true);
				}
			}, [ctx]);
			const refreshStatus = react.useCallback(async () => {
				setChecking(true);
				try {
					const response = await fetch(STATUS_ROUTE, { credentials: "same-origin" });
					setStatus(await response.json());
				} catch {
					setStatus({
						ok: false,
						error: "Нет связи с плагином"
					});
				} finally {
					setChecking(false);
				}
			}, []);
			react.useEffect(() => {
				load();
				refreshStatus();
				return ctx.remote.$on?.("settings/document-updated", (ns) => {
					if (ns === "copylee-office") load();
				}) ?? void 0;
			}, [
				ctx,
				load,
				refreshStatus
			]);
			const disabled = !writable || view === void 0;
			const change = async (key, value) => {
				if (view === void 0) return;
				setSettings((previous) => ({
					...previous,
					[key]: value
				}));
				try {
					const result = await ctx.remote.settings.mutate(ENTRY_ID, [{
						op: "set",
						path: [key],
						value
					}], view.revision);
					if (!result.ok) throw new Error(result.error.message);
					setMessage({
						kind: "ok",
						text: "Сохранено, применится при следующем вызове"
					});
				} catch (error) {
					setMessage({
						kind: "error",
						text: `Не удалось сохранить: ${error.message}`
					});
				}
				await load();
			};
			if (!loaded) return h("div", { style: S.page }, "Загрузка…");
			return h("div", { style: S.page }, h("div", null, h("h2", { style: S.title }, "Office"), h("p", { style: S.subtitle }, "ИИ правит документ прямо в открытых Word, Excel или PowerPoint на этом компьютере: изменения сразу видны в окне, и вы можете редактировать одновременно. Окно не обязано быть на переднем плане. Файл записывается только при сохранении.")), view === void 0 ? h("div", { style: S.error }, "Настройки этого плагина не найдены (возможно, плагин не включён).") : null, view !== void 0 && !writable ? h("div", { style: S.error }, "Настройки доступны только для чтения.") : null, h("section", { style: S.card }, h("div", { style: {
				display: "flex",
				justifyContent: "space-between",
				alignItems: "center"
			} }, h("h3", { style: S.cardTitle }, "Состояние приложений"), h("button", {
				type: "button",
				style: S.secondary,
				disabled: checking,
				onClick: () => {
					refreshStatus();
				}
			}, checking ? "Проверка…" : "Проверить снова")), status === null ? h("p", { style: S.hint }, "Проверка…") : !status.ok ? h("div", { style: S.error }, `Служба управления недоступна: ${status.error ?? ""}`) : (status.apps ?? []).map((app) => h("div", {
				key: `${app.suite ?? "office"}-${app.app}`,
				style: S.statusLine
			}, h("span", { style: {
				...S.dot,
				background: !app.installed ? "#999" : app.running ? "#2a2" : ACCENT
			} }), h("span", { style: {
				minWidth: 86,
				fontWeight: 500
			} }, (app.suite === "wps" ? WPS_NAMES : APP_NAMES)[app.app]), h("span", { style: {
				...S.hint,
				fontSize: 13
			} }, !app.installed ? "не установлено" : !app.running ? "установлено, не запущено (запустится по необходимости)" : app.documents.length === 0 ? "запущено, документы не открыты" : `запущено: ${app.documents.map((doc) => doc.name + (doc.saved ? "" : " (не сохранён)")).join(", ")}`))), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Офисный пакет", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "«Авто»: если установлен Microsoft Office — открывать в нём, иначе в WPS. Уже открытый документ всегда правится в той программе, где он открыт. В WPS Writer формулы — редактируемые родные формулы; WPS Presentation не умеет вставлять формулы: там формула — векторная картинка поверх текста, её нельзя редактировать, а после перемещения надписи текст придётся переписать через ИИ. Если на слайдах много формул, лучше PowerPoint.")), h("div", { style: {
				display: "flex",
				gap: 6,
				flexShrink: 0
			} }, SUITES.map(([value, label]) => h("button", {
				key: value,
				type: "button",
				disabled,
				onClick: () => {
					change("suite", value);
				},
				style: {
					...S.secondary,
					...settings.suite === value ? {
						background: ACCENT,
						color: "#fff",
						borderColor: ACCENT
					} : {}
				}
			}, label)))), h("p", { style: S.hint }, "На компьютере должен быть установлен Microsoft Office или WPS Office. В Word пачку правок ИИ можно отменить одним Ctrl+Z; в Excel и PowerPoint отмена через Ctrl+Z не работает. Если вы печатаете в ячейке или у вас открыт диалог, ИИ подождёт.")), h("section", { style: S.card }, h("h3", { style: S.cardTitle }, "Поведение"), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Тихий режим", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "Всё делается в фоне: окна Word, Excel и PowerPoint не открываются, мини-карточка не показывается, текст вставляется целиком. ИИ по-прежнему отрисовывает страницы для проверки; в конце хода открытые в фоне документы сохраняются и закрываются. Ваши уже открытые документы правятся в своих окнах, просто без прокрутки и карточки. Пока режим включён, «Следовать за правками», «Печать по буквам» и «Мини-карточка» не действуют.")), h(Switch, {
				checked: settings.silent,
				disabled,
				label: "Тихий режим",
				onChange: (value) => {
					change("silent", value);
				}
			})), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Следовать за правками ИИ", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "Окно само прокручивается туда, где ИИ вносит правку (Word — к абзацу, Excel — к ячейкам, PowerPoint — к слайду), искать вручную не нужно. Если выключить, правки идут молча: ИИ работает как обычно, но не трогает ваш вид. Захотите посмотреть — нажмите «Смотреть» на мини-карточке: окно документа выходит на передний план и начинает следовать, кнопка становится «Просмотр»; стоит переключиться на другое окно — подсветка гаснет, нажмите ещё раз, чтобы вернуться.")), h(Switch, {
				checked: settings.follow,
				disabled,
				label: "Следовать за правками ИИ",
				onChange: (value) => {
					change("follow", value);
				}
			})), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Печать по буквам", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "Текст появляется постепенно, как при наборе, а не вставляется блоком; таблицы заполняются построчно. Каждый абзац занимает примерно на 0,3 с дольше; выключите — будет быстрее всего.")), h(Switch, {
				checked: settings.typing,
				disabled,
				label: "Печать по буквам",
				onChange: (value) => {
					change("typing", value);
				}
			})), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Мини-карточка", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "Когда ИИ берётся править документ, в правом нижнем углу экрана появляется карточка: какой документ правится, на каком пункте, и два переключателя — «Смотреть» и «Быстро» (горит «Быстро» — вставка целиком, погас — по буквам); нажатие действует сразу, даже для текущей пачки правок. Карточку можно перетаскивать, фокус она не забирает; в конце хода ИИ исчезает. Переключатели, тронутые на карточке, действуют до конца этого запуска.")), h(Switch, {
				checked: settings.card,
				disabled,
				label: "Мини-карточка",
				onChange: (value) => {
					change("card", value);
				}
			})), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Визуальная проверка перед выдачей", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "При сохранении, если ИИ ещё не смотрел готовый результат, документ автоматически собирается в обзорный лист с номерами страниц (до 6 страниц на лист), и ИИ просматривает его, а найденные огрехи правит до выдачи. Расходует больше токенов.")), h(Switch, {
				checked: settings.finalCheck,
				disabled,
				label: "Визуальная проверка перед выдачей",
				onChange: (value) => {
					change("finalCheck", value);
				}
			})), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Работать в настоящем Office", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "Встроенные в DSH навыки office-docx и office-pptx создают файл скриптом: процесс не виден, формулы и вёрстку решает скрипт. Пока опция включена, ИИ при первой попытке загрузить эти навыки направляется обратно в этот плагин (только если соответствующее приложение Office установлено); если ему это действительно нужно и он попросит снова — пропускается. Таблицы сюда не входят: анализ данных по умолчанию идёт кодом и встроенным навыком office-xlsx, а в окне Excel или WPS Spreadsheets ИИ работает, только если вы прямо об этом попросите.")), h(Switch, {
				checked: settings.preferLive,
				disabled,
				label: "Работать в настоящем Office",
				onChange: (value) => {
					change("preferLive", value);
				}
			})), h("div", { style: S.toggleRow }, h("div", { style: S.toggleText }, "Показывать документ на переднем плане", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "Если выключить, документ всё равно откроется — просто не перехватит ваше текущее окно.")), h(Switch, {
				checked: settings.showOnOpen,
				disabled,
				label: "Показывать документ на переднем плане",
				onChange: (value) => {
					change("showOnOpen", value);
				}
			})), h("div", { style: {
				display: "grid",
				gap: 8
			} }, h("div", { style: S.toggleText }, "Ширина картинки для проверки вёрстки", h("span", { style: {
				...S.hint,
				fontWeight: 400
			} }, "После правок ИИ отрисовывает страницы и слайды в картинки, чтобы проверить вёрстку. Чем больше, тем чётче и тем больше токенов.")), h("div", { style: S.chips }, WIDTHS.map((width) => h("button", {
				key: width,
				type: "button",
				disabled,
				onClick: () => {
					change("renderWidth", width);
				},
				style: {
					...S.secondary,
					...settings.renderWidth === width ? {
						background: ACCENT,
						borderColor: ACCENT,
						color: ACCENT_INK
					} : {}
				}
			}, `${width} px${width === DEFAULTS.renderWidth ? " (по умолчанию)" : ""}`)))), message === null ? null : h("span", { style: message.kind === "ok" ? S.ok : S.error }, message.text)), h(AccentPicker, null));
		}
		const inject = [
			"slots",
			"remote",
			"remote.settings"
		];
		function apply(ctx) {
			ctx.effect(() => installAccent(), "office: accent colour");
			ctx.effect(() => registerNavIcon("Office"), "office: settings nav icon");
			ctx.slots.inject("settings.section", () => ctx.slots.register({
				name: "settings.section",
				id: ENTRY_ID,
				order: 62,
				label: () => "Office"
			}, () => h(OfficeSection, { ctx })));
		}
		//#endregion
		exports.apply = apply;
		exports.inject = inject;
		return module.exports;
	}
});
