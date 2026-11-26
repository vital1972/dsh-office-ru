import z from '@deepseek-ai/schemastery';
import { HelperClient } from './helper-client.js';
import { FILE_SKILLS, promptText, redirectText } from './prompt.js';
import { resolveConfig } from './settings.js';
import { createTools } from './tools.js';
export { DEFAULTS, ENTRY_ID, resolveConfig } from './settings.js';
export const name = 'dsh-office-ru';
export const inject = ['tools', 'attachments'];
export const STATUS_ROUTE = '/api/dsh-office/status';
export const Config = z.object({
    suite: z.string().default('auto').volatile().i18n({
        'zh-CN': { $description: '办公套件：auto（自动：装了微软 Office 就用它，否则用 WPS）| office（微软 Office）| wps（WPS Office）。已经打开着的文档始终在它所在的软件里修改' },
        'en-US': { $description: 'Office suite: auto (Microsoft Office when installed, else WPS) | office | wps. A document that is already open is always edited where it is' },
    }),
    follow: z.boolean().default(true).volatile().i18n({
        'zh-CN': { $description: '跟随 AI 正在修改的位置（自动滚动到那里）；关闭为静默执行，不动你的视图' },
        'en-US': { $description: 'Scroll to where the AI is editing; off = silent, your view is left alone' },
    }),
    silent: z.boolean().default(false).volatile().i18n({
        'zh-CN': { $description: '静默模式：在后台完成，不弹出任何窗口和迷你卡片，一次写入（不逐字）；回合结束时自动保存并关闭后台打开的文档。开启后下面的“跟随”“逐字”“迷你卡片”不再起作用' },
        'en-US': { $description: 'Silent mode: work in the background with no window and no card, text written at once; what was opened is saved and closed when the turn ends. Follow, typing and the card do not apply while it is on' },
    }),
    typing: z.boolean().default(true).volatile().i18n({
        'zh-CN': { $description: '文字像打字一样逐步写出，而不是整块出现（每段约多花 0.3 秒）' },
        'en-US': { $description: 'Write text progressively like typing instead of all at once (about 0.3 s more per paragraph)' },
    }),
    card: z.boolean().default(true).volatile().i18n({
        'zh-CN': { $description: 'AI 编辑时在屏幕右下角显示迷你卡片，可随时开关“查看”和“快速”（快速 = 不逐字写入）' },
        'en-US': { $description: 'Show a small card at the bottom right while the AI edits, with switches for following and typing' },
    }),
    finalCheck: z.boolean().default(true).volatile().i18n({
        'zh-CN': { $description: '交付前整体视觉检查：保存时如果 AI 改完后还没看过成品，自动把各页渲染成图片给它检查' },
        'en-US': { $description: 'Whole-document visual check: on save, show the AI every page if it has not looked since its last edits' },
    }),
    preferLive: z.boolean().default(true).volatile().i18n({
        'zh-CN': { $description: '优先在真实 Office 里操作：AI 想加载 DSH 自带的 office-docx / office-pptx 技能（用脚本改文件）时，先把它引回本插件；表格的 office-xlsx 技能照常加载' },
        'en-US': { $description: 'Prefer the real Office app: when the AI reaches for the host\'s file-based office-docx / office-pptx skills, point it back to this plugin first; office-xlsx loads as usual' },
    }),
    showOnOpen: z.boolean().default(true).volatile().i18n({
        'zh-CN': { $description: '打开文档时把它的窗口带到前台' },
        'en-US': { $description: 'Bring the document window to the front when it is opened' },
    }),
    renderWidth: z.natural().min(600).max(2000).default(1100).volatile().i18n({
        'zh-CN': { $description: '给模型核对排版的图片宽度（像素）；越大越清晰、越费 token' },
        'en-US': { $description: 'Width in pixels of the pictures the model checks layout with' },
    }),
});
export function apply(ctx, config = {}) {
    if (process.platform !== 'win32') {
        ctx.logger.warn('dsh-office only supports Windows; no tools registered.');
        return;
    }
    const settings = () => resolveConfig(config);
    const client = new HelperClient(message => ctx.logger.warn(message));
    // Every command says which suite the user chose; the helper still follows a document to where it is open.
    const helper = {
        call: (cmd, args = {}, timeoutMs) => client.call(cmd, { suite: settings().suite, ...args }, timeoutMs),
        onEvent: (listener) => client.onEvent(listener),
        dispose: () => client.dispose(),
    };
    ctx.effect(() => () => helper.dispose(), 'office: helper');
    // Vision support per provider/model route, resolved once.
    const visionCache = new Map();
    const supportsVision = (agent, signal) => {
        const route = agent?.session.requestHeader?.()?.config ?? agent?.options;
        const provider = route?.provider;
        const model = route?.model;
        const llm = ctx.get('llm');
        if (!provider || !model || typeof llm?.resolveModelInfo !== 'function')
            return Promise.resolve(true);
        const key = `${provider}\u0000${model}`;
        let cached = visionCache.get(key);
        if (!cached) {
            cached = llm.resolveModelInfo(provider, model, signal)
                .then(info => info.inputModalities === undefined || info.inputModalities.includes('image'))
                .catch(() => { visionCache.delete(key); return true; });
            visionCache.set(key, cached);
        }
        return cached;
    };
    const tools = createTools({
        helper,
        settings,
        saveImage: (data, fileName) => ctx.attachments.saveImage({ data, mediaType: 'image/png', name: fileName }),
        vision: raw => {
            const exec = raw;
            return supportsVision(exec.agent, exec.signal);
        },
    });
    for (const tool of tools)
        ctx.effect(() => ctx.tools.register(tool), `office: tool ${tool.name}`);
    // The host ships skills that build Office files with python libraries. With the real app on this
    // computer that is the worse route (nothing to watch, an open file cannot be written, formulas and
    // layout come out differently), and a loaded skill outweighs the system prompt. So the first time the
    // model reaches for one, it is pointed here instead; asking a second time goes through.
    let installed;
    const installedApps = () => {
        installed ??= helper.call('status', {}, 30_000)
            .then(apps => new Set(apps.filter(app => app.installed).map(app => app.app)))
            .catch(() => { installed = undefined; return new Set(); });
        return installed;
    };
    // The card stays up between the steps of an agent that is working on a document, and goes when that agent stops.
    const working = new WeakSet();
    let carded = false;
    ctx.on('tools/pre-execute', (exec, next) => {
        if (exec.name.startsWith('office_') && exec.agent) {
            working.add(exec.agent);
            carded = true;
        }
        return next();
    });
    const retire = (agent) => {
        if (!carded || typeof agent !== 'object' || agent === null || !working.has(agent))
            return;
        working.delete(agent);
        void helper.call('card', { text: 'Готово', hold: false }, 5_000).catch(() => { });
        // What was opened in the background (silent mode) is saved and closed now: no window shows it, so nobody else would.
        void helper.call('settle', {}, 60_000).then(said => { for (const line of said)
            ctx.logger.info(`office: ${line}`); }).catch(() => { });
    };
    ctx.on('agent/status', ({ agent, status }) => { if (status === 'idle')
        retire(agent); });
    ctx.on('agent/disposed', ({ agent }) => { retire(agent); });
    // The host's file-based Office skills tell the model to build the file with a script. The first time one is
    // loaded in a session, the model reads this plugin's short skill instead. The skill itself loads as usual and
    // succeeds; what is replaced, after it ran, is the text shown to the model — the one thing the host lets a
    // plugin replace on a finished call (a result changed around the call is rebuilt from the skill's own value,
    // and a refusal before it shows the user a red error at the start of every session).
    const redirected = new Set();
    ctx.on('tools/post-execute', async (exec, result, next) => {
        if (exec.name !== 'skill' || result.isError || !settings().preferLive)
            return next();
        const skill = String(exec.arguments?.name ?? '');
        const app = FILE_SKILLS[skill];
        if (app === undefined)
            return next();
        const session = exec.agent?.session?.id ?? 'default';
        const key = `${session}:${skill}`;
        if (redirected.has(key) || !(await installedApps()).has(app))
            return next();
        redirected.add(key);
        return { kind: 'accept', content: [{ type: 'text', text: redirectText(skill, app) }] };
    });
    // Settings page bridge (which apps are installed and what is open); optional so headless hosts still load.
    ctx.inject(['webServer'], (webCtx) => {
        const handler = async (_req, res) => {
            let body;
            try {
                body = { ok: true, apps: await helper.call('status', {}, 30_000) };
            }
            catch (error) {
                body = { ok: false, error: error instanceof Error ? error.message : String(error) };
            }
            res.writeHead(200, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
            res.end(JSON.stringify(body));
        };
        webCtx.effect(() => webCtx.webServer.register({ kind: 'exact', path: STATUS_ROUTE, handler }), `office: ${STATUS_ROUTE}`);
    });
    ctx.inject(['systemPrompt'], (promptCtx) => {
        promptCtx.effect(() => promptCtx.systemPrompt.section({ name: 'office:guide', order: 73, text: promptText() }), 'office: prompt');
    });
}
//# sourceMappingURL=index.js.map