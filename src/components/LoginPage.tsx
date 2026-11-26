import React, { useEffect, useState } from 'react';
import {
  AlertCircle,
  ArrowRight,
  Eye,
  EyeOff,
  Loader2,
  Table2,
} from 'lucide-react';
import type { AuthSession } from '../types/spreadsheet';
import sheetPreviewImg from '../assets/images/yuanqi_sheet_preview_1795702647387.jpg';

type AuthMode = 'login' | 'register';

interface LoginPageProps {
  docId: string;
  initialNotice?: string | null;
  onAuthenticated: (session: AuthSession) => void;
}

const CORE_HIGHLIGHTS = [
  {
    title: '多人实时协同',
    desc: '在线光标定位、实时同步与逐格锁定防覆盖',
  },
  {
    title: '在线版 Excel',
    desc: '即开即用的电子表格编辑、公式计算与 XLSX 导入导出',
  },
  {
    title: '记录与版本回溯',
    desc: '实时操作记录、单元格批注与历史快照一键恢复',
  },
];

export const LoginPage: React.FC<LoginPageProps> = ({
  initialNotice,
  onAuthenticated,
}) => {
  const [mode, setMode] = useState<AuthMode>('login');
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [displayName, setDisplayName] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [alipayLoading, setAlipayLoading] = useState(false);
  const [error, setError] = useState<string | null>(initialNotice || null);
  const [alipayCallbackHint, setAlipayCallbackHint] = useState<string | null>(null);

  useEffect(() => {
    const handleMessage = async (event: MessageEvent) => {
      const origin = event.origin;
      if (!origin.endsWith('.run.app') && !origin.includes('localhost')) {
        return;
      }
      if (event.data?.type === 'ALIPAY_OAUTH_ERROR') {
        setAlipayLoading(false);
        setError(event.data.error || '支付宝授权登录失败');
        return;
      }
      if (event.data?.type === 'ALIPAY_OAUTH_SUCCESS' && event.data?.ticket) {
        try {
          const res = await fetch('/api/auth/alipay/exchange', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ ticket: event.data.ticket }),
          });
          const payload = (await res.json().catch(() => ({}))) as {
            token?: string;
            user?: AuthSession['user'];
            error?: string;
          };
          if (!res.ok || !payload.token || !payload.user) {
            setError(payload.error || '支付宝登录校验失败，请重试');
            return;
          }
          onAuthenticated({ token: payload.token, user: payload.user });
        } catch {
          setError('完成支付宝登录时网络异常，请重试');
        } finally {
          setAlipayLoading(false);
        }
      }
    };

    window.addEventListener('message', handleMessage);
    return () => window.removeEventListener('message', handleMessage);
  }, [onAuthenticated]);

  const switchMode = (next: AuthMode) => {
    setMode(next);
    setError(null);
    setAlipayCallbackHint(null);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setAlipayCallbackHint(null);
    setSubmitting(true);

    try {
      let endpoint = '/api/auth/login';
      let body: Record<string, string> = {};

      if (mode === 'login') {
        if (!username.trim() || !password) {
          setError('请输入登录账号与密码');
          setSubmitting(false);
          return;
        }
        endpoint = '/api/auth/login';
        body = { username: username.trim(), password };
      } else {
        if (!username.trim()) {
          setError('请设置登录账号');
          setSubmitting(false);
          return;
        }
        if (password.length < 6) {
          setError('密码长度不能少于 6 位');
          setSubmitting(false);
          return;
        }
        endpoint = '/api/auth/register';
        body = {
          username: username.trim(),
          password,
          displayName: displayName.trim() || username.trim(),
        };
      }

      const res = await fetch(endpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(body),
      });

      const payload = (await res.json().catch(() => ({}))) as {
        token?: string;
        user?: AuthSession['user'];
        error?: string;
      };

      if (!res.ok || !payload.token || !payload.user) {
        setError(payload.error || '登录失败，请检查输入信息后重试');
        return;
      }

      onAuthenticated({
        token: payload.token,
        user: payload.user,
      });
    } catch {
      setError('无法连接到服务器，请稍后重试');
    } finally {
      setSubmitting(false);
    }
  };

  const handleAlipayLogin = async () => {
    setError(null);
    setAlipayCallbackHint(null);
    setAlipayLoading(true);
    try {
      const res = await fetch('/api/auth/alipay/url');
      const payload = (await res.json().catch(() => ({}))) as {
        url?: string;
        callbackUrl?: string;
        error?: string;
      };
      if (!res.ok || !payload.url) {
        setError(payload.error || '获取支付宝授权链接失败');
        if (payload.callbackUrl) {
          setAlipayCallbackHint(payload.callbackUrl);
        }
        setAlipayLoading(false);
        return;
      }

      const popup = window.open(
        payload.url,
        'alipay_oauth_popup',
        'width=560,height=680'
      );
      if (!popup) {
        setError('浏览器拦截了授权弹窗，请允许弹窗后再次点击支付宝一键登录');
        setAlipayLoading(false);
      }
    } catch {
      setError('发起支付宝登录请求失败，请稍后重试');
      setAlipayLoading(false);
    }
  };

  return (
    <div className="min-h-screen w-screen bg-slate-50 text-slate-900 flex flex-col">
      <div className="flex-1 grid lg:grid-cols-12">
        {/* Left: Product Showcase + Highlights */}
        <section className="lg:col-span-7 bg-slate-50 border-b lg:border-b-0 lg:border-r border-slate-200 px-6 sm:px-10 lg:px-12 py-6 lg:py-8 flex flex-col justify-between gap-6">
          {/* Top Brand + Quick Spec Bar */}
          <div className="flex flex-wrap items-center justify-between gap-3 pb-4 border-b border-slate-200/80">
            <div className="flex items-center gap-2.5">
              <span className="w-8 h-8 rounded-lg bg-emerald-700 text-white flex items-center justify-center shrink-0">
                <Table2 className="w-4 h-4" />
              </span>
              <span className="text-lg font-semibold tracking-tight text-slate-900 whitespace-nowrap">
                元启表格
              </span>
            </div>
            <div className="text-xs text-slate-500 flex items-center gap-3">
              <span>实时协同编辑</span>
              <span className="text-slate-300">|</span>
              <span>兼容 XLSX / CSV</span>
              <span className="text-slate-300">|</span>
              <span>版本快照回溯</span>
            </div>
          </div>

          {/* Center: Headline + Full-Width Product Screenshot */}
          <div className="w-full space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-end sm:justify-between gap-2">
              <h1 className="text-2xl lg:text-[28px] font-semibold text-slate-900 tracking-tight leading-tight">
                团队实时协同表格工作台
              </h1>
              <p className="text-xs text-slate-500">
                打开浏览器即可同步编辑、计算公式与管理数据
              </p>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white shadow-sm overflow-hidden">
              <div className="px-3.5 py-2 bg-slate-100/90 border-b border-slate-200 flex items-center justify-between">
                <div className="flex items-center gap-1.5">
                  <span className="w-2.5 h-2.5 rounded-full bg-slate-300" />
                  <span className="w-2.5 h-2.5 rounded-full bg-slate-300" />
                  <span className="w-2.5 h-2.5 rounded-full bg-slate-300" />
                </div>
                <span className="text-[11px] text-slate-500 font-medium">
                  元启表格 · 在线协同工作台预览
                </span>
                <span className="text-[11px] text-emerald-700 font-medium">
                  实时同步
                </span>
              </div>
              <img
                src={sheetPreviewImg}
                alt="元启表格协同电子表格产品界面截图"
                referrerPolicy="no-referrer"
                className="w-full h-auto block object-cover"
              />
            </div>
          </div>

          {/* Bottom: Structured Core Cards + Capability Bar */}
          <div className="space-y-3">
            <div className="grid sm:grid-cols-3 gap-3">
              {CORE_HIGHLIGHTS.map((item, idx) => (
                <div
                  key={item.title}
                  className="bg-white border border-slate-200 rounded-lg p-3.5 space-y-1.5"
                >
                  <div className="flex items-center gap-2">
                    <span className="text-[11px] font-mono-tabular text-emerald-700 font-semibold">
                      0{idx + 1}
                    </span>
                    <span className="text-xs font-semibold text-slate-900">
                      {item.title}
                    </span>
                  </div>
                  <p className="text-[11px] text-slate-600 leading-relaxed">
                    {item.desc}
                  </p>
                </div>
              ))}
            </div>

            <div className="pt-2 border-t border-slate-200/80 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-500">
              <span>支持多工作表分栏管理、单元格批注与字段数据类型校验</span>
              <span className="font-mono-tabular text-slate-400">
                SUM · AVERAGE · IF · VLOOKUP · COUNTIF
              </span>
            </div>
          </div>
        </section>

        {/* Right: Auth Panel */}
        <section className="lg:col-span-5 bg-white px-6 sm:px-10 lg:px-12 py-6 lg:py-8 flex flex-col justify-between gap-6">
          {/* Top Entry Context */}
          <div className="flex items-center justify-between pb-4 border-b border-slate-200/80 text-xs text-slate-500">
            <span className="font-medium text-slate-700">账号安全接入</span>
            <span>支持账号密码与支付宝授权登录</span>
          </div>

          {/* Middle: Auth Form */}
          <div className="w-full max-w-md mx-auto">
            <div className="mb-5">
              <h2 className="text-2xl font-semibold text-slate-900 tracking-tight">
                {mode === 'login' ? '登录元启表格' : '注册元启表格账号'}
              </h2>
              <p className="text-sm text-slate-500 mt-1.5">
                {mode === 'login'
                  ? '使用账号密码登录，或通过支付宝一键授权进入。'
                  : '创建团队成员账号，登录后即可开始实时协同编辑。'}
              </p>
            </div>

            {/* 2-Tab Switcher: Login | Register */}
            <div
              role="tablist"
              aria-label="登录方式"
              className="grid grid-cols-2 gap-1 p-1 bg-slate-100 rounded-lg mb-5"
            >
              <button
                type="button"
                role="tab"
                aria-selected={mode === 'login'}
                onClick={() => switchMode('login')}
                className={`h-8 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  mode === 'login'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                账号登录
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={mode === 'register'}
                onClick={() => switchMode('register')}
                className={`h-8 text-xs font-medium rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  mode === 'register'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                注册账号
              </button>
            </div>

            {error && (
              <div
                role="alert"
                className="mb-4 px-3 py-2.5 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700 space-y-1.5"
              >
                <div className="flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                  <span>{error}</span>
                </div>
                {alipayCallbackHint && (
                  <div className="pl-6 text-[11px] text-red-600 font-mono-tabular break-all">
                    回调地址：{alipayCallbackHint}
                  </div>
                )}
              </div>
            )}

            <form onSubmit={handleSubmit} className="space-y-3.5">
              {mode === 'register' && (
                <div>
                  <label
                    htmlFor="login-display-name"
                    className="block text-xs font-medium text-slate-700 mb-1.5"
                  >
                    显示姓名（协作者可见）
                  </label>
                  <input
                    id="login-display-name"
                    type="text"
                    maxLength={24}
                    value={displayName}
                    onChange={(e) => setDisplayName(e.target.value)}
                    placeholder="例如：林致远"
                    className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:ring-2 focus:ring-emerald-700/15 outline-none"
                  />
                </div>
              )}

              <div>
                <label
                  htmlFor="login-username"
                  className="block text-xs font-medium text-slate-700 mb-1.5"
                >
                  账号
                </label>
                <input
                  id="login-username"
                  type="text"
                  autoComplete="username"
                  autoFocus
                  value={username}
                  onChange={(e) => setUsername(e.target.value)}
                  placeholder="输入字母、数字或邮箱前缀"
                  className="w-full h-10 px-3 text-sm bg-white border border-slate-300 rounded-lg text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:ring-2 focus:ring-emerald-700/15 outline-none"
                />
              </div>

              <div>
                <label
                  htmlFor="login-password"
                  className="block text-xs font-medium text-slate-700 mb-1.5"
                >
                  密码
                </label>
                <div className="relative">
                  <input
                    id="login-password"
                    type={showPassword ? 'text' : 'password'}
                    autoComplete={mode === 'register' ? 'new-password' : 'current-password'}
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder={mode === 'register' ? '设置至少 6 位登录密码' : '输入登录密码'}
                    className="w-full h-10 pl-3 pr-10 text-sm bg-white border border-slate-300 rounded-lg text-slate-900 placeholder:text-slate-400 focus:border-emerald-700 focus:ring-2 focus:ring-emerald-700/15 outline-none"
                  />
                  <button
                    type="button"
                    onClick={() => setShowPassword((v) => !v)}
                    data-tip={showPassword ? '隐藏密码' : '显示密码'}
                    aria-label={showPassword ? '隐藏密码' : '显示密码'}
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 p-1 text-slate-400 hover:text-slate-700 cursor-pointer"
                  >
                    {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
                  </button>
                </div>
              </div>

              <button
                type="submit"
                disabled={submitting || alipayLoading}
                className="w-full h-10 px-4 bg-emerald-700 hover:bg-emerald-800 text-white text-sm font-medium rounded-lg flex items-center justify-center gap-2 transition-colors whitespace-nowrap cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed mt-1"
              >
                {submitting ? (
                  <>
                    <Loader2 className="w-4 h-4 animate-spin" />
                    <span>正在验证登录...</span>
                  </>
                ) : (
                  <>
                    <span>
                      {mode === 'login' ? '登录进入元启表格' : '注册并进入元启表格'}
                    </span>
                    <ArrowRight className="w-4 h-4" />
                  </>
                )}
              </button>
            </form>

            {/* Third-Party One-Click Login (Alipay) */}
            <div className="mt-5">
              <div className="relative flex items-center justify-center mb-3.5">
                <div className="border-t border-slate-200 w-full" />
                <span className="bg-white px-3 text-xs text-slate-400 whitespace-nowrap shrink-0">
                  或使用快捷登录
                </span>
                <div className="border-t border-slate-200 w-full" />
              </div>

              <button
                type="button"
                disabled={submitting || alipayLoading}
                onClick={handleAlipayLogin}
                data-tip="使用支付宝授权一键登录元启表格"
                className="w-full h-10 px-4 bg-[#1677FF] hover:bg-[#0958D9] text-white text-sm font-medium rounded-lg flex items-center justify-center gap-2 transition-colors whitespace-nowrap cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed"
              >
                {alipayLoading ? (
                  <>
                    <Loader2 className="w-4 h-4 animate-spin" />
                    <span>等待支付宝授权...</span>
                  </>
                ) : (
                  <>
                    <svg viewBox="0 0 24 24" className="w-4 h-4 fill-current shrink-0" aria-hidden="true">
                      <path d="M19.5 3h-15A1.5 1.5 0 0 0 3 4.5v15A1.5 1.5 0 0 0 4.5 21h15a1.5 1.5 0 0 0 1.5-1.5v-15A1.5 1.5 0 0 0 19.5 3zm-1.15 13.78c-1.8-.63-3.68-1.45-4.96-2.16-.96 1.25-2.38 2.2-4.27 2.2-2.09 0-3.57-1.19-3.57-2.85 0-1.78 1.56-2.97 3.85-2.97 1.22 0 2.34.33 3.31.83.27-.58.48-1.22.63-1.91H7.65V8.67h3.73V7.31H6.85V6.06h4.53V4.8h1.56v1.26h4.59v1.25h-4.59v1.36h3.88v1.25h-1.69c-.22 1.07-.56 2.04-1.01 2.89 1.35.69 3.01 1.39 4.78 1.97l-.55 2zm-8.98-4.57c-1.39 0-2.29.66-2.29 1.66 0 .97.86 1.62 2.13 1.62 1.32 0 2.37-.66 3.09-1.69-.92-.5-1.92-.99-2.93-.99z" />
                    </svg>
                    <span>支付宝一键登录</span>
                  </>
                )}
              </button>
            </div>
          </div>

          {/* Bottom Onboarding Guide */}
          <div className="pt-4 border-t border-slate-200/80 grid grid-cols-1 sm:grid-cols-3 gap-3 text-[11px]">
            <div className="space-y-0.5">
              <div className="font-semibold text-slate-800">多表权限分级</div>
              <div className="text-slate-500 leading-relaxed">
                支持按工作表配置查看、编辑或管理权限
              </div>
            </div>
            <div className="space-y-0.5">
              <div className="font-semibold text-slate-800">无缝文件迁移</div>
              <div className="text-slate-500 leading-relaxed">
                直接导入导出 .xlsx / .csv 并保留单元格样式
              </div>
            </div>
            <div className="space-y-0.5">
              <div className="font-semibold text-slate-800">操作安全可溯</div>
              <div className="text-slate-500 leading-relaxed">
                协同改动自动记录，历史版本随时预览恢复
              </div>
            </div>
          </div>
        </section>
      </div>

      <footer className="border-t border-slate-200 bg-white px-6 sm:px-10 lg:px-12 py-3 text-xs text-slate-500 flex flex-col sm:flex-row items-center justify-between gap-2">
        <span>北京智成元启科技有限公司</span>
        <a
          href="mailto:283685878@qq.com"
          className="hover:text-slate-800 transition-colors"
        >
          联系邮箱：283685878@qq.com
        </a>
      </footer>
    </div>
  );
};
