<!DOCTYPE html>
<html lang="fa" dir="rtl">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>پورتال جامع ردیابی و کنترل تولید | نسخه دمو</title>
    <!-- Tailwind CSS -->
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- Vazirmatn Font with Graceful Offline Fallback -->
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Vazirmatn:wght@300;400;500;600;700;800&display=swap" rel="stylesheet">
    <!-- SheetJS for Real Multi-Sheet Excel Export (with offline fallback) -->
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <style>
        :root {
            --primary: #0284c7;
            --primary-dark: #0369a1;
            --emerald: #10b981;
            --amber: #f59e0b;
            --violet: #7c3aed;
            --danger: #ef4444;
        }

        * {
            box-sizing: border-box;
            font-family: 'Vazirmatn', 'B Nazanin', Tahoma, sans-serif;
        }

        body {
            margin: 0;
            min-height: 100vh;
            background-color: #0f172a;
            background-image:
                radial-gradient(circle at 15% 15%, rgba(14, 165, 233, 0.22) 0%, transparent 45%),
                radial-gradient(circle at 85% 85%, rgba(16, 185, 129, 0.16) 0%, transparent 45%),
                linear-gradient(135deg, #0f172a 0%, #1e293b 50%, #0c4a6e 100%);
            background-attachment: fixed;
            color: #0f172a;
            overflow-x: hidden;
        }

        /* Subtle Industrial Grid Overlay */
        body::before {
            content: '';
            position: fixed;
            inset: 0;
            background-image:
                linear-gradient(rgba(255, 255, 255, 0.03) 1px, transparent 1px),
                linear-gradient(90deg, rgba(255, 255, 255, 0.03) 1px, transparent 1px);
            background-size: 32px 32px;
            pointer-events: none;
            z-index: 0;
        }

        .glass-card {
            background: rgba(255, 255, 255, 0.90);
            backdrop-filter: blur(12px);
            -webkit-backdrop-filter: blur(12px);
            border: 1px solid rgba(255, 255, 255, 0.75);
            box-shadow: 0 12px 36px -8px rgba(15, 23, 42, 0.35);
        }

        .glass-dark {
            background: rgba(15, 23, 42, 0.82);
            backdrop-filter: blur(14px);
            -webkit-backdrop-filter: blur(14px);
            border-bottom: 1px solid rgba(148, 163, 184, 0.2);
        }

        .hover-lift {
            transition: transform 0.25s cubic-bezier(0.4, 0, 0.2, 1), box-shadow 0.25s ease;
        }
        .hover-lift:hover {
            transform: translateY(-4px);
            box-shadow: 0 20px 28px -8px rgba(2, 132, 199, 0.25);
        }

        /* Login Screen Animations */
        .login-bg {
            background:
                radial-gradient(circle at 12% 18%, rgba(56, 189, 248, 0.35) 0%, transparent 45%),
                radial-gradient(circle at 88% 82%, rgba(125, 211, 252, 0.45) 0%, transparent 50%),
                linear-gradient(160deg, #f5f9ff 0%, #dbeafe 55%, #bae6fd 100%);
        }

        @keyframes emblemReveal {
            0% { transform: scale(0.75) rotate(-8deg); opacity: 0; }
            60% { transform: scale(1.04) rotate(2deg); opacity: 1; }
            100% { transform: scale(1) rotate(0deg); opacity: 1; }
        }

        @keyframes pulseRing {
            0% { transform: scale(0.95); opacity: 0.7; }
            70% { transform: scale(1.18); opacity: 0; }
            100% { transform: scale(1.18); opacity: 0; }
        }

        @keyframes fadeUp {
            from { opacity: 0; transform: translateY(16px); }
            to { opacity: 1; transform: translateY(0); }
        }

        .animate-emblem {
            animation: emblemReveal 0.85s cubic-bezier(0.16, 1, 0.3, 1) forwards;
        }
        .animate-ring {
            animation: pulseRing 2.6s cubic-bezier(0.215, 0.61, 0.355, 1) infinite;
        }
        .animate-fade-up {
            animation: fadeUp 0.6s cubic-bezier(0.16, 1, 0.3, 1) forwards;
        }

        /* Form Elements */
        .form-input {
            width: 100%;
            padding: 0.6rem 0.85rem;
            border: 1px solid #cbd5e1;
            border-radius: 0.65rem;
            background: rgba(255, 255, 255, 0.96);
            color: #0f172a;
            font-size: 0.92rem;
            transition: border-color 0.2s, box-shadow 0.2s;
            outline: none;
        }
        .form-input:focus {
            border-color: var(--primary);
            box-shadow: 0 0 0 3px rgba(2, 132, 199, 0.18);
            background: #ffffff;
        }
        .form-label {
            display: block;
            font-size: 0.85rem;
            font-weight: 700;
            color: #1e293b;
            margin-bottom: 0.35rem;
        }

        /* Station Tabs */
        .station-tab {
            padding: 0.55rem 1rem;
            border-radius: 0.65rem;
            font-size: 0.88rem;
            font-weight: 700;
            border: 1px solid #cbd5e1;
            background: rgba(255, 255, 255, 0.85);
            color: #334155;
            cursor: pointer;
            transition: all 0.2s ease;
        }
        .station-tab:hover {
            border-color: var(--primary);
            color: var(--primary);
        }
        .station-tab.active {
            background: var(--primary);
            color: #ffffff;
            border-color: var(--primary);
            box-shadow: 0 4px 12px rgba(2, 132, 199, 0.32);
        }

        /* Custom Scrollbar */
        ::-webkit-scrollbar { width: 8px; height: 8px; }
        ::-webkit-scrollbar-track { background: rgba(15, 23, 42, 0.08); }
        ::-webkit-scrollbar-thumb { background: rgba(100, 116, 139, 0.45); border-radius: 99px; }
        ::-webkit-scrollbar-thumb:hover { background: rgba(2, 132, 199, 0.7); }

        /* Print Styles for Detail Modal */
        @media print {
            body * { visibility: hidden !important; }
            #detailModal, #detailModal * { visibility: visible !important; }
            #detailModal {
                position: fixed !important;
                inset: 0 !important;
                background: #ffffff !important;
                padding: 0 !important;
                display: block !important;
            }
            #detailModalContent {
                box-shadow: none !important;
                max-width: 100% !important;
                max-height: none !important;
                border: none !important;
            }
            .no-print { display: none !important; }
        }
    </style>
</head>
<body>

    <!-- ==========================================
         TOAST NOTIFICATION CONTAINER
    ========================================== -->
    <div id="toastContainer" class="fixed top-4 left-4 right-4 sm:right-auto sm:w-96 z-[100] flex flex-col gap-2 pointer-events-none"></div>

    <!-- ==========================================
         PERSISTENT TOP DEMO BAR (Hidden on Login)
    ========================================== -->
    <header id="topBar" class="hidden sticky top-0 z-40 glass-dark text-white shadow-lg">
        <div class="max-w-7xl mx-auto px-3 sm:px-6 py-2.5 flex flex-wrap items-center justify-between gap-2">
            <!-- Brand & Role Badge -->
            <div class="flex items-center gap-2.5">
                <div class="w-9 h-9 rounded-xl bg-sky-500/20 border border-sky-400/40 flex items-center justify-center text-sky-300 shrink-0">
                    <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24">
                        <path stroke-linecap="round" stroke-linejoin="round" d="M19.428 15.428a2 2 0 00-1.022-.547l-2.387-.477a6 6 0 00-3.86.517l-.318.158a6 6 0 01-3.86.517L6.05 15.21a2 2 0 00-1.806.547M8 4h8l-1 1v5.172a2 2 0 00.586 1.414l5 5c1.26 1.26.367 3.414-1.415 3.414H4.828c-1.782 0-2.674-2.154-1.414-3.414l5-5A2 2 0 009 10.172V5L8 4z"/>
                    </svg>
                </div>
                <div>
                    <div class="text-sm font-extrabold leading-tight">پورتال ردیابی تولید</div>
                    <div class="flex items-center gap-1.5 mt-0.5">
                        <span id="roleBadge" class="text-[11px] px-2 py-0.5 rounded-full font-bold bg-sky-500/25 text-sky-200 border border-sky-400/30">سرپرست تولید</span>
                        <span class="text-[10px] text-slate-400 hidden sm:inline">نسخه تعاملی گیت‌هاب</span>
                    </div>
                </div>
            </div>

            <!-- Navigation Links -->
            <nav class="flex flex-wrap items-center gap-1.5">
                <button onclick="navigate('dashboard')" data-nav="dashboard" class="nav-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-bold transition-colors bg-white/10 hover:bg-white/20 text-white">داشبورد</button>
                <button onclick="navigate('supervisor')" data-nav="supervisor" class="nav-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-bold transition-colors bg-white/10 hover:bg-white/20 text-white">پنل سرپرست</button>
                <button onclick="navigate('operator')" data-nav="operator" class="nav-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-bold transition-colors bg-white/10 hover:bg-white/20 text-white">پنل اپراتور</button>
                <button onclick="navigate('analytics')" data-nav="analytics" class="nav-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-bold transition-colors bg-white/10 hover:bg-white/20 text-white">تراز جرم و راندمان</button>
            </nav>

            <!-- Demo Controls -->
            <div class="flex items-center gap-1.5">
                <button onclick="toggleRole()" id="switchRoleBtn" class="px-2.5 py-1.5 rounded-lg text-xs font-bold bg-amber-500/20 hover:bg-amber-500/35 text-amber-200 border border-amber-400/35 transition-colors" title="تغییر سریع نقش برای تست دمو">
                    تغییر نقش
                </button>
                <button onclick="requestResetDemo()" class="px-2.5 py-1.5 rounded-lg text-xs font-bold bg-slate-700 hover:bg-slate-600 text-slate-200 border border-slate-500/50 transition-colors" title="بازگردانی داده‌های نمونه اولیه">
                    بازنشانی دمو
                </button>
                <button onclick="logout()" class="px-2.5 py-1.5 rounded-lg text-xs font-bold bg-red-500/80 hover:bg-red-600 text-white transition-colors">
                    خروج
                </button>
            </div>
        </div>
    </header>

    <!-- ==========================================
         VIEW 1: ANIMATED LOGIN SCREEN
    ========================================== -->
    <section id="view-login" class="min-h-screen login-bg relative z-10 flex items-center justify-center p-4">
        <div class="w-full max-w-md flex flex-col items-center">
            <!-- Animated Emblem -->
            <div class="relative mb-5 animate-emblem">
                <div class="absolute inset-0 rounded-full bg-sky-400/40 animate-ring"></div>
                <div class="relative w-24 h-24 rounded-full bg-gradient-to-br from-sky-500 to-sky-700 shadow-2xl border-4 border-white/80 flex items-center justify-center text-white">
                    <svg class="w-12 h-12" fill="none" stroke="currentColor" stroke-width="1.8" viewBox="0 0 24 24">
                        <path stroke-linecap="round" stroke-linejoin="round" d="M10.325 4.317c.426-1.756 2.924-1.756 3.35 0a1.724 1.724 0 002.573 1.066c1.543-.94 3.31.826 2.37 2.37a1.724 1.724 0 001.065 2.572c1.756.426 1.756 2.924 0 3.35a1.724 1.724 0 00-1.066 2.573c.94 1.543-.826 3.31-2.37 2.37a1.724 1.724 0 00-2.572 1.065c-.426 1.756-2.924 1.756-3.35 0a1.724 1.724 0 00-2.573-1.066c-1.543.94-3.31-.826-2.37-2.37a1.724 1.724 0 00-1.065-2.572c-1.756-.426-1.756-2.924 0-3.35a1.724 1.724 0 001.066-2.573c-.94-1.543.826-3.31 2.37-2.37.996.608 2.296.07 2.572-1.065z"/>
                        <path stroke-linecap="round" stroke-linejoin="round" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z"/>
                    </svg>
                </div>
            </div>

            <div class="text-center mb-5 animate-fade-up">
                <h1 class="text-xl sm:text-2xl font-extrabold text-sky-900">سامانه هوشمند پایش و ردیابی خطوط تولید</h1>
                <p class="text-xs sm:text-sm text-slate-600 mt-1 font-medium">پورتال دستور تولید، گزارش شیفت و تراز جرم (نسخه دمو)</p>
            </div>

            <!-- Glass Auth Card -->
            <div class="w-full bg-white/75 backdrop-blur-xl border border-white/90 rounded-3xl p-6 sm:p-7 shadow-2xl animate-fade-up">
                <!-- One-Click Demo Buttons -->
                <div class="mb-5">
                    <div class="text-xs font-bold text-slate-500 text-center mb-2.5">ورود سریع بدون نیاز به رمز (ویژه بازدیدکنندگان دمو):</div>
                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                        <button type="button" onclick="quickLogin('supervisor')" class="hover-lift py-2.5 px-3 rounded-xl bg-slate-800 hover:bg-slate-900 text-white text-xs sm:text-sm font-bold shadow-md flex items-center justify-center gap-1.5">
                            <svg class="w-4 h-4 text-sky-300" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 12l2 2 4-4m5.618-4.016A11.955 11.955 0 0112 2.944a11.955 11.955 0 01-8.618 3.04A12.02 12.02 0 003 9c0 5.591 3.824 10.29 9 11.622 5.176-1.332 9-6.03 9-11.622 0-1.042-.133-2.052-.382-3.016z"/></svg>
                            ورود سرپرست تولید
                        </button>
                        <button type="button" onclick="quickLogin('operator')" class="hover-lift py-2.5 px-3 rounded-xl bg-sky-600 hover:bg-sky-700 text-white text-xs sm:text-sm font-bold shadow-md flex items-center justify-center gap-1.5">
                            <svg class="w-4 h-4 text-sky-100" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z"/></svg>
                            ورود اپراتور خط
                        </button>
                    </div>
                </div>

                <div class="relative flex py-2 items-center mb-4">
                    <div class="flex-grow border-t border-slate-300/70"></div>
                    <span class="flex-shrink mx-3 text-xs text-slate-400 font-bold">یا ورود با فرم استاندارد</span>
                    <div class="flex-grow border-t border-slate-300/70"></div>
                </div>

                <form id="loginForm" onsubmit="handleLoginSubmit(event)" class="space-y-3.5">
                    <div>
                        <label class="form-label" for="loginUsername">نام کاربری</label>
                        <input id="loginUsername" type="text" class="form-input" placeholder="مثال: supervisor یا operator" required>
                    </div>
                    <div>
                        <label class="form-label" for="loginPassword">کلمه عبور</label>
                        <input id="loginPassword" type="password" class="form-input" placeholder="هر عبارتی برای دمو مجاز است" required>
                    </div>
                    <button type="submit" class="w-full py-2.5 rounded-xl bg-gradient-to-l from-sky-600 to-sky-500 hover:from-sky-700 hover:to-sky-600 text-white font-bold shadow-lg transition-all">
                        ورود به پورتال
                    </button>
                </form>
            </div>
        </div>
    </section>

    <!-- ==========================================
         MAIN APP SHELL
    ========================================== -->
    <main id="appShell" class="hidden relative z-10 max-w-7xl mx-auto px-3 sm:px-6 py-6 sm:py-8">

        <!-- ==========================================
             VIEW 2: MAIN DASHBOARD
        ========================================== -->
        <section id="view-dashboard" class="hidden space-y-6">
            <div class="glass-card rounded-3xl p-6 sm:p-8">
                <div class="text-center border-b border-slate-200 pb-6 mb-6">
                    <div class="inline-flex items-center gap-2 px-3.5 py-1 rounded-full bg-sky-100 text-sky-800 text-xs font-bold mb-3 border border-sky-200">
                        <span class="w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span>
                        پورتال یکپارچه مدیریت اطلاعات خطوط تولید
                    </div>
                    <h1 class="text-2xl sm:text-3xl font-extrabold text-slate-900">سیستم جامع ردیابی و کنترل تولید</h1>
                    <p class="text-slate-600 text-sm sm:text-base mt-2">مدیریت دستورات تولید (لات‌ها)، ثبت آمار شیفت، ردیابی متریال و محاسبه تراز جرم</p>
                </div>

                <!-- 4 Live KPI Cards -->
                <div class="grid grid-cols-2 lg:grid-cols-4 gap-3 sm:gap-4 mb-7">
                    <div class="bg-white/90 rounded-2xl p-4 border border-slate-200 shadow-sm">
                        <div class="text-xs font-bold text-slate-500">تعداد لات‌های فعال</div>
                        <div id="kpiActiveLots" class="text-2xl sm:text-3xl font-extrabold text-sky-600 mt-1">0</div>
                        <div class="text-[11px] text-slate-400 mt-1">در حال تولید روی خطوط</div>
                    </div>
                    <div class="bg-white/90 rounded-2xl p-4 border border-slate-200 shadow-sm">
                        <div class="text-xs font-bold text-slate-500">کل کارتن‌های تولیدشده</div>
                        <div id="kpiTotalCartons" class="text-2xl sm:text-3xl font-extrabold text-emerald-600 mt-1">0</div>
                        <div class="text-[11px] text-slate-400 mt-1">مجموع فله و خرد (غیرباطل)</div>
                    </div>
                    <div class="bg-white/90 rounded-2xl p-4 border border-slate-200 shadow-sm">
                        <div class="text-xs font-bold text-slate-500">میانگین دسترس‌پذیری خط</div>
                        <div id="kpiAvailability" class="text-2xl sm:text-3xl font-extrabold text-amber-600 mt-1">0%</div>
                        <div class="text-[11px] text-slate-400 mt-1">نسبت کارکرد مفید به کل زمان</div>
                    </div>
                    <div class="bg-white/90 rounded-2xl p-4 border border-slate-200 shadow-sm">
                        <div class="text-xs font-bold text-slate-500">میانگین راندمان وزنی (Yield)</div>
                        <div id="kpiYield" class="text-2xl sm:text-3xl font-extrabold text-violet-600 mt-1">0%</div>
                        <div class="text-[11px] text-slate-400 mt-1">خروجی سالم به ورودی کل</div>
                    </div>
                </div>

                <!-- 3 Main Entry Cards -->
                <div class="grid grid-cols-1 md:grid-cols-3 gap-4 sm:gap-5 mb-7">
                    <button onclick="navigate('supervisor')" class="hover-lift text-right flex flex-col items-center p-6 sm:p-7 bg-slate-800 hover:bg-slate-900 rounded-2xl text-white border border-slate-600 shadow-lg">
                        <div class="w-14 h-14 rounded-2xl bg-slate-700 flex items-center justify-center mb-3 text-sky-300">
                            <svg class="w-8 h-8" fill="none" stroke="currentColor" stroke-width="1.8" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-3 7h3m-3 4h3m-6-4h.01M9 16h.01"/></svg>
                        </div>
                        <span class="text-xl font-extrabold mb-1">ورود سرپرست تولید</span>
                        <span class="text-xs text-slate-300 text-center">تعریف دستور تولید، مدیریت لات‌ها و ابطال گزارش‌ها</span>
                    </button>

                    <button onclick="navigate('operator')" class="hover-lift text-right flex flex-col items-center p-6 sm:p-7 bg-sky-600 hover:bg-sky-700 rounded-2xl text-white border border-sky-400 shadow-lg">
                        <div class="w-14 h-14 rounded-2xl bg-sky-500/60 flex items-center justify-center mb-3 text-white">
                            <svg class="w-8 h-8" fill="none" stroke="currentColor" stroke-width="1.8" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z"/></svg>
                        </div>
                        <span class="text-xl font-extrabold mb-1">ورود اپراتور خط</span>
                        <span class="text-xs text-sky-100 text-center">ثبت آمار شیفت، ایستگاه‌های کاری، متریال و توقفات</span>
                    </button>

                    <button onclick="navigate('analytics')" class="hover-lift text-right flex flex-col items-center p-6 sm:p-7 bg-violet-700 hover:bg-violet-800 rounded-2xl text-white border border-violet-500 shadow-lg">
                        <div class="w-14 h-14 rounded-2xl bg-violet-600/70 flex items-center justify-center mb-3 text-violet-100">
                            <svg class="w-8 h-8" fill="none" stroke="currentColor" stroke-width="1.8" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 19v-6a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2a2 2 0 002-2zm0 0V9a2 2 0 012-2h2a2 2 0 012 2v10m-6 0a2 2 0 002 2h2a2 2 0 002-2m0 0V5a2 2 0 012-2h2a2 2 0 012 2v14a2 2 0 01-2 2h-2a2 2 0 01-2-2z"/></svg>
                        </div>
                        <span class="text-xl font-extrabold mb-1">تحلیل تراز جرم و بهره‌وری</span>
                        <span class="text-xs text-violet-100 text-center">محاسبه Yield، پرت پنهان، نفر-ساعت و نرخ تولید</span>
                    </button>
                </div>

                <!-- Excel Export Box -->
                <div class="border-t border-slate-200 pt-6">
                    <div class="text-center mb-3">
                        <h2 class="text-base sm:text-lg font-extrabold text-slate-800">دریافت گزارش تجمیعی اکسل چندشیتی (.xlsx)</h2>
                        <p class="text-xs text-slate-500 mt-0.5">شامل ۵ شیت کامل: Traceability، Energy &amp; Efficiency، Fact_Lots_Balance، Fact_Materials و Raw Logs</p>
                    </div>
                    <div class="flex flex-col md:flex-row gap-3 justify-center items-end bg-slate-50/90 p-4 rounded-2xl border border-slate-200 max-w-3xl mx-auto">
                        <div class="w-full md:w-44">
                            <label class="form-label text-xs" for="exportStartDate">از تاریخ (شمسی):</label>
                            <input type="text" id="exportStartDate" class="form-input text-center font-bold" dir="ltr" placeholder="1405/09/01" value="1405/09/01">
                        </div>
                        <div class="w-full md:w-44">
                            <label class="form-label text-xs" for="exportEndDate">تا تاریخ (شمسی):</label>
                            <input type="text" id="exportEndDate" class="form-input text-center font-bold" dir="ltr" placeholder="1405/09/30" value="1405/09/30">
                        </div>
                        <div class="flex gap-2 w-full md:w-auto">
                            <button type="button" onclick="exportExcelReport()" class="flex-1 md:flex-none hover-lift px-5 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl font-bold text-sm shadow-md flex items-center justify-center gap-2">
                                <svg class="w-5 h-5" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                دانلود گزارش اکسل
                            </button>
                            <button type="button" onclick="clearExportDates()" class="px-3.5 py-2.5 bg-slate-200 hover:bg-slate-300 text-slate-700 rounded-xl font-bold text-sm transition-colors" title="پاک کردن تاریخ‌ها (کل گزارش‌ها)">
                                پاک کردن
                            </button>
                        </div>
                    </div>
                </div>
            </div>
        </section>

        <!-- ==========================================
             VIEW 3: SUPERVISOR PANEL
        ========================================== -->
        <section id="view-supervisor" class="hidden space-y-6">
            <!-- Create New Lot Card -->
            <div class="glass-card rounded-2xl p-5 sm:p-7 border-t-4 border-t-sky-600">
                <h2 class="text-lg sm:text-xl font-extrabold text-sky-700 border-b border-slate-200 pb-3 mb-5 flex items-center gap-2">
                    <svg class="w-6 h-6" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" d="M9 13h6m-3-3v6m5 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                    تعریف دستور تولید جدید (لات)
                </h2>
                <form id="addLotForm" onsubmit="handleAddLot(event)" class="space-y-4">
                    <div class="grid grid-cols-1 md:grid-cols-3 gap-4">
                        <div>
                            <label class="form-label">شماره لات (Lot Number) *</label>
                            <input type="text" name="lot_number" class="form-input" required placeholder="مثال: 16155">
                        </div>
                        <div>
                            <label class="form-label">نوع محصول *</label>
                            <select name="product_name" class="form-input" required>
                                <option value="">-- انتخاب نوع محصول --</option>
                                <option value="خرما">خرما</option>
                                <option value="کشمش">کشمش</option>
                                <option value="زرشک">زرشک</option>
                                <option value="قیسی">قیسی</option>
                                <option value="پسته">پسته</option>
                            </select>
                        </div>
                        <div>
                            <label class="form-label">توضیح / واریته</label>
                            <input type="text" name="product_description" class="form-input" placeholder="مثال: سایر بدون هسته، تیزابی...">
                        </div>
                    </div>
                    <div class="grid grid-cols-1 md:grid-cols-3 gap-4">
                        <div>
                            <label class="form-label">کارتن هدف *</label>
                            <input type="number" step="0.1" min="0" name="target_cartons" class="form-input" required placeholder="مثال: 1500">
                        </div>
                        <div>
                            <label class="form-label">تعداد بسته در کارتن <span class="font-normal text-slate-400">(اختیاری)</span></label>
                            <input type="number" min="0" name="packs_per_carton" class="form-input" placeholder="مثال: 12">
                        </div>
                        <div>
                            <label class="form-label">وزن خالص کارتن (kg) *</label>
                            <input type="number" step="0.1" min="0" name="net_weight" class="form-input" required placeholder="مثال: 10">
                        </div>
                    </div>

                    <!-- Initial Lot Inputs -->
                    <div class="pt-4 border-t border-dashed border-slate-300">
                        <div class="text-sm font-extrabold text-emerald-700 mb-3">تخصیص اولیه کدهای ورودی انبار</div>
                        <div id="supMatContainer" class="space-y-2.5"></div>
                        <button type="button" onclick="addSupMatRow()" class="mt-3 px-4 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 text-xs sm:text-sm font-bold border border-slate-300 transition-colors">
                            + افزودن کد محموله دیگر
                        </button>
                    </div>

                    <button type="submit" class="w-full py-3 rounded-xl bg-sky-600 hover:bg-sky-700 text-white font-extrabold text-sm sm:text-base shadow-md transition-colors">
                        ثبت نهایی دستور تولید
                    </button>
                </form>
            </div>

            <!-- Live Production Progress Table -->
            <div class="glass-card rounded-2xl p-5 sm:p-7 border-t-4 border-t-violet-600">
                <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3 border-b border-slate-200 pb-3 mb-4">
                    <h2 class="text-lg sm:text-xl font-extrabold text-violet-700">داشبورد لحظه‌ای پیشرفت تولید</h2>
                    <div class="relative w-full sm:w-64">
                        <input type="text" id="supLotSearch" oninput="renderSupervisor()" class="form-input text-xs sm:text-sm" placeholder="جستجوی شماره لات یا محصول...">
                    </div>
                </div>
                <div class="overflow-x-auto rounded-xl border border-slate-200 bg-white">
                    <table class="w-full text-right text-xs sm:text-sm border-collapse">
                        <thead class="bg-slate-100 text-slate-700 border-b border-slate-200">
                            <tr>
                                <th class="p-3 font-extrabold">شماره لات</th>
                                <th class="p-3 font-extrabold">محصول و واریته</th>
                                <th class="p-3 font-extrabold">هدف</th>
                                <th class="p-3 font-extrabold">تولیدشده</th>
                                <th class="p-3 font-extrabold">پیشرفت و اختلاف</th>
                                <th class="p-3 font-extrabold">وضعیت</th>
                                <th class="p-3 font-extrabold">عملیات</th>
                            </tr>
                        </thead>
                        <tbody id="supLotsTableBody" class="divide-y divide-slate-100"></tbody>
                    </table>
                </div>
            </div>

            <!-- Full Shift Logs History -->
            <div class="glass-card rounded-2xl p-5 sm:p-7 border-t-4 border-t-amber-500">
                <h2 class="text-lg sm:text-xl font-extrabold text-amber-700 border-b border-slate-200 pb-3 mb-4">تاریخچه کامل گزارش‌های شیفت</h2>
                <div class="overflow-x-auto rounded-xl border border-slate-200 bg-white">
                    <table class="w-full text-right text-xs sm:text-sm border-collapse">
                        <thead class="bg-slate-100 text-slate-700 border-b border-slate-200">
                            <tr>
                                <th class="p-3 font-extrabold">لات</th>
                                <th class="p-3 font-extrabold">تاریخ و شیفت</th>
                                <th class="p-3 font-extrabold">اپراتور</th>
                                <th class="p-3 font-extrabold">تولید (کارتن)</th>
                                <th class="p-3 font-extrabold">وضعیت</th>
                                <th class="p-3 font-extrabold">عملیات</th>
                            </tr>
                        </thead>
                        <tbody id="supLogsTableBody" class="divide-y divide-slate-100"></tbody>
                    </table>
                </div>
            </div>
        </section>

        <!-- ==========================================
             VIEW 4: OPERATOR PANEL
        ========================================== -->
        <section id="view-operator" class="hidden space-y-6">
            <form id="operatorForm" onsubmit="return false;" class="space-y-5">
                <!-- Base Info Card -->
                <div class="glass-card rounded-2xl p-5 sm:p-7 border-t-4 border-t-sky-600">
                    <div class="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-3 mb-5">
                        <h2 id="opBaseTitle" class="text-lg sm:text-xl font-extrabold text-sky-700">اطلاعات پایه شیفت و دستور تولید</h2>
                        <span id="opProductBadge" class="hidden text-xs font-extrabold px-3 py-1 rounded-full bg-red-100 text-red-700 border border-red-200"></span>
                    </div>

                    <div class="grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div>
                            <label class="form-label">تاریخ گزارش (شمسی) *</label>
                            <input type="text" id="op_report_date" name="report_date" class="form-input text-center font-bold text-sky-700" dir="ltr" value="1405/09/26" required>
                        </div>
                        <div>
                            <label class="form-label">شیفت کاری *</label>
                            <select name="shift_name" id="op_shift_name" class="form-input" required>
                                <option value="صبح">صبح</option>
                                <option value="عصر">عصر</option>
                                <option value="شب">شب</option>
                            </select>
                        </div>
                        <div>
                            <label class="form-label">نام ثبت‌کننده (اپراتور) *</label>
                            <input type="text" name="operator_name" id="op_operator_name" class="form-input" placeholder="نام و نام خانوادگی اپراتور" value="رضا محمدی" required>
                        </div>
                    </div>

                    <div class="grid grid-cols-1 md:grid-cols-2 gap-4 mt-4">
                        <div>
                            <label class="form-label text-sky-700">لات در حال تولید *</label>
                            <div class="flex gap-2">
                                <select name="lot_id" id="op_lot_select" onchange="handleOpLotChange()" class="form-input font-bold flex-1" required></select>
                                <button type="button" onclick="requestCompleteSelectedLot()" class="px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs sm:text-sm font-bold whitespace-nowrap shadow-sm transition-colors">
                                    اتمام تولید
                                </button>
                            </div>
                        </div>
                        <div>
                            <label class="form-label">تعداد پرسنل حاضر (نفر) *</label>
                            <input type="number" min="0" name="personnel_count" id="op_personnel" class="form-input" placeholder="مثال: 12" required>
                        </div>
                    </div>

                    <!-- Dynamic Lot Progress Box -->
                    <div id="opLotInfoBox" class="hidden mt-4 p-3.5 rounded-xl bg-sky-50 border border-sky-200 text-xs sm:text-sm flex flex-wrap items-center justify-between gap-2">
                        <div class="flex flex-wrap items-center gap-3 text-slate-700">
                            <span>هدف: <strong id="opInfoTarget" class="text-slate-900">0</strong></span>
                            <span>| تولیدشده: <strong id="opInfoProduced" class="text-emerald-600">0</strong></span>
                            <span>| باقیمانده: <strong id="opInfoRemaining" class="text-red-600">0</strong> کارتن</span>
                        </div>
                        <div class="text-slate-500 font-bold">
                            وزن کارتن: <span id="opInfoWeight">-</span> kg | بسته در کارتن: <span id="opInfoPacks">-</span>
                        </div>
                    </div>

                    <div class="grid grid-cols-1 sm:grid-cols-3 gap-4 mt-4">
                        <div>
                            <label class="form-label">کارکرد مفید خط (دقیقه) *</label>
                            <input type="number" min="0" name="runtime" id="op_runtime" class="form-input" placeholder="مثال: 420" required>
                        </div>
                        <div>
                            <label class="form-label">توقفات خط (دقیقه)</label>
                            <input type="number" min="0" name="downtime" id="op_downtime" class="form-input" placeholder="مثال: 30">
                        </div>
                        <div>
                            <label class="form-label">علت توقف</label>
                            <input type="text" name="downtime_reason" class="form-input" placeholder="در صورت وجود">
                        </div>
                    </div>

                    <!-- Progressive Disclosure Prompts & Station Tabs -->
                    <div id="opSelectLotPrompt" class="mt-5 p-3.5 rounded-xl bg-amber-50 border border-dashed border-amber-400 text-amber-800 text-center text-xs sm:text-sm font-bold">
                        لطفاً ابتدا «لات در حال تولید» را انتخاب کنید تا ایستگاه‌های کاری متناسب با محصول نمایش داده شوند.
                    </div>

                    <div id="opStationTabs" class="hidden flex-wrap gap-2 border-t border-slate-200 pt-4 mt-5">
                        <button type="button" class="station-tab" data-tab="sec_sort" onclick="openOpTab('sec_sort', this)">سرت و بسته‌بندی فله</button>
                        <button type="button" class="station-tab" data-tab="sec_sort2" onclick="openOpTab('sec_sort2', this)">سرت ثانویه</button>
                        <button type="button" class="station-tab" data-tab="sec_pack" onclick="openOpTab('sec_pack', this)">سرت و بسته‌بندی خرد</button>
                        <button type="button" class="station-tab" data-tab="sec_oil" id="tabBtnOil" onclick="openOpTab('sec_oil', this)">روغن زدن</button>
                        <button type="button" class="station-tab" data-tab="sec_metal" onclick="openOpTab('sec_metal', this)">فلزیابی</button>
                        <button type="button" class="station-tab" data-tab="sec_load" onclick="openOpTab('sec_load', this)">بارگیری</button>
                        <button type="button" class="station-tab" data-tab="sec_other" onclick="openOpTab('sec_other', this)">عملیات جانبی</button>
                    </div>

                    <div id="opSelectTabPrompt" class="hidden mt-4 p-3 rounded-xl bg-sky-50 border border-dashed border-sky-400 text-sky-800 text-center text-xs sm:text-sm font-bold">
                        اکنون ایستگاه کاری مورد نظر خود را از نوار بالا انتخاب کنید تا فرم ثبت آمار و مصرف متریال باز شود.
                    </div>
                </div>

                <!-- STATION 1: سرت و بسته‌بندی فله -->
                <div id="sec_sort" class="op-section hidden glass-card rounded-2xl overflow-hidden border-t-4 border-t-emerald-500">
                    <div class="bg-emerald-50/90 px-5 py-3 font-extrabold text-emerald-800 text-sm border-b border-emerald-100">۱. تولید و مشخصات (سرت و بسته‌بندی فله)</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                        <div><label class="form-label">تولید سالم (کارتن)</label><input type="number" step="0.1" name="s_out_qty" class="form-input"></div>
                        <div><label class="form-label">نوع / رنگ کارتن</label><input type="text" name="s_carton_type" class="form-input" placeholder="مثال: لمینت قرمز"></div>
                        <div class="product-field" data-products="کشمش"><label class="form-label">تولید ریزدانه (کارتن)</label><input type="number" step="0.1" name="small_seed_cartons" class="form-input"></div>
                        <div class="product-field" data-products="کشمش"><label class="form-label">شماره سرند</label><input type="text" name="sieve_number" class="form-input" placeholder="مثال: 9"></div>
                    </div>

                    <div class="bg-red-50/80 px-5 py-2.5 font-extrabold text-red-700 text-sm border-y border-red-100">۲. ضایعات و ریجکتی‌ها</div>
                    <div class="p-5 space-y-4">
                        <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
                            <div class="p-3.5 rounded-xl bg-red-50/60 border border-dashed border-red-300">
                                <label class="form-label text-red-800">ریجکت ایکس‌ری</label>
                                <div class="grid grid-cols-2 gap-2">
                                    <input type="number" name="xray_waste_baskets" class="form-input" placeholder="تعداد سبد">
                                    <input type="number" step="0.1" name="xray_waste_kg" class="form-input" placeholder="وزن (kg)">
                                </div>
                            </div>
                            <div class="p-3.5 rounded-xl bg-red-50/60 border border-dashed border-red-300">
                                <label class="form-label text-red-800">ریجکت فلزیاب</label>
                                <div class="grid grid-cols-2 gap-2">
                                    <input type="number" name="metal_waste_baskets" class="form-input" placeholder="تعداد سبد">
                                    <input type="number" step="0.1" name="metal_waste_kg" class="form-input" placeholder="وزن (kg)">
                                </div>
                            </div>
                        </div>
                        <div class="grid grid-cols-1 sm:grid-cols-3 gap-4">
                            <div class="product-field" data-products="خرما,قیسی"><label class="form-label">خاکه (kg)</label><input type="number" step="0.1" name="s_dust" class="form-input"></div>
                            <div class="product-field" data-products="خرما,قیسی"><label class="form-label">ضایعات خرما / درجه ۲ (kg)</label><input type="number" step="0.1" name="s_waste" class="form-input"></div>
                            <div class="product-field" data-products="کشمش,زرشک"><label class="form-label">له شده (kg)</label><input type="number" step="0.1" name="crushed_waste" class="form-input"></div>
                            <div class="product-field" data-products="کشمش,زرشک"><label class="form-label">دمگیر (kg)</label><input type="number" step="0.1" name="stemmer_waste" class="form-input"></div>
                            <div class="product-field" data-products="کشمش,زرشک"><label class="form-label">لیزر (kg)</label><input type="number" step="0.1" name="laser_waste" class="form-input"></div>
                            <div class="product-field" data-products="کشمش,زرشک">
                                <label class="form-label">اختلاف باسکول (kg) <span class="font-normal text-[11px] text-slate-500">(+ کسری / - مازاد)</span></label>
                                <input type="number" step="0.1" name="scale_diff" class="form-input" placeholder="مثال: -2.5 یا 4">
                            </div>
                            <div class="product-field" data-products="کشمش,زرشک"><label class="form-label">ضایعات Dead (kg)</label><input type="number" step="0.1" name="dead_waste" class="form-input"></div>
                            <div class="product-field" data-products="all"><label class="form-label">روغن مصرفی در خط (kg)</label><input type="number" step="0.1" name="s_oil" class="form-input"></div>
                        </div>
                    </div>

                    <div class="bg-slate-100 px-5 py-2.5 font-extrabold text-slate-700 text-sm border-y border-slate-200">۳. ضایعات بسته‌بندی سرت</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div><label class="form-label">ضایعات کارتن (عدد)</label><input type="number" name="s_carton_waste" class="form-input"></div>
                        <div><label class="form-label">ضایعات درب (kg)</label><input type="number" step="0.1" name="s_lid_waste" class="form-input"></div>
                        <div><label class="form-label">تلورانس (kg)</label><input type="number" step="0.1" name="s_tol" class="form-input"></div>
                    </div>
                </div>

                <!-- STATION 2: سرت ثانویه -->
                <div id="sec_sort2" class="op-section hidden glass-card rounded-2xl overflow-hidden border-t-4 border-t-emerald-500">
                    <div class="bg-emerald-50/90 px-5 py-3 font-extrabold text-emerald-800 text-sm border-b border-emerald-100">سرت ثانویه</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-2 gap-4">
                        <div><label class="form-label">تعداد کارتن ورودی</label><input type="number" step="0.1" name="sec_in_qty" class="form-input"></div>
                        <div><label class="form-label">وزن ضایعات (kg)</label><input type="number" step="0.1" name="sec_waste" class="form-input"></div>
                    </div>
                    <div class="bg-slate-100 px-5 py-2.5 font-extrabold text-slate-700 text-sm border-y border-slate-200">ضایعات بسته‌بندی سرت ثانویه</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div><label class="form-label">ضایعات کارتن (عدد)</label><input type="number" name="sec_carton_waste" class="form-input"></div>
                        <div><label class="form-label">ضایعات درب (kg)</label><input type="number" step="0.1" name="sec_lid_waste" class="form-input"></div>
                        <div><label class="form-label">تلورانس (kg)</label><input type="number" step="0.1" name="sec_tol" class="form-input"></div>
                    </div>
                </div>

                <!-- STATION 3: سرت و بسته‌بندی خرد -->
                <div id="sec_pack" class="op-section hidden glass-card rounded-2xl overflow-hidden border-t-4 border-t-emerald-500">
                    <div class="bg-emerald-50/90 px-5 py-3 font-extrabold text-emerald-800 text-sm border-b border-emerald-100">تولید و مشخصات (سرت و بسته‌بندی خرد)</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                        <div><label class="form-label">تولید خرد (بسته)</label><input type="number" step="0.1" name="pk_small" id="pk_small_input" oninput="syncPackStandRequired()" class="form-input"></div>
                        <div><label class="form-label" id="pk_stand_label">تولید (کارتن)</label><input type="number" step="0.1" name="pk_stand" id="pk_stand_input" oninput="syncPackStandRequired()" class="form-input"></div>
                        <div><label class="form-label">تولید کارتن مادر</label><input type="number" step="0.1" name="pk_mother" id="pk_mother_input" oninput="syncPackStandRequired()" class="form-input"></div>
                        <div><label class="form-label">نوع / رنگ کارتن</label><input type="text" name="pk_carton_type" class="form-input" placeholder="مثال: کوئینز"></div>
                    </div>
                    <div class="bg-red-50/80 px-5 py-2.5 font-extrabold text-red-700 text-sm border-y border-red-100">ضایعات و مصرفی‌های بسته‌بندی</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div><label class="form-label">ضایعات بدنه (kg)</label><input type="number" step="0.1" name="pk_w_body" class="form-input"></div>
                        <div><label class="form-label">ضایعات درب (kg)</label><input type="number" step="0.1" name="pk_w_lid" class="form-input"></div>
                        <div><label class="form-label">ضایعات استندی (kg)</label><input type="number" step="0.1" name="pk_w_stand" class="form-input"></div>
                        <div><label class="form-label">ضایعات کارتن مادر (kg)</label><input type="number" step="0.1" name="pk_w_mother" class="form-input"></div>
                        <div class="product-field" data-products="کشمش,زرشک"><label class="form-label">ضایعات کارتن یقه (عدد)</label><input type="number" name="collar_carton_waste" class="form-input"></div>
                        <div><label class="form-label">ضایعات کارتن (عدد)</label><input type="number" name="carton_waste_count" class="form-input"></div>
                        <div><label class="form-label">تلورانس (kg)</label><input type="number" step="0.1" name="pk_tol" class="form-input"></div>
                        <div><label class="form-label">سلفون مصرفی (kg)</label><input type="number" step="0.1" name="pk_cello" class="form-input"></div>
                        <div><label class="form-label">چسب مصرفی (رول)</label><input type="number" step="0.1" name="pk_glue" class="form-input"></div>
                        <div><label class="form-label">ضایعات لیبل (عدد)</label><input type="number" name="label_waste" class="form-input"></div>
                    </div>
                </div>

                <!-- STATION 4: روغن زدن -->
                <div id="sec_oil" class="op-section hidden glass-card rounded-2xl overflow-hidden border-t-4 border-t-emerald-500">
                    <div class="bg-emerald-50/90 px-5 py-3 font-extrabold text-emerald-800 text-sm border-b border-emerald-100">روغن زدن مستقل</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div><label class="form-label">ورودی (سبد/کارتن)</label><input type="number" step="0.1" name="oil_in" class="form-input"></div>
                        <div><label class="form-label">خروجی (سبد/کارتن)</label><input type="number" step="0.1" name="oil_out" class="form-input"></div>
                        <div><label class="form-label">ضایعات بطری</label><input type="number" step="0.1" name="oil_bot" class="form-input"></div>
                        <div><label class="form-label">ضایعات حین کار (kg)</label><input type="number" step="0.1" name="oil_wsort" class="form-input"></div>
                        <div><label class="form-label">تلورانس روغن (kg)</label><input type="number" step="0.1" name="oil_tol" class="form-input"></div>
                    </div>
                </div>

                <!-- STATION 5: فلزیابی -->
                <div id="sec_metal" class="op-section hidden glass-card rounded-2xl overflow-hidden border-t-4 border-t-emerald-500">
                    <div class="bg-emerald-50/90 px-5 py-3 font-extrabold text-emerald-800 text-sm border-b border-emerald-100">فلزیابی و پالتایز</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div><label class="form-label">ورودی</label><input type="number" step="0.1" name="mp_in" class="form-input"></div>
                        <div><label class="form-label">خروجی</label><input type="number" step="0.1" name="mp_out" class="form-input"></div>
                        <div><label class="form-label">ضایعات (kg)</label><input type="number" step="0.1" name="mp_waste" class="form-input"></div>
                    </div>
                </div>

                <!-- STATION 6: بارگیری -->
                <div id="sec_load" class="op-section hidden glass-card rounded-2xl overflow-hidden border-t-4 border-t-emerald-500">
                    <div class="bg-emerald-50/90 px-5 py-3 font-extrabold text-emerald-800 text-sm border-b border-emerald-100">تخلیه و بارگیری</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div>
                            <label class="form-label">نوع عملیات</label>
                            <select name="ld_type" class="form-input">
                                <option value="">-- انتخاب کنید --</option>
                                <option value="تخلیه">تخلیه</option>
                                <option value="بارگیری">بارگیری</option>
                            </select>
                        </div>
                        <div><label class="form-label">مقدار</label><input type="number" step="0.1" name="ld_qty" class="form-input"></div>
                        <div><label class="form-label">شرح / راننده</label><input type="text" name="ld_desc" class="form-input"></div>
                    </div>
                </div>

                <!-- STATION 7: عملیات جانبی -->
                <div id="sec_other" class="op-section hidden glass-card rounded-2xl overflow-hidden border-t-4 border-t-emerald-500">
                    <div class="bg-emerald-50/90 px-5 py-3 font-extrabold text-emerald-800 text-sm border-b border-emerald-100">عملیات جانبی</div>
                    <div class="p-5 grid grid-cols-1 sm:grid-cols-3 gap-4">
                        <div><label class="form-label">شرح عملیات</label><input type="text" name="so_desc" class="form-input"></div>
                        <div><label class="form-label">ورودی</label><input type="number" step="0.1" name="so_in" class="form-input"></div>
                        <div><label class="form-label">خروجی</label><input type="number" step="0.1" name="so_out" class="form-input"></div>
                        <div><label class="form-label">مصرف کارتن</label><input type="number" step="0.1" name="so_wcarton" class="form-input"></div>
                        <div><label class="form-label">مصرف چسب</label><input type="number" step="0.1" name="so_glue" class="form-input"></div>
                        <div><label class="form-label">تلورانس (kg)</label><input type="number" step="0.1" name="so_tol" class="form-input"></div>
                        <div><label class="form-label">ضایعات (kg)</label><input type="number" step="0.1" name="so_wkg" class="form-input"></div>
                    </div>
                </div>

                <!-- Extra Sections: Material Consumption, Notes, Submit -->
                <div id="opExtraSections" class="hidden space-y-5">
                    <div class="glass-card rounded-2xl p-5 sm:p-6 border-t-4 border-t-violet-600">
                        <h3 class="text-base sm:text-lg font-extrabold text-violet-700 border-b border-violet-100 pb-2.5 mb-3">ثبت مصرف بارهای ورودی به خط</h3>
                        <p class="text-xs text-violet-800 bg-violet-50 p-2.5 rounded-lg mb-3">فقط کدهای محموله ثبت‌شده برای همین لات در لیست زیر نمایش داده می‌شوند.</p>
                        <div id="opConsumptionContainer" class="space-y-2.5"></div>
                        <button type="button" onclick="addOpConsumptionRow()" class="mt-3 px-4 py-2 rounded-xl bg-violet-50 hover:bg-violet-100 text-violet-800 text-xs sm:text-sm font-bold border border-violet-200 transition-colors">
                            + افزودن ردیف مصرف دیگر
                        </button>
                    </div>

                    <div class="glass-card rounded-2xl p-5 sm:p-6">
                        <div class="grid grid-cols-1 md:grid-cols-2 gap-4">
                            <div><label class="form-label">نمونه شلف</label><input type="text" name="shelf_sample" class="form-input" placeholder="در صورت وجود"></div>
                            <div><label class="form-label">توضیحات متفرقه</label><textarea name="notes" rows="2" class="form-input"></textarea></div>
                        </div>
                    </div>

                    <button type="button" onclick="openOperatorPreview()" class="w-full py-3.5 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white font-extrabold text-base shadow-lg transition-all">
                        پیش‌نمایش و ثبت نهایی گزارش
                    </button>
                </div>
            </form>

            <!-- Operator Recent Logs -->
            <div class="glass-card rounded-2xl p-5 sm:p-6 border-t-4 border-t-slate-500">
                <h3 class="text-base sm:text-lg font-extrabold text-slate-700 border-b border-slate-200 pb-3 mb-4">تاریخچه گزارش‌های ثبت‌شده اخیر</h3>
                <div class="overflow-x-auto rounded-xl border border-slate-200 bg-white">
                    <table class="w-full text-right text-xs sm:text-sm border-collapse">
                        <thead class="bg-slate-100 text-slate-700 border-b border-slate-200">
                            <tr>
                                <th class="p-3 font-extrabold">لات</th>
                                <th class="p-3 font-extrabold">تاریخ / شیفت</th>
                                <th class="p-3 font-extrabold">تولید ثبت‌شده</th>
                                <th class="p-3 font-extrabold">وضعیت</th>
                                <th class="p-3 font-extrabold">عملیات</th>
                            </tr>
                        </thead>
                        <tbody id="opLogsTableBody" class="divide-y divide-slate-100"></tbody>
                    </table>
                </div>
            </div>
        </section>

        <!-- ==========================================
             VIEW 5: ANALYTICS & MASS BALANCE
        ========================================== -->
        <section id="view-analytics" class="hidden space-y-6">
            <!-- Visual Bars Card -->
            <div class="glass-card rounded-2xl p-5 sm:p-7 border-t-4 border-t-violet-600">
                <div class="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-3 mb-5">
                    <div>
                        <h2 class="text-lg sm:text-xl font-extrabold text-violet-800">نمودار تحقق هدف و تفکیک تراز جرم لات‌ها</h2>
                        <p class="text-xs text-slate-500 mt-0.5">محاسبه زنده بر اساس تمام گزارش‌های غیرباطل</p>
                    </div>
                    <button onclick="exportExcelReport()" class="px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold shadow-sm">
                        خروجی اکسل تحلیلی (.xlsx)
                    </button>
                </div>
                <div id="analyticsVisualBars" class="grid grid-cols-1 md:grid-cols-2 gap-4"></div>
            </div>

            <!-- Table 1: Fact_Lots_Balance -->
            <div class="glass-card rounded-2xl p-5 sm:p-7 border-t-4 border-t-sky-600">
                <h2 class="text-base sm:text-lg font-extrabold text-sky-800 border-b border-slate-200 pb-3 mb-4">جدول ۱: تراز جرم و عملکرد تجمیعی لات‌ها (Fact_Lots_Balance)</h2>
                <div class="overflow-x-auto rounded-xl border border-slate-200 bg-white">
                    <table class="w-full text-right text-xs border-collapse whitespace-nowrap">
                        <thead class="bg-slate-100 text-slate-700 border-b border-slate-200">
                            <tr>
                                <th class="p-2.5 font-extrabold">لات</th>
                                <th class="p-2.5 font-extrabold">محصول</th>
                                <th class="p-2.5 font-extrabold">شیفت‌ها</th>
                                <th class="p-2.5 font-extrabold">کارکرد/توقف (دقیقه)</th>
                                <th class="p-2.5 font-extrabold">نفر-ساعت</th>
                                <th class="p-2.5 font-extrabold">تحقق هدف %</th>
                                <th class="p-2.5 font-extrabold">ورودی کل (kg)</th>
                                <th class="p-2.5 font-extrabold">خروجی سالم (kg)</th>
                                <th class="p-2.5 font-extrabold">ضایعات (kg)</th>
                                <th class="p-2.5 font-extrabold">تلورانس (kg)</th>
                                <th class="p-2.5 font-extrabold">Yield %</th>
                                <th class="p-2.5 font-extrabold">پرت پنهان (kg)</th>
                            </tr>
                        </thead>
                        <tbody id="analyticsBalanceBody" class="divide-y divide-slate-100"></tbody>
                    </table>
                </div>
            </div>

            <!-- Table 2: Energy & Efficiency -->
            <div class="glass-card rounded-2xl p-5 sm:p-7 border-t-4 border-t-emerald-600">
                <h2 class="text-base sm:text-lg font-extrabold text-emerald-800 border-b border-slate-200 pb-3 mb-4">جدول ۲: بهره‌وری و دسترس‌پذیری شیفت‌ها (Energy &amp; Efficiency)</h2>
                <div class="overflow-x-auto rounded-xl border border-slate-200 bg-white">
                    <table class="w-full text-right text-xs border-collapse whitespace-nowrap">
                        <thead class="bg-slate-100 text-slate-700 border-b border-slate-200">
                            <tr>
                                <th class="p-2.5 font-extrabold">تاریخ و شیفت</th>
                                <th class="p-2.5 font-extrabold">لات</th>
                                <th class="p-2.5 font-extrabold">اپراتور</th>
                                <th class="p-2.5 font-extrabold">پرسنل</th>
                                <th class="p-2.5 font-extrabold">کارکرد / توقف</th>
                                <th class="p-2.5 font-extrabold">دسترس‌پذیری %</th>
                                <th class="p-2.5 font-extrabold">وزن تولیدی (kg)</th>
                                <th class="p-2.5 font-extrabold">نرخ تولید (kg/hr)</th>
                                <th class="p-2.5 font-extrabold">بهره‌وری (kg/p-hr)</th>
                            </tr>
                        </thead>
                        <tbody id="analyticsEfficiencyBody" class="divide-y divide-slate-100"></tbody>
                    </table>
                </div>
            </div>
        </section>
    </main>

    <!-- ==========================================
         MODALS
    ========================================== -->

    <!-- 1. Printable Detail Modal -->
    <div id="detailModal" class="hidden fixed inset-0 z-50 bg-slate-900/75 backdrop-blur-sm items-center justify-center p-4">
        <div id="detailModalContent" class="bg-white rounded-2xl w-full max-w-3xl max-h-[88vh] overflow-y-auto p-6 shadow-2xl border-t-4 border-t-sky-600">
            <div class="flex items-center justify-between gap-2 border-b border-slate-200 pb-3 mb-4">
                <div class="flex items-center gap-2 flex-wrap">
                    <h3 id="detailModalTitle" class="text-lg font-extrabold text-sky-700">جزئیات</h3>
                    <span id="detailModalStatus" class="text-xs font-bold px-2.5 py-1 rounded-full bg-sky-100 text-sky-800"></span>
                </div>
                <div class="flex items-center gap-2 no-print">
                    <button type="button" onclick="window.print()" class="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold">چاپ / PDF</button>
                    <button type="button" onclick="closeModal('detailModal')" class="px-3 py-1.5 rounded-lg bg-slate-200 hover:bg-slate-300 text-slate-700 text-xs font-bold">بستن</button>
                </div>
            </div>
            <div id="detailModalGrid" class="grid grid-cols-1 sm:grid-cols-2 gap-3 text-sm"></div>
        </div>
    </div>

    <!-- 2. Add LotInput Modal (+ بار جدید) -->
    <div id="addInputModal" class="hidden fixed inset-0 z-50 bg-slate-900/75 backdrop-blur-sm items-center justify-center p-4">
        <div class="bg-white rounded-2xl w-full max-w-md p-6 shadow-2xl border-t-4 border-t-sky-600">
            <h3 class="text-base font-extrabold text-sky-700 border-b border-slate-200 pb-2.5 mb-4">
                افزودن بار جدید به لات <span id="modalLotNumberLabel" class="text-red-600"></span>
            </h3>
            <form id="addInputForm" onsubmit="handleAddLotInput(event)" class="space-y-3">
                <input type="hidden" id="modalLotId">
                <div>
                    <label class="form-label">نوع متریال</label>
                    <select id="modalMatCategory" class="form-input">
                        <option value="مواد اولیه">مواد اولیه (خرما/کشمش/زرشک)</option>
                        <option value="کارتن">کارتن</option>
                        <option value="سلفون">سلفون</option>
                        <option value="چسب">چسب</option>
                        <option value="روغن">روغن</option>
                    </select>
                </div>
                <div>
                    <label class="form-label">کد محموله *</label>
                    <input type="text" id="modalInputCode" class="form-input" required placeholder="مثال: 01450">
                </div>
                <div>
                    <label class="form-label">نام تامین‌کننده *</label>
                    <input type="text" id="modalMatSupplier" class="form-input" required placeholder="نام شرکت یا شخص">
                </div>
                <div>
                    <label class="form-label">تاریخ ورود محموله (شمسی) *</label>
                    <input type="text" id="modalMatDate" class="form-input text-center" dir="ltr" required value="1405/09/26">
                </div>
                <div class="flex gap-2 pt-3">
                    <button type="button" onclick="closeModal('addInputModal')" class="flex-1 py-2.5 rounded-xl bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold text-sm">انصراف</button>
                    <button type="submit" class="flex-1 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-sm">ثبت در سیستم</button>
                </div>
            </form>
        </div>
    </div>

    <!-- 3. Void Log Modal -->
    <div id="voidModal" class="hidden fixed inset-0 z-50 bg-slate-900/75 backdrop-blur-sm items-center justify-center p-4">
        <div class="bg-white rounded-2xl w-full max-w-md p-6 shadow-2xl border-t-4 border-t-amber-500">
            <h3 class="text-base font-extrabold text-amber-700 border-b border-slate-200 pb-2.5 mb-3">ابطال گزارش شیفت</h3>
            <p class="text-xs text-slate-600 mb-3">گزارش باطل‌شده از محاسبات تولید و تراز جرم حذف می‌شود اما در تاریخچه ممیزی باقی می‌ماند.</p>
            <input type="hidden" id="voidLogId">
            <label class="form-label">دلیل ابطال (الزامی) *</label>
            <textarea id="voidReasonInput" rows="3" class="form-input" placeholder="مثال: ثبت اشتباه وزن باسکول یا تکرار شیفت"></textarea>
            <div class="flex gap-2 pt-4">
                <button type="button" onclick="closeModal('voidModal')" class="flex-1 py-2.5 rounded-xl bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold text-sm">انصراف</button>
                <button type="button" onclick="confirmVoidLog()" class="flex-1 py-2.5 rounded-xl bg-amber-500 hover:bg-amber-600 text-white font-bold text-sm">تایید ابطال</button>
            </div>
        </div>
    </div>

    <!-- 4. Operator Preview Modal -->
    <div id="previewModal" class="hidden fixed inset-0 z-50 bg-slate-900/75 backdrop-blur-sm items-center justify-center p-4">
        <div class="bg-white rounded-2xl w-full max-w-xl max-h-[85vh] overflow-y-auto p-6 shadow-2xl border-t-4 border-t-emerald-600">
            <h3 class="text-lg font-extrabold text-sky-700 text-center border-b border-slate-200 pb-3 mb-4">تایید نهایی اطلاعات گزارش شیفت</h3>
            <div id="previewBody" class="divide-y divide-dashed divide-slate-200 text-sm mb-5"></div>
            <div class="flex gap-3">
                <button type="button" onclick="closeModal('previewModal')" class="flex-1 py-2.5 rounded-xl bg-red-500 hover:bg-red-600 text-white font-bold text-sm">ویرایش مجدد</button>
                <button type="button" id="confirmSubmitLogBtn" onclick="confirmSubmitOperatorLog()" class="flex-1 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-sm">ثبت قطعی در دیتابیس</button>
            </div>
        </div>
    </div>

    <!-- 5. Generic Confirm Modal (Replaces window.confirm) -->
    <div id="confirmModal" class="hidden fixed inset-0 z-50 bg-slate-900/75 backdrop-blur-sm items-center justify-center p-4">
        <div class="bg-white rounded-2xl w-full max-w-sm p-6 shadow-2xl border-t-4 border-t-red-500">
            <h3 id="confirmModalTitle" class="text-base font-extrabold text-slate-900 mb-2">تایید عملیات</h3>
            <p id="confirmModalMessage" class="text-sm text-slate-600 mb-5 leading-relaxed"></p>
            <div class="flex gap-2">
                <button type="button" onclick="closeModal('confirmModal')" class="flex-1 py-2 rounded-xl bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold text-sm">انصراف</button>
                <button type="button" id="confirmModalActionBtn" class="flex-1 py-2 rounded-xl bg-red-600 hover:bg-red-700 text-white font-bold text-sm">تایید</button>
            </div>
        </div>
    </div>

    <!-- ==========================================
         APPLICATION LOGIC (JavaScript)
    ========================================== -->
    <script>
        'use strict';

        // ==========================================
        // 1. CONSTANTS & HELPERS
        // ==========================================
        const STORAGE_KEY = 'industrial_traceability_demo_v1';
        const PRODUCT_WASTE_FIELDS = [
            'xray_waste_kg', 'metal_waste_kg', 's_dust', 's_waste',
            'crushed_waste', 'stemmer_waste', 'laser_waste', 'dead_waste',
            'sec_waste', 'oil_wsort', 'mp_waste', 'so_wkg'
        ];
        const TOLERANCE_FIELDS = ['s_tol', 'sec_tol', 'pk_tol', 'oil_tol', 'so_tol'];
        const SHIFT_ORDER = { 'صبح': 1, 'عصر': 2, 'شب': 3 };

        const FIELD_LABELS = {
            lot_number: 'شماره لات', product_name: 'نام محصول', product_description: 'واریته / توضیح',
            target_cartons: 'کارتن هدف', packs_per_carton: 'تعداد بسته در کارتن', net_weight_per_carton: 'وزن خالص کارتن (kg)',
            status: 'وضعیت لات', report_date: 'تاریخ گزارش', shift_name: 'شیفت کاری', operator_name: 'نام اپراتور',
            personnel_count: 'تعداد پرسنل (نفر)', runtime_minutes: 'کارکرد خط (دقیقه)', downtime_minutes: 'توقف خط (دقیقه)',
            downtime_reason: 'علت توقف', carton_type: 'نوع/رنگ کارتن', shelf_sample: 'نمونه شلف', operator_notes: 'توضیحات',
            void_reason: 'دلیل ابطال', s_out_qty: 'تولید سالم فله (کارتن)', small_seed_cartons: 'تولید ریزدانه (کارتن)',
            sieve_number: 'شماره سرند', xray_waste_baskets: 'سبد ریجکت ایکس‌ری', xray_waste_kg: 'وزن ریجکت ایکس‌ری (kg)',
            metal_waste_baskets: 'سبد ریجکت فلزیاب', metal_waste_kg: 'وزن ریجکت فلزیاب (kg)', s_dust: 'خاکه (kg)',
            s_waste: 'ضایعات خرما/درجه ۲ (kg)', crushed_waste: 'ضایعات له شده (kg)', stemmer_waste: 'ضایعات دمگیر (kg)',
            laser_waste: 'ضایعات لیزر (kg)', scale_diff: 'اختلاف باسکول (kg)', dead_waste: 'ضایعات Dead (kg)',
            s_oil: 'روغن مصرفی در خط (kg)', s_carton_waste: 'ضایعات کارتن سرت (عدد)', s_lid_waste: 'ضایعات درب سرت (kg)',
            s_tol: 'تلورانس سرت (kg)', sec_in_qty: 'کارتن ورودی سرت ثانویه', sec_waste: 'ضایعات سرت ثانویه (kg)',
            sec_carton_waste: 'ضایعات کارتن سرت۲', sec_lid_waste: 'ضایعات درب سرت۲ (kg)', sec_tol: 'تلورانس سرت۲ (kg)',
            pk_small: 'تولید خرد (بسته)', pk_stand: 'تولید خرد (کارتن)', pk_mother: 'تولید کارتن مادر',
            pk_w_body: 'ضایعات بدنه (kg)', pk_w_lid: 'ضایعات درب بسته‌بندی (kg)', pk_w_stand: 'ضایعات استندی (kg)',
            pk_w_mother: 'ضایعات کارتن مادر (kg)', collar_carton_waste: 'ضایعات کارتن یقه (عدد)',
            carton_waste_count: 'ضایعات کارتن (عدد)', pk_tol: 'تلورانس بسته‌بندی (kg)', pk_cello: 'سلفون مصرفی (kg)',
            pk_glue: 'چسب مصرفی (رول)', label_waste: 'ضایعات لیبل (عدد)', oil_in: 'ورودی روغن زدن',
            oil_out: 'خروجی روغن زدن', oil_bot: 'ضایعات بطری', oil_wsort: 'ضایعات حین کار روغن (kg)',
            oil_tol: 'تلورانس روغن (kg)', mp_in: 'ورودی فلزیابی', mp_out: 'خروجی فلزیابی', mp_waste: 'ضایعات فلزیابی (kg)',
            ld_type: 'نوع تخلیه/بارگیری', ld_qty: 'مقدار بارگیری', ld_desc: 'شرح/راننده',
            so_desc: 'شرح عملیات جانبی', so_in: 'ورودی جانبی', so_out: 'خروجی جانبی', so_wcarton: 'مصرف کارتن جانبی',
            so_glue: 'مصرف چسب جانبی', so_tol: 'تلورانس جانبی (kg)', so_wkg: 'ضایعات جانبی (kg)'
        };

        function escapeHTML(str) {
            if (str === null || str === undefined) return '';
            return String(str).replace(/[&<>'"]/g, tag => ({
                '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
            }[tag]));
        }

        function toEnglishDigits(str) {
            if (str === null || str === undefined) return '';
            const persian = '۰۱۲۳۴۵۶۷۸۹';
            const arabic = '٠١٢٣٤٥٦٧٨٩';
            return String(str).replace(/[۰-۹٠-٩]/g, ch => {
                const p = persian.indexOf(ch);
                return p !== -1 ? String(p) : String(arabic.indexOf(ch));
            });
        }

        function sNum(val, fallback = 0) {
            if (val === null || val === undefined || val === '') return fallback;
            const clean = toEnglishDigits(val).replace(/٫/g, '.').replace(/[،,]/g, '').trim();
            const n = parseFloat(clean);
            return Number.isFinite(n) ? n : fallback;
        }

        function fmtNum(val) {
            const n = sNum(val, 0);
            return Number.isInteger(n) ? String(n) : String(Number(n.toFixed(2)));
        }

        function normalizeJalaliDate(str) {
            const clean = toEnglishDigits(str || '').trim().replace(/-/g, '/');
            const m = clean.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
            if (!m) return null;
            const y = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
            if (y < 1300 || y > 1500 || mo < 1 || mo > 12 || d < 1 || d > 31) return null;
            return `${String(y).padStart(4, '0')}/${String(mo).padStart(2, '0')}/${String(d).padStart(2, '0')}`;
        }

        function xlSafe(val) {
            if (typeof val === 'string' && val.length > 0 && val !== '-' && ['=', '+', '-', '@', '|', '\t', '\r'].includes(val[0])) {
                return "'" + val;
            }
            return val;
        }

        // ==========================================
        // 2. PRELOADED REALISTIC INDUSTRIAL DATA
        // ==========================================
        function getInitialDemoData() {
            return {
                nextIds: { lot: 5, input: 20, log: 20 },
                lots: [
                    {
                        id: 1, lot_number: '16136', product_name: 'خرما', product_description: 'سایر بدون هسته',
                        target_cartons: 1500, packs_per_carton: null, net_weight_per_carton: 10,
                        status: 'در حال تولید', is_archived: false
                    },
                    {
                        id: 2, lot_number: '16142', product_name: 'کشمش', product_description: 'تیزابی طلایی',
                        target_cartons: 1200, packs_per_carton: null, net_weight_per_carton: 10,
                        status: 'در حال تولید', is_archived: false
                    },
                    {
                        id: 3, lot_number: '16150', product_name: 'خرما', product_description: 'بسته‌بندی خرد ۵۰۰ گرمی',
                        target_cartons: 800, packs_per_carton: 12, net_weight_per_carton: 6,
                        status: 'در حال تولید', is_archived: false
                    },
                    {
                        id: 4, lot_number: '16118', product_name: 'زرشک', product_description: 'پفکی صادراتی',
                        target_cartons: 500, packs_per_carton: null, net_weight_per_carton: 5,
                        status: 'تکمیل شده', is_archived: false
                    }
                ],
                inputs: [
                    { id: 1, lot_id: 1, material_category: 'مواد اولیه', input_code: '00548', supplier_name: 'باغداران نخلستان جنوب', input_date: '1405/09/18' },
                    { id: 2, lot_id: 1, material_category: 'مواد اولیه', input_code: '00552', supplier_name: 'تعاونی نخل طلایی', input_date: '1405/09/20' },
                    { id: 3, lot_id: 1, material_category: 'کارتن', input_code: 'C-901', supplier_name: 'کارتن‌سازی پارس', input_date: '1405/09/17' },
                    { id: 4, lot_id: 1, material_category: 'روغن', input_code: 'O-104', supplier_name: 'صنایع روغن خوراکی سپهر', input_date: '1405/09/15' },

                    { id: 5, lot_id: 2, material_category: 'مواد اولیه', input_code: 'R-410', supplier_name: 'تاکستان ملایر', input_date: '1405/09/19' },
                    { id: 6, lot_id: 2, material_category: 'کارتن', input_code: 'C-908', supplier_name: 'کارتن‌سازی پارس', input_date: '1405/09/19' },
                    { id: 7, lot_id: 2, material_category: 'روغن', input_code: 'O-105', supplier_name: 'صنایع روغن خوراکی سپهر', input_date: '1405/09/18' },

                    { id: 8, lot_id: 3, material_category: 'مواد اولیه', input_code: '00560', supplier_name: 'باغداران نخلستان جنوب', input_date: '1405/09/22' },
                    { id: 9, lot_id: 3, material_category: 'کارتن', input_code: 'C-915', supplier_name: 'بسته‌بندی نوین', input_date: '1405/09/21' },
                    { id: 10, lot_id: 3, material_category: 'سلفون', input_code: 'S-204', supplier_name: 'پلیمر شرق', input_date: '1405/09/21' },
                    { id: 11, lot_id: 3, material_category: 'چسب', input_code: 'G-301', supplier_name: 'چسب صنعتی رازی', input_date: '1405/09/20' },

                    { id: 12, lot_id: 4, material_category: 'مواد اولیه', input_code: 'B-801', supplier_name: 'مزارع زرشک قائنات', input_date: '1405/09/10' },
                    { id: 13, lot_id: 4, material_category: 'کارتن', input_code: 'C-880', supplier_name: 'کارتن‌سازی پارس', input_date: '1405/09/09' },
                    { id: 14, lot_id: 4, material_category: 'سلفون', input_code: 'S-199', supplier_name: 'پلیمر شرق', input_date: '1405/09/09' }
                ],
                logs: [
                    // Lot 16136 (Dates - 2 active + 1 voided)
                    {
                        id: 1, lot_id: 1, report_date: '1405/09/22', shift_name: 'صبح', operator_name: 'رضا محمدی',
                        personnel_count: 14, runtime_minutes: 430, downtime_minutes: 50, downtime_reason: 'تنظیم نوار نقاله سرت',
                        carton_type: 'لمینت قهوه‌ای ۱۰ کیلویی', s_out_qty: 520, xray_waste_baskets: 2, xray_waste_kg: 18.5,
                        metal_waste_baskets: 1, metal_waste_kg: 9.2, s_dust: 42, s_waste: 85, s_oil: 26, s_carton_waste: 4,
                        s_lid_waste: 1.5, s_tol: 12, operator_notes: 'کیفیت بار ورودی مطلوب بود.', is_void: false, void_reason: '',
                        consumptions: [
                            { input_code: '00548', material_category: 'مواد اولیه', supplier_name: 'باغداران نخلستان جنوب', input_date: '1405/09/18', pack_count: 270, pack_type: 'سبد', weight_kg: 5380 },
                            { input_code: 'C-901', material_category: 'کارتن', supplier_name: 'کارتن‌سازی پارس', input_date: '1405/09/17', pack_count: 525, pack_type: 'کارتن', weight_kg: 210 }
                        ]
                    },
                    {
                        id: 2, lot_id: 1, report_date: '1405/09/22', shift_name: 'عصر', operator_name: 'علی کریمی',
                        personnel_count: 12, runtime_minutes: 440, downtime_minutes: 40, downtime_reason: 'توقف برقی جزئی',
                        carton_type: 'لمینت قهوه‌ای ۱۰ کیلویی', s_out_qty: 610, s_dust: 30, s_waste: 60, is_void: true,
                        void_reason: 'ثبت اشتباه وزن باسکول',
                        consumptions: [
                            { input_code: '00552', material_category: 'مواد اولیه', supplier_name: 'تعاونی نخل طلایی', input_date: '1405/09/20', pack_count: 300, pack_type: 'سبد', weight_kg: 6000 }
                        ]
                    },
                    {
                        id: 3, lot_id: 1, report_date: '1405/09/23', shift_name: 'صبح', operator_name: 'رضا محمدی',
                        personnel_count: 14, runtime_minutes: 455, downtime_minutes: 25, downtime_reason: 'تعویض رول چسب',
                        carton_type: 'لمینت قهوه‌ای ۱۰ کیلویی', s_out_qty: 580, xray_waste_baskets: 1, xray_waste_kg: 11,
                        metal_waste_baskets: 1, metal_waste_kg: 7.5, s_dust: 48, s_waste: 92, s_oil: 29, s_carton_waste: 3,
                        s_tol: 14, shelf_sample: '۲ بسته کنترل کیفیت', is_void: false, void_reason: '',
                        consumptions: [
                            { input_code: '00552', material_category: 'مواد اولیه', supplier_name: 'تعاونی نخل طلایی', input_date: '1405/09/20', pack_count: 302, pack_type: 'سبد', weight_kg: 5990 },
                            { input_code: 'O-104', material_category: 'روغن', supplier_name: 'صنایع روغن خوراکی سپهر', input_date: '1405/09/15', pack_count: 2, pack_type: 'فله', weight_kg: 29 }
                        ]
                    },
                    // Lot 16142 (Raisins - 2 active logs)
                    {
                        id: 4, lot_id: 2, report_date: '1405/09/23', shift_name: 'عصر', operator_name: 'مهدی حسینی',
                        personnel_count: 11, runtime_minutes: 420, downtime_minutes: 60, downtime_reason: 'کالیبراسیون سورتینگ لیزری',
                        carton_type: 'کارتن صادراتی آبی', s_out_qty: 410, small_seed_cartons: 35, sieve_number: '9',
                        crushed_waste: 28, stemmer_waste: 65, laser_waste: 44, scale_diff: -6, dead_waste: 12,
                        s_oil: 22, s_tol: 9, is_void: false, void_reason: '',
                        consumptions: [
                            { input_code: 'R-410', material_category: 'مواد اولیه', supplier_name: 'تاکستان ملایر', input_date: '1405/09/19', pack_count: 235, pack_type: 'سبد', weight_kg: 4610 },
                            { input_code: 'C-908', material_category: 'کارتن', supplier_name: 'کارتن‌سازی پارس', input_date: '1405/09/19', pack_count: 450, pack_type: 'کارتن', weight_kg: 180 }
                        ]
                    },
                    {
                        id: 5, lot_id: 2, report_date: '1405/09/24', shift_name: 'صبح', operator_name: 'مهدی حسینی',
                        personnel_count: 12, runtime_minutes: 460, downtime_minutes: 20, downtime_reason: 'نظافت سرند',
                        carton_type: 'کارتن صادراتی آبی', s_out_qty: 490, small_seed_cartons: 42, sieve_number: '9',
                        crushed_waste: 31, stemmer_waste: 74, laser_waste: 51, scale_diff: 4.5, dead_waste: 15,
                        s_oil: 25, s_tol: 11, is_void: false, void_reason: '',
                        consumptions: [
                            { input_code: 'R-410', material_category: 'مواد اولیه', supplier_name: 'تاکستان ملایر', input_date: '1405/09/19', pack_count: 280, pack_type: 'سبد', weight_kg: 5520 }
                        ]
                    },
                    // Lot 16150 (Retail Dates Packaging)
                    {
                        id: 6, lot_id: 3, report_date: '1405/09/25', shift_name: 'صبح', operator_name: 'سارا احمدی',
                        personnel_count: 16, runtime_minutes: 450, downtime_minutes: 30, downtime_reason: 'تنظیم دستگاه شرینک',
                        carton_type: 'استندی ۵۰۰ گرمی کوئینز', pk_small: 5400, pk_stand: 450, pk_mother: 75,
                        pk_w_body: 4.5, pk_w_lid: 2.2, pk_w_stand: 3.1, pk_w_mother: 1.8, carton_waste_count: 6,
                        pk_tol: 8.5, pk_cello: 14, pk_glue: 6, label_waste: 22, is_void: false, void_reason: '',
                        consumptions: [
                            { input_code: '00560', material_category: 'مواد اولیه', supplier_name: 'باغداران نخلستان جنوب', input_date: '1405/09/22', pack_count: 142, pack_type: 'سبد', weight_kg: 2740 },
                            { input_code: 'S-204', material_category: 'سلفون', supplier_name: 'پلیمر شرق', input_date: '1405/09/21', pack_count: 2, pack_type: 'فله', weight_kg: 14 },
                            { input_code: 'G-301', material_category: 'چسب', supplier_name: 'چسب صنعتی رازی', input_date: '1405/09/20', pack_count: 6, pack_type: 'فله', weight_kg: 3 }
                        ]
                    },
                    // Lot 16118 (Barberry - Completed, ~97% Yield)
                    {
                        id: 7, lot_id: 4, report_date: '1405/09/14', shift_name: 'صبح', operator_name: 'حسین رضایی',
                        personnel_count: 10, runtime_minutes: 445, downtime_minutes: 35, downtime_reason: 'تنظیم مکنده برگ‌گیر',
                        carton_type: 'کارتن ۵ کیلویی سفید', s_out_qty: 260, crushed_waste: 8, stemmer_waste: 14,
                        laser_waste: 11, dead_waste: 4, s_tol: 3, is_void: false, void_reason: '',
                        consumptions: [
                            { input_code: 'B-801', material_category: 'مواد اولیه', supplier_name: 'مزارع زرشک قائنات', input_date: '1405/09/10', pack_count: 135, pack_type: 'کارتن', weight_kg: 1345 }
                        ]
                    },
                    {
                        id: 8, lot_id: 4, report_date: '1405/09/15', shift_name: 'صبح', operator_name: 'حسین رضایی',
                        personnel_count: 10, runtime_minutes: 430, downtime_minutes: 20, downtime_reason: 'توقف کوتاه بسته‌بندی',
                        carton_type: 'کارتن ۵ کیلویی سفید', s_out_qty: 245, crushed_waste: 7, stemmer_waste: 12,
                        laser_waste: 9, dead_waste: 3, s_tol: 2.5, operator_notes: 'اتمام کامل سفارش با کیفیت صادراتی.',
                        is_void: false, void_reason: '',
                        consumptions: [
                            { input_code: 'B-801', material_category: 'مواد اولیه', supplier_name: 'مزارع زرشک قائنات', input_date: '1405/09/10', pack_count: 126, pack_type: 'کارتن', weight_kg: 1260 }
                        ]
                    }
                ]
            };
        }

        // ==========================================
        // 3. STATE MANAGEMENT (localStorage)
        // ==========================================
        let db = loadDB();
        let currentUser = null; // { role: 'supervisor' | 'operator', username: string }
        let currentView = 'login';
        let pendingOperatorPayload = null;
        let isSubmittingLog = false;

        function loadDB() {
            try {
                const raw = localStorage.getItem(STORAGE_KEY);
                if (raw) return JSON.parse(raw);
            } catch (e) { /* fallback */ }
            const fresh = getInitialDemoData();
            localStorage.setItem(STORAGE_KEY, JSON.stringify(fresh));
            return fresh;
        }

        function saveDB() {
            try { localStorage.setItem(STORAGE_KEY, JSON.stringify(db)); } catch (e) { /* ignore quota */ }
        }

        // ==========================================
        // 4. TOAST & MODAL UTILITIES
        // ==========================================
        function showToast(message, type = 'success') {
            const container = document.getElementById('toastContainer');
            // Prevent duplicate identical toasts
            const existing = Array.from(container.children).find(el => el.dataset.msg === message);
            if (existing) existing.remove();

            const colors = {
                success: 'bg-emerald-600 border-emerald-400',
                error: 'bg-red-600 border-red-400',
                info: 'bg-sky-600 border-sky-400'
            };
            const toast = document.createElement('div');
            toast.dataset.msg = message;
            toast.className = `pointer-events-auto flex items-center justify-between gap-3 px-4 py-3 rounded-xl text-white text-xs sm:text-sm font-bold shadow-xl border ${colors[type] || colors.info} animate-fade-up`;
            toast.innerHTML = `<span>${escapeHTML(message)}</span><button type="button" onclick="this.parentElement.remove()" class="text-white/80 hover:text-white text-lg leading-none px-1">&times;</button>`;
            container.appendChild(toast);
            setTimeout(() => { if (toast.parentElement) toast.remove(); }, 4500);
        }

        function openModal(id) {
            const el = document.getElementById(id);
            el.classList.remove('hidden');
            el.classList.add('flex');
        }

        function closeModal(id) {
            const el = document.getElementById(id);
            el.classList.add('hidden');
            el.classList.remove('flex');
        }

        function openConfirmModal(title, message, onConfirm) {
            document.getElementById('confirmModalTitle').textContent = title;
            document.getElementById('confirmModalMessage').textContent = message;
            const btn = document.getElementById('confirmModalActionBtn');
            btn.onclick = () => {
                closeModal('confirmModal');
                onConfirm();
            };
            openModal('confirmModal');
        }

        // ==========================================
        // 5. AUTH & NAVIGATION
        // ==========================================
        function quickLogin(role) {
            currentUser = {
                role,
                username: role === 'supervisor' ? 'سرپرست تولید (دمو)' : 'اپراتور خط (دمو)'
            };
            enterPortal();
            showToast(`ورود موفق به عنوان ${role === 'supervisor' ? 'سرپرست تولید' : 'اپراتور خط'}`, 'success');
        }

        function handleLoginSubmit(e) {
            e.preventDefault();
            const u = document.getElementById('loginUsername').value.trim().toLowerCase();
            const role = u.includes('op') || u.includes('اپراتور') ? 'operator' : 'supervisor';
            currentUser = { role, username: u || role };
            enterPortal();
            showToast(`خوش آمدید! نقش فعال: ${role === 'supervisor' ? 'سرپرست تولید' : 'اپراتور خط'}`, 'success');
        }

        function enterPortal() {
            document.getElementById('view-login').classList.add('hidden');
            document.getElementById('topBar').classList.remove('hidden');
            document.getElementById('appShell').classList.remove('hidden');
            updateRoleUI();
            navigate('dashboard');
        }

        function logout() {
            currentUser = null;
            document.getElementById('topBar').classList.add('hidden');
            document.getElementById('appShell').classList.add('hidden');
            document.getElementById('view-login').classList.remove('hidden');
            showToast('از سامانه خارج شدید.', 'info');
        }

        function toggleRole() {
            if (!currentUser) return;
            currentUser.role = currentUser.role === 'supervisor' ? 'operator' : 'supervisor';
            updateRoleUI();
            showToast(`نقش شما به «${currentUser.role === 'supervisor' ? 'سرپرست تولید' : 'اپراتور خط'}» تغییر یافت.`, 'info');
        }

        function updateRoleUI() {
            const isSup = currentUser && currentUser.role === 'supervisor';
            const badge = document.getElementById('roleBadge');
            badge.textContent = isSup ? 'سرپرست تولید' : 'اپراتور خط';
            badge.className = isSup
                ? 'text-[11px] px-2 py-0.5 rounded-full font-bold bg-sky-500/25 text-sky-200 border border-sky-400/30'
                : 'text-[11px] px-2 py-0.5 rounded-full font-bold bg-emerald-500/25 text-emerald-200 border border-emerald-400/30';
            document.getElementById('switchRoleBtn').textContent = isSup ? 'تغییر به اپراتور' : 'تغییر به سرپرست';
        }

        function navigate(viewName) {
            currentView = viewName;
            ['dashboard', 'supervisor', 'operator', 'analytics'].forEach(v => {
                document.getElementById(`view-${v}`).classList.toggle('hidden', v !== viewName);
            });
            document.querySelectorAll('.nav-btn').forEach(btn => {
                const active = btn.dataset.nav === viewName;
                btn.className = active
                    ? 'nav-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-bold transition-colors bg-sky-500 text-white shadow'
                    : 'nav-btn px-3 py-1.5 rounded-lg text-xs sm:text-sm font-bold transition-colors bg-white/10 hover:bg-white/20 text-white';
            });

            if (viewName === 'dashboard') renderDashboard();
            if (viewName === 'supervisor') renderSupervisor();
            if (viewName === 'operator') renderOperator();
            if (viewName === 'analytics') renderAnalytics();
            window.scrollTo({ top: 0, behavior: 'smooth' });
        }

        function requestResetDemo() {
            openConfirmModal(
                'بازنشانی داده‌های دمو',
                'تمامی تغییرات شما در حافظه مرورگر پاک شده و داده‌های نمونه اولیه کارخانه بازگردانی می‌شوند. ادامه می‌دهید؟',
                () => {
                    db = getInitialDemoData();
                    saveDB();
                    navigate(currentView);
                    showToast('داده‌های دمو با موفقیت بازنشانی شدند.', 'success');
                }
            );
        }

        // ==========================================
        // 6. CORE ANALYTICS & MASS BALANCE ENGINE
        // ==========================================
        function getLotProducedCartons(lotId) {
            return db.logs
                .filter(l => l.lot_id === lotId && !l.is_void)
                .reduce((acc, l) => acc + sNum(l.s_out_qty) + sNum(l.pk_stand), 0);
        }

        function computeLotBalance(lot) {
            const logs = db.logs.filter(l => l.lot_id === lot.id && !l.is_void);
            let faleh = 0, khord = 0, smallSeed = 0, runtime = 0, downtime = 0, personHours = 0;
            let wasteKg = 0, tolKg = 0, lineOilKg = 0, scaleDiff = 0;
            let rawMatKg = 0, oilMatKg = 0, celloMatKg = 0;

            logs.forEach(l => {
                faleh += sNum(l.s_out_qty);
                khord += sNum(l.pk_stand);
                smallSeed += sNum(l.small_seed_cartons);
                const rt = sNum(l.runtime_minutes);
                const dt = sNum(l.downtime_minutes);
                runtime += rt;
                downtime += dt;
                if (rt > 0) personHours += (sNum(l.personnel_count) * rt) / 60;
                PRODUCT_WASTE_FIELDS.forEach(f => { wasteKg += sNum(l[f]); });
                TOLERANCE_FIELDS.forEach(f => { tolKg += sNum(l[f]); });
                lineOilKg += sNum(l.s_oil);
                scaleDiff += sNum(l.scale_diff);

                (l.consumptions || []).forEach(c => {
                    if (c.material_category === 'مواد اولیه') rawMatKg += sNum(c.weight_kg);
                    if (c.material_category === 'روغن') oilMatKg += sNum(c.weight_kg);
                    if (c.material_category === 'سلفون') celloMatKg += sNum(c.weight_kg);
                });
            });

            const totalCartons = faleh + khord;
            const netW = sNum(lot.net_weight_per_carton);
            const target = sNum(lot.target_cartons);
            const outputKg = (totalCartons + smallSeed) * netW;
            const effectiveOil = lineOilKg > 0 ? lineOilKg : oilMatKg;
            const totalInputKg = rawMatKg + effectiveOil;
            const targetAch = target > 0 ? ((totalCartons + smallSeed) / target) * 100 : null;
            const yieldPct = totalInputKg > 0 && outputKg > 0 ? (outputKg / totalInputKg) * 100 : null;
            const massBalanceDiff = rawMatKg > 0 ? totalInputKg - (outputKg + wasteKg + tolKg + scaleDiff) : null;

            return {
                lot, shiftsCount: logs.length, runtime, downtime, personHours,
                faleh, khord, totalCartons, smallSeed, target, targetAch,
                netW, outputKg, rawMatKg, oilMatKg, lineOilKg, effectiveOil, celloMatKg,
                totalInputKg, wasteKg, tolKg, scaleDiff, yieldPct, massBalanceDiff
            };
        }

        function computeShiftEfficiency(log) {
            const lot = db.lots.find(x => x.id === log.lot_id) || {};
            const rt = sNum(log.runtime_minutes);
            const dt = sNum(log.downtime_minutes);
            const pers = sNum(log.personnel_count);
            const totalTime = rt + dt;
            const personHours = rt > 0 ? (pers * rt) / 60 : 0;
            const availability = totalTime > 0 ? (rt / totalTime) * 100 : null;
            const faleh = sNum(log.s_out_qty);
            const khord = sNum(log.pk_stand);
            const smallSeed = sNum(log.small_seed_cartons);
            const netW = sNum(lot.net_weight_per_carton);
            const shiftWeight = (faleh + khord + smallSeed) * netW;
            const kgPerHr = rt > 0 ? shiftWeight / (rt / 60) : 0;
            const kgPerPHr = personHours > 0 ? shiftWeight / personHours : 0;
            return { lot, rt, dt, pers, personHours, availability, faleh, khord, smallSeed, shiftWeight, kgPerHr, kgPerPHr };
        }

        // ==========================================
        // 7. DASHBOARD RENDERING
        // ==========================================
        function renderDashboard() {
            const activeLots = db.lots.filter(l => !l.is_archived && l.status === 'در حال تولید');
            const activeLogs = db.logs.filter(l => !l.is_void);
            const totalCartons = activeLogs.reduce((s, l) => s + sNum(l.s_out_qty) + sNum(l.pk_stand), 0);

            const availList = activeLogs.map(l => computeShiftEfficiency(l).availability).filter(v => v !== null);
            const avgAvail = availList.length ? availList.reduce((a, b) => a + b, 0) / availList.length : 0;

            const yieldList = db.lots.filter(l => !l.is_archived).map(l => computeLotBalance(l).yieldPct).filter(v => v !== null);
            const avgYield = yieldList.length ? yieldList.reduce((a, b) => a + b, 0) / yieldList.length : 0;

            document.getElementById('kpiActiveLots').textContent = activeLots.length;
            document.getElementById('kpiTotalCartons').textContent = fmtNum(totalCartons);
            document.getElementById('kpiAvailability').textContent = `${avgAvail.toFixed(1)}%`;
            document.getElementById('kpiYield').textContent = `${avgYield.toFixed(1)}%`;
        }

        function clearExportDates() {
            document.getElementById('exportStartDate').value = '';
            document.getElementById('exportEndDate').value = '';
            showToast('فیلتر تاریخ پاک شد؛ کل گزارش‌های فعال خروجی گرفته می‌شوند.', 'info');
        }

        // ==========================================
        // 8. SUPERVISOR PANEL
        // ==========================================
        function addSupMatRow() {
            const container = document.getElementById('supMatContainer');
            const row = document.createElement('div');
            row.className = 'grid grid-cols-1 sm:grid-cols-12 gap-2 bg-slate-50 p-2.5 rounded-xl border border-slate-200 items-center';
            row.innerHTML = `
                <select name="mat_category[]" class="form-input sm:col-span-3 text-xs">
                    <option value="مواد اولیه">مواد اولیه (خرما/کشمش/زرشک)</option>
                    <option value="کارتن">کارتن</option>
                    <option value="سلفون">سلفون</option>
                    <option value="چسب">چسب</option>
                    <option value="روغن">روغن</option>
                </select>
                <input type="text" name="input_code[]" class="form-input sm:col-span-3 text-xs" placeholder="کد محموله (مثال: 00548)">
                <input type="text" name="mat_supplier[]" class="form-input sm:col-span-3 text-xs" placeholder="نام تامین‌کننده">
                <input type="text" name="mat_date[]" class="form-input sm:col-span-2 text-xs text-center" dir="ltr" placeholder="1405/09/26">
                <button type="button" onclick="this.parentElement.remove()" class="sm:col-span-1 py-2 rounded-lg bg-red-100 hover:bg-red-200 text-red-700 font-bold text-xs">حذف</button>
            `;
            container.appendChild(row);
        }

        function handleAddLot(e) {
            e.preventDefault();
            const fd = new FormData(e.target);
            const lotNumber = String(fd.get('lot_number') || '').trim();
            const productName = String(fd.get('product_name') || '').trim();
            const productDesc = String(fd.get('product_description') || '').trim();
            const targetCartons = sNum(fd.get('target_cartons'), -1);
            const packsPerCarton = fd.get('packs_per_carton') ? Math.round(sNum(fd.get('packs_per_carton'))) : null;
            const netWeight = sNum(fd.get('net_weight'), -1);

            if (!lotNumber || !productName) {
                showToast('شماره لات و نوع محصول الزامی هستند.', 'error');
                return;
            }
            if (targetCartons < 0 || netWeight < 0) {
                showToast('مقادیر هدف و وزن خالص نمی‌توانند منفی باشند.', 'error');
                return;
            }
            if (db.lots.some(l => l.lot_number === lotNumber)) {
                showToast(`خطا: شماره لات «${lotNumber}» قبلاً ثبت شده است.`, 'error');
                return;
            }

            const cats = fd.getAll('mat_category[]');
            const codes = fd.getAll('input_code[]');
            const sups = fd.getAll('mat_supplier[]');
            const dates = fd.getAll('mat_date[]');
            const seenCodes = new Set();
            const newInputs = [];

            for (let i = 0; i < codes.length; i++) {
                const code = String(codes[i] || '').trim();
                if (!code) continue;
                if (seenCodes.has(code)) {
                    showToast(`کد محموله «${code}» در ردیف‌های اولیه تکراری است.`, 'error');
                    return;
                }
                seenCodes.add(code);
                newInputs.push({
                    material_category: cats[i] || 'مواد اولیه',
                    input_code: code,
                    supplier_name: String(sups[i] || '').trim() || '-',
                    input_date: toEnglishDigits(dates[i] || '').trim().replace(/-/g, '/') || '-'
                });
            }

            const newLotId = db.nextIds.lot++;
            db.lots.unshift({
                id: newLotId, lot_number: lotNumber, product_name: productName,
                product_description: productDesc, target_cartons: targetCartons,
                packs_per_carton: packsPerCarton, net_weight_per_carton: netWeight,
                status: 'در حال تولید', is_archived: false
            });
            newInputs.forEach(inp => {
                db.inputs.push({ id: db.nextIds.input++, lot_id: newLotId, ...inp });
            });

            saveDB();
            e.target.reset();
            document.getElementById('supMatContainer').innerHTML = '';
            addSupMatRow();
            renderSupervisor();
            showToast(`دستور تولید لات ${lotNumber} با موفقیت ثبت شد.`, 'success');
        }

        function renderSupervisor() {
            const container = document.getElementById('supMatContainer');
            if (container.children.length === 0) addSupMatRow();

            const query = (document.getElementById('supLotSearch').value || '').trim().toLowerCase();
            const visibleLots = db.lots.filter(l => !l.is_archived && (
                !query || l.lot_number.toLowerCase().includes(query) || l.product_name.toLowerCase().includes(query)
            ));

            const lotsBody = document.getElementById('supLotsTableBody');
            if (!visibleLots.length) {
                lotsBody.innerHTML = `<tr><td colspan="7" class="p-6 text-center text-slate-400 font-bold">لاتی یافت نشد.</td></tr>`;
            } else {
                lotsBody.innerHTML = visibleLots.map(lot => {
                    const produced = getLotProducedCartons(lot.id);
                    const diff = produced - sNum(lot.target_cartons);
                    const pct = lot.target_cartons > 0 ? Math.min(100, Math.round((produced / lot.target_cartons) * 100)) : 0;
                    const diffBadge = lot.target_cartons === 0
                        ? `<span class="text-slate-400">نامشخص</span>`
                        : diff > 0
                            ? `<span class="text-emerald-600 font-bold">+${fmtNum(diff)} مازاد</span>`
                            : diff < 0
                                ? `<span class="text-red-600 font-bold">${fmtNum(Math.abs(diff))} کمبود</span>`
                                : `<span class="text-sky-600 font-bold">دقیق</span>`;
                    const statusBadge = lot.status === 'تکمیل شده'
                        ? `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-emerald-100 text-emerald-800">بسته شده</span>`
                        : `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-sky-100 text-sky-800">در حال تولید</span>`;

                    return `
                        <tr class="hover:bg-slate-50 transition-colors">
                            <td class="p-3 font-extrabold text-slate-900">${escapeHTML(lot.lot_number)}</td>
                            <td class="p-3">
                                <div class="font-bold text-slate-800">${escapeHTML(lot.product_name)}</div>
                                ${lot.product_description ? `<div class="text-[11px] text-slate-500">${escapeHTML(lot.product_description)}</div>` : ''}
                            </td>
                            <td class="p-3 font-bold text-slate-600">${fmtNum(lot.target_cartons)}</td>
                            <td class="p-3 font-extrabold text-emerald-600">${fmtNum(produced)}</td>
                            <td class="p-3">
                                <div class="w-28 bg-slate-200 rounded-full h-1.5 mb-1 overflow-hidden">
                                    <div class="bg-sky-600 h-1.5 rounded-full" style="width:${pct}%"></div>
                                </div>
                                <div class="text-[11px]">${diffBadge} (${pct}%)</div>
                            </td>
                            <td class="p-3">${statusBadge}</td>
                            <td class="p-3">
                                <div class="flex flex-wrap gap-1.5">
                                    <button type="button" onclick="openAddInputModal(${lot.id})" class="px-2 py-1 rounded-lg bg-sky-50 hover:bg-sky-100 text-sky-700 border border-sky-200 text-xs font-bold">+ بار جدید</button>
                                    <button type="button" onclick="toggleLotStatus(${lot.id})" class="px-2 py-1 rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-700 border border-amber-200 text-xs font-bold">${lot.status === 'تکمیل شده' ? 'بازگشایی' : 'بستن'}</button>
                                    <button type="button" onclick="openLotDetail(${lot.id})" class="px-2 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-bold">جزئیات</button>
                                    <button type="button" onclick="requestDeleteLot(${lot.id})" class="px-2 py-1 rounded-lg bg-red-50 hover:bg-red-100 text-red-600 border border-red-200 text-xs font-bold">حذف</button>
                                </div>
                            </td>
                        </tr>
                    `;
                }).join('');
            }

            const logsBody = document.getElementById('supLogsTableBody');
            const sortedLogs = [...db.logs].sort((a, b) => b.id - a.id);
            logsBody.innerHTML = sortedLogs.map(log => {
                const lot = db.lots.find(l => l.id === log.lot_id);
                const produced = sNum(log.s_out_qty) + sNum(log.pk_stand);
                return `
                    <tr class="${log.is_void ? 'opacity-60 bg-slate-50' : 'hover:bg-slate-50'}">
                        <td class="p-3 font-extrabold">${escapeHTML(lot ? lot.lot_number : '-')}</td>
                        <td class="p-3">${escapeHTML(log.report_date)} - شیفت ${escapeHTML(log.shift_name)}</td>
                        <td class="p-3">${escapeHTML(log.operator_name)}</td>
                        <td class="p-3 font-bold text-emerald-700">${fmtNum(produced)}</td>
                        <td class="p-3">
                            ${log.is_void
                                ? `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-red-100 text-red-700">باطل شده</span><div class="text-[11px] text-slate-500 mt-0.5">${escapeHTML(log.void_reason)}</div>`
                                : `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-emerald-100 text-emerald-700">فعال</span>`
                            }
                        </td>
                        <td class="p-3">
                            <div class="flex gap-1.5">
                                <button type="button" onclick="openLogDetail(${log.id})" class="px-2.5 py-1 rounded-lg bg-sky-100 hover:bg-sky-200 text-sky-800 text-xs font-bold">محتوا</button>
                                ${!log.is_void ? `<button type="button" onclick="openVoidModal(${log.id})" class="px-2.5 py-1 rounded-lg bg-amber-500 hover:bg-amber-600 text-white text-xs font-bold">ابطال</button>` : ''}
                            </div>
                        </td>
                    </tr>
                `;
            }).join('');
        }

        function openAddInputModal(lotId) {
            const lot = db.lots.find(l => l.id === lotId);
            if (!lot) return;
            document.getElementById('modalLotId').value = lot.id;
            document.getElementById('modalLotNumberLabel').textContent = lot.lot_number;
            document.getElementById('modalInputCode').value = '';
            document.getElementById('modalMatSupplier').value = '';
            openModal('addInputModal');
        }

        function handleAddLotInput(e) {
            e.preventDefault();
            const lotId = parseInt(document.getElementById('modalLotId').value, 10);
            const cat = document.getElementById('modalMatCategory').value;
            const code = document.getElementById('modalInputCode').value.trim();
            const sup = document.getElementById('modalMatSupplier').value.trim();
            const dt = toEnglishDigits(document.getElementById('modalMatDate').value).trim().replace(/-/g, '/');

            if (!code) { showToast('کد محموله الزامی است.', 'error'); return; }
            if (db.inputs.some(i => i.lot_id === lotId && i.input_code === code)) {
                showToast(`کد محموله «${code}» قبلاً برای این لات ثبت شده است.`, 'error');
                return;
            }
            db.inputs.push({ id: db.nextIds.input++, lot_id: lotId, material_category: cat, input_code: code, supplier_name: sup, input_date: dt });
            saveDB();
            closeModal('addInputModal');
            showToast(`محموله ${code} با موفقیت به لات اضافه شد.`, 'success');
        }

        function toggleLotStatus(lotId) {
            const lot = db.lots.find(l => l.id === lotId);
            if (!lot) return;
            lot.status = lot.status === 'تکمیل شده' ? 'در حال تولید' : 'تکمیل شده';
            saveDB();
            renderSupervisor();
            showToast(`وضعیت لات ${lot.lot_number} به «${lot.status}» تغییر یافت.`, 'info');
        }

        function requestDeleteLot(lotId) {
            const lot = db.lots.find(l => l.id === lotId);
            if (!lot) return;
            const hasLogs = db.logs.some(l => l.lot_id === lotId);
            openConfirmModal(
                hasLogs ? 'بایگانی دستور تولید' : 'حذف دائمی دستور تولید',
                hasLogs
                    ? `لات ${lot.lot_number} دارای سابقه گزارش شیفت است و جهت حفظ ردیابی قابل حذف فیزیکی نیست؛ به جای آن بایگانی می‌شود. ادامه می‌دهید؟`
                    : `آیا از حذف دائمی لات ${lot.lot_number} مطمئن هستید؟`,
                () => {
                    if (hasLogs) {
                        lot.is_archived = true;
                        showToast(`لات ${lot.lot_number} با موفقیت بایگانی شد.`, 'info');
                    } else {
                        db.lots = db.lots.filter(l => l.id !== lotId);
                        db.inputs = db.inputs.filter(i => i.lot_id !== lotId);
                        showToast(`لات ${lot.lot_number} برای همیشه حذف شد.`, 'success');
                    }
                    saveDB();
                    renderSupervisor();
                }
            );
        }

        function openVoidModal(logId) {
            document.getElementById('voidLogId').value = logId;
            document.getElementById('voidReasonInput').value = '';
            openModal('voidModal');
        }

        function confirmVoidLog() {
            const logId = parseInt(document.getElementById('voidLogId').value, 10);
            const reason = document.getElementById('voidReasonInput').value.trim();
            if (!reason) {
                showToast('وارد کردن دلیل ابطال الزامی است.', 'error');
                return;
            }
            const log = db.logs.find(l => l.id === logId);
            if (log) {
                log.is_void = true;
                log.void_reason = reason;
                saveDB();
                closeModal('voidModal');
                renderSupervisor();
                showToast(`گزارش با موفقیت باطل شد (دلیل: ${reason}).`, 'success');
            }
        }

        // ==========================================
        // 9. OPERATOR PANEL
        // ==========================================
        function renderOperator() {
            const select = document.getElementById('op_lot_select');
            const prevVal = select.value;
            const activeLots = db.lots.filter(l => !l.is_archived && l.status === 'در حال تولید');
            select.innerHTML = `<option value="">-- یک لات فعال انتخاب کنید --</option>` + activeLots.map(l =>
                `<option value="${l.id}">لات ${escapeHTML(l.lot_number)} (${escapeHTML(l.product_name)}${l.product_description ? ' - ' + escapeHTML(l.product_description) : ''})</option>`
            ).join('');
            if (activeLots.some(l => String(l.id) === String(prevVal))) {
                select.value = prevVal;
            }
            handleOpLotChange();
            renderOperatorLogsTable();
        }

        function handleOpLotChange() {
            const lotId = parseInt(document.getElementById('op_lot_select').value, 10);
            const lot = db.lots.find(l => l.id === lotId);

            if (!lot) {
                document.getElementById('opLotInfoBox').classList.add('hidden');
                document.getElementById('opProductBadge').classList.add('hidden');
                document.getElementById('opStationTabs').classList.add('hidden');
                document.getElementById('opSelectTabPrompt').classList.add('hidden');
                document.getElementById('opSelectLotPrompt').classList.remove('hidden');
                document.getElementById('opExtraSections').classList.add('hidden');
                document.querySelectorAll('.op-section').forEach(s => s.classList.add('hidden'));
                document.querySelectorAll('.station-tab').forEach(b => b.classList.remove('active'));
                return;
            }

            const produced = getLotProducedCartons(lot.id);
            const remaining = sNum(lot.target_cartons) - produced;
            document.getElementById('opInfoTarget').textContent = fmtNum(lot.target_cartons);
            document.getElementById('opInfoProduced').textContent = fmtNum(produced);
            const remEl = document.getElementById('opInfoRemaining');
            remEl.textContent = remaining > 0 ? fmtNum(remaining) : 'تکمیل شده';
            remEl.className = remaining > 0 ? 'text-red-600' : 'text-emerald-600';
            document.getElementById('opInfoWeight').textContent = lot.net_weight_per_carton || '-';
            document.getElementById('opInfoPacks').textContent = lot.packs_per_carton || '-';
            document.getElementById('opLotInfoBox').classList.remove('hidden');

            const badge = document.getElementById('opProductBadge');
            badge.textContent = `خط تولید ${lot.product_name}`;
            badge.classList.remove('hidden');

            // Product-specific field filtering
            document.querySelectorAll('.product-field').forEach(el => {
                const allowed = el.dataset.products;
                const show = allowed === 'all' || allowed.split(',').includes(lot.product_name);
                el.classList.toggle('hidden', !show);
                if (!show) el.querySelectorAll('input, select').forEach(i => i.value = '');
            });

            // Hide Oil tab for Barberry (زرشک)
            const oilBtn = document.getElementById('tabBtnOil');
            const hideOil = lot.product_name === 'زرشک';
            oilBtn.classList.toggle('hidden', hideOil);
            if (hideOil && oilBtn.classList.contains('active')) {
                oilBtn.classList.remove('active');
                document.getElementById('sec_oil').classList.add('hidden');
                document.getElementById('opExtraSections').classList.add('hidden');
            }

            document.getElementById('opSelectLotPrompt').classList.add('hidden');
            document.getElementById('opStationTabs').classList.remove('hidden');
            document.getElementById('opStationTabs').classList.add('flex');

            const hasActiveTab = !!document.querySelector('.station-tab.active');
            document.getElementById('opSelectTabPrompt').classList.toggle('hidden', hasActiveTab);
            document.getElementById('opExtraSections').classList.toggle('hidden', !hasActiveTab);

            // Refresh material consumption dropdowns
            const cont = document.getElementById('opConsumptionContainer');
            cont.innerHTML = '';
            addOpConsumptionRow();
        }

        function openOpTab(tabId, btn) {
            if (!document.getElementById('op_lot_select').value) {
                showToast('ابتدا یک لات فعال انتخاب کنید.', 'error');
                return;
            }
            document.getElementById('opSelectTabPrompt').classList.add('hidden');
            document.querySelectorAll('.op-section').forEach(s => s.classList.add('hidden'));
            document.getElementById(tabId).classList.remove('hidden');
            document.getElementById('opExtraSections').classList.remove('hidden');

            document.querySelectorAll('.station-tab').forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
        }

        function addOpConsumptionRow() {
            const lotId = parseInt(document.getElementById('op_lot_select').value, 10);
            const lotInputs = db.inputs.filter(i => i.lot_id === lotId);
            const options = `<option value="">-- انتخاب کد ورودی --</option>` + lotInputs.map(i =>
                `<option value="${escapeHTML(i.input_code)}">${escapeHTML(i.material_category)} (کد: ${escapeHTML(i.input_code)}) - ${escapeHTML(i.supplier_name)}</option>`
            ).join('');

            const row = document.createElement('div');
            row.className = 'grid grid-cols-1 sm:grid-cols-12 gap-2 bg-slate-50 p-2.5 rounded-xl border border-slate-200 items-center';
            row.innerHTML = `
                <select name="consumed_code[]" class="form-input sm:col-span-5 text-xs">${options}</select>
                <input type="number" min="0" name="consumed_pack_count[]" class="form-input sm:col-span-2 text-xs" placeholder="تعداد">
                <select name="consumed_pack_type[]" class="form-input sm:col-span-2 text-xs">
                    <option value="سبد">سبد</option>
                    <option value="کارتن">کارتن</option>
                    <option value="فله">فله</option>
                </select>
                <input type="number" step="0.1" min="0" name="consumed_qty[]" class="form-input sm:col-span-2 text-xs" placeholder="وزن (kg)">
                <button type="button" onclick="this.parentElement.remove()" class="sm:col-span-1 py-2 rounded-lg bg-red-100 hover:bg-red-200 text-red-700 font-bold text-xs">حذف</button>
            `;
            document.getElementById('opConsumptionContainer').appendChild(row);
        }

        function syncPackStandRequired() {
            const small = sNum(document.getElementById('pk_small_input').value);
            const mother = sNum(document.getElementById('pk_mother_input').value);
            const standEl = document.getElementById('pk_stand_input');
            const labelEl = document.getElementById('pk_stand_label');
            const req = small > 0 || mother > 0;
            standEl.required = req;
            labelEl.innerHTML = req ? 'تولید (کارتن) <span class="text-red-600 text-xs">* الزامی</span>' : 'تولید (کارتن)';
            const valid = !req || sNum(standEl.value) > 0;
            standEl.style.borderColor = valid ? '' : '#ef4444';
            return valid;
        }

        function requestCompleteSelectedLot() {
            const lotId = parseInt(document.getElementById('op_lot_select').value, 10);
            const lot = db.lots.find(l => l.id === lotId);
            if (!lot) { showToast('لطفاً ابتدا یک لات را انتخاب کنید.', 'error'); return; }
            openConfirmModal(
                'اتمام تولید لات',
                `آیا از بستن و اتمام تولید لات ${lot.lot_number} (${lot.product_name}) مطمئن هستید؟`,
                () => {
                    lot.status = 'تکمیل شده';
                    saveDB();
                    renderOperator();
                    showToast(`لات ${lot.lot_number} با موفقیت بسته شد.`, 'success');
                }
            );
        }

        function openOperatorPreview() {
            const form = document.getElementById('operatorForm');
            if (!syncPackStandRequired()) {
                openOpTab('sec_pack', document.querySelector('.station-tab[data-tab="sec_pack"]'));
                showToast('در ایستگاه بسته‌بندی خرد، با ورود «تولید خرد (بسته)» یا «کارتن مادر»، فیلد «تولید (کارتن)» الزامی است.', 'error');
                document.getElementById('pk_stand_input').focus();
                return;
            }
            if (!form.reportValidity()) return;

            const fd = new FormData(form);
            const lotId = parseInt(fd.get('lot_id'), 10);
            const lot = db.lots.find(l => l.id === lotId);
            const normDate = normalizeJalaliDate(fd.get('report_date'));
            const shiftName = String(fd.get('shift_name') || '').trim();
            const opName = String(fd.get('operator_name') || '').trim();

            if (!normDate) { showToast('فرمت تاریخ شمسی نامعتبر است (مثال: 1405/09/26).', 'error'); return; }
            if (!lot) { showToast('لات معتبر انتخاب نشده است.', 'error'); return; }

            // Duplicate check
            if (db.logs.some(l => l.lot_id === lotId && l.report_date === normDate && l.shift_name === shiftName && !l.is_void)) {
                showToast(`آمار لات ${lot.lot_number} در شیفت ${shiftName} تاریخ ${normDate} قبلاً ثبت شده است.`, 'error');
                return;
            }

            const runtime = sNum(fd.get('runtime'));
            const downtime = sNum(fd.get('downtime'));
            if (runtime < 0 || downtime < 0) { showToast('کارکرد و توقف نمی‌توانند منفی باشند.', 'error'); return; }
            if (runtime + downtime > 1440) { showToast('مجموع دقایق کارکرد و توقف نمی‌تواند بیش از ۱۴۴۰ دقیقه (۲۴ ساعت) باشد.', 'error'); return; }

            // Check negative numbers (allow negative scale_diff)
            const textFields = new Set(['lot_id', 'report_date', 'shift_name', 'operator_name', 'downtime_reason', 's_carton_type', 'pk_carton_type', 'sieve_number', 'ld_type', 'ld_desc', 'so_desc', 'shelf_sample', 'notes']);
            const logObj = {
                lot_id: lotId, report_date: normDate, shift_name: shiftName, operator_name: opName,
                personnel_count: Math.round(sNum(fd.get('personnel_count'))),
                runtime_minutes: Math.round(runtime), downtime_minutes: Math.round(downtime),
                downtime_reason: String(fd.get('downtime_reason') || '').trim(),
                carton_type: [fd.get('s_carton_type'), fd.get('pk_carton_type')].map(s => String(s || '').trim()).filter(Boolean).join(' / '),
                shelf_sample: String(fd.get('shelf_sample') || '').trim(),
                operator_notes: String(fd.get('notes') || '').trim(),
                is_void: false, void_reason: '', consumptions: []
            };

            let hasOperationalData = false;
            const numericKeys = [
                's_out_qty', 'small_seed_cartons', 'xray_waste_baskets', 'xray_waste_kg', 'metal_waste_baskets', 'metal_waste_kg',
                's_dust', 's_waste', 'crushed_waste', 'stemmer_waste', 'laser_waste', 'scale_diff', 'dead_waste', 's_oil',
                's_carton_waste', 's_lid_waste', 's_tol', 'sec_in_qty', 'sec_waste', 'sec_carton_waste', 'sec_lid_waste', 'sec_tol',
                'pk_small', 'pk_stand', 'pk_mother', 'pk_w_body', 'pk_w_lid', 'pk_w_stand', 'pk_w_mother', 'collar_carton_waste',
                'carton_waste_count', 'pk_tol', 'pk_cello', 'pk_glue', 'label_waste', 'oil_in', 'oil_out', 'oil_bot', 'oil_wsort', 'oil_tol',
                'mp_in', 'mp_out', 'mp_waste', 'ld_qty', 'so_in', 'so_out', 'so_wcarton', 'so_glue', 'so_tol', 'so_wkg'
            ];

            for (const key of numericKeys) {
                const raw = String(fd.get(key) || '').trim();
                if (!raw) continue;
                const val = sNum(raw, NaN);
                if (Number.isNaN(val)) { showToast(`مقدار عددی نامعتبر در فیلد ${FIELD_LABELS[key] || key}`, 'error'); return; }
                if (val < 0 && key !== 'scale_diff') { showToast(`مقدار منفی در فیلد ${FIELD_LABELS[key] || key} مجاز نیست.`, 'error'); return; }
                if (val !== 0) {
                    logObj[key] = val;
                    hasOperationalData = true;
                }
            }

            ['sieve_number', 'ld_type', 'ld_desc', 'so_desc'].forEach(k => {
                const v = String(fd.get(k) || '').trim();
                if (v) { logObj[k] = v; hasOperationalData = true; }
            });

            // Consumptions validation
            const codes = fd.getAll('consumed_code[]');
            const counts = fd.getAll('consumed_pack_count[]');
            const types = fd.getAll('consumed_pack_type[]');
            const qtys = fd.getAll('consumed_qty[]');
            const lotInputsMap = new Map(db.inputs.filter(i => i.lot_id === lotId).map(i => [i.input_code, i]));

            for (let i = 0; i < codes.length; i++) {
                const c = String(codes[i] || '').trim();
                const cnt = sNum(counts[i]);
                const q = sNum(qtys[i]);
                if (cnt < 0 || q < 0) { showToast('مقادیر مصرف متریال نمی‌توانند منفی باشند.', 'error'); return; }
                if ((cnt > 0 || q > 0) && !c) { showToast('در بخش مصرف متریال، مقدار وارد کرده‌اید اما کد محموله را انتخاب نکرده‌اید.', 'error'); return; }
                if (c && (cnt > 0 || q > 0)) {
                    const inp = lotInputsMap.get(c);
                    logObj.consumptions.push({
                        input_code: c,
                        material_category: inp ? inp.material_category : 'ثبت‌نشده',
                        supplier_name: inp ? inp.supplier_name : '-',
                        input_date: inp ? inp.input_date : '-',
                        pack_count: Math.round(cnt),
                        pack_type: types[i] || 'سبد',
                        weight_kg: q
                    });
                    hasOperationalData = true;
                }
            }

            if (!hasOperationalData) {
                showToast('حداقل یک آمار تولید، عملیات یا مصرف متریال باید وارد شود.', 'error');
                return;
            }

            pendingOperatorPayload = logObj;

            // Build Preview HTML
            const rows = [
                ['لات انتخابی', `${lot.lot_number} (${lot.product_name})`],
                ['تاریخ و شیفت', `${logObj.report_date} - شیفت ${logObj.shift_name}`],
                ['اپراتور', logObj.operator_name],
                ['پرسنل / کارکرد / توقف', `${logObj.personnel_count} نفر | ${logObj.runtime_minutes} دقیقه کارکرد | ${logObj.downtime_minutes} دقیقه توقف`]
            ];
            Object.entries(logObj).forEach(([k, v]) => {
                if (['lot_id', 'report_date', 'shift_name', 'operator_name', 'personnel_count', 'runtime_minutes', 'downtime_minutes', 'is_void', 'void_reason', 'consumptions'].includes(k)) return;
                if (v !== '' && v !== 0 && v !== null && v !== undefined) {
                    rows.push([FIELD_LABELS[k] || k, v]);
                }
            });
            logObj.consumptions.forEach(c => {
                rows.push([`مصرف ${c.material_category} (${c.input_code})`, `${c.pack_count} ${c.pack_type} | ${fmtNum(c.weight_kg)} kg`]);
            });

            document.getElementById('previewBody').innerHTML = rows.map(([k, v]) =>
                `<div class="flex justify-between py-2 gap-4"><span class="text-slate-600">${escapeHTML(k)}</span><strong class="text-sky-800 text-left">${escapeHTML(v)}</strong></div>`
            ).join('');

            openModal('previewModal');
        }

        function confirmSubmitOperatorLog() {
            if (isSubmittingLog || !pendingOperatorPayload) return;
            isSubmittingLog = true;
            const btn = document.getElementById('confirmSubmitLogBtn');
            btn.disabled = true;

            db.logs.push({ id: db.nextIds.log++, ...pendingOperatorPayload });
            saveDB();
            pendingOperatorPayload = null;

            closeModal('previewModal');
            document.getElementById('operatorForm').reset();
            document.getElementById('op_report_date').value = '1405/09/26';
            document.getElementById('op_operator_name').value = 'رضا محمدی';
            syncPackStandRequired();
            renderOperator();
            showToast('گزارش شیفت با موفقیت در سیستم ثبت شد.', 'success');

            setTimeout(() => { isSubmittingLog = false; btn.disabled = false; }, 350);
        }

        function renderOperatorLogsTable() {
            const tbody = document.getElementById('opLogsTableBody');
            const recent = [...db.logs].sort((a, b) => b.id - a.id).slice(0, 10);
            tbody.innerHTML = recent.map(log => {
                const lot = db.lots.find(l => l.id === log.lot_id);
                const total = sNum(log.s_out_qty) + sNum(log.pk_stand);
                return `
                    <tr class="${log.is_void ? 'opacity-55 bg-slate-50' : ''}">
                        <td class="p-3 font-extrabold">${escapeHTML(lot ? lot.lot_number : '-')}</td>
                        <td class="p-3">${escapeHTML(log.report_date)} (${escapeHTML(log.shift_name)})</td>
                        <td class="p-3 font-bold text-emerald-700">${fmtNum(total)} کارتن</td>
                        <td class="p-3">${log.is_void ? '<span class="text-red-600 font-bold">باطل شده</span>' : '<span class="text-emerald-600 font-bold">ثبت‌شده</span>'}</td>
                        <td class="p-3"><button type="button" onclick="openLogDetail(${log.id})" class="px-2.5 py-1 rounded-lg bg-sky-600 hover:bg-sky-700 text-white text-xs font-bold">جزئیات</button></td>
                    </tr>
                `;
            }).join('');
        }

        // ==========================================
        // 10. ANALYTICS & MASS BALANCE VIEW
        // ==========================================
        function renderAnalytics() {
            const lots = db.lots.filter(l => !l.is_archived);
            const balances = lots.map(computeLotBalance);

            // Visual Bars
            document.getElementById('analyticsVisualBars').innerHTML = balances.map(b => {
                const ach = b.targetAch !== null ? Math.min(100, b.targetAch) : 0;
                const yieldVal = b.yieldPct !== null ? Math.min(100, b.yieldPct) : 0;
                const wastePct = b.totalInputKg > 0 ? Math.min(100, (b.wasteKg / b.totalInputKg) * 100) : 0;
                return `
                    <div class="bg-white rounded-xl p-4 border border-slate-200 shadow-sm space-y-3">
                        <div class="flex items-center justify-between">
                            <div>
                                <span class="font-extrabold text-slate-900">لات ${escapeHTML(b.lot.lot_number)}</span>
                                <span class="text-xs text-slate-500 mr-1.5">${escapeHTML(b.lot.product_name)}</span>
                            </div>
                            <span class="text-xs font-bold px-2 py-0.5 rounded-full ${b.lot.status === 'تکمیل شده' ? 'bg-emerald-100 text-emerald-800' : 'bg-sky-100 text-sky-800'}">${escapeHTML(b.lot.status)}</span>
                        </div>
                        <div>
                            <div class="flex justify-between text-xs font-bold mb-1">
                                <span class="text-slate-600">تحقق هدف تولید</span>
                                <span class="text-sky-700">${b.targetAch !== null ? b.targetAch.toFixed(1) + '%' : '-'}</span>
                            </div>
                            <div class="w-full h-2.5 bg-slate-100 rounded-full overflow-hidden">
                                <div class="h-full bg-sky-500 rounded-full transition-all" style="width:${ach}%"></div>
                            </div>
                        </div>
                        <div>
                            <div class="flex justify-between text-xs font-bold mb-1">
                                <span class="text-slate-600">تراز جرم (راندمان سالم / ضایعات)</span>
                                <span class="text-emerald-700">Yield: ${b.yieldPct !== null ? b.yieldPct.toFixed(1) + '%' : '-'}</span>
                            </div>
                            <div class="w-full h-2.5 bg-slate-100 rounded-full overflow-hidden flex">
                                <div class="h-full bg-emerald-500" style="width:${yieldVal}%" title="خروجی سالم"></div>
                                <div class="h-full bg-red-400" style="width:${wastePct}%" title="ضایعات"></div>
                            </div>
                        </div>
                    </div>
                `;
            }).join('');

            // Table 1: Fact_Lots_Balance
            document.getElementById('analyticsBalanceBody').innerHTML = balances.map(b => `
                <tr class="hover:bg-slate-50">
                    <td class="p-2.5 font-extrabold text-slate-900">${escapeHTML(b.lot.lot_number)}</td>
                    <td class="p-2.5">${escapeHTML(b.lot.product_name)}</td>
                    <td class="p-2.5">${b.shiftsCount}</td>
                    <td class="p-2.5">${b.runtime} / <span class="text-red-600">${b.downtime}</span></td>
                    <td class="p-2.5">${b.personHours.toFixed(1)}</td>
                    <td class="p-2.5 font-bold text-sky-700">${b.targetAch !== null ? b.targetAch.toFixed(1) + '%' : '-'}</td>
                    <td class="p-2.5 font-bold">${fmtNum(b.totalInputKg)}</td>
                    <td class="p-2.5 font-bold text-emerald-700">${fmtNum(b.outputKg)}</td>
                    <td class="p-2.5 text-red-600">${fmtNum(b.wasteKg)}</td>
                    <td class="p-2.5">${fmtNum(b.tolKg)}</td>
                    <td class="p-2.5 font-extrabold text-violet-700">${b.yieldPct !== null ? b.yieldPct.toFixed(1) + '%' : '-'}</td>
                    <td class="p-2.5 font-bold ${b.massBalanceDiff !== null && Math.abs(b.massBalanceDiff) > 50 ? 'text-amber-600' : 'text-slate-700'}">${b.massBalanceDiff !== null ? fmtNum(b.massBalanceDiff) : '-'}</td>
                </tr>
            `).join('');

            // Table 2: Energy & Efficiency
            const activeLogs = db.logs.filter(l => !l.is_void).sort((a, b) => a.report_date.localeCompare(b.report_date));
            document.getElementById('analyticsEfficiencyBody').innerHTML = activeLogs.map(log => {
                const eff = computeShiftEfficiency(log);
                return `
                    <tr class="hover:bg-slate-50">
                        <td class="p-2.5 font-bold">${escapeHTML(log.report_date)} (${escapeHTML(log.shift_name)})</td>
                        <td class="p-2.5 font-extrabold text-sky-800">${escapeHTML(eff.lot.lot_number || '-')}</td>
                        <td class="p-2.5">${escapeHTML(log.operator_name)}</td>
                        <td class="p-2.5">${eff.pers}</td>
                        <td class="p-2.5">${eff.rt} / <span class="text-red-600">${eff.dt}</span></td>
                        <td class="p-2.5 font-bold text-amber-700">${eff.availability !== null ? eff.availability.toFixed(1) + '%' : '-'}</td>
                        <td class="p-2.5 font-bold text-emerald-700">${fmtNum(eff.shiftWeight)}</td>
                        <td class="p-2.5 font-bold">${fmtNum(eff.kgPerHr)}</td>
                        <td class="p-2.5 font-bold text-violet-700">${fmtNum(eff.kgPerPHr)}</td>
                    </tr>
                `;
            }).join('');
        }

        // ==========================================
        // 11. PRINTABLE DETAIL MODALS
        // ==========================================
        function openLotDetail(lotId) {
            const lot = db.lots.find(l => l.id === lotId);
            if (!lot) return;
            const inputs = db.inputs.filter(i => i.lot_id === lotId);
            const items = [
                ['شماره لات', lot.lot_number],
                ['نوع محصول', lot.product_name],
                ['واریته / توضیح', lot.product_description],
                ['کارتن هدف', fmtNum(lot.target_cartons)],
                ['تولید ثبت‌شده تاکنون', `${fmtNum(getLotProducedCartons(lot.id))} کارتن`],
                ['وزن خالص هر کارتن', `${fmtNum(lot.net_weight_per_carton)} kg`],
                ['تعداد بسته در کارتن', lot.packs_per_carton]
            ].filter(([, v]) => v !== null && v !== undefined && v !== '');

            inputs.forEach(i => {
                items.push([`محموله ${i.material_category} (${i.input_code})`, `${i.supplier_name} | تاریخ: ${i.input_date}`]);
            });

            showDetailModal(`شناسنامه دستور تولید (لات ${lot.lot_number})`, lot.status, items);
        }

        function openLogDetail(logId) {
            const log = db.logs.find(l => l.id === logId);
            if (!log) return;
            const lot = db.lots.find(l => l.id === log.lot_id);
            const items = [];
            Object.entries(log).forEach(([k, v]) => {
                if (['id', 'lot_id', 'is_void', 'consumptions'].includes(k)) return;
                if (v !== null && v !== undefined && v !== '' && v !== 0) {
                    items.push([FIELD_LABELS[k] || k, v]);
                }
            });
            (log.consumptions || []).forEach(c => {
                items.push([`مصرف ${c.material_category} (کد ${c.input_code})`, `${c.pack_count} ${c.pack_type} | ${fmtNum(c.weight_kg)} kg`]);
            });
            showDetailModal(
                `جزئیات گزارش اپراتور (لات ${lot ? lot.lot_number : '-'})`,
                log.is_void ? 'باطل شده' : 'ثبت‌شده',
                items
            );
        }

        function showDetailModal(title, status, items) {
            document.getElementById('detailModalTitle').textContent = title;
            document.getElementById('detailModalStatus').textContent = status;
            document.getElementById('detailModalGrid').innerHTML = items.map(([k, v]) => `
                <div class="bg-slate-50 border border-slate-200 rounded-xl p-3 flex justify-between items-center gap-3">
                    <span class="text-slate-500 text-xs font-bold">${escapeHTML(k)}</span>
                    <strong class="text-slate-900 text-left">${escapeHTML(v)}</strong>
                </div>
            `).join('');
            openModal('detailModal');
        }

        // ==========================================
        // 12. MULTI-SHEET EXCEL EXPORT (SheetJS + Fallback)
        // ==========================================
        function exportExcelReport() {
            const startRaw = document.getElementById('exportStartDate').value.trim();
            const endRaw = document.getElementById('exportEndDate').value.trim();

            if (Boolean(startRaw) !== Boolean(endRaw)) {
                showToast('لطفاً هر دو فیلد «از تاریخ» و «تا تاریخ» را با هم پر کنید یا هر دو را خالی بگذارید.', 'error');
                return;
            }

            let startNorm = null, endNorm = null;
            if (startRaw && endRaw) {
                startNorm = normalizeJalaliDate(startRaw);
                endNorm = normalizeJalaliDate(endRaw);
                if (!startNorm || !endNorm) {
                    showToast('فرمت تاریخ شمسی معتبر نیست (مثال صحیح: 1405/09/01).', 'error');
                    return;
                }
                if (endNorm < startNorm) {
                    showToast('تاریخ پایان نمی‌تواند قبل از تاریخ شروع باشد.', 'error');
                    return;
                }
            }

            const filteredLogs = db.logs.filter(l => {
                if (l.is_void) return false;
                if (startNorm && endNorm) return l.report_date >= startNorm && l.report_date <= endNorm;
                return true;
            });

            if (!filteredLogs.length) {
                showToast('در بازه زمانی انتخابی هیچ گزارش فعالی یافت نشد.', 'info');
                return;
            }

            const activeLotIds = new Set(filteredLogs.map(l => l.lot_id));
            const activeLots = db.lots.filter(l => activeLotIds.has(l.id));

            // Sheet 1: Traceability
            const sheetTrace = activeLots.map((lot, idx) => {
                const lLogs = filteredLogs.filter(l => l.lot_id === lot.id);
                const sum = k => lLogs.reduce((a, r) => a + sNum(r[k]), 0);
                const matSummary = cat => lLogs.flatMap(r => r.consumptions || [])
                    .filter(c => c.material_category === cat)
                    .map(c => `${c.pack_count} ${c.pack_type} - ${c.input_code} (${fmtNum(c.weight_kg)}kg)`)
                    .join(' | ');
                return {
                    'ردیف': idx + 1,
                    'نوع محصول': xlSafe(lot.product_name + (lot.product_description ? ' - ' + lot.product_description : '')),
                    'شماره لات': xlSafe(lot.lot_number),
                    'تعداد کارتن': sum('s_out_qty') + sum('pk_stand'),
                    'تولید ریزدانه (کارتن)': sum('small_seed_cartons'),
                    'وزن خالص کارتن': lot.net_weight_per_carton,
                    'ضایعات فلزیاب (سبد)': sum('metal_waste_baskets'),
                    'ضایعات ایکس‌ری (سبد)': sum('xray_waste_baskets'),
                    'ورودی مواد اولیه': xlSafe(matSummary('مواد اولیه')),
                    'ورودی کارتن': xlSafe(matSummary('کارتن')),
                    'ورودی سلفون': xlSafe(matSummary('سلفون')),
                    'ورودی روغن': xlSafe(matSummary('روغن'))
                };
            });

            // Sheet 2: Energy & Efficiency
            const sheetEff = filteredLogs.map(log => {
                const e = computeShiftEfficiency(log);
                return {
                    'تاریخ گزارش': log.report_date,
                    'شیفت': log.shift_name,
                    'اپراتور': xlSafe(log.operator_name),
                    'شماره لات': xlSafe(e.lot.lot_number || ''),
                    'محصول': xlSafe(e.lot.product_name || ''),
                    'پرسنل': e.pers,
                    'کارکرد (دقیقه)': e.rt,
                    'توقف (دقیقه)': e.dt,
                    'دسترس‌پذیری (%)': e.availability !== null ? Number(e.availability.toFixed(1)) : '',
                    'وزن تولیدی (kg)': Number(e.shiftWeight.toFixed(2)),
                    'نرخ تولید (kg/hr)': Number(e.kgPerHr.toFixed(2)),
                    'بهره‌وری (kg/p-hr)': Number(e.kgPerPHr.toFixed(2))
                };
            });

            // Sheet 3: Fact_Lots_Balance
            const sheetBal = activeLots.map(lot => {
                const b = computeLotBalance(lot);
                return {
                    'شماره لات': xlSafe(lot.lot_number),
                    'محصول': xlSafe(lot.product_name),
                    'وضعیت': lot.status,
                    'تعداد شیفت': b.shiftsCount,
                    'کارتن هدف': b.target,
                    'تولید کل (کارتن)': b.totalCartons,
                    'تحقق هدف (%)': b.targetAch !== null ? Number(b.targetAch.toFixed(1)) : '',
                    'ورودی کل (kg)': Number(b.totalInputKg.toFixed(2)),
                    'خروجی سالم (kg)': Number(b.outputKg.toFixed(2)),
                    'ضایعات کل (kg)': Number(b.wasteKg.toFixed(2)),
                    'تلورانس (kg)': Number(b.tolKg.toFixed(2)),
                    'راندمان Yield (%)': b.yieldPct !== null ? Number(b.yieldPct.toFixed(1)) : '',
                    'پرت پنهان (kg)': b.massBalanceDiff !== null ? Number(b.massBalanceDiff.toFixed(2)) : ''
                };
            });

            // Sheet 4: Fact_Materials
            const sheetMats = filteredLogs.flatMap(log => {
                const lot = db.lots.find(l => l.id === log.lot_id) || {};
                return (log.consumptions || []).map(c => ({
                    'تاریخ': log.report_date,
                    'شیفت': log.shift_name,
                    'شماره لات': xlSafe(lot.lot_number || ''),
                    'دسته متریال': c.material_category,
                    'کد محموله': xlSafe(c.input_code),
                    'تامین‌کننده': xlSafe(c.supplier_name),
                    'تعداد': c.pack_count,
                    'نوع بسته': c.pack_type,
                    'وزن مصرفی (kg)': c.weight_kg
                }));
            });

            // Sheet 5: Raw Logs
            const sheetRaw = filteredLogs.map(log => {
                const { consumptions, ...rest } = log;
                return rest;
            });

            const filename = startNorm ? `Report_${startNorm.replace(/\//g, '-')}_To_${endNorm.replace(/\//g, '-')}.xlsx` : 'Report_All_Active.xlsx';

            if (typeof XLSX !== 'undefined') {
                const wb = XLSX.utils.book_new();
                const addSheet = (data, name) => {
                    const ws = XLSX.utils.json_to_sheet(data.length ? data : [{ 'پیام': 'داده‌ای وجود ندارد' }]);
                    ws['!views'] = [{ RTL: true }];
                    XLSX.utils.book_append_sheet(wb, ws, name);
                };
                addSheet(sheetTrace, 'Traceability (ردیابی)');
                addSheet(sheetEff, 'Energy & Efficiency');
                addSheet(sheetBal, 'Fact_Lots_Balance');
                addSheet(sheetMats, 'Fact_Materials');
                addSheet(sheetRaw, 'Raw Logs');
                XLSX.writeFile(wb, filename);
                showToast(`فایل اکسل ۵ شیتی (${filename}) با موفقیت دانلود شد.`, 'success');
            } else {
                // Offline CSV Fallback
                const headers = Object.keys(sheetBal[0] || {});
                const csv = '\uFEFF' + [headers.join(','), ...sheetBal.map(r => headers.map(h => `"${String(r[h] ?? '').replace(/"/g, '""')}"`).join(','))].join('\n');
                const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = filename.replace('.xlsx', '.csv');
                a.click();
                URL.revokeObjectURL(url);
                showToast('کتابخانه اکسل آفلاین بود؛ فایل گزارش در قالب CSV سازگار با اکسل دانلود شد.', 'info');
            }
        }
    </script>
</body>
</html>
