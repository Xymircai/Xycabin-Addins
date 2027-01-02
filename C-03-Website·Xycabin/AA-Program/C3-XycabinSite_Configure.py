"""FinAxis 网站配置。改对应章节的文字或素材路径后，在 C-03 运行 python "AC-Original Code/src/site_core.py" 生成网页。
素材按 AB-Resource 下的 D1-Graphic（图片）、D3-Video（视频）、D4-Music（音乐）归档；按钮与页面实现方案沉淀在 D2-Solution。
视频由网站服务播放，图片、封面与背景音乐可随网页预览。
管理端明确保存的内容优先于配置默认值，投稿和账号由数据库维护。
保留变量名和字段名；列表可按需要增减。每个栏目的素材列表支持 file、caption、alt。视频可加 poster 封面路径。
"""

# ===== 全站共用 / 品牌、顶部导航与工作台 =====

# SITE 的 headline、intro 是首页首屏，footer 是页脚。

SITE = {
    "title": "FinAxis",
    "headline": ["让表格与文档", "协作更顺畅"],
    "intro": "从看清公式的每一条引用，到让文档跟随表格同步更新\n从批量处理到减负提效，自动化的漫途，刚启新章",
    "icp": "皖ICP备2026043498号",
    "footer": "愿您工作稳步向前，生活自在圆满",
}

# 页脚三组菜单，依次填写分组标题与（显示名称，站内路由）列表。
FOOTER_LINKS = [
    ("产品资源", [("WPS 插件", "#addins"), ("Skill 仓库", "#skills"),
                ("效率工具", "#tools"), ("启学指南", "#learning")]),
    ("探索与协作", [("网址导航", "#links"), ("欢迎上传", "#upload"), ("版本更新", "#welcome/updates")]),
    ("关于与支持", [("开发团队", "#team"), ("问题反馈", "#feedback"), ("立即下载", "#welcome/downloads")]),
]

THEME = {
    "accent": "#2f5bd3", "accent_dark": "#82a2ff", "default_mode": "dark",
    "action_fill": "#2f5bd3", "copy_fill": "#e8eeff",
    "version_fill": "#ffffff", "version_selected_fill": "#e8eeff", "version_text": "#2f5bd3",
}

ICONS = {
    "home": "AB-Resource/D1-Graphic/00-全站/导航图标/home.png",       # 首页.png
    "guide": "AB-Resource/D1-Graphic/00-全站/导航图标/guide.png",     # 使用指南.png
    "feedback": "AB-Resource/D1-Graphic/07-问题反馈/联系方式/feedback.png", # 问题反馈.png
    "addins": "AB-Resource/D1-Graphic/02-WPS插件/功能介绍/addins.png",   # 加载项.png
    "skills": "AB-Resource/D1-Graphic/03-Skill仓库/功能介绍/skills.png",   # Skill.png
    "tools": "AB-Resource/D1-Graphic/04-效率工具/功能介绍/tools.png",     # 效率工具.png
    "theme": "AB-Resource/D1-Graphic/00-全站/导航图标/theme.png",     # 夜间.png
    "music": "AB-Resource/D1-Graphic/00-全站/背景音乐/music.png",     # 音乐.png
    "admin": "AB-Resource/D1-Graphic/00-全站/账号与管理/admin.png",     # 管理页面.png
}

CATEGORIES = [
    {"id": "addins", "name": "WPS 加载项", "icon": "addins", "caption": "表格与文档的好搭档"},
    {"id": "skills", "name": "Skill 文件", "icon": "skills", "caption": "给 AI 的专业工作方法"},
    {"id": "tools", "name": "效率工具", "icon": "tools", "caption": "让重复操作少一点"},
]

WEB_DIRECTORY = [
    {"name": "知识导航", "links": [
        {"name": "企查查", "description": "查询企业、股东和风险信息", "url": "https://www.qcc.com/"},
        {"name": "天眼查", "description": "工商登记与企业信用信息查询", "url": "https://www.tianyancha.com/"},
        {"name": "中国会计准则", "description": "财政部企业会计准则专题", "url": "https://kjs.mof.gov.cn/zt/kjzzss/kuaijizhunzeshishi/"},
        {"name": "国际会计准则", "description": "IFRS 基金会与国际财务报告准则", "url": "https://www.ifrs.org/"},
    ]},
    {"name": "工具导航", "links": [
        {"name": "Rsm 下载平台", "description": "容诚资源下载平台", "url": "https://download.rsmchina.com.cn/#/login"},
        {"name": "Rsm 邮箱系统", "description": "容诚企业邮箱登录", "url": "https://mail.rccpa.com.cn/"},
        {"name": "Gmail", "description": "Google 邮箱", "url": "https://mail.google.com/"},
        {"name": "QQ 邮箱", "description": "QQ 邮箱登录", "url": "https://mail.qq.com/"},
    ]},
    {"name": "Agent 应用", "links": [
        {"name": "GitHub", "description": "代码托管与协作", "url": "https://github.com/"},
        {"name": "Trae", "description": "AI 编程环境", "url": "https://www.trae.ai/"},
        {"name": "CodeBuddy", "description": "AI 开发助手", "url": "https://www.codebuddy.cn/home/"},
        {"name": "Codex", "description": "从 ChatGPT 进入 Codex", "url": "https://chatgpt.com/"},
        {"name": "Antigravity", "description": "Google 的 Agent 开发平台", "url": "https://antigravity.google/"},
        {"name": "Claude", "description": "Anthropic AI 对话与编程助手", "url": "https://claude.ai/"},
        {"name": "Qoder", "description": "Agentic AI 编程平台", "url": "https://qoder.com/"},
    ]},
    {"name": "团队空间", "links": [
        {"name": "郭阳审计小队", "description": "WorkBuddy 团队空间", "url": "https://www.workbuddy.cn/space/s/8kguVCfD0qwjeDNgGBub8K"},
        {"name": "Xy的小白审计", "description": "WorkBuddy 团队空间", "url": "https://www.workbuddy.cn/space/s/PPswjFgrd0khcxEVnp3Fx5"},
    ]},
]

TEXT_NAV = {
    "nav_welcome": "Hub",
    "nav_addins": "WPS插件",
    "nav_skills": "Skill仓库",
    "nav_tools": "效率工具",
    "nav_learning": "启学指南",
    "nav_links": "网址导航",
    "nav_upload": "欢迎上传",
    "nav_team": "开发团队",
    "nav_guide": "使用指南",
    "nav_feedback": "问题反馈",
    "theme": "切换暗色",
    "theme_light": "切换浅色",
}

TEXT_COMMON_UI = {
    "skip_content": "跳到正文",
    "main_navigation": "主导航",
    "admin_page": "管理页面",
    "search_all": "搜索全部资源与指南",
    "search_trigger": "搜索资源与指南",
    "search_placeholder": "搜索资源、功能或操作步骤…",
    "search_close": "关闭搜索",
    "search_keys_select": "↑ ↓ 选择",
    "search_keys_open": "Enter 打开",
    "search_keys_close": "Esc 关闭",
    "palette": "网页配色",
    "palette_blue": "蓝白",
    "palette_warm": "暖灰",
    "palette_green": "青绿",
    "palette_purple": "雾紫",
    "palette_mono": "黑白",
    "palette_lagoon": "海盐",
    "palette_honey": "琥珀",
    "palette_rose": "玫瑰",
    "account_area": "账号入口",
    "sidebar_heading": "导航窗格",
    "sidebar_open": "打开导航窗格",
    "sidebar_close": "关闭导航窗格",
    "sidebar_collapse": "收起导航窗格",
    "sidebar_resize": "调整导航窗格宽度",
    "sidebar_resize_hint": "拖动或使用方向键调整宽度，双击重置",
    "sidebar_tagline": "让日常工作，顺一点。",
    "sidebar_explore": "导航窗格",
    "sidebar_tree": "分类与功能目录",
    "sidebar_status": "持续更新 · 本地说明可离线阅读",
    "sidebar_brand_suffix": " 工作台",
    "sidebar_expand": "展开导航窗格",
    "previous_page": "上一页",
    "next_page": "下一页"
}

# 账号和管理页

TEXT_AUTH = {
    "auth_register": "注册", "auth_login": "登录",
    "auth_register_title": "注册账号", "auth_login_title": "登录 FinAxis",
    "auth_register_intro": "欢迎来到 FinAxis。", "auth_login_intro": "欢迎回来。",
    "auth_preview": "FinAxis 账号", "auth_disclaimer": "请验证邮箱并提交注册，审核通过后会收到通知邮件。",
    "auth_username": "用户名", "auth_password": "密码", "auth_confirm": "确认密码",
    "auth_email": "邮箱", "auth_email_code": "邮箱验证码", "auth_captcha": "图形验证码",
    "auth_username_placeholder": "请输入用户名", "auth_password_placeholder": "请输入密码",
    "auth_new_password_placeholder": "设置 8–64 位密码", "auth_confirm_placeholder": "请再次输入密码",
    "auth_email_placeholder": "请输入邮箱地址", "auth_email_code_placeholder": "6 位数字验证码",
    "auth_captcha_placeholder": "输入右侧字符", "auth_username_hint": "1–15 个字符，支持中文、符号和表情。",
    "auth_send_code": "获取验证码", "auth_send_again": "秒后重试",
    "auth_refresh_captcha": "换一张", "auth_captcha_alt": "图形验证码，点击更换",
    "auth_show_password": "显示", "auth_hide_password": "隐藏",
    "auth_submit_register": "提交注册", "auth_forgot": "忘记密码？",
    "auth_reset_title": "重置密码",
    "auth_reset_intro": "填写账号已验证的邮箱，获取验证码后设置新密码。",
    "auth_reset_password": "新密码", "auth_reset_confirm": "确认新密码",
    "auth_reset_submit": "保存新密码", "auth_reset_back": "返回登录",
    "auth_reset_hint": "请先填写图形验证码。邮件验证码 10 分钟内有效，连续输错 5 次需重新获取。",
    "auth_reset_disclaimer": "密码重置成功后，原来的登录会话将失效。",
    "auth_have_account": "已有账号？", "auth_no_account": "还没有账号？",
    "auth_go_login": "去登录", "auth_go_register": "立即注册",
    "auth_username_invalid": "请输入 1–15 个字符，支持中文、符号和表情，不含控制字符。",
    "auth_username_required": "请输入用户名。", "auth_password_required": "请输入密码。",
    "auth_password_invalid": "密码需要 8–64 个字符，且不能全部为空格。",
    "auth_confirm_invalid": "两次输入的密码不一致。", "auth_email_invalid": "请输入有效的邮箱地址。",
    "auth_email_code_invalid": "请输入 6 位数字邮箱验证码。",
    "auth_captcha_invalid": "图形验证码不正确，请重试或换一张。",
    "auth_offline_hint": "账号服务未连接，请通过网站地址注册、登录或找回密码。",
    "auth_registration_closed": "注册暂未开放。",
    "auth_busy": "正在处理…",
}

TEXT_MANAGEMENT = {
    "submission_formats_title": "投稿文件格式",
    "submission_formats_hint": "在指定格式中填写文件后缀，可用逗号、空格或换行分隔，例如 md、exe、tar.gz。",
    "submission_formats_any": "允许任意文件类型",
    "submission_formats_extensions": "允许的后缀",
    "submission_formats_save": "保存投稿格式",
    "submission_formats_saved": "投稿格式已保存。",
    "admin_users": "用户信息管理",
    "admin_content": "导航管理",
    "admin_resources": "资源与管理",
    "admin_visits": "访问明细",
    "admin_recycle": "回收站",
    "admin_welcome": "主页设置",
    "admin_uploads": "投稿审核",
    "admin_settings": "系统设置",
    "admin_intro": "管理网站账号、公开资源和运行设置。",
    "admin_mail_help": "邮箱授权码设置教程",
    "admin_mail_help_close": "关闭设置教程",
    "admin_mail_help_done": "我知道了",
    "admin_edit_close": "关闭编辑",
    "admin_review_title": "用户投稿",
    "admin_review_filter": "审核状态",
    "admin_approve": "通过并发布",
    "admin_reject": "拒绝",
    "admin_review_file": "下载送审文件 ↓",
}

TEXT_OPERATIONS = {
    "admin_operations_title": "域名与服务器",
    "admin_operations_expand": "展开运维工具",
    "admin_operations_collapse": "收起运维工具",
    "admin_renewal_title": "续费管理",
    "admin_renewal_short": "续费",
    "admin_quota_title": "额度管理",
    "admin_quota_short": "额度",
    "admin_operations_sample": "示例数据",
    "admin_domain_renewal": "域名续费",
    "admin_server_renewal": "服务器续费",
    "admin_operations_expires": "到期时间",
    "admin_quota_traffic": "本周期流量",
    "admin_quota_disk": "硬盘",
    "admin_quota_memory": "内存",
    "admin_quota_disk_detail": "硬盘用量明细",
    "admin_quota_memory_detail": "内存用量明细",
    "admin_quota_learning_files": "启学指南资料",
    "admin_quota_media_files": "音乐与媒体文件",
    "admin_quota_db_logs": "数据库与日志",
    "admin_quota_backups": "备份文件",
    "admin_quota_other_files": "系统及其他文件",
    "admin_quota_web_process": "网站进程",
    "admin_quota_other_processes": "系统及其他进程",
    "admin_quota_file_cache": "文件缓存",
    "admin_quota_available": "可用",
    "admin_ops_loaded_at": "本机更新",
    "admin_ops_cloud_pending": "待配置腾讯云接口",
    "admin_ops_cloud_loading": "正在读取腾讯云数据",
    "admin_ops_cloud_no_package": "当前没有可用流量包",
    "admin_ops_cloud_remaining": "剩余",
    "admin_ops_cloud_period_end": "本期截止",
    "admin_ops_cloud_checked": "腾讯云查询时间",
    "admin_ops_cloud_cached": "上次成功查询",
    "admin_ops_unavailable": "暂时无法读取",
    "admin_ops_cleanup": "清理空间",
    "admin_ops_cleanup_scope": "可选择到期回收站项目、安装包临时文件或网站缓存。",
    "admin_ops_cleanup_empty": "当前没有可清理的项目。",
    "admin_ops_cleanup_select": "全选",
    "admin_ops_cleanup_apply": "清理所选",
    "admin_ops_cleanup_running": "正在清理…",
    "admin_ops_cleanup_selected": "已选 {count} 项",
    "admin_ops_cleanup_result": "已清理 {removed} 项，文件大小 {size}。",
    "admin_ops_cleanup_memory_result": "已清理 {count} 项网站内存缓存。",
    "admin_ops_cleanup_skipped": "有 {count} 项未完成清理，可刷新列表重试。",
    "admin_ops_cleanup_recycle": "到期回收站",
    "admin_ops_cleanup_temporary": "安装包临时文件",
    "admin_ops_cleanup_disk_cache": "网站磁盘缓存",
    "admin_ops_cleanup_memory_cache": "网站内存缓存",
    "admin_ops_renew_confirm": "确认打开这个续费页面？",
    "admin_ops_inventory_loading": "正在统计分区用量…",
    "admin_ops_inventory_partial": "未归类空间包含无权读取或尚未扫完的文件，以及文件系统开销。",
    "admin_ops_inventory_stamp": "分区统计",
    "admin_ops_disk_skills": "Skill 仓库",
    "admin_ops_disk_tools": "效率工具",
    "admin_ops_disk_wps": "WPS 加载项",
    "admin_ops_disk_uploads": "其他投稿和资源",
    "admin_ops_disk_website": "网站程序及其他数据",
    "admin_ops_disk_other": "其他文件",
    "admin_ops_disk_unattributed": "未归类占用",
    "admin_ops_disk_reserved": "文件系统保留",
    "admin_ops_disk_total": "分区总容量",
    "admin_ops_capacity_used": "已用",
    "admin_ops_memory_cache": "缓存与缓冲",
    "admin_ops_disk_folders": "查看其他文件目录",
    "admin_ops_memory_program": "程序与共享内存",
    "admin_ops_memory_kernel": "内核",
    "admin_ops_memory_other": "其他占用",
    "admin_ops_memory_combined": "系统与程序占用",
    "admin_ops_memory_free": "空闲",
    "admin_ops_memory_total": "内存总容量",
    "admin_ops_memory_available": "系统估计可用 · 含可回收内存",
    "admin_ops_music_files": "上传的音乐",
    "admin_ops_database": "数据库文件",
    "admin_ops_disk_note": "统计网站数据所在的整个分区。",
    "admin_ops_memory_note": "圆环按整机总量减系统可用量估算。下方明细包含文件缓存，系统会按需回收。本站进程常驻内存已包含在整机统计中。",
}

# 音乐与页脚

TEXT_AUDIO = {
    "audio_title": "音乐盒",
    "audio_controls_hint": "打开可切歌、暂停或静音",
    "audio_close": "关闭音乐盒",
    "audio_scenes": "播放列表",
    "audio_empty": "播放列表暂无曲目",
    "audio_controls": "播放控制",
    "audio_previous": "上一首",
    "audio_next": "下一首",
    "audio_effects": "按钮音效",
    "audio_background": "背景音量",
    "audio_volume": "音效音量",
    "music_play": "播放",
    "music_pause": "暂停",
    "audio_mute": "全部静音",
    "audio_unmute": "取消静音",
    "audio_muted": "已静音",
    "audio_paused": "背景音已暂停",
    "audio_playing": "正在播放",
    "audio_starting": "正在准备声音…",
    "audio_failure": "声音暂不可用，请再次点击播放或检查浏览器设置。",
    "sound_unavailable": "音效暂不可用",
    "audio_track_add": "新增曲目",
    "audio_track_edit": "编辑曲目",
    "audio_track_name": "曲目名称",
    "audio_track_description": "曲目简介",
    "audio_track_position": "播放顺序",
    "audio_track_position_hint": "数字越小，曲目越靠前。",
    "audio_track_enable": "在播放列表中启用",
    "audio_track_replace": "替换音频",
    "audio_track_upload": "上传音频",
    "audio_track_upload_hint": "支持 MP3，单份最多 20 MB。",
    "audio_track_replace_hint": "留空保留当前音频。支持 MP3，单份最多 20 MB。",
    "audio_track_saved": "曲目已保存",
    "audio_track_delete_confirm": "删除曲目「{name}」？",
    "audio_track_builtin": "内置曲目",
    "audio_track_order": "顺序 {position}",
    "audio_track_enabled": "已启用",
    "audio_track_disabled": "已停用",
    "audio_track_edit_action": "编辑",
    "audio_track_delete_action": "删除",
}

SOUND = {"enabled": True, "waveform": "sine", "frequency_hz": 640, "duration_ms": 70, "gain": 0.40, "max_gain": 1.0}

BACKGROUND = {
    "default_scene": "take_me_away_in_september", "volume": 0.20, "max_gain": 0.90, "autoplay": True,
    "play_on_first_interaction": True,  # 自动播放被浏览器阻止后，首次普通功能点击补播一次。
    # 在线音乐盒完整歌单（5 首）已归档于 AB-Resource/D4-Music/背景音乐/；
    # 离线单文件默认内嵌算法音景与首播曲目，避免离线 HTML 体积过大。
    "scenes": [
        {"id": "afternoon", "name": "午后暖阳", "description": "柔和琴音 · 慢慢放松"},
        {"id": "take_me_away_in_september", "name": "Take me away in September", "description": "网站音乐盒默认首播曲目", "audio_file": "AB-Resource/D4-Music/背景音乐/Take me away in September.mp3"},
    ],
}

TEXT_FOOTER = {
    "back_top": "返回顶部",
    "copy_fallback": "请选中文本，按 Ctrl+C 复制",
    "copy_value_label": "待复制内容",
    "copy_success": "版本信息已复制",
    "close": "关闭",
}

TEXT_PLAYER = {
    "media_title": "栏目素材",
    "media_offline": "在网站服务中打开页面即可播放视频。"
}

# ===== 01 A-Cabin / 首屏、联动演示、资源下载与分类入口 =====

TEXT_HERO = {
    "route_loading": "正在打开页面…",
    "hero_primary": "了解功能",
    "hero_immediate": "立即下载",
}

TEXT_HOME_UI = {
    "demo_title": "表格与文档联动演示",
    "demo_sheet": "利润简表.xlsx",
    "demo_doc": "年度报告.docx",
    "demo_item": "项目",
    "demo_this_year": "本年",
    "demo_last_year": "上年",
    "demo_sales": "营业收入",
    "demo_cost": "营业成本",
    "demo_profit": "毛利",
    "demo_adjust": "拖动调整营业收入",
    "demo_input": "本年营业收入（万元）",
    "demo_doc_heading": "经营情况",
    "demo_report_sales": "本年公司实现营业收入 ",
    "demo_report_profit": " 万元，毛利 ",
    "demo_report_growth": " 万元，较上年",
    "demo_growth": "增长",
    "demo_decline": "下降",
    "demo_synced": "3 处数据链接到利润简表，已同步",
    "demo_paused": "链接已暂停 · 文档保留上次同步结果",
    "demo_trace": "追踪引用",
    "demo_link": "链接到文档",
    "demo_interactive": "可交互演示",
    "demo_reset": "重置演示",
    "home_downloads": "资源下载",
    "hero_current_version": " 当前版本",
    "hero_guide_count": "篇操作指南",
    "home_no_downloads": "暂无可下载资源。",
    "home_download_button": "下载 ↓",
    "visits_title": "网站访问人数",
    "visits_peak": "峰值",
    "visits_public_note": "统计登录后访问网站的浏览器数量，同一浏览器在所选区间内计一次。时区为 UTC+8。",
    "visits_day": "今日",
    "visits_week": "本周",
    "visits_month": "本月",
    "visits_year": "本年",
    "visits_custom": "自选日期",
    "visits_all": "全部日期",
    "visits_start": "开始日期",
    "visits_end": "结束日期",
    "visits_period": "统计周期",
    "visits_apply": "查看",
    "visits_account": "账号",
    "visits_account_hint": "输入全部或部分账号",
    "visits_search": "搜索",
    "visits_hour": "按小时",
    "visits_date": "按日",
    "visits_week_unit": "按周",
    "visits_month_unit": "按月",
    "visits_select_point": "悬停或轻点查看人数，也可用左右方向键切换",
    "visits_unique": "位访客",
    "visits_loading": "正在读取访问统计…",
    "visits_empty": "这个时间段暂无访问记录。",
}

# 示例：{"file": "AB-Resource/D3-Video/01-A-Cabin/联动演示/演示.mp4", "caption": "操作演示"}

HOME_MEDIA = []

# ===== 02 WPS插件 / 插件介绍、下载与版本历程、功能指南及演示 =====

# 功能教程按资源 id 和功能 id 放进 AB-Resource/D1-Graphic（图片）或 D3-Video（视频）对应栏目的「功能介绍」目录。
# 例如 D3-Video/02-WPS插件/功能介绍/word/02/ 存放「链接 Excel 数据」的 MP4、WebM，D1-Graphic 同路径存放 GIF、PNG、WebP。
# id 保留 word / excel；名称、介绍、功能和指南可编辑。版本源自各加载项配置器，版本历程须与项目档案一致。

TEXT_PROJECTS = {
    "products_title": "两种场景，一套协作思路",
    "products_intro": "分别服务 WPS 文字与表格，用熟悉的功能区入口连接日常工作。",
    "learn_product": "阅读使用指南",
}

TEXT_VERSIONS = {
    "download_login_required": "请先登录后下载。",
    "versions_title": "版本历程",
    "versions_intro": "查看此插件的历史版本和主要变化。",
    "copy_versions": "版本拷贝",
    "version_current": "当前版本",
    "version_history": "历史版本",
    "version_iterations": " 次迭代",
    "download": "点我下载",
    "download_methods": "选择下载方式",
    "download_default": "默认下载",
    "download_baidu": "百度网盘",
    "download_quark": "夸克网盘",
    "download_missing": "未配置",
    "download_unavailable_short": "此页面不可用",
    "download_unconfigured": "下载暂未上线，敬请期待",
    "download_unavailable": "此页面未携带安装包，可选择已配置的网盘下载。",
    "download_requested": "已请求下载，请查看浏览器下载列表。",
    "download_failure": "安装包提取失败，请使用网盘下载或重新获取网页。",
}

TEXT_DOWNLOAD_OPTIONS = {
    "download_options_title": "选择下载方式",
    "download_direct": "直接下载",
    "download_direct_description": "下载此资源的文件或安装包。",
    "download_baidu_choice": "百度网盘下载",
    "download_baidu_description": "打开资源的百度网盘分享页。",
}

DOWNLOADS = {"word": {"baidu": "https://pan.baidu.com/s/1dGAsZVuu0MUolqocmkDmLA?pwd=yqqx", "quark": ""},
             "excel": {"baidu": "https://pan.baidu.com/s/1dGAsZVuu0MUolqocmkDmLA?pwd=yqqx", "quark": ""}}

PRODUCTS = [{'id': 'word',
             'feature_guides': [1, 2, 2, 3, 5, 6, 7],
  'name': 'WordUpdater',
  'host': 'WPS 文字',
  'version': '1.0.9',
  'tagline': '表格在更新，文档也跟上。',
  'purpose': '将 WPS 表格区域逐格链接到文字表格，批量更新数据、套用表格模板、转换选区数字，并在交付前清理文档。',
  'features': ['逐格链接 Excel', '批量更新链接', '链接总览与定位', '正文顶层表格选择', '表格格式', '数字格式', '一键工具'],
  'guides': [{'id': '01', 'title': '安装与启用',
              'summary': '安装运行库，完成授权后启用加载项。',
              'steps': ['安装 Microsoft VSTO 运行库。',
                        '保存文件并完全退出 WPS，包括后台进程。',
                        '运行 WordUpdater_Setup.exe，选择位置，在官方安装窗口完成授权。',
                        '等待安装器显示成功，再打开 WPS，确认 WordUpdater 选项卡。'],
              'note': '取消授权或安装失败时尚未完成安装；先查看安装日志再重试。'},
             {'id': '02', 'title': '链接 Excel 数据',
              'summary': '源与目标格数相等，逐格建立链接。',
              'steps': ['在 WPS 表格复制源区域，例如 A1:B2，共4格。', '在 WPS 文字中拖选同样格数的规则矩形，例如2×2。', '点击链接 → 链接Excel；全部建立并刷新成功时默认在状态栏提示、不弹窗，失败或部分刷新失败仍弹窗提醒。'],
              'note': '目标内容会被覆盖，单次最多500格；所选区域须为独立单元格组成且列边界对齐的规则矩形，不跨表、不含合并或嵌套。选区外的合并、拆分或嵌套不阻止链接。如需链接成功也弹窗，可在 Agent-Evo → 自定配置 → 交互弹窗的「成功弹窗」列开启。Ctrl多选如A1:C1与A3:C3（或A4:C4）可对应2×3共6格；复制后保持源工作簿打开、选区不变并核对对应关系，程序按来源路径读取实际工作簿。必要时逐块复制，执行前保存文档。'},
             {'id': '03', 'title': '更新与查看链接',
              'summary': '同步源数据，并检查整篇文档的来源。',
              'steps': ['源数据变化后，在文字中选中需要更新的范围，点击更新链接。',
                        '查看成功、失败和变化明细；关闭提示后，变化处标黄约2.5秒。',
                        '点击查看链接，检查全文来源，可更新全部、跳转或打开源文件。'],
              'note': '中断所有链接需两次确认，之后变为静态内容，恢复须重新建立。文档改动后先刷新列表；源文件须仍可访问。'},
             {'id': '04', 'title': '全选正文表格',
              'summary': '一次选择正文顶层表格，统一调整格式。',
              'steps': ['打开目标文档，点击操作 → 全选表格。', '根据选区使用字体或表格工具调整格式。'],
              'note': '仅选择，不修改内容；不含页眉页脚、文本框及嵌套表格。表单填写保护时须先停止保护。'},
             {'id': '05', 'title': 'Agent-Evo、自定配置与实验计划',
              'summary': '调整菜单顺序、名称、控件格式及窗口尺寸，并记录需求。',
              'steps': ['点击扩展 → Agent扩展显示Agent-Evo。',
                        '开发全文每次验证口令后选择应用，文档配图可离线查看；用户全文无需口令。',
                        '在自定配置中调整顺序、名称、格式，或在交互弹窗中设置窗口尺寸与一键直达操作的「成功弹窗」开关；名称和排序保存后立即生效，格式、尺寸与成功弹窗开关下次生效，无须重启WPS。',
                        '点击实验计划右侧的问题反馈打开 QQ 邮箱。主选项卡的扩展分组还可打开作者网站。'],
              'note': '格式编辑先选窗口与控件，点击“调整控件缩放”拖动蓝色手柄改宽高，可恢复默认尺寸；下拉框和数字框仅调宽度，整体窗口尺寸用“交互弹窗”。粗体、斜体与颜色同排，左栏可加宽及滚动；排序与名称窗口用蓝色+/−展开菜单，图文紧凑对齐；六点只提示排序子项可拖拽。预览不执行业务；两产品独立保存设置和需求。可恢复默认，取消格式编辑不保存。宿主退出时保留未保存需求草稿，下次打开可选择恢复。'},
             {'id': '06', 'title': '表格格式',
              'summary': '在预览中设计方案，再套用到当前表或选中的多张表。',
              'steps': ['打开操作 → 表格格式下拉菜单，点击管理与配置表格模板。', '从当前表格吸取样式或复制预设，编辑边距、边框、字体、对齐和特殊行。', '仅保存方案会设置默认项，保存并应用还会处理目标表格。'],
              'note': '点主按钮套用默认方案，点下拉中的方案会立即切换并应用。没有选中表格时需确认全文应用。'},
             {'id': '07', 'title': '数字格式',
              'summary': '只修改选中的完整数字，保留周围文字。',
              'steps': ['选中正文或表格中的金额。', '选择操作 → 数字格式：添千分位统一格式化为千分位并保留两位小数（如 12345.1 → 12,345.10），添加万字仅在末尾加「万」（不除以 10000）。'],
              'note': '添百分号与添加万字均只追加符号，保留原数值和小数位；除以 1 万会除以 10,000 并保留两位小数。将 0.1523 转成 15.23% 时，先乘以100，再添百分号。'},
             {'id': '08', 'title': '一键工具',
              'summary': '交付前定稿，或单独清理空白。',
              'steps': ['先保存文件，选择链接 → 一键工具。', '清洁定稿前核对全文处理统计和备份选项。去除空白有选区时仅处理选区，没有选区时处理全文。'],
              'note': '定稿会断开外部数据链接、固化表格公式、接受修订、删除批注并统一黑字和无底纹。请保留备份。'}],
  'versions': [{'version': '1.0.9',
                 'summary': '1. 使用官网账号登录，两款加载项在同一 Windows 用户下共享登录状态。 2. 优化功能的载入效率与使用体验、UI界面美化与引导升级 3. 本版本为后续大更新的前置测试版本，后续更新即将支持覆盖安装，无需前往官网下载后再安装'},
                {'version': '1.0.8',
                 'summary': '1. 使用官网账号登录，两款加载项在同一 Windows 用户下共享登录状态。 2. 优化载入效率与使用体验 3. 后续大更新的前置测试版本，后续更新将支持直接覆盖安装，无需前往官网下载再安装'},
                {'version': '1.0.7',
                 'summary': '1. 数字格式「添加万字」仅在数字末尾加「万」不再除以 10000，「添千分位」统一格式化为千分位并保留两位小数；2. 「链接Excel」全部建立并刷新成功时默认不弹窗改写状态栏，失败或部分刷新失败仍弹窗；3. 「交互弹窗」新增「成功弹窗」开关列，统一管理 Word 10 项一键直达操作的成功弹窗。'},
                {'version': '1.0.6',
                 'summary': '1. 新增表格格式，支持模板预览、吸取样式、导入导出及批量应用。2. 新增选区数字格式和一键工具，可清洁定稿或去除空白。3. 扩展分组加入关于作者，问题反馈移至 Agent-Evo。'},
                {'version': '1.0.5',
                 'summary': '1. 修复「检查更新」当前版本和最新版本发布日期显示「未提供」的问题，支持按版本显示网站上传时间并精确到秒；2. 保留旧版本日期回退。'},
                {'version': '1.0.4',
                 'summary': '1. 取消功能区按钮的悬停说明浮窗，悬停时不再弹出提示；2. 「问题反馈」悬停仅显示加粗标题「开发者邮箱：2783935558@qq.com；若有建议，欢迎来信」。'},
                {'version': '1.0.3',
                 'summary': '1. PDF 工具「添加水印」新增水印设置与实时预览，可调字号、颜色、旋转、不透明度、对齐偏移和应用页范围；2. PDF 输出设置改为圆角卡片，移除「保留来源子目录结构」选项并固定保留。'},
                {'version': '1.0.2',
                'summary': '1. PDF 后台转换器改以无窗口模式编译，遇 WPS 子进程策略拦截时直接静默切换隔离域，消除转换时弹出黑框终端；2. 「打开输出目录」改用系统外壳 RPC/COM 打开资源管理器，修复 WPS 内点击报拒绝访问。'},
               {'version': '1.0.1',
                'summary': '1. 扩展组新增「检查更新」按钮，默认开启启动自动检查，发现新版时通过右下角通知与图标红点提醒并支持跳过版本；2. PDF 工具升级雾蓝极简玻璃页签与滑动开关，精简工具栏与说明小字，支持输出目录浏览及三层转换回落；3. 统一采用三段版本号。'},
               {'version': '1.0.0',
                'summary': '1. 查看链接先显示窗口，再读取文档，扫描、更新和中断链接时显示进度；2. 改用平面图标，三个链接命令并排显示为大图标，精简底部操作栏，统一数值调节按钮、PDF 工具和 Agent-Evo 的样式。蓝白安装器将署名放在顶部，版本与操作按钮同排。'},
               {'version': '0.9.9',
                'summary': '1. Agent-Evo 支持排序、改名、控件缩放与需求记录，内嵌 B2 与 A-UserGuide 全文及离线配图；2. 查看链接去除工具窗样式，网格表头单行居中加粗；3. 链接 Excel 仅校验规则矩形、支持 Ctrl 多选与隐藏表定位；4. 目录重构为 AA-Program/AB-Graphic，同步离线站点与版本。'},
               {'version': '0.9.8',
                'summary': '1. 完善链接建立、更新和查看；2. Agent-Evo提供离线开发/用户预览、全文应用选择和树形尺寸设置；3. XyCabin统一指南、离线下载、音乐和独立音量；4. 规范交付、文档与清理流程。'},
               {'version': '0.9.7',
                'summary': '1. 按操作流程整理链接菜单，区分操作与反馈入口；2. 新增Agent-Evo选项卡；3. 支持离线阅读开发、使用文档及访问网站。'},
               {'version': '0.9.6',
                'summary': '1. 完善Excel链接、数据更新与查看功能；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。'},
               {'version': '0.9.5',
                'summary': '1. 首次提供WPS文字加载项，支持链接Excel数据；2. 采用VSTO构建，提供单文件安装包。'}]},
 {'id': 'excel',
             'feature_guides': [1, 2, 3, 4, 5, 11, 8, 9],
  'name': 'Excel-Iterate',
  'host': 'WPS 表格',
  'version': '1.2.3',
  'tagline': '每一条引用，都看得清。',
  'purpose': '追踪公式引用与从属关系、提供公式处理、筛选、外部链接维护、簿表工具、文件整理与重命名、文件清单与百度/阿里云OCR，以及按表头匹配合并工作簿数据、生成合并抵消分录。',
  'features': ['引用与从属追踪', '公式封装及数值计算', '筛选增强', '链接助手与簿表工具', '文件整理与重命名', '文件清单与百度/阿里云OCR', '按表头匹配合并', '合并抵消'],
  'guides': [{'id': '01', 'title': '安装与启用',
              'summary': '安装运行库，完成授权后启用加载项。',
              'steps': ['安装 Microsoft VSTO 运行库。',
                        '保存文件并完全退出 WPS，包括后台进程。',
                        '运行 Excel_Iterate_Setup.exe，选择位置，在官方安装窗口完成授权。',
                        '等待安装器显示成功，再打开 WPS，确认 Excel-Iterate 选项卡。'],
              'note': '取消授权或安装失败时尚未完成安装；先查看安装日志再重试。'},
             {'id': '02', 'title': '追踪引用与从属',
              'summary': '查看公式引用谁，以及谁引用当前单元格。',
              'steps': ['选中含公式的单元格，点击追踪引用，查看引用清单。', '双击条目跳转，目标短暂标黄；首行所选单元格可返回起点。', '点击追踪从属，扫描已打开工作簿中的引用者；较慢时可取消。'],
              'note': '右键可复制路径、公式和行内容；跨簿目标未打开时会自动打开，文件须仍在原位置。'},
             {'id': '03', 'title': '公式封装与数值计算',
              'summary': '使用默认参数，或预览本次自定义参数。',
              'steps': ['选中已有公式，打开一键公式 → 进行公式封装，选择 IFERROR、ROUND 或 ABS。',
                        '选择默认项，或自定义后检查预览并应用；参数窗打开期间可继续操作表格，仍只处理开窗时的原选区。',
                        '处理数值时使用数值计算，例如20乘100得到 =20*100。'],
              'note': 'IFERROR默认返回空，ROUND默认两位；封装只处理已有公式。取消参数窗不修改，失败尝试还原；按提示保留恢复记录，勿只依赖Ctrl+Z。'},
             {'id': '04', 'title': '按列筛选与快捷高筛',
              'summary': '选择显示列，或用选区作为筛选条件。',
              'steps': ['选中表格内任意单元格，打开筛选增强 → 按列筛选。', '核对范围，搜索并勾选显示列，再应用；至少保留一列。', '快捷高筛在同一带表头原表中选条件格，结果输出到新表。'],
              'note': '按列筛选改变整列显示，取消不修改。高筛同行条件为且，不同行为或，支持Ctrl多选，不修改原表；结果按全部写入数据适配列宽，表头居中加粗。'},
             {
                'id': '05',
                'title': '维护外部链接',
                'summary': '填写新路径或断链指令，执行后核对保存结果。',
                'steps': ['链接助手中选择当前工作簿、自选文件或文件夹本层，点击扫描。', '在外部链接表第三列填写新 xlsx 完整路径，或填写“断开链接”后执行替换。空白行跳过，目标文件暂缺时仍保存新路径和公式。文件就位后可在 WPS 中更新值。', '查看逐条结果和失败原因，可复制日志。', '处理成功自动保存，可扫描下一批。失败时自动尝试回退，待核对的改动及副本位置见日志。'],
                'note': '断链将对应来源的公式转为当前值，并清理该来源未使用的名称。名称仍被使用、混合来源或无法安全分析时停止。扫描和处理会先保存相关工作簿。清单状态回写后按内容适配列宽并保存。关闭窗口可用右上角 × 或 Esc。'
              },
             {'id': '06', 'title': '文件整理',
              'summary': '归集文件，按需处理同名、分类或类型。',
              'steps': ['文件操作 → 文件整理，选择文件夹及选项。', '核对数量和列出的原目录，确认执行；逐文件结果见日志。', '取消操作还原文件；确认操作保留结果并回收列出的原目录和本批记录。'],
              'note': '三选项默认关闭；同名默认编号保留。替换保留最新，其余暂存备份。确认会回收原目录及剩余、后来新增内容；未完成还原不能确认，关闭重开可继续。'},
             {'id': '07', 'title': '文件命名',
              'summary': '通过清单第三列批量填写新名。',
              'steps': ['文件操作 → 文件命名，选择文件夹，生成第一层文件清单。', '只填第三列，可填主体或完整文件名；空白跳过。', '执行替换并核对处理状态，再取消还原或确认清理本批记录。'],
              'note': '清单可排序，勿改其他列、表头或增删行；清单按表头及全部数据适配列宽，表头居中加粗。改后缀不转换内容；重复目标、文件变化或占用会暂停整批，未还原项按提示保留恢复资料。'},
             {'id': '08', 'title': '生成工作表目录',
              'summary': '查看全部原工作表，并点击跳转。',
              'steps': ['打开工作簿，点击操作 → 簿表工具 → 生成目录。', '在新目录中找到工作表，点击跳转至本表。'],
              'note': '重名自动编号，目录文字加粗居中，按表头及全部数据最适应列宽。隐藏表先显示再跳转，需要加载项启用且结构未保护。'},
             {'id': '09', 'title': '表头匹配合并',
              'summary': '按同名表头匹配列，逐列追加来源数据，并保留本次还原能力。',
              'steps': ['点击数据 → 审计工具箱 → 表头匹配合并，选择目标工作簿和工作表，设置目标表头行。',
                        '添加来源并设置表头行，点击“读取表头并预检”，核对缺失列及列映射。',
                        '点击“执行合并”，核对逐列追加结果；需要还原时点击“取消操作”，确认无误后点击“确认操作”。'],
              'note': '各列按自己的已有数据末尾追加，起始行可能不同；不会自动新增目标列。公式相对行按行差偏移，跨表/跨簿前缀及列不变，绝对行不变。最多20个来源、50万单元格；目标工作簿需先保存，文件备份在确认后仍保留。'},
             {'id': '10', 'title': '合并抵消',
              'summary': '双向配对以小抵大生成往来或收入成本抵消差异表与结果底稿，支持多层级合并及原表回写。',
              'steps': ['点击数据 → 审计工具箱 → 合并抵消 → 往来抵消（或收入成本抵消），选择来源工作簿和工作表，只处理 .xlsx。',
                        '点击“读取表头并预检”，在“列角色映射”页签确认主体、客商、期间及金额/损益/层级/合并抵消金额等列角色。',
                        '在“抵消差异预览”与“抵消结果底稿”页签核对数据，选择两张输出表目标并执行写入；取消操作可一键还原。'],
              'note': '往来抵消与收入成本抵消均按双向以小抵大生成差异表与结果底稿：收入成本抵消按(销售方→采购方)×年度定向配对，无未实现损益写2行、有未实现损益写3行且借贷平衡；映射层级列可另存集团汇总表与各层级结果/差异表，映射合并抵消金额列可对称回写源表。写入前同目录自动备份。'},
             {'id': '11', 'title': 'Agent-Evo、自定配置与实验计划',
              'summary': '调整菜单顺序、名称、控件格式及窗口尺寸，并记录需求。',
              'steps': ['点击扩展 → Agent扩展显示Agent-Evo。',
                        '开发全文每次验证口令后选择应用，文档配图可离线查看；用户全文无需口令。',
                        '在自定配置中调整顺序、名称、格式，或在交互弹窗中设置窗口尺寸与一键直达操作的「成功弹窗」开关；名称和排序保存后立即生效，格式、尺寸与成功弹窗开关下次生效，无须重启WPS。',
                        '实验计划中的需求记录可保存重开，OCR识别为灰色占位。'],
              'note': '格式编辑先选窗口与控件，点击“调整控件缩放”拖动蓝色手柄改宽高，可恢复默认尺寸；下拉框和数字框仅调宽度，整体窗口尺寸用“交互弹窗”。粗体、斜体与颜色同排，左栏可加宽及滚动；排序与名称窗口用蓝色+/−展开菜单，图文紧凑对齐；六点只提示排序子项可拖拽。预览不执行业务；两产品独立保存设置和需求。可恢复默认，取消格式编辑不保存。宿主退出时保留未保存需求草稿，下次打开可选择恢复。'},
             {'id': '12', 'title': '文件名称与文件OCR识别',
              'summary': '六列预览文件清单，逐前缀筛选OCR字符并组合结果，支持PDF指定页。',
              'steps': ['打开文件操作 → 文件提取名称，先输入或浏览文件夹，在自定义配置下选择深度、起始列（默认1）和字符类型。',
                        '启用文件OCR，点击“设置前缀”增删、启用、调整顺序，每个前缀独立勾选中文、数字、字母和其他符号，默认全选且启用项至少选一类；规则记在本机。选择服务商和版本，填写对应密钥。',
                        'PDF页码默认1，支持0跳过、ALL全部页、数字或范围；页数未知时ALL回退第一页。旁有API平台入口。',
                        '字段X187向宇##只选数字得187，只选符号得##，数字＋字母得X187；数字和英文含半角／全角，其余非空白字符按类别保留。',
                        '各前缀值按顺序用“-”组合，如12345-10kg-98765；缺失、多候选或筛选后为空先逐项核对补填。人工选定、补填和整行手改不删字符；修改规则使用窗口缓存，不额外上传。',
                        '预览从开窗显示六列，未运行OCR时状态为“未启用OCR”、候选不可用。表头完整单行居中、默认加粗，可自定关闭粗体。新扫描按内容适配正文列宽，上限当前字体30个英文字符0加内边距、通常下限50逻辑像素，完整表头宽度优先；手动缩窄不能截表头，手调列宽优先，本窗口后续操作不覆盖，新扫描重新适配。',
                        '写入OCR提取结果表：未启用OCR三列，启用后增加第四列组合值；按表头及全部写入行最适应列宽，表头居中加粗，超宿主列宽正文换行且适配行高。配置及说明区随窗口宽度增高或回缩，数据网格紧接上方。'],
              'note': '百度可选四种标准/高精度及含位置接口，PDF按页码规则逐页识别；阿里云仅全文识别高精版，不支持PDF，PDF行会跳过。两家密钥分别管理，文件会上传且可能计费。不含位置的接口逐行提取。已有同名结果表会先清空，已有筛选保留，工作簿不自动保存。字符选项只筛选OCR候选，不影响前缀和“-”分隔符；旧规则默认全选。自动列宽上限不截断内容，用户可继续手调并横向滚动，列宽不跨窗口保存。安装包已移除离线OCR环境。'}],
  'versions': [{'version': '1.2.3',
                 'summary': '1. 使用官网账号登录，两款加载项在同一 Windows 用户下共享登录状态。 2. 优化功能的载入效率与使用体验、UI界面美化与引导升级 3. 本版本为后续大更新的前置测试版本，后续更新即将支持覆盖安装，无需前往官网下载后再安装'},
                {'version': '1.2.2',
                 'summary': '1. 使用官网账号登录，两款加载项在同一 Windows 用户下共享登录状态。 2. 优化载入效率与使用体验 3. 后续大更新的前置测试版本，后续更新将支持直接覆盖安装，无需前往官网下载再安装'},
                {'version': '1.2.1',
                 'summary': '1. Agent-Evo「自定配置 → 交互弹窗」最右侧新增「成功弹窗」开关列，支持为「快捷高筛」「生成目录」等一键直达操作独立配置成功时是否弹出提示弹窗（默认关闭，保持状态栏反馈，失败始终弹窗）；2. 开关草稿与窗口尺寸统一保存至 DialogSizes.xml，保存后立即生效并支持随「恢复默认」重置。'},
                {'version': '1.2.0',
                 'summary': '1. 重构收入成本抵消为双向配对以小抵大，同步产出收入抵消差异表与结果底稿，支持多层级合并输出与原表合并抵消金额回写；2. 统一重构美化审计工具箱全系窗口工作台界面；3. 共享配置器支持拆分按钮，同步更新使用指南与离线网站。'},
                {'version': '1.1.9',
                 'summary': '1. 修复「检查更新」当前版本和最新版本发布日期显示「未提供」的问题，支持按版本显示网站上传时间并精确到秒；2. 保留旧版本日期回退。'},
                {'version': '1.1.8',
                 'summary': '1. 往来抵消新增可选列角色「客商主体层级」，原「层级结构」更名为「核算主体层级」，任一层级列即进入层级模式并统一汇总主体层级；2. 支持单边余额省略对手方零金额行时补全层级，层级列留空/格式错误按行阻断、跨列冲突阻断。'},
                {'version': '1.1.7',
                 'summary': '1. 批量复制数据更新目标原文件执行结束后，由用户自行选择是否保存更新前的目标工作簿备份：选择“确定”可指定电脑中的保存文件夹并保留还原能力，选择“取消”立即彻底删除全部临时备份与备份目录且无任何残留。'},
                {'version': '1.1.6',
                 'summary': '1. 批量复制数据全方式预检及粘贴链接/只写数值/只写公式执行提速（未加密 xlsx/xlsm 走 OOXML 预检与缓存、分块读写及落盘核验）；2. 「预检与预览」更名为「开始预检」，其左侧新增「停止操作」按钮；执行进度按映射逐格推进并采用启动前固定预估耗时。'},
                {'version': '1.1.5',
                 'summary': '1. 批量复制数据「方式」表头新增批量下拉框，可一次设置全部映射的写入方式，逐行重算行仍限两种数值方式；2. 粘贴链接预检与执行改为整块读写并保留逐格回退，显著缩短大数据量等待。'},
                {'version': '1.1.4',
                 'summary': '1. 往来抵消全部输出（含层级结果/差异表与集团往来差异汇总表）表头及非金额列居中，金额列保留会计格式；2. 合并抵消弹窗写入空行默认 1 行，表头行默认 2。'},
                {'version': '1.1.3',
                 'summary': '1. 层级结构模式新增七表输出：集团往来差异汇总表覆盖全部原始主体，00 根仅统计跨第一层组原始主体往来，01/02 等分组按最近共同父分组的组内往来抵消，有下级时禁止同层主体存在；2. 合并抵消金额 E 列按最近共同父分组逐行回写，非层级模式不变。'},
                {'version': '1.1.2',
                 'summary': '1. 往来抵消差异/结果表列宽按合计行、表头及全部数据行的最宽显示内容自适应，首行合计长数字不再显示为 #####；2. 修正关闭首行合计或自定义起始行时合计行范围推断。'},
                {'version': '1.1.1',
                 'summary': '1. 往来抵消层级结构支持开头任意非数字前缀（如 ！02-01-），同一来源表须统一，前缀仅保留到工作表名（如 ！00-往来抵消差异/结果）而不改变层级归属与报表显示名；2. 新增往来抵消可选列角色「合并抵消金额」，按同主体内部抵消、净额法跨主体抵消与源行顺序逐行分摊并回写来源表、自动保存，写入前备份，取消或失败可还原。'},
                {'version': '1.1.0',
                 'summary': '1. 取消功能区按钮的悬停说明浮窗，悬停时不再弹出提示；2. 「问题反馈」悬停仅显示加粗标题「开发者邮箱：2783935558@qq.com；若有建议，欢迎来信」。'},
                {'version': '1.0.9',
                 'summary': '1. 重构往来抵消层级模型：层级结构改为数字段路径（01-、02-01-），核算主体为真实公司，按 -01- 母公司与至少两家成员识别合并报表，逐层嵌套生成 00-、02-、02-01- 差异/结果表；2. 报表名仅作显示/校验，误用于主体或客商时阻断。'},
                {'version': '1.0.8',
                 'summary': '1. 合并抵消移除「条件值」输入，映射「参与抵消条件列」后仅列值为「是」、「Y」或「1」（忽略大小写与首尾空格）的行参与，空白及其他值不参与；2. 未映射条件列时仍全部参与。'},
                {'version': '1.0.7',
                 'summary': '1. 往来抵消新增可选列角色「层级结构」，按有下级的合并主体分别生成差异表与结果表并另存为新工作簿；2. 一键转换全系列、批量插入与删截、工作表批量操作及链接路径清单取消 10 万格上限，改为分块读写。'},
                {'version': '1.0.6',
                 'summary': '1. PDF 工具「添加水印」新增水印设置与实时预览，可调字号、颜色、旋转、不透明度、对齐偏移和应用页范围；2. PDF 输出设置改为圆角卡片，移除「保留来源子目录结构」选项并固定保留。'},
                {'version': '1.0.5',
                'summary': '1. 「命名簿表」预览前三列只读，点击「新工作表名」单元格一次即可输入；2. 问题反馈悬停提示使用指定邮箱文案。'},
               {'version': '1.0.4',
                'summary': '1. 新增「簿表工具」，集中生成目录，并支持按勾选或表名字段复制工作表、按旧表名批量改名并保存；2. 「问题反馈」移至 Agent-Evo 且更新提示，扩展中新增「关于作者」。'},
               {'version': '1.0.3',
                'summary': '1. 修复「追踪从属」在扫描启动时因未对已精简的刷新按钮判空导致的空引用异常（扫描出错），并补充空表安全跳过与地址/表名大小写无关匹配。'},
               {'version': '1.0.2',
                'summary': '1. PDF 后台转换器改以无窗口模式编译，遇 WPS 子进程策略拦截时直接静默切换隔离域，消除转换时弹出黑框终端；2. 「打开输出目录」改用系统外壳 RPC/COM 打开资源管理器，修复 WPS 内点击报拒绝访问。'},
               {'version': '1.0.1',
                'summary': '1. PDF 工具升级雾蓝极简玻璃页签与滑动开关，精简工具栏与说明小字，支持输出目录浏览及三层转换回落；2. 按列筛选打开默认全未勾选并删恢复原勾选，支持批量读写提速、包含匹配与搜索态应用，修复高缩放截断；3. 检查更新默认启动自动检查，支持右下角通知、图标红点与跳过版本。'},
               {'version': '1.0.0',
                'summary': '1. 采用平面线条图标与蓝白界面，精简追踪窗口和底部操作栏，更新数值调节按钮，安装器采用绿白配色；2. 单体模板生成支持路径粘贴、参数聚焦，先去除 Excel 后缀再裁剪；3. 表头匹配更名为表头匹配合并；4. 批量复制数据、链接助手等显示任务进度，优化窗口响应；5. 检查更新显示两个版本的发布日期。'},
               {'version': '0.9.9',
                'summary': '1. 新增文件整理、OCR 清单、批量命名与合并抵消，改进追踪、预览和网格显示；2. 链接助手支持按来源断链和整簿恢复，允许替换到暂缺文件；3. 工作表批量操作支持预览、格式设置及撤销；4. 更新内嵌说明与开发文档。'},
               {'version': '0.9.8',
                'summary': '1. 新增文件整理与清单改名、链接清单保存替换，支持取消还原与确认清理；2. 改善筛选与反馈；3. Agent-Evo提供离线文档及树形尺寸设置；4. XyCabin提供离线下载、音乐和独立音量。'},
               {'version': '0.9.7',
                'summary': '1. 新增公式封装与计算、筛选增强、链接助手和工作表目录；2. 改善选区兼容与目录显示；3. 新增Agent-Evo选项卡、离线文档预览及网站入口。'},
               {'version': '0.9.6',
                'summary': '1. 完善引用与从属追踪；2. 统一窗口和图标；3. 增加运行库检查与固定证书签名，提升安装可靠性。'},
               {'version': '0.9.5',
                'summary': '1. 首次提供WPS表格加载项，支持引用与从属追踪；2. 采用VSTO构建，提供单文件安装包。'}]}]

TEXT_GUIDE = {
    "guide_kicker": "02 / FIELD GUIDE",
    "guide_search": "搜索 {name} 的功能…",
    "clear_search": "清空搜索",
    "guide_print": "打印当前指南",
    "note": "使用边界",
}

TEXT_GUIDE_UI = {
    "guide_location": "当前位置",
    "guide_search_label": "搜索当前资源的功能",
    "guide_toc_label": "本页目录",
    "guide_toc_title": "本页内容",
    "guide_overview": "功能概览",
    "resource_download_address": "下载地址",
    "guide_features": "功能介绍",
    "guide_theater": "分步剧场",
    "guide_steps_all": "展开全部步骤",
    "guide_step_auto": "自动连播",
    "guide_step_native": "查看原生演示",
    "guide_step_media": "查看实拍素材",
    "guide_step_badge": "{count} 步图解",
    "guide_no_resources": "暂无公开资源。",
    "guide_start": "开始使用",
    "guide_note": "使用提示",
    "tutorial_title": "教程演示",
    "tutorial_empty": "演示待补充。",
    "tutorial_directory_label": "教程素材目录",
    "tutorial_directory_after_save": "保存功能说明后可查看教程素材目录。",
    "guide_expand_all": "展开全部",
    "guide_collapse_all": "收起全部",
    "guide_intro_hint": "展开功能查看简要说明；勾选步骤可记录本机阅读进度。",
    "guide_feature_controls": "切换相邻功能",
    "guide_next_feature": "下一项功能",
    "guide_previous_feature": "上一项功能",
    "guide_first_feature": "已经是第一项功能",
    "guide_last_feature": "已经是最后一项功能",
    "guide_no_results": "没有找到相关功能，试试其他关键词。",
    "guide_search_results": "搜索结果",
    "guide_missing_version": "版本待补充",
    "guide_skill_format": "ZIP · 解压后按安装指南使用",
    "guide_tools_format": "EXE · Windows 桌面程序",
    "guide_uploaded_format": "{format} · 用户投稿",
    "guide_uploaded_file": "用户投稿",
    "guide_addin_format": "Windows · WPS 加载项",
    "guide_installer_suffix": " 安装包",
}

WPS_MEDIA = []

# ===== 03 Skill仓库 / 默认资源、指南及演示 =====

SKILL_RESOURCES = [
    {
        "id": "image-to-editable-ppt", "category": "skills", "name": "Image to Editable PPT",
        "version": "0.4.0", "summary": "把图片与扫描页，重建成可编辑的演示文稿。",
        "purpose": "将幻灯片截图、图片型 PPT 或 PDF 页面重建为对象级可编辑 PPTX，适合旧资料整理与演示文稿再编辑。",
        "filename": "image-to-editable-ppt-skill-v0.4.0.zip", "download_url": "",
        "author": "原 Skill 提供者", "license": "请保留包内说明与原始文件。",
        "guides": [
            {'id': '01', "title": "图片与 PDF 重建", "summary": "从视觉页面恢复可编辑文字、图形和版式。", "steps": ["准备清晰的幻灯片图片、PDF 或图片型 PPT。", "将任务交给已安装此 Skill 的 AI 工具，说明需要可编辑 PPTX。", "核对重建后的文字、对象、排版与原始页面。"], "note": "重建效果受原图清晰度和运行环境影响；完整依赖及使用边界以包内 SKILL.md 为准。"},
            {'id': '02', "title": "安装与运行准备", "summary": "下载完整 Skill 包，按说明准备运行环境。", "steps": ["下载并解压完整 ZIP，保留脚本、提示词与参考资料目录。", "按所用 AI 工具的 Skill 安装方式添加 image-to-editable-ppt 目录。", "按包内说明安装 editppt CLI，并检查 OCR 与图像能力配置。"], "note": "网站提供资源介绍和下载，不会在浏览器中执行 Skill 或上传文档。"},
        ],
    },
    {
        "id": "ppt-master", "category": "skills", "name": "PPT Master",
        "version": "6.8.0", "summary": "从想法到演示，让内容、版式与编辑连起来。",
        "purpose": "面向 AI 的演示文稿工作流，支持生成可编辑 PPT、视觉重建、演示美化、模板创建和原生 PPTX 编辑。",
        "filename": "ppt-master-skill-v6.8.0.zip", "download_url": "",
        "author": "Hugo He", "license": "MIT · 保留原作者版权、许可证及包内说明。",
        "guides": [
            {'id': '01', "title": "生成与美化演示", "summary": "按内容目标选择演示生成或美化工作流。", "steps": ["提供主题、材料、目标读者及页数要求。", "让已安装此 Skill 的 AI 工具选择对应工作流。", "检查生成的 PPTX，并按实际展示需求继续调整。"], "note": "具体能力和运行依赖以当前下载包的说明为准。"},
            {'id': '02', "title": "模板与原生编辑", "summary": "创建可复用模板，或修改已有 PPTX。", "steps": ["提供参考演示文稿或已有模板。", "说明要保留的风格及需要编辑的页面和对象。", "核对输出文件的版式、内容与可编辑性。"], "note": "保留模板、脚本、参考资料和许可证，不要只复制 SKILL.md。"},
            {'id': '03', "title": "安装与使用", "summary": "完整安装 Skill，并核对所需依赖。", "steps": ["下载并解压 ZIP。", "将包内 skills/ppt-master 目录按所用 AI 工具要求安装。", "阅读 SKILL.md 与 requirements.txt，并完成对应环境配置。"], "note": "作者：Hugo He。使用和分发时保留 MIT 许可证与作者声明。"},
        ],
    },
]

SKILL_MEDIA = []

# ===== 04 效率工具 / 默认资源、指南及演示 =====

TOOL_RESOURCES = [
    {
        "id": "eas-login-helper", "category": "tools", "name": "EasLoginHelper",
        "version": "0.2.2", "summary": "Windows 桌面的登录辅助工具。",
        "purpose": "EasLoginHelper 桌面效率工具。此处先提供程序下载与简要使用说明，具体支持的软件及功能范围以后续实测说明为准。",
        "filename": "EasLoginHelper.exe", "download_url": "",
        "author": "工具提供者", "license": "使用范围以程序说明为准。",
        "guides": [
            {'id': '01', "title": "下载与启动", "summary": "下载 Windows 程序，并按程序提示操作。", "steps": ["下载 EasLoginHelper.exe 到本机。", "在适用的 Windows 环境中自行启动程序。", "按程序附带说明核对设置与操作方式。"], "note": "本次仅接入下载，尚未执行该程序，也未验证支持的软件清单和自动登录行为。"},
            {'id': '02', "title": "环境与使用说明", "summary": "先核对程序环境，再补充实际操作指南。", "steps": ["核对本机系统和目标软件的适用条件。", "按程序自带说明完成配置。", "遇到问题时记录程序版本、操作步骤和错误信息。"], "note": "详细截图、兼容环境和功能说明待提供或实测后补充；网站不收集登录凭据。"},
        ],
    },
]

TOOL_MEDIA = []

# ===== 05 欢迎上传 / 投稿表单和审核状态 =====

TEXT_UPLOAD = {
    "upload_any_type": "任意类型",
    "upload_edit_guide": "编辑功能介绍",
    "upload_guide_editor": "功能介绍与教学演示",
    "upload_guide_save": "保存功能介绍",
    "upload_guide_saved": "功能介绍已保存。",
    "upload_guide_media": "教学演示",
    "upload_guide_media_add": "上传演示",
    "upload_guide_media_delete": "删除演示",
    "upload_guide_media_hint": "支持 MP4、WebM、GIF、WebP，单个文件最多 250 MB。",
    "upload_guide_media_after_save": "先保存这项功能，再上传演示。",
    "upload_guide_media_sending": "正在上传演示…",
    "upload_guide_media_uploaded": "演示已上传。",
    "upload_guide_media_removed": "演示已删除。",
    "upload_guide_close": "关闭编辑窗口",
    "guide_editor_heading": "功能介绍与操作步骤",
    "guide_editor_legend": "功能说明",
    "guide_editor_title": "功能标题",
    "guide_editor_summary": "功能摘要",
    "guide_editor_steps": "操作步骤",
    "guide_editor_steps_hint": "每行填写一个步骤。",
    "guide_editor_note": "使用提示",
    "guide_editor_add": "添加功能",
    "guide_editor_remove": "移除此功能",
    "guide_editor_prev": "上一项",
    "guide_editor_next": "下一项",
    "upload_intro": "分享 Skill 或效率工具。管理员审核通过后，资源会出现在对应分类中。",
    "upload_login_required": "请登录后提交文件。",
    "upload_offline": "请在已连接账号服务的网站提交文件。",
    "upload_form_title": "提交资源",
    "upload_category_label": "资源分类",
    "upload_type_label": "文件类型",
    "upload_name_label": "资源名称",
    "upload_name_placeholder": "输入便于查找的名称",
    "upload_version_label": "版本（可选）",
    "upload_version_placeholder": "三段版本号，例如 1.0.1",
    "upload_summary_label": "资源简介",
    "upload_summary_placeholder": "介绍用途、适用环境和基本使用方法",
    "upload_file_label": "上传文件",
    "upload_submit_button": "提交审核",
    "upload_history_title": "我的投稿",
    "upload_history_empty": "提交后可在这里查看审核进度。",
    "upload_file_hint": "支持 {types}。单次提交一个文件，最大 {size}。",
    "upload_form_invalid": "请选择符合格式和大小要求的文件。",
    "upload_sending": "文件正在上传，请稍候。",
    "upload_sent": "已提交审核，可以在「我的投稿」查看进度。",
    "upload_no_categories": "当前没有可投稿的公开分类。",
    "upload_unpublished": "（已下架）",
    "upload_public_link": "查看公开资源 ↗",
    "upload_review_note": "审核说明："
}

UPLOAD_MEDIA = []

# ===== 06 开发团队 / 成员、开发流程、后续计划与素材 =====

TEXT_TEAM = {
    "team_intro": "认识参与 FinAxis 开发的成员，了解项目如何从想法走到交付。",
    "team_signature": "个人签名",
    "team_responsibility": "负责模块",
    "team_school": "就读院校",
}

# 头像放入 AB-Resource/D1-Graphic/06-开发团队/团队介绍/，photo 填写项目相对路径。
TEAM_MEMBERS = [
    {"name": "向宇", "signature": "工作行稳致远，生活自在圆满",
     "responsibility": "统筹开发与程序设计", "school": "安徽大学",
     "photo": "AB-Resource/D1-Graphic/06-开发团队/团队介绍/向宇.jpg"},
    {"name": "鲁心怡", "signature": "轻舟已过万重山",
     "responsibility": "前端设计和功能开发", "school": "南京审计大学",
     "photo": "AB-Resource/D1-Graphic/06-开发团队/团队介绍/鲁心怡.jpg"},
    {"name": "陈荣超", "signature": "忙有所值，闲有所趣",
     "responsibility": "前端设计和功能开发", "school": "安徽大学",
     "photo": "AB-Resource/D1-Graphic/06-开发团队/团队介绍/陈荣超.jpg"},
    {"name": "吴雨萌", "signature": "活着本身就很妙，如果连这道理都不懂，怎么去探索更深的东西呢？",
     "responsibility": "前端设计和功能开发", "school": "南京审计大学",
     "photo": "AB-Resource/D1-Graphic/06-开发团队/团队介绍/吴雨萌.jpg"},
]

TEXT_WORKFLOW = {
    "workflow_title": "从想法到可用的加载项",
    "workflow_intro": "配置、编译、签名、打包与验收，共同组成开发流程。",
}

WORKFLOW = [
    {"title": "理解问题", "text": "从文档更新、公式追踪等日常任务确定功能目标与使用边界。"},
    {"title": "配置与实现", "text": "程序配置管理功能区；网站配置管理说明内容。业务逻辑与界面分别实现。"},
    {"title": "编译与验证", "text": "运行离线探针，检查菜单、文档、导出行为和多档缩放布局。"},
    {"title": "签名与打包", "text": "沿用项目固定证书，核对清单签名、版本与五项载荷后生成单文件安装器。"},
    {"title": "安装后验收", "text": "保存文件、退出 WPS，手动重装，再验证真实菜单、网页及全文应用选择。"},
]

TEXT_FUTURE = {
    "future_title": "下一步，继续打磨",
    "future_intro": "我会结合大家的反馈，持续完善以下方向，尽力让日常工作更轻松、使用体验更顺畅。",
}

FUTURE = [
    {"title": "兼容性与稳定性", "text": "扩大真实 WPS 环境的验收，补充默认浏览器、系统缩放和不同文档状态的验证。"},
    {"title": "现有功能完善", "text": "围绕链接维护、引用追踪和筛选处理继续打磨边界行为，优先解决实际反馈。"},
    {"title": "指南与交互体验", "text": "完善操作实例、错误提示和可访问性，让第一次使用更清楚、日常操作更顺畅。"},
]

TEAM_MEDIA = []

# ===== 07 问题反馈 / 表单、邮件与联系方式 =====

TEXT_FEEDBACK = {
    "feedback_mail": "邮件联系",
    "copy_email": "复制邮箱",
    "copy_email_success": "邮箱已复制",
}

TEXT_FEEDBACK_UI = {
    "feedback_form_label": "填写反馈",
    "feedback_resource_label": "反馈哪个资源",
    "feedback_kind_label": "反馈类型",
    "feedback_issue": "遇到问题",
    "feedback_suggestion": "功能建议",
    "feedback_environment_label": "运行环境或 WPS 版本（可选）",
    "feedback_environment_placeholder": "例如 Windows 11 / WPS 12.1",
    "feedback_message_label": "操作步骤、遇到的问题或期望效果",
    "feedback_message_placeholder": "1. 打开……\n2. 点击……\n结果：……",
    "feedback_draft": "生成邮件草稿 ↗",
    "feedback_copy": "复制反馈内容",
    "feedback_draft_hint": "将打开本机邮件应用，由你确认发送；也可以复制右侧邮箱地址联系。",
    "feedback_contact_label": "预览与联系方式",
    "feedback_preview": "邮件预览",
    "feedback_empty_environment": "待填写",
    "feedback_empty_message": "请描述操作步骤、问题或期望效果。",
    "feedback_message_required": "请先填写问题或建议。",
    "feedback_copied": "反馈内容已复制",
    "feedback_main_email": "常用邮箱",
    "feedback_backup_email": "备用邮箱",
    "feedback_template": "资源：{resource}\n版本：{version}\n类型：{kind}\n环境：{environment}\n\n{message}"
}

FEEDBACK = {
    "title": "问题反馈",
    "intro": "使用过程中遇到问题，或希望新增功能，欢迎通过以下邮箱联系我。",
    "emails": ["2783935558@qq.com", "Xymircai@gmail.com"],
    "subject": "问题反馈或功能建议",  # 未配置官网的邮箱仍使用邮件应用，此时预填主题
    "webmail_urls": {"qq.com": "https://mail.qq.com/", "gmail.com": "https://mail.google.com/"},
    "hint": "建议用户附上具体的项目名称、加载项版本、WPS 版本、复现步骤或期望功能。可点击邮件联系，或复制地址后在常用邮箱中发送给我，工作学习之余一定会回复。",
}

FEEDBACK_MEDIA = []

# ===== 08 启学指南 / 教程资料库 =====
# 上传文件和用户创建的文件夹由后台保存。此处管理界面文案。
TEXT_LEARNING = {
    "learning_guest": "登录后即可浏览、上传资料和创建文件夹。资料供网站已登录用户查阅。",
    "learning_offline": "请在运行了网站服务的页面中登录并使用资料库。",
    "learning_new_folder": "新建文件夹",
    "learning_upload": "上传文件",
    "learning_location": "资料库位置",
    "learning_root": "启学指南",
    "learning_search": "搜索当前文件夹",
    "learning_loading": "正在读取资料…",
    "learning_empty": "这个文件夹还没有资料。",
    "learning_no_match": "当前文件夹没有匹配的资料。",
    "learning_folder": "文件夹",
    "learning_preview": "预览",
    "learning_download": "下载",
    "learning_rename": "重命名",
    "learning_delete": "删除",
    "learning_delete_title": "移入回收站",
    "learning_delete_prompt": "将「{name}」移入回收站？",
    "learning_name": "名称",
    "learning_save": "保存",
    "learning_cancel": "取消",
    "learning_saved": "已保存",
    "learning_removed": "已移入回收站",
    "learning_close": "关闭",
    "learning_progress": "正在上传 {current} / {total}…",
    "learning_uploaded": "已上传 {count} 个文件。",
}

# ===== 生成器读取的配置索引 =====

CATALOG = [*SKILL_RESOURCES, *TOOL_RESOURCES]

MEDIA = {
    "welcome": HOME_MEDIA, "addins": WPS_MEDIA, "skills": SKILL_MEDIA,
    "tools": TOOL_MEDIA, "upload": UPLOAD_MEDIA, "team": TEAM_MEDIA, "feedback": FEEDBACK_MEDIA,
}

TEXT = {
    **TEXT_NAV, **TEXT_COMMON_UI, **TEXT_AUTH, **TEXT_MANAGEMENT, **TEXT_OPERATIONS, **TEXT_AUDIO, **TEXT_FOOTER, **TEXT_PLAYER,
    **TEXT_HERO, **TEXT_HOME_UI, **TEXT_PROJECTS, **TEXT_VERSIONS, **TEXT_DOWNLOAD_OPTIONS,
    **TEXT_WORKFLOW, **TEXT_FUTURE, **TEXT_GUIDE, **TEXT_GUIDE_UI,
    **TEXT_UPLOAD, **TEXT_TEAM, **TEXT_FEEDBACK, **TEXT_FEEDBACK_UI, **TEXT_LEARNING,
}
