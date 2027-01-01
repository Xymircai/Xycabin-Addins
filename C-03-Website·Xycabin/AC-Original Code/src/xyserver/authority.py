"""Named website capabilities. The role/template control plane stays owner-only."""
from django.core.exceptions import ValidationError

INVOICE_CAPS = {
    'folder_export': '文件批量导出', 'invoice_ocr': '发票识别管理', 'invoice_verify': '发票核验管理',
    'invoice_review': '发票异常复核', 'invoice_original': '发票原件查看',
    'invoice_stats': '发票统计分析', 'invoice_cost': 'API 费用管理',
    'invoice_correct': '修改上传人与发票信息',
}
CAPS = {
    **INVOICE_CAPS,
    'users': '查看账号', 'create': '新增用户', 'rename': '修改账号名', 'email': '修改邮箱',
    'password': '设置密码', 'state': '启停账号', 'approve': '注册审核与通知', 'delete': '移入账号回收站',
    'restore': '查看及恢复账号', 'purge': '彻底删除账号', 'retention': '账号保留期限',
    'bulk': '批量操作', 'import': 'Excel 导入', 'export': 'Excel 导出',
    'navigation': '导航与网址', 'resources': '资源与目录管理', 'access': '下载权限与受限资源',
    'rules': '命名规则', 'publish': '发布与下载版本', 'welcome': '主页设置',
    'review': '投稿审核', 'visits': '访问明细', 'recycle': '资源回收站',
    'music': '编辑音乐盒', 'music_delete': '删除曲目',
    'site': '网站资料', 'login': '注册与登录', 'mail': '查看发信邮箱', 'formats': '投稿格式',
    'operations': '运行与续费概览', 'cleanup': '磁盘清理',
}
ROUTES = {
    'users': 'overview users user_detail account_actions account_excel',
    'approve': 'review_registration',
    'navigation': 'navigation_pane category_detail web_directory',
    'navigation resources': 'categories',
    'resources': 'catalog_item move_catalog_item trash_catalog_batch resources resource_detail guide_media',
    'rules': 'admin_folder_rules admin_folder_rule_detail admin_folder_rule_folders admin_folder_rule_duplicate admin_folder_rule_assignment',
    'access': 'admin_download_policy',
    'publish': 'release_downloads update_release_download resource_download_settings',
    'welcome': 'welcome_downloads welcome_download_detail set_brand_icon project_shortcuts',
    'review invoice_review': 'rail_counts',
    'review': 'shared_upload_queue review_shared_upload clear_shared_uploads download_shared_review_file review_queue review_upload clear_review_uploads download_review_file',
    'music': 'admin_music admin_music_detail admin_music_batch admin_music_defaults',
    'visits': 'visit_details',
    'recycle': 'resource_recycle restore_resource restore_learning_item restore_recycle_batch',
    'site login': 'configuration', 'mail': 'mail_configuration', 'formats': 'submission_format_settings',
    'operations': 'admin_operations admin_renewal_guide_image', 'cleanup': 'admin_disk_cleanup',
}
BY_VIEW = {name: rights.split() for rights, names in ROUTES.items() for name in names.split()}


def rights(user):
    if not user or not user.is_staff or not user.is_active:
        return set()
    return set(CAPS) if user.is_superuser else set(user.grants or ()) & CAPS.keys()


def can(user, key):
    return key in rights(user)


def checked(values):
    if not isinstance(values, list) or any(not isinstance(k, str) or k not in CAPS for k in values):
        raise ValidationError('请选择有效权限')
    return sorted(set(values))


def allowed(user, view, method):
    if user.is_superuser:
        return True
    current = rights(user)
    if view in ('mail_configuration', 'project_shortcuts') and method != 'GET':
        # This transport delivers the superuser's device challenges.
        return False
    if view == 'categories' and method != 'GET':
        return 'navigation' in current
    if view == 'admin_music_detail' and method == 'DELETE':
        return {'music', 'music_delete'} <= current
    if view == 'review_registration' and 'users' not in current:
        return False
    return bool(current.intersection(BY_VIEW.get(view, ())))
