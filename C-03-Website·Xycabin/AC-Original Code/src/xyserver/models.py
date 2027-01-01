from uuid import uuid4

from django.contrib.auth.models import AbstractUser
from django.db import models

from .learning_names import learning_name_sort_key


class User(AbstractUser):
    class RegistrationStatus(models.TextChoices):
        APPROVED = 'approved', '已通过'
        PENDING = 'pending', '待审核'
        REJECTED = 'rejected', '未通过'

    username_key = models.CharField(max_length=64, unique=True)
    email_key = models.CharField(max_length=254, unique=True, null=True, blank=True)
    email_verified = models.BooleanField(default=False)
    registration_status = models.CharField(max_length=10, choices=RegistrationStatus.choices,
                                           default=RegistrationStatus.APPROVED, db_index=True)
    registration_reviewed_at = models.DateTimeField(null=True, blank=True)
    approval_email_sent_at = models.DateTimeField(null=True, blank=True)

    grants = models.JSONField(null=True, blank=True)
    project_access = models.BooleanField(default=False)
    grant_source = models.JSONField(default=dict, blank=True)
    previous_grant = models.JSONField(default=dict, blank=True)
    removed_at = models.DateTimeField(null=True, blank=True, db_index=True)
    removed_by = models.CharField(max_length=150, blank=True)
    activation_due = models.DateTimeField(blank=True, null=True)
    session_epoch = models.PositiveIntegerField(default=0)

    @property
    def can_use_projects(self):
        return bool(self.is_active and not self.removed_at and not self.activation_due
                    and self.registration_status == self.RegistrationStatus.APPROVED
                    and (self.is_staff or self.is_superuser or self.project_access))

    def _get_session_auth_hash(self, secret=None):
        original = super()._get_session_auth_hash(secret)
        if not self.session_epoch:
            return original
        from django.utils.crypto import salted_hmac
        return salted_hmac('cabin-epoch', f'{original}/{self.session_epoch}', secret=secret, algorithm='sha256').hexdigest()

    def save(self, *args, **kwargs):
        if self._state.adding and self.grants is None:
            # Trusted local provisioning. Website appointments always supply an explicit list.
            from .authority import CAPS
            self.grants = sorted(CAPS) if self.is_staff else []
        self.username = self.username.strip()
        self.username_key = self.username.casefold()
        self.email = self.email.strip().lower()
        self.email_key = self.email or None
        super().save(*args, **kwargs)


class ProjectMap(models.Model):
    """Private graph definitions and the latest durable, resumable execution."""
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    owner = models.ForeignKey(User, on_delete=models.CASCADE)
    title = models.CharField(max_length=80)
    position = models.PositiveIntegerField(default=0)
    graph = models.JSONField(default=dict)
    progress = models.JSONField(default=dict)
    revision = models.PositiveBigIntegerField(default=1)
    run = models.UUIDField(null=True, editable=False)
    updated = models.DateTimeField(auto_now=True)

    class Meta:
        indexes = [models.Index(fields=['owner', '-updated'], name='project_recent_by_user')]
        constraints = [models.UniqueConstraint(fields=['owner'], condition=models.Q(run__isnull=False),
                                               name='project_one_run_per_owner')]


class ProjectFile(models.Model):
    """Private input or output. Storage keys are independent of user-supplied names."""
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    project = models.ForeignKey(ProjectMap, on_delete=models.CASCADE)
    node = models.CharField(max_length=48)
    output = models.BooleanField(default=False)
    name = models.CharField(max_length=160)
    size = models.PositiveIntegerField()
    text = models.TextField()


class ProjectTemplate(models.Model):
    """Shared or private mind-map template; templates in recycle bin never auto-expire."""
    class Mode(models.TextChoices):
        SHARED_EDIT = 'shared_edit', '可编辑共享导图模板'
        SHARED_LOCKED = 'shared_locked', '不可编辑共享导图模板'
        PRIVATE = 'private', '隐私导图模板'

    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    title = models.CharField(max_length=80)
    description = models.CharField(max_length=240, blank=True, default='')
    mode = models.CharField(max_length=20, choices=Mode.choices, default=Mode.SHARED_EDIT)
    graph = models.JSONField(default=dict)
    attachment_count = models.PositiveIntegerField(default=0)
    builtin = models.BooleanField(default=False)
    owner = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='project_templates')
    updated_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='+')
    created = models.DateTimeField(auto_now_add=True)
    updated = models.DateTimeField(auto_now=True)
    trashed_at = models.DateTimeField(null=True, blank=True, db_index=True)
    trashed_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='+')
    purge_requested = models.BooleanField(default=False, db_index=True)
    purge_reason = models.CharField(max_length=200, blank=True, default='')
    purge_requested_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='+')
    purge_requested_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        indexes = [
            models.Index(fields=['mode', 'trashed_at'], name='project_tpl_mode_trashed'),
            models.Index(fields=['owner', 'trashed_at'], name='project_tpl_owner_trashed'),
        ]


class ProjectTemplateFile(models.Model):
    """Independent copy of a node input attachment bundled with a template."""
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    template = models.ForeignKey(ProjectTemplate, on_delete=models.CASCADE, related_name='files')
    node = models.CharField(max_length=48)
    name = models.CharField(max_length=255)
    size = models.PositiveIntegerField()
    text = models.TextField()


class LifeRoute(models.Model):
    """Immutable prefix copied on a fork, so deleting a sibling cannot break this story."""
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    owner = models.ForeignKey(User, on_delete=models.CASCADE)
    payload = models.TextField()
    updated = models.DateTimeField(auto_now=True)

    class Meta:
        indexes = [models.Index(fields=['owner', '-updated'], name='life_recent_by_user')]


class LifeAction(models.Model):
    """A retry after deletion must not create another copy of the old route."""
    owner = models.ForeignKey(User, on_delete=models.CASCADE)
    token = models.UUIDField()
    route = models.ForeignKey(LifeRoute, null=True, on_delete=models.SET_NULL)

    class Meta:
        constraints = [models.UniqueConstraint(fields=['owner', 'token'], name='life_once_per_owner')]


class DownloadPolicy(models.Model):
    class Audience(models.TextChoices):
        ALL = 'all', '全部登录用户'
        ADMIN = 'admin', '仅管理员'
        SELECTED = 'selected', '指定用户及管理员'

    audience = models.CharField(max_length=8, choices=Audience.choices, default=Audience.ALL)
    permitted_users = models.ManyToManyField(User, blank=True, related_name='+')
    download_password = models.CharField(max_length=128, blank=True, default='')

    class Meta:
        abstract = True


class Category(models.Model):
    slug = models.SlugField(max_length=48, unique=True)
    name = models.CharField(max_length=60)
    caption = models.CharField(max_length=160, blank=True)
    icon = models.CharField(max_length=24, default='tools')
    position = models.PositiveIntegerField(default=0)
    visible = models.BooleanField(default=True)
    show_in_nav = models.BooleanField(default=False)
    protected = models.BooleanField(default=False)

    class Meta:
        ordering = ['position', 'id']


class Resource(DownloadPolicy):
    slug = models.SlugField(max_length=64, unique=True)
    category = models.ForeignKey(Category, on_delete=models.PROTECT, related_name='resources')
    library_folder = models.ForeignKey('LearningItem', null=True, blank=True, on_delete=models.SET_NULL)
    library_index = models.CharField(max_length=64, blank=True, default='')
    data = models.JSONField(default=dict)
    position = models.PositiveIntegerField(default=0)
    visible = models.BooleanField(default=True)
    builtin = models.BooleanField(default=False)
    updated_at = models.DateTimeField(auto_now=True)
    trashed_at = models.DateTimeField(null=True, blank=True)
    purge_at = models.DateTimeField(null=True, blank=True, db_index=True)
    trashed_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL)

    class Meta:
        ordering = ['position', 'id']

    @classmethod
    def active(cls):
        return cls.objects.filter(trashed_at__isnull=True)


class VisitDay(models.Model):
    day = models.DateField(primary_key=True)
    visits = models.PositiveIntegerField(default=0)
    browsers = models.PositiveIntegerField(default=0)
    trimmed = models.BooleanField(default=False)


class VisitMark(models.Model):
    expires = models.PositiveIntegerField(db_index=True)
    key = models.CharField(max_length=72, unique=True)


class BrowserAlias(models.Model):
    user = models.ForeignKey(User, on_delete=models.CASCADE)
    browser_key = models.CharField(max_length=64)
    alias = models.CharField(max_length=48)

    class Meta:
        constraints = [models.UniqueConstraint(fields=['user', 'browser_key'], name='alias_per_user_browser')]


class AddinDevice(models.Model):
    """One login per account and computer, shared by both WPS hosts."""
    user = models.ForeignKey(User, on_delete=models.CASCADE)
    machine_key = models.CharField(max_length=64)
    proof_digest = models.CharField(max_length=64)
    account_state = models.CharField(max_length=64)
    session_digest = models.CharField(max_length=64, unique=True, null=True)
    device_name = models.CharField(max_length=128)
    system = models.CharField(max_length=128)
    client = models.CharField(max_length=8)
    version = models.CharField(max_length=32)
    login_at = models.DateTimeField()
    last_seen = models.DateTimeField()
    trust_until = models.DateTimeField()

    class Meta:
        constraints = [models.UniqueConstraint(fields=['user', 'machine_key'], name='addin_per_user_machine')]


class SiteVisit(models.Model):
    client = models.CharField(max_length=8, default='web', db_index=True)
    version = models.CharField(max_length=32, blank=True, default='')
    device_name = models.CharField(max_length=128, blank=True, default='')
    event = models.CharField(max_length=16, blank=True, default='')
    account_id = models.PositiveBigIntegerField(null=True, db_index=True)
    browser_key = models.CharField(max_length=64, db_index=True)
    session_key = models.CharField(max_length=64)
    username = models.CharField(max_length=150)
    ip = models.GenericIPAddressField(null=True)
    device = models.CharField(max_length=120)
    user_agent = models.CharField(max_length=384)
    day = models.DateField(db_index=True)
    interval = models.PositiveIntegerField()
    entered_at = models.DateTimeField(db_index=True)

    class Meta:
        indexes = [models.Index(fields=['-entered_at', '-id'], name='visit_recent')]
        constraints = [
            models.UniqueConstraint(fields=['session_key', 'interval'], name='visit_per_session_interval'),
        ]


class UploadSubmission(models.Model):
    class Status(models.TextChoices):
        PENDING = 'pending', '待审核'
        APPROVED = 'approved', '已通过'
        REJECTED = 'rejected', '未通过'

    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    uploader = models.ForeignKey(User, null=True, on_delete=models.SET_NULL, related_name='submissions')
    uploader_name = models.CharField(max_length=64)
    category = models.ForeignKey(Category, null=True, on_delete=models.SET_NULL)
    category_name = models.CharField(max_length=60)
    target_folder = models.UUIDField(null=True, blank=True)
    target_index = models.CharField(max_length=64, blank=True, default='')
    title = models.CharField(max_length=100)
    version = models.CharField(max_length=40, blank=True)
    description = models.CharField(max_length=400)
    filename = models.CharField(max_length=160)
    size = models.PositiveBigIntegerField()
    status = models.CharField(max_length=12, choices=Status.choices, default=Status.PENDING, db_index=True)
    review_note = models.CharField(max_length=400, blank=True)
    reviewed_by = models.ForeignKey(User, null=True, on_delete=models.SET_NULL, related_name='submission_reviews')
    reviewed_at = models.DateTimeField(null=True)
    resource = models.OneToOneField(Resource, null=True, on_delete=models.SET_NULL, related_name='submission')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at', '-id']


class SubmissionTutorial(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    resource = models.ForeignKey(Resource, on_delete=models.CASCADE, related_name='submission_tutorials')
    guide_id = models.CharField(max_length=32)
    filename = models.CharField(max_length=160)
    review_status = models.CharField(max_length=12, choices=UploadSubmission.Status.choices,
                                     default=UploadSubmission.Status.APPROVED, db_index=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['created_at', 'id']


class FolderRule(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    name = models.CharField(max_length=80)
    name_key = models.CharField(max_length=160, unique=True, editable=False)
    description = models.CharField(max_length=240, blank=True, default='')
    separator = models.CharField(max_length=8, default='—')
    allowed_extensions = models.JSONField(default=list, blank=True)
    fields = models.JSONField(default=list)
    created_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='+')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    def save(self, *args, **kwargs):
        self.name = self.name.strip()
        self.name_key = self.name.casefold()
        super().save(*args, **kwargs)

    class Meta:
        ordering = ['name_key', 'id']


class LearningItem(DownloadPolicy):
    class Kind(models.TextChoices):
        FOLDER = 'folder', '文件夹'
        FILE = 'file', '文件'

    class RuleMode(models.TextChoices):
        INHERIT = 'inherit', '继承上级'
        CUSTOM = 'custom', '应用规则'
        NONE = 'none', '禁用规则'

    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    parent = models.ForeignKey('self', null=True, on_delete=models.PROTECT, related_name='children')
    library = models.CharField(max_length=48, default='learning')
    owner = models.ForeignKey(User, null=True, on_delete=models.SET_NULL)
    kind = models.CharField(max_length=6, choices=Kind.choices)
    name = models.CharField(max_length=160)
    name_key = models.CharField(max_length=480, editable=False)
    name_sort_key = models.TextField(editable=False)
    index_number = models.CharField(max_length=64, blank=True, default='')
    size = models.PositiveBigIntegerField(default=0)
    version = models.CharField(max_length=40, blank=True, default='')
    description = models.CharField(max_length=400, blank=True, default='')
    review_status = models.CharField(max_length=12, choices=UploadSubmission.Status.choices,
                                     default=UploadSubmission.Status.APPROVED, db_index=True)
    rule_mode = models.CharField(max_length=10, choices=RuleMode.choices, default=RuleMode.INHERIT)
    folder_rule = models.ForeignKey(FolderRule, null=True, blank=True, on_delete=models.SET_NULL, related_name='folders')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)
    trashed_at = models.DateTimeField(null=True, blank=True)
    purge_at = models.DateTimeField(null=True, blank=True, db_index=True)
    trashed_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='+')

    @classmethod
    def active(cls):
        return cls.objects.filter(trashed_at__isnull=True)

    def save(self, *args, **kwargs):
        fields = kwargs.get('update_fields')
        if fields is None or 'name' in fields:
            self.name_sort_key = learning_name_sort_key(self.name)
            if fields is not None:
                kwargs['update_fields'] = {*fields, 'name_sort_key'}
        super().save(*args, **kwargs)

    class Meta:
        ordering = ['-kind', 'name_key', 'id']
        constraints = [
            models.UniqueConstraint(fields=['parent', 'name_key'], condition=models.Q(trashed_at__isnull=True),
                                    name='learning_item_unique_sibling'),
            models.UniqueConstraint(fields=['library', 'name_key'], condition=models.Q(parent__isnull=True, trashed_at__isnull=True),
                                    name='learning_item_unique_root'),
        ]


class SiteSettings(models.Model):
    key = models.CharField(max_length=32, unique=True, default='main')
    data = models.JSONField(default=dict)


class WelcomeDownload(DownloadPolicy):
    GROUPS = (('addins', 'WPS 加载项'), ('skills', 'Skill 文件'), ('tools', '效率工具'))

    resource_slug = models.SlugField(max_length=64, blank=True)
    category = models.CharField(max_length=16, choices=GROUPS, default='tools')
    name = models.CharField(max_length=100, blank=True)
    summary = models.CharField(max_length=400, blank=True)
    download_url = models.URLField(max_length=2000, blank=True)
    baidu_download_url = models.URLField(max_length=2000, blank=True)
    position = models.PositiveIntegerField(default=0)
    visible = models.BooleanField(default=True)

    class Meta:
        ordering = ['position', 'id']


class MailSettings(models.Model):
    key = models.CharField(max_length=32, unique=True, default='main')
    from_email = models.EmailField(blank=True)
    from_name = models.CharField(max_length=100, default='XyCabin')
    smtp_host = models.CharField(max_length=253, blank=True)
    smtp_port = models.PositiveIntegerField(default=465)
    smtp_security = models.CharField(max_length=16, default='ssl')
    smtp_username = models.CharField(max_length=254, blank=True)
    auth_code_encrypted = models.TextField(blank=True)
    updated_at = models.DateTimeField(auto_now=True)


class Throttle(models.Model):
    key = models.CharField(max_length=64, unique=True)
    count = models.PositiveIntegerField(default=0)
    expires_at = models.DateTimeField()


class EmailVerification(models.Model):
    binding_hash = models.CharField(max_length=64, unique=True)
    email = models.EmailField()
    code_digest = models.CharField(max_length=64)
    requested_at = models.DateTimeField()
    sent_at = models.DateTimeField(null=True)
    expires_at = models.DateTimeField()
    attempts = models.PositiveIntegerField(default=0)
    consumed = models.BooleanField(default=False)


class AuditEvent(models.Model):
    actor = models.ForeignKey(User, null=True, on_delete=models.SET_NULL)
    action = models.CharField(max_length=64)
    target = models.CharField(max_length=100)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        indexes = [models.Index(fields=['target', 'action'], name='audit_target_action')]

class FolderInvoicePolicy(models.Model):
    folder = models.OneToOneField(LearningItem, on_delete=models.CASCADE, related_name='invoice_config')
    options = models.JSONField(default=dict)
    grants = models.JSONField(default=dict)


class UploadFieldSnapshot(models.Model):
    identity = models.CharField(max_length=90, unique=True)
    filename = models.CharField(max_length=180)
    schema = models.JSONField(default=list)
    values = models.JSONField(default=dict)


class InvoiceDocument(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    owner = models.ForeignKey(User, null=True, on_delete=models.SET_NULL)
    folder = models.ForeignKey(LearningItem, on_delete=models.PROTECT)
    original = models.CharField(max_length=180)
    filename = models.CharField(max_length=160, blank=True)
    published = models.CharField(max_length=90, blank=True, db_index=True)
    options = models.JSONField(default=dict)
    schema = models.JSONField(default=list)
    stage = models.CharField(max_length=24, default='reading', db_index=True)
    digest = models.CharField(max_length=64)
    message = models.CharField(max_length=256, blank=True)
    created = models.DateTimeField(auto_now_add=True)


class InvoiceRecord(models.Model):
    document = models.ForeignKey(InvoiceDocument, related_name='pages', on_delete=models.CASCADE)
    page = models.PositiveIntegerField()
    kind = models.CharField(max_length=16, default='invoice')
    initial = models.JSONField(default=dict)
    fields = models.JSONField(default=dict)
    values = models.JSONField(default=dict)
    identity = models.CharField(max_length=96, blank=True, db_index=True)
    duplicate = models.ForeignKey('self', null=True, blank=True, on_delete=models.SET_NULL)
    name = models.CharField(max_length=160, blank=True)
    state = models.CharField(max_length=24, default='draft', db_index=True)
    reason = models.CharField(max_length=200, blank=True)
    amount = models.DecimalField(max_digits=17, decimal_places=2, null=True)
    booked = models.DecimalField(max_digits=17, decimal_places=2, null=True)
    effective = models.DecimalField(max_digits=17, decimal_places=2, null=True)
    checked = models.DateTimeField(null=True)
    due = models.DateTimeField(null=True, db_index=True)

    class Meta:
        constraints = [models.UniqueConstraint(fields=['document','page'], name='invoice_page_unique')]


class InvoiceEvent(models.Model):
    record = models.ForeignKey(InvoiceRecord, related_name='events', on_delete=models.CASCADE)
    actor = models.ForeignKey(User, null=True, on_delete=models.SET_NULL)
    created = models.DateTimeField(auto_now_add=True)
    state = models.CharField(max_length=24)
    note = models.CharField(max_length=250)
    details = models.JSONField(default=dict)


class InvoiceTask(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid4, editable=False)
    owner = models.ForeignKey(User, on_delete=models.CASCADE)
    key = models.CharField(max_length=120, unique=True, null=True)
    kind = models.CharField(max_length=16)
    status = models.CharField(max_length=16, default='waiting', db_index=True)
    payload = models.JSONField(default=dict)
    message = models.CharField(max_length=255, blank=True)
    tries = models.PositiveIntegerField(default=0)
    progress = models.PositiveIntegerField(default=0)
    due = models.DateTimeField(db_index=True)
    updated = models.DateTimeField(auto_now=True)


class InvoiceApiUsage(models.Model):
    folder = models.ForeignKey(LearningItem, null=True, on_delete=models.SET_NULL)
    service = models.CharField(max_length=16)
    estimate = models.DecimalField(max_digits=11, decimal_places=4)
    created = models.DateTimeField(auto_now_add=True, db_index=True)
