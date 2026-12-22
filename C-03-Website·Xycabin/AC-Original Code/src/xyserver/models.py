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

    def save(self, *args, **kwargs):
        self.username = self.username.strip()
        self.username_key = self.username.casefold()
        self.email = self.email.strip().lower()
        self.email_key = self.email or None
        super().save(*args, **kwargs)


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
    protected = models.BooleanField(default=False)

    class Meta:
        ordering = ['position', 'id']


class ResourceGroup(models.Model):
    category = models.ForeignKey(Category, on_delete=models.CASCADE, related_name='resource_groups')
    name = models.CharField(max_length=60)
    position = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['position', 'id']
        constraints = [models.UniqueConstraint(fields=['category', 'name'], name='resource_group_unique_name')]


class Resource(DownloadPolicy):
    slug = models.SlugField(max_length=64, unique=True)
    category = models.ForeignKey(Category, on_delete=models.PROTECT, related_name='resources')
    group = models.ForeignKey(ResourceGroup, null=True, blank=True, on_delete=models.SET_NULL)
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


class SiteVisit(models.Model):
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


class LearningItem(DownloadPolicy):
    class Kind(models.TextChoices):
        FOLDER = 'folder', '文件夹'
        FILE = 'file', '文件'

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
