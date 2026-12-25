from django.contrib.auth.backends import ModelBackend
from django.contrib.auth import get_user_model


class CabinBackend(ModelBackend):
    def user_can_authenticate(self, user):
        return (not user.removed_at and user.registration_status == user.RegistrationStatus.APPROVED
                and super().user_can_authenticate(user))

    def get_user(self, user_id):
        user = super().get_user(user_id)
        return None if user and user.activation_due else user

    def authenticate(self, request, username=None, password=None, **kwargs):
        User = get_user_model()
        try:
            user = User.objects.get(username_key=(username or '').strip().casefold())
        except User.DoesNotExist:
            User().set_password(password or '')  # Keep an unknown-user request on the hashing path.
            return None
        if not user.check_password(password or ''):
            return None
        if request is not None:
            request.registration_status = user.registration_status
        return user if self.user_can_authenticate(user) else None
