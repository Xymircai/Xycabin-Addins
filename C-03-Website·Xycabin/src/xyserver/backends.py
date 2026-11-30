from django.contrib.auth.backends import ModelBackend
from django.contrib.auth import get_user_model


class CabinBackend(ModelBackend):
    def authenticate(self, request, username=None, password=None, **kwargs):
        User = get_user_model()
        try:
            user = User.objects.get(username_key=(username or '').strip().casefold())
        except User.DoesNotExist:
            User().set_password(password or '')  # Keep an unknown-user request on the hashing path.
            return None
        return user if user.check_password(password or '') and self.user_can_authenticate(user) else None
