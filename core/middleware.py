from django.shortcuts import redirect
from django.urls import reverse

class LoginRequiredMiddleware:
    """Перенаправляет неавторизованных пользователей на страницу логина."""
    
    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        # Если пользователь не авторизован и пытается зайти НЕ на страницу логина
        if not request.user.is_authenticated:
            # Список путей, которые доступны без логина
            allowed_paths = [
                reverse('login'), 
                '/admin/', # Админка Django сама защищена, но пусть будет
                '/api/',   # <-- НОВАЯ СТРОКА: API уведомлений (сам проверяет авторизацию)
            ]
            
            # Если путь не в списке разрешенных и это не медиа/статика
            if not any(request.path.startswith(path) for path in allowed_paths):
                if not request.path.startswith('/static/') and not request.path.startswith('/media/'):
                    return redirect('login')

        response = self.get_response(request)
        return response