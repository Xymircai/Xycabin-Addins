class NoStoreAPI:
    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        response = self.get_response(request)
        if request.path.startswith('/api/'):
            response['Cache-Control'] = 'no-store'
            response['X-Content-Type-Options'] = 'nosniff'
        from .file_offload import offload
        offload(request, response)
        return response
