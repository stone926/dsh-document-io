class DocumentError(Exception):
    def __init__(self, code, message, stage="inspect", retryable=False, *, reason=None, backend=None):
        super().__init__(message)
        self.code, self.stage, self.retryable = code, stage, retryable
        self.reason, self.backend = reason, backend

    def as_dict(self):
        value = dict(code=self.code, message=str(self), stage=self.stage, retryable=self.retryable)
        if self.reason:
            value["reason"] = self.reason
        if self.backend:
            value["backend"] = self.backend
        if getattr(self, "failed_page", None) is not None:
            value["failedPage"] = self.failed_page
        if getattr(self, "checked_pages", None) is not None:
            value["checkedPages"] = self.checked_pages
        return value
