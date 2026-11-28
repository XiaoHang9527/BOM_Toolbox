class MissingOptionalDependencyError(ImportError):
    pass


class _MissingRequests:
    class exceptions:
        RequestException = MissingOptionalDependencyError

    def _raise(self, *args, **kwargs):
        raise MissingOptionalDependencyError("缺少 requests 库，在线更新功能不可用。BOM 本地处理功能不受影响。")

    get = _raise
    head = _raise
    post = _raise


requests = _MissingRequests()


class _SimpleVersion:
    @staticmethod
    def parse(value):
        parts = []
        for part in str(value).lstrip("vV").replace("-", ".").split("."):
            number = ""
            for char in part:
                if char.isdigit():
                    number += char
                else:
                    break
            parts.append(int(number or 0))
        return tuple(parts)


version = _SimpleVersion()
