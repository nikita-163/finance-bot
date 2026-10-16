def is_allowed(user_id: int | None, allowed_user_id: int) -> bool:
    return user_id is not None and user_id == allowed_user_id
