def solve(value):
    marked_ids = {}
    for rec in value:
        if rec['marked']:
            marked_ids[rec['id']] = True
        elif rec['id'] not in marked_ids:
            marked_ids[rec['id']] = False
    total = len(marked_ids)
    marked = sum((1 for v in marked_ids.values() if v))
    unmarked = total - marked
    return {'total': total, 'marked': marked, 'unmarked': unmarked}
