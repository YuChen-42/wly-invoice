"""Match business records within duplicate sources and initialize their inclusion."""

from collections import Counter, defaultdict
from decimal import Decimal
from itertools import combinations

from business import IMAGE_KINDS
from invoice import PARSE_KINDS, duplicate_partitions
from workbook import INCLUDE, detail_records, record_id


def image_matches(left, right):
    def boundaries(rows):
        counts = Counter(row.get('boundary') for _, row in rows if row)
        return {row['boundary']: index for index, row in rows
                if row and row.get('boundary') and counts[row['boundary']] == 1}

    known_left, known_right = boundaries(left), boundaries(right)
    matches = {(known_left[key], known_right[key]) for key in known_left.keys() & known_right.keys()}
    inferred = set()
    if len(left) == len(right) and all(a == b for a, b in matches):
        if any(first and second and first.get('boundary') and second.get('boundary')
               and first['boundary'] != second['boundary'] for (_, first), (_, second) in zip(left, right)):
            return matches, inferred
        for (a, first), (b, second) in zip(left, right):
            if first is None or second is None:
                continue
            first_boundary, second_boundary = first.get('boundary'), second.get('boundary')
            if ((not first_boundary or first_boundary in known_left)
                    and (not second_boundary or second_boundary in known_right)
                    and not (first_boundary and second_boundary)):
                inferred.add((a, b))
    return matches, inferred


def connected(neighbors):
    seen = set()
    for key in neighbors:
        if key in seen:
            continue
        component = {key}
        stack = [key]
        while stack:
            new = neighbors[stack.pop()] - component
            component.update(new)
            stack.extend(new)
        seen.update(component)
        yield component


def components(members, records, prior_groups):
    if members[0]['kind'] == 'invoice':
        return [[(entry['id'], 1) for entry in members]]

    exact = defaultdict(set)
    inferred = []
    for left, right in combinations(members, 2):
        a, b = left['id'], right['id']
        matches, candidates = image_matches(records[a], records[b])
        for i, j in matches:
            exact[a, i].add((b, j))
            exact[b, j].add((a, i))
        if left['kind'] == right['kind']:
            inferred.extend(((a, i), (b, j)) for i, j in candidates)
    former = defaultdict(list)
    for entry in members:
        source = entry['id']
        for index, row in records[source]:
            if row and (group := prior_groups.get(record_id(entry, index))):
                former[group].append((source, index))
    for keys in former.values():
        for a, b in zip(keys, keys[1:]):
            exact[a].add(b)
            exact[b].add(a)
    neighbors = defaultdict(set, {key: set(values) for key, values in exact.items()})
    for a, b in inferred:
        neighbors[a].add(b)
        neighbors[b].add(a)
    matched = []
    for component in connected(neighbors):
        sources = {source for source, _ in component}
        boundaries = {records[source][index - 1][1].get('boundary') for source, index in component}
        if len(sources) == len(component) and len(boundaries - {None, ''}) <= 1:
            matched.append(component)
        else:
            # Ambiguous positional links must not erase definite matches.
            matched.extend(connected({key: exact[key] for key in component if key in exact}))
    return matched


def parsing_differences(rows, kind):
    fields = (('number', '票据号码'), ('items', '项目名称'), ('amount', '价税合计')) if kind == 'invoice' else (
        ('merchant', '店铺名称'), ('products', '商品名称'), ('amount', '实付金额'),
        ('platform', '平台'), ('kind', '解析通道'))

    def value(row, field):
        item = row.get(field)
        return Decimal(item) if field == 'amount' and item is not None else item

    return [f'{label}识别不一致' for field, label in fields
            if any(value(row, field) != value(rows[0], field) for row in rows[1:])]


def previous_batch(history):
    if 'last_batch' in history:
        return history['last_batch']
    legacy_batches = {entry['incremental_batch'] for entry in history['files']
                      if entry.get('kind') in PARSE_KINDS and entry.get('incremental_batch')}
    known = max((entry.get('batch_number', 0) for entry in history['files']), default=0)
    return max(1 + len(legacy_batches), known)


def assign_records(result, *, history=None):
    old_files = history['files'] if history else []
    old_ids = {entry['id'] for entry in old_files}
    old_groups = history.get('record_groups', []) if history else []
    used_ids = set()
    next_group = history.get('last_record_group', 0) if history else 0
    next_group = max(next_group, max((int(group['id'][4:]) for group in old_groups), default=0))
    prior_groups = {identifier: group['id'] for group in old_groups for identifier in group['members']}
    entries = {entry['id']: entry for entry in result['files'] if entry.get('kind') in PARSE_KINDS}
    rows = {source: [(index, order) for index, order, _ in detail_records(entry)]
            for source, entry in entries.items()}
    last_batch = previous_batch(history) if history else 0
    added = entries.keys() - old_ids
    if added:
        last_batch += 1
    result['last_batch'] = last_batch
    for source, entry in entries.items():
        if source in added:
            entry['batch_number'] = last_batch
        entry['record_duplicates'] = {}

    groups = []
    warnings = []
    for members in duplicate_partitions(result['files']):
        kind = 'invoice' if members[0]['kind'] == 'invoice' else 'screenshot'
        historical_sources = {entry['id'] for entry in members} & old_ids
        for entry in members:
            if entry['kind'] in IMAGE_KINDS:
                entry['record_duplicates'] = {
                    str(index): {'issue': '重复来源的记录无法可靠对应，待核实', 'include': False}
                    for index, _ in rows[entry['id']]
                }
        # Source IDs are allocated in batch and source order, independent of saved Excel sorting.
        ordered = sorted((sorted(keys, key=lambda pair: (int(pair[0][4:]), pair[1]))
                          for keys in components(members, rows, prior_groups)),
                         key=lambda keys: (int(keys[0][0][4:]), keys[0][1]))
        for keys in ordered:
            identities = [record_id(entries[source], index) for source, index in keys]
            identifier = next((prior_groups[rid] for rid in identities
                               if rid in prior_groups and prior_groups[rid] not in used_ids), None)
            if identifier is None:
                next_group += 1
                identifier = f'DUP-{next_group:03}'
            used_ids.add(identifier)
            values = [entries[source] if kind == 'invoice' else
                      {**rows[source][index - 1][1], 'platform': entries[source]['platform'],
                       'kind': entries[source]['kind']}
                      for source, index in keys]
            reasons = parsing_differences(values, kind)
            groups.append({'id': identifier, 'kind': kind, 'members': identities, 'record_count': len(keys),
                           'sources': [entries[source]['path'] for source, _ in keys], 'conflict_reasons': reasons})
            historical = [rid for (source, index), rid in zip(keys, identities)
                          if source in old_ids and entries[source].get('edits', {}).get(
                              str(index), {}).get('values', {}).get(INCLUDE) is True]
            if len(historical) > 1:
                warnings.append(f'{identifier} 保留历史计入选择，无法自动判断：{", ".join(historical)}')
            issue = '解析差异：' + '、'.join(reasons) if reasons else None
            if historical_sources and not any(member in historical_sources for member, _ in keys):
                issue = '与历史重复来源的记录无法可靠对应，待核实' + (f'；{issue}' if issue else '')
            for position, (source, index) in enumerate(keys):
                entries[source]['record_duplicates'][str(index)] = {
                    'group': identifier, 'include': position == 0 and not historical_sources,
                    **({'issue': issue} if issue else {}),
                }
    if warnings:
        result['inheritance_warnings'] = warnings
    result['record_groups'] = groups
    result['last_record_group'] = next_group
