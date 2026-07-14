from __future__ import annotations

from dataclasses import replace
from difflib import SequenceMatcher
from math import inf, isfinite
from typing import Any

from .models import Alignment, DiffSpan, DocumentBlock
from .text_utils import is_short_field_value, joined_block_text, normalize_text, tokenize_with_offsets


_GAP_COST = 0.47
_PAIR_THRESHOLD = 0.36
_MAX_DP_WINDOW = 160


def _ratio(left: str, right: str) -> float:
    if not left and not right:
        return 1.0
    return SequenceMatcher(None, left, right, autojunk=False).ratio()


def _token_set(text: str) -> set[str]:
    return {token.casefold() for token, _, _ in tokenize_with_offsets(normalize_text(text))}


def _jaccard(left: str, right: str) -> float:
    a, b = _token_set(left), _token_set(right)
    if not a and not b:
        return 1.0
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def _group_text(blocks: list[DocumentBlock], indices: tuple[int, ...]) -> str:
    return joined_block_text(blocks[index].text for index in indices)


def _trimmed_bounds(text: str) -> tuple[int, int]:
    start = 0
    end = len(text)
    while start < end and text[start].isspace():
        start += 1
    while end > start and text[end - 1].isspace():
        end -= 1
    return start, end


def _group_score(left: list[DocumentBlock], right: list[DocumentBlock]) -> float:
    left_text = joined_block_text(block.text for block in left)
    right_text = joined_block_text(block.text for block in right)
    left_compact = "".join(block.compact for block in left)
    right_compact = "".join(block.compact for block in right)
    text_ratio = _ratio(left_compact.casefold(), right_compact.casefold())
    token_overlap = _jaccard(left_text, right_text)

    left_kind = left[0].kind if left else ""
    right_kind = right[0].kind if right else ""
    kind_score = 1.0 if left_kind == right_kind else 0.0
    path_score = _ratio(left[0].path, right[0].path) if len(left) == len(right) == 1 else 0.0
    label_score = 0.0
    if len(left) == len(right) == 1 and left[0].label and right[0].label:
        label_score = _ratio(left[0].label.casefold(), right[0].label.casefold())

    score = (
        0.56 * text_ratio
        + 0.14 * token_overlap
        + 0.10 * kind_score
        + 0.10 * path_score
        + 0.10 * label_score
    )

    if len(left) == len(right) == 1 and left[0].path == right[0].path:
        score = max(score, 0.88)
    if label_score >= 0.9:
        score = max(score, 0.82)
    if left_compact and left_compact == right_compact:
        score = 1.0
    return min(score, 1.0)


def _linear_fallback(
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
    left_offset: int,
    right_offset: int,
    segment_id: str,
) -> list[Alignment]:
    result: list[Alignment] = []
    paired = min(len(left_blocks), len(right_blocks))
    for index in range(paired):
        score = _group_score([left_blocks[index]], [right_blocks[index]])
        if score >= _PAIR_THRESHOLD or left_blocks[index].path == right_blocks[index].path:
            relation = "same" if left_blocks[index].compact == right_blocks[index].compact else "modify"
            result.append(
                Alignment(
                    (left_offset + index,),
                    (right_offset + index,),
                    relation,
                    score,
                    "large_window_linear",
                    segment_id,
                )
            )
        else:
            result.append(Alignment((left_offset + index,), (), "delete", 0.7, "large_window_delete", segment_id))
            result.append(Alignment((), (right_offset + index,), "add", 0.7, "large_window_add", segment_id))
    for index in range(paired, len(left_blocks)):
        result.append(Alignment((left_offset + index,), (), "delete", 0.8, "large_window_delete", segment_id))
    for index in range(paired, len(right_blocks)):
        result.append(Alignment((), (right_offset + index,), "add", 0.8, "large_window_add", segment_id))
    return result


def _align_window(
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
    *,
    left_offset: int,
    right_offset: int,
    segment_id: str,
) -> list[Alignment]:
    n, m = len(left_blocks), len(right_blocks)
    if not n:
        return [Alignment((), (right_offset + j,), "add", 0.95, "unmatched_right", segment_id) for j in range(m)]
    if not m:
        return [Alignment((left_offset + i,), (), "delete", 0.95, "unmatched_left", segment_id) for i in range(n)]
    if n > _MAX_DP_WINDOW or m > _MAX_DP_WINDOW or n * m > 12_000:
        return _linear_fallback(left_blocks, right_blocks, left_offset, right_offset, segment_id)

    costs = [[inf] * (m + 1) for _ in range(n + 1)]
    previous: list[list[tuple[int, int, str, int, int, float] | None]] = [
        [None] * (m + 1) for _ in range(n + 1)
    ]
    costs[0][0] = 0.0
    transitions = ((1, 1), (1, 2), (2, 1), (2, 2))

    for i in range(n + 1):
        for j in range(m + 1):
            current = costs[i][j]
            if current == inf:
                continue
            if i < n and current + _GAP_COST < costs[i + 1][j]:
                costs[i + 1][j] = current + _GAP_COST
                previous[i + 1][j] = (i, j, "delete", 1, 0, 0.0)
            if j < m and current + _GAP_COST < costs[i][j + 1]:
                costs[i][j + 1] = current + _GAP_COST
                previous[i][j + 1] = (i, j, "add", 0, 1, 0.0)

            for left_count, right_count in transitions:
                if i + left_count > n or j + right_count > m:
                    continue
                score = _group_score(
                    left_blocks[i : i + left_count],
                    right_blocks[j : j + right_count],
                )
                force_context_pair = (
                    left_count == right_count == 1
                    and n == m
                )
                if score < _PAIR_THRESHOLD and not force_context_pair:
                    continue
                if force_context_pair:
                    score = max(score, 0.45)
                extra_group_penalty = 0.08 * (left_count + right_count - 2)
                pair_cost = 1.0 - score + extra_group_penalty
                ni, nj = i + left_count, j + right_count
                if current + pair_cost < costs[ni][nj]:
                    costs[ni][nj] = current + pair_cost
                    previous[ni][nj] = (i, j, "pair", left_count, right_count, score)

    result: list[Alignment] = []
    i, j = n, m
    while i or j:
        step = previous[i][j]
        if step is None:
            if i:
                result.append(Alignment((left_offset + i - 1,), (), "delete", 0.5, "dp_recovery", segment_id))
                i -= 1
            else:
                result.append(Alignment((), (right_offset + j - 1,), "add", 0.5, "dp_recovery", segment_id))
                j -= 1
            continue
        pi, pj, operation, left_count, right_count, score = step
        if operation == "delete":
            result.append(Alignment((left_offset + pi,), (), "delete", 0.9, "sequence_gap", segment_id))
        elif operation == "add":
            result.append(Alignment((), (right_offset + pj,), "add", 0.9, "sequence_gap", segment_id))
        else:
            left_indices = tuple(range(left_offset + pi, left_offset + pi + left_count))
            right_indices = tuple(range(right_offset + pj, right_offset + pj + right_count))
            left_compact = "".join(left_blocks[k].compact for k in range(pi, pi + left_count))
            right_compact = "".join(right_blocks[k].compact for k in range(pj, pj + right_count))
            relation = "same" if left_compact == right_compact else "modify"
            result.append(Alignment(left_indices, right_indices, relation, score, "sequence_pair", segment_id))
        i, j = pi, pj

    result.reverse()
    return result


def _review_window_if_needed(
    reviewer: Any,
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
    proposed: list[Alignment],
    *,
    left_offset: int,
    right_offset: int,
    segment_id: str,
) -> list[Alignment]:
    if reviewer is None or not left_blocks or not right_blocks:
        return proposed
    ambiguous = any(
        alignment.relation in {"add", "delete"}
        or (alignment.relation == "modify" and alignment.confidence < 0.72)
        for alignment in proposed
    )
    if not ambiguous or len(left_blocks) + len(right_blocks) > 20:
        return proposed

    try:
        resolution = reviewer.resolve_window(left_blocks, right_blocks, proposed)
    except Exception:
        return proposed
    groups = resolution.get("groups", []) if isinstance(resolution, dict) else []
    if not isinstance(groups, list) or not groups:
        return proposed

    left_by_id = {block.block_id: left_offset + index for index, block in enumerate(left_blocks)}
    right_by_id = {block.block_id: right_offset + index for index, block in enumerate(right_blocks)}
    used_left: set[int] = set()
    used_right: set[int] = set()
    reviewed: list[Alignment] = []

    for group in groups:
        if not isinstance(group, dict):
            return proposed
        left_ids = group.get("left_ids")
        right_ids = group.get("right_ids")
        if (
            not isinstance(left_ids, list)
            or not isinstance(right_ids, list)
            or not left_ids
            or not right_ids
            or not all(isinstance(value, str) for value in left_ids + right_ids)
            or len(left_ids) != len(set(left_ids))
            or len(right_ids) != len(set(right_ids))
            or group.get("relation") not in {"same", "modify"}
        ):
            return proposed
        try:
            left_indices = tuple(left_by_id[value] for value in left_ids)
            right_indices = tuple(right_by_id[value] for value in right_ids)
        except KeyError:
            return proposed
        if used_left.intersection(left_indices) or used_right.intersection(right_indices):
            return proposed
        used_left.update(left_indices)
        used_right.update(right_indices)
        left_text = _group_text(left_blocks, tuple(index - left_offset for index in left_indices))
        right_text = _group_text(right_blocks, tuple(index - right_offset for index in right_indices))
        relation = "same" if normalize_text(left_text) == normalize_text(right_text) else "modify"
        try:
            confidence = float(group.get("confidence", 0.8))
        except (TypeError, ValueError):
            return proposed
        if not isfinite(confidence) or not 0.0 <= confidence <= 1.0:
            return proposed
        reviewed.append(
            Alignment(
                left_indices,
                right_indices,
                relation,
                confidence,
                "llm_review",
                segment_id,
                True,
            )
        )

    for index in range(left_offset, left_offset + len(left_blocks)):
        if index not in used_left:
            reviewed.append(Alignment((index,), (), "delete", 0.8, "llm_unmatched_left", segment_id, True))
    for index in range(right_offset, right_offset + len(right_blocks)):
        if index not in used_right:
            reviewed.append(Alignment((), (index,), "add", 0.8, "llm_unmatched_right", segment_id, True))

    reviewed.sort(
        key=lambda item: (
            item.left_indices[0] if item.left_indices else left_offset + len(left_blocks),
            item.right_indices[0] if item.right_indices else right_offset + len(right_blocks),
        )
    )
    return reviewed


def _consolidate_exact_moves(
    alignments: list[Alignment],
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
) -> list[Alignment]:
    deletes: dict[str, list[int]] = {}
    adds: dict[str, list[int]] = {}
    for position, alignment in enumerate(alignments):
        if alignment.relation == "delete" and len(alignment.left_indices) == 1:
            key = left_blocks[alignment.left_indices[0]].compact
            if key:
                deletes.setdefault(key, []).append(position)
        elif alignment.relation == "add" and len(alignment.right_indices) == 1:
            key = right_blocks[alignment.right_indices[0]].compact
            if key:
                adds.setdefault(key, []).append(position)

    replacements: dict[int, Alignment] = {}
    removed: set[int] = set()
    for key in deletes.keys() & adds.keys():
        if len(deletes[key]) != 1 or len(adds[key]) != 1:
            continue
        delete_pos, add_pos = deletes[key][0], adds[key][0]
        delete_alignment, add_alignment = alignments[delete_pos], alignments[add_pos]
        replacements[min(delete_pos, add_pos)] = Alignment(
            delete_alignment.left_indices,
            add_alignment.right_indices,
            "same",
            0.98,
            "moved_exact",
            delete_alignment.segment_id or add_alignment.segment_id,
        )
        removed.update({delete_pos, add_pos})

    result: list[Alignment] = []
    for position, alignment in enumerate(alignments):
        if position in replacements:
            result.append(replacements[position])
        if position not in removed:
            result.append(alignment)
    return result


def _structure_id(block: DocumentBlock) -> tuple[str, str, str]:
    return block.part, block.kind, block.path


def _retarget_repeated_occurrences(
    alignments: list[Alignment],
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
) -> list[Alignment]:
    """Use exact OOXML paths to resolve SequenceMatcher's repeated-text ties."""

    result = list(alignments)
    # Rebuild after each swap: the carried gap can unlock the next link in a
    # repeated chain, while a non-unique exact-path candidate remains untouched.
    while True:
        delete_targets: dict[tuple[str, tuple[str, str, str]], list[int]] = {}
        add_targets: dict[tuple[str, tuple[str, str, str]], list[int]] = {}
        for position, same in enumerate(result):
            if (
                same.relation != "same"
                or len(same.left_indices) != 1
                or len(same.right_indices) != 1
            ):
                continue
            same_left = left_blocks[same.left_indices[0]]
            same_right = right_blocks[same.right_indices[0]]
            if _structure_id(same_left) == _structure_id(same_right):
                continue
            if same_right.path:
                delete_targets.setdefault(
                    (same_left.compact, _structure_id(same_right)), []
                ).append(position)
            if same_left.path:
                add_targets.setdefault(
                    (same_right.compact, _structure_id(same_left)), []
                ).append(position)

        swapped = False
        for gap_position, gap in enumerate(result):
            if gap.relation == "delete" and len(gap.left_indices) == 1:
                gap_left = left_blocks[gap.left_indices[0]]
                candidates = delete_targets.get((gap_left.compact, _structure_id(gap_left)), [])
                if gap_left.path and len(candidates) == 1:
                    same_position = candidates[0]
                    same = result[same_position]
                    result[same_position] = replace(same, left_indices=gap.left_indices)
                    result[gap_position] = replace(gap, left_indices=same.left_indices)
                    swapped = True
                    break
            elif gap.relation == "add" and len(gap.right_indices) == 1:
                gap_right = right_blocks[gap.right_indices[0]]
                candidates = add_targets.get((gap_right.compact, _structure_id(gap_right)), [])
                if gap_right.path and len(candidates) == 1:
                    same_position = candidates[0]
                    same = result[same_position]
                    result[same_position] = replace(same, right_indices=gap.right_indices)
                    result[gap_position] = replace(gap, right_indices=same.right_indices)
                    swapped = True
                    break
        if not swapped:
            return result


def _is_local_structural_replacement(
    alignments: list[Alignment],
    delete_position: int,
    add_position: int,
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
) -> bool:
    delete = alignments[delete_position]
    add = alignments[add_position]
    if abs(delete_position - add_position) == 1:
        return True
    if delete.segment_id and delete.segment_id == add.segment_id:
        return True

    deleted_compact = left_blocks[delete.left_indices[0]].compact
    between = alignments[min(delete_position, add_position) + 1 : max(delete_position, add_position)]
    return bool(between) and all(
        item.relation == "same"
        and len(item.left_indices) == len(item.right_indices) == 1
        and left_blocks[item.left_indices[0]].compact == deleted_compact
        and right_blocks[item.right_indices[0]].compact == deleted_compact
        and _structure_id(left_blocks[item.left_indices[0]])
        == _structure_id(right_blocks[item.right_indices[0]])
        for item in between
    )


def _consolidate_structural_replacements(
    alignments: list[Alignment],
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
) -> list[Alignment]:
    """Join a local delete/add split only when both identify the exact OOXML node."""

    deletes: dict[tuple[str, str, str], list[int]] = {}
    adds: dict[tuple[str, str, str], list[int]] = {}
    for position, alignment in enumerate(alignments):
        if alignment.relation == "delete" and len(alignment.left_indices) == 1:
            block = left_blocks[alignment.left_indices[0]]
            if block.path:
                deletes.setdefault(_structure_id(block), []).append(position)
        elif alignment.relation == "add" and len(alignment.right_indices) == 1:
            block = right_blocks[alignment.right_indices[0]]
            if block.path:
                adds.setdefault(_structure_id(block), []).append(position)

    replacements: dict[int, Alignment] = {}
    removed: set[int] = set()
    for structure_id in deletes.keys() & adds.keys():
        if len(deletes[structure_id]) != 1 or len(adds[structure_id]) != 1:
            continue
        delete_position = deletes[structure_id][0]
        add_position = adds[structure_id][0]
        delete = alignments[delete_position]
        add = alignments[add_position]
        left = left_blocks[delete.left_indices[0]]
        right = right_blocks[add.right_indices[0]]
        if left.compact == right.compact or not _is_local_structural_replacement(
            alignments, delete_position, add_position, left_blocks, right_blocks
        ):
            continue
        replacements[min(delete_position, add_position)] = Alignment(
            delete.left_indices,
            add.right_indices,
            "modify",
            _group_score([left], [right]),
            "structural_replacement",
            delete.segment_id or add.segment_id,
            delete.reviewed_by_llm or add.reviewed_by_llm,
        )
        removed.update({delete_position, add_position})

    result: list[Alignment] = []
    for position, alignment in enumerate(alignments):
        if position in replacements:
            result.append(replacements[position])
        if position not in removed:
            result.append(alignment)
    return result


def match_blocks(
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
    *,
    reviewer: Any = None,
) -> list[Alignment]:
    matcher = SequenceMatcher(
        None,
        [block.normalized for block in left_blocks],
        [block.normalized for block in right_blocks],
        autojunk=False,
    )
    alignments: list[Alignment] = []
    for segment_number, (tag, i1, i2, j1, j2) in enumerate(matcher.get_opcodes()):
        segment_id = f"segment-{segment_number}"
        if tag == "equal":
            for left_index, right_index in zip(range(i1, i2), range(j1, j2)):
                alignments.append(
                    Alignment((left_index,), (right_index,), "same", 1.0, "exact_sequence", segment_id)
                )
            continue
        proposed = _align_window(
            left_blocks[i1:i2],
            right_blocks[j1:j2],
            left_offset=i1,
            right_offset=j1,
            segment_id=segment_id,
        )
        alignments.extend(
            _review_window_if_needed(
                reviewer,
                left_blocks[i1:i2],
                right_blocks[j1:j2],
                proposed,
                left_offset=i1,
                right_offset=j1,
                segment_id=segment_id,
            )
        )
    alignments = _retarget_repeated_occurrences(alignments, left_blocks, right_blocks)
    alignments = _consolidate_structural_replacements(alignments, left_blocks, right_blocks)
    return _consolidate_exact_moves(alignments, left_blocks, right_blocks)


def build_diff_spans(
    alignment: Alignment,
    left_blocks: list[DocumentBlock],
    right_blocks: list[DocumentBlock],
) -> list[DiffSpan]:
    left_text = _group_text(left_blocks, alignment.left_indices)
    right_text = _group_text(right_blocks, alignment.right_indices)

    if alignment.relation == "same":
        left_start, left_end = _trimmed_bounds(left_text)
        right_start, right_end = _trimmed_bounds(right_text)
        return [
            DiffSpan(
                "same",
                left_text[left_start:left_end],
                right_text[right_start:right_end],
                left_start,
                left_end,
                right_start,
                right_end,
            )
        ]
    if alignment.relation == "add":
        right_start, right_end = _trimmed_bounds(right_text)
        return [DiffSpan("add", "", right_text[right_start:right_end], 0, 0, right_start, right_end)]
    if alignment.relation == "delete":
        left_start, left_end = _trimmed_bounds(left_text)
        return [DiffSpan("delete", left_text[left_start:left_end], "", left_start, left_end, 0, 0)]

    similarity = _ratio(normalize_text(left_text), normalize_text(right_text))
    if (
        len(alignment.left_indices) != 1
        or len(alignment.right_indices) != 1
        or (max(len(left_text), len(right_text)) > 320 and similarity < 0.58)
    ):
        if normalize_text(left_text) == normalize_text(right_text):
            return []
        left_start, left_end = _trimmed_bounds(left_text)
        right_start, right_end = _trimmed_bounds(right_text)
        return [
            DiffSpan(
                "modify_paragraph",
                left_text[left_start:left_end],
                right_text[right_start:right_end],
                left_start,
                left_end,
                right_start,
                right_end,
            )
        ]

    if is_short_field_value(left_text) and is_short_field_value(right_text):
        left_start, left_end = _trimmed_bounds(left_text)
        right_start, right_end = _trimmed_bounds(right_text)
        return [
            DiffSpan(
                "modify",
                left_text[left_start:left_end],
                right_text[right_start:right_end],
                left_start,
                left_end,
                right_start,
                right_end,
            )
        ]

    left_tokens = tokenize_with_offsets(left_text)
    right_tokens = tokenize_with_offsets(right_text)
    sequence = SequenceMatcher(
        None,
        [token for token, _, _ in left_tokens],
        [token for token, _, _ in right_tokens],
        autojunk=False,
    )
    spans: list[DiffSpan] = []
    for tag, i1, i2, j1, j2 in sequence.get_opcodes():
        if tag == "equal":
            continue
        left_start = left_tokens[i1][1] if i1 < len(left_tokens) else len(left_text)
        left_end = left_tokens[i2 - 1][2] if i2 > i1 else left_start
        right_start = right_tokens[j1][1] if j1 < len(right_tokens) else len(right_text)
        right_end = right_tokens[j2 - 1][2] if j2 > j1 else right_start
        left_value = left_text[left_start:left_end]
        right_value = right_text[right_start:right_end]
        diff_type = "modify"
        if tag == "insert":
            diff_type = "add"
        elif tag == "delete":
            diff_type = "delete"
        spans.append(
            DiffSpan(
                diff_type,  # type: ignore[arg-type]
                left_value,
                right_value,
                left_start,
                left_end,
                right_start,
                right_end,
            )
        )
    return spans
