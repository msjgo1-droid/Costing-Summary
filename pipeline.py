"""parser.py 의 결과(스타일 정보 + 컬러웨이별 DateBlock 목록)를
summary_builder.SummaryRow 로 변환하는 연결 코드.

날짜/단계별로 컬럼을 늘리면 컬럼 수가 너무 많아지고 빈 칸이 많아지므로, 컬러웨이별로
가장 최근(날짜가 가장 늦은, 동점이면 EOC 리뷰 시트 우선, 그래도 동점이면 시트 탭이
더 왼쪽/최신인 쪽) 제출분 딱 하나만 SUMMARY의 한 줄에 반영한다. FOB/CM/MARGIN%은
내부(좌측)/오픈(우측) 값을 각각 따로 담는다.
"""
import datetime as dt

from summary_builder import SummaryRow
from parser import extract_stage


def _latest_sort_key(b):
    """'가장 최근' 블록을 고르기 위한 정렬 키. 날짜가 가장 늦은 것을 우선하고,
    날짜가 같으면 EOC(End of Costing 리뷰) 시트를 우선한다(같은 날짜의 일반
    제출 시트보다 리뷰/확정 단계가 나중이라는 의미이므로). 그래도 동점이면
    시트 탭 순서(sheet_order, 값이 클수록 더 왼쪽/최신)가 더 큰 쪽을 선택한다."""
    is_eoc = 1 if "EOC" in (b.sheet_name or "").upper() else 0
    return (b.date or dt.date.min, is_eoc, b.sheet_order)


def _pick_latest(blocks: list):
    """컬러웨이의 여러 블록 중 SUMMARY에 반영할 가장 최근 스냅샷 하나를 고른다.
    날짜가 있는 블록을 우선하고, 없으면 전체 블록 중에서 고른다."""
    dated = [b for b in blocks if b.date is not None and b.fob is not None]
    candidates = dated if dated else blocks
    if not candidates:
        return None
    return max(candidates, key=_latest_sort_key)


def _compose_remark(blocks: list) -> tuple[str, bool]:
    """CM 옆 노란색 REMARK + 단계별 변경점을 하나의 REMARK 텍스트로 합친다.
    반환: (remark_text, needs_review)
    """
    dated = [b for b in blocks if b.date is not None and b.fob is not None]
    if not dated:
        dated = blocks
    if not dated:
        return "", False

    needs_review = False
    lines = []

    latest = max(dated, key=_latest_sort_key)
    base_note = latest.remark.strip() if latest.remark else ""
    if base_note:
        lines.append(base_note)
        # 노란색 강조가 아니어도 REMARK 텍스트 자체는 그대로 사용하고,
        # 화면에 노출되는 문구는 남기지 않는다 (review_flags로만 내부 추적).
        if not latest.remark_is_yellow:
            needs_review = True
    else:
        needs_review = True
        lines.append("[검토 필요: REMARK 미검출]")

    for b in dated:
        if not b.diffs:
            continue
        date_txt = f"{b.date.month}/{b.date.day}" if b.date else b.sheet_name
        # CM 변경을 우선 노출, 그 다음 항목 최대 2개까지만
        cm_diffs = [d for d in b.diffs if d.upper().startswith("CM")]
        other_diffs = [d for d in b.diffs if not d.upper().startswith("CM")]
        picked = (cm_diffs + other_diffs)[:3]
        for d in picked:
            lines.append(f"[{date_txt}] {d}")

    return "\n".join(lines), needs_review


def submitted_to_summary_rows(style_info, blocks_by_colorway: dict, season_override: str = "") -> list:
    rows = []
    for colorway, blocks in blocks_by_colorway.items():
        latest = _pick_latest(blocks)
        remark_text, needs_review = _compose_remark(blocks)

        stage_label = extract_stage(latest.sheet_name) if latest else ""

        # 내부FOB는 원가 시트의 CBS 확정가 칸(좌측)이 아니라 'Net' 행(좌측/내부
        # 항목만 전부 합산한 값, CM 포함)에서 가져온다. CBS 확정가 칸(좌측)은
        # 파일 안에서 '=+P41'처럼 오픈쪽 값을 그대로 가져오는 수식으로 되어 있어
        # (미러링), 그 값을 내부FOB로 쓰면 내부FOB가 오픈FOB와 항상 똑같아져
        # 버려서 잘못된 값이 된다. 반면 'Net' 행은 오픈쪽을 참조하지 않는, 순수
        # 좌측(내부/제안) 항목들만 더한 값이라 이게 진짜 '내부FOB'다. ('Net' 행을
        # 못 찾은 예전 파일은 CBS 확정가 칸 값으로 대체한다.)
        cm_internal = latest.cm if latest else None
        fob_internal = None
        if latest is not None:
            fob_internal = latest.internal_net if latest.internal_net is not None else latest.fob

        # 오픈(우측) FOB/CM 값이 파일에 없는 경우, 내부 값으로 보완한다 (보통
        # 좌우가 같거나 오픈 쪽만 채워져 있는 템플릿도 있어서). 오픈 MARGIN%는
        # 원본 파일에 별도 셀 자체가 없어(계산 로직을 알 수 없어) 다루지 않는다.
        fob_open = None
        cm_open = None
        if latest is not None:
            fob_open = latest.fob_right if latest.fob_right is not None else fob_internal
            cm_open = latest.cm_right if latest.cm_right is not None else cm_internal

        # 내부MARGIN% = 1 - (내부FOB / 오픈FOB). 원본 파일의 실제 마진% 수식도
        # 이와 동일한 구조다 (예: '=1-(I40/P41)' - I40이 내부 Net(=내부FOB),
        # P41이 오픈FOB).
        margin_internal = None
        if fob_internal is not None and fob_open:
            margin_internal = 1 - (fob_internal / fob_open)
        elif latest is not None:
            margin_internal = latest.margin

        row = SummaryRow(
            season=season_override or style_info.season,
            style_no=style_info.style_no,
            colorway=colorway,
            description=style_info.description,
            stage=stage_label,
            fob_internal=fob_internal,
            cm_internal=cm_internal,
            margin_internal=margin_internal,
            fob_open=fob_open,
            cm_open=cm_open,
            remark=remark_text,
        )
        row.needs_review = needs_review  # type: ignore[attr-defined]
        rows.append(row)
    return rows
