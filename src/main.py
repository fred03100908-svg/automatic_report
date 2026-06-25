from pathlib import Path
from numbers import Number
import json

import pandas as pd
import win32com.client as win32


# ==============================
# 기본 경로 설정
# ==============================

BASE_DIR = Path(__file__).resolve().parents[1]

DATA_DIR = BASE_DIR / "data"
TEMPLATE_DIR = BASE_DIR / "templates"
OUTPUT_DIR = BASE_DIR / "output"

SHEET_BASIC = "입력1(학교시설명 등 기본사항 입력) 보고서1,2"
SHEET_REPORT3 = "보고서3"


# ==============================
# 공통 함수
# ==============================

def clean(value):
    """NaN 값을 빈 문자열로 바꾸고, 줄바꿈을 정리하는 함수"""
    if pd.isna(value):
        return ""

    if isinstance(value, Number):
        if float(value).is_integer():
            return str(int(value))
        return str(value)

    return str(value).replace("\n", " ").strip()


def get_cell(df, row, col):
    """엑셀 특정 셀 값을 안전하게 가져오는 함수, row/col은 0부터 시작"""
    try:
        return clean(df.iloc[row, col])
    except Exception:
        return ""


def find_excel_file():
    """data 폴더에서 xlsm 파일을 자동으로 찾는 함수"""
    files = list(DATA_DIR.glob("*.xlsm"))

    if not files:
        files = list(DATA_DIR.glob("*.xlsx"))

    if not files:
        return None

    return files[0]


def find_template_file(suffix):
    """
    templates 폴더에서 A/B 템플릿 찾기.
    예:
    - template_A.hwp
    - template_B.hwp
    - 번호.지역_00학교 보고서 (측정날짜) -A.hwp
    - 번호.지역_00학교 보고서 (측정날짜) -B.hwp
    """

    simple_name = TEMPLATE_DIR / f"template_{suffix}.hwp"
    if simple_name.exists():
        return simple_name

    for file_path in TEMPLATE_DIR.glob("*.hwp"):
        stem = file_path.stem.strip()

        if stem.endswith(f"-{suffix}") or stem.endswith(f" -{suffix}"):
            return file_path

    return None


# ==============================
# 엑셀 데이터 추출
# ==============================

def extract_basic_info(df):
    """입력1 시트에서 학교 기본정보 및 측정조건 추출"""

    basic_info = {
        "학교명": get_cell(df, 1, 2),
        "교장": get_cell(df, 1, 7),

        "소재지": get_cell(df, 2, 2),

        "설립구분": get_cell(df, 3, 2),
        "교실수_일반": get_cell(df, 3, 8),
        "교실수_특별": get_cell(df, 3, 10),

        "전화번호": get_cell(df, 4, 2),
        "FAX번호": get_cell(df, 4, 7),

        "먹는물": get_cell(df, 5, 9),
        "저수조": get_cell(df, 6, 9),
        "정수기": get_cell(df, 7, 9),

        "급식시설_조리실": get_cell(df, 8, 2),
        "급식시설_조리실_여부": get_cell(df, 8, 3),
        "급식시설_식당": get_cell(df, 8, 4),
        "급식시설_식당_여부": get_cell(df, 8, 5),
        "체육장": get_cell(df, 8, 8),

        "체육관": get_cell(df, 9, 2),
        "체육관_수": get_cell(df, 9, 3),
        "강당": get_cell(df, 9, 4),
        "강당_수": get_cell(df, 9, 5),
        "기숙사": get_cell(df, 9, 8),
        "신축년도": get_cell(df, 9, 10),

        "측정일자": get_cell(df, 12, 2),
        "측정시간": get_cell(df, 12, 8),
        "측정장소": get_cell(df, 13, 2),
        "측정기관": get_cell(df, 14, 3),
        "측정자": get_cell(df, 14, 8),

        "온도": get_cell(df, 16, 2),
        "습도": get_cell(df, 16, 3),
        "기압": get_cell(df, 16, 4),
        "소음": get_cell(df, 16, 5),
        "CO2": get_cell(df, 16, 6),
        "PM10": get_cell(df, 16, 7),
        "PM2.5": get_cell(df, 16, 8),
        "오존": get_cell(df, 16, 9),
        "환기장치": get_cell(df, 16, 10),
    }

    return basic_info


def extract_report3_results(df):
    """보고서3 시트에서 측정결과 데이터 추출"""

    results = []

    df = df.copy()

    # 병합셀 때문에 측정항목이 첫 줄에만 있으므로 아래 행까지 채움
    df[0] = df[0].ffill()

    # 실제 데이터는 4행부터 시작
    data_rows = df.iloc[4:]

    for _, row in data_rows.iterrows():
        item = clean(row[0])
        location = clean(row[1])
        time = clean(row[2])
        count = clean(row[3])
        min_value = clean(row[4])
        max_value = clean(row[5])
        avg_value = clean(row[6])
        standard = clean(row[7])
        result = clean(row[8])
        method = clean(row[14])

        # 빈 줄 또는 "-" 줄 제외
        if location == "" or location == "-":
            continue

        results.append({
            "측정항목": item,
            "검사장소": location,
            "검사시간": time,
            "횟수": count,
            "최소": min_value,
            "최대": max_value,
            "평균": avg_value,
            "유지기준": standard,
            "평가결과": result,
            "검사방법": method,
        })

    return results


def read_excel_data(excel_path):
    """엑셀에서 필요한 두 시트를 읽고 데이터 추출"""

    if excel_path is None:
        print("오류: data 폴더에서 엑셀 파일을 찾을 수 없습니다.")
        return None, None

    if not excel_path.exists():
        print("오류: 엑셀 파일을 찾을 수 없습니다.")
        print("현재 찾는 경로:", excel_path)
        return None, None

    print("엑셀 파일 경로:", excel_path)

    basic_df = pd.read_excel(
        excel_path,
        sheet_name=SHEET_BASIC,
        engine="openpyxl",
        header=None
    )

    report3_df = pd.read_excel(
        excel_path,
        sheet_name=SHEET_REPORT3,
        engine="openpyxl",
        header=None
    )

    basic_info = extract_basic_info(basic_df)
    report3_results = extract_report3_results(report3_df)

    return basic_info, report3_results


# ==============================
# JSON 저장
# ==============================

def save_json(basic_info, report3_results):
    """추출한 데이터를 JSON 파일로 저장"""

    OUTPUT_DIR.mkdir(exist_ok=True)

    output_data = {
        "basic_info": basic_info,
        "report3_results": report3_results,
    }

    output_json_path = OUTPUT_DIR / "extracted_report.json"

    with open(output_json_path, "w", encoding="utf-8") as f:
        json.dump(output_data, f, ensure_ascii=False, indent=2)

    print("\nJSON 저장 완료!")
    print("저장 위치:", output_json_path)


# ==============================
# 한글 생성 관련 함수
# ==============================

def create_replace_map(basic_info, report3_results):
    """엑셀 값과 한글 문서에 넣을 문자열을 매핑"""

    replace_map = {}

    for key, value in basic_info.items():
        replace_map[key] = value

    not_ok_results = [
        row for row in report3_results
        if row.get("평가결과", "") not in ["", "적합", "-"]
    ]

    if not_ok_results:
        summary = f"총 {len(report3_results)}개 측정결과 중 {len(not_ok_results)}개 항목에서 부적합 또는 확인 필요 결과가 확인되었습니다."
    else:
        summary = f"총 {len(report3_results)}개 측정결과가 추출되었으며, 확인된 평가결과는 모두 적합입니다."

    replace_map["보고서3_요약"] = summary
    replace_map["보고서3_전체개수"] = str(len(report3_results))

    return replace_map


def build_report_content(replace_map):
    """새 한글 문서에 들어갈 내용을 구성"""
    lines = []
    lines.append("[학교 기본정보]")
    lines.append(f"학교명: {replace_map.get('학교명', '')}")
    lines.append(f"교장: {replace_map.get('교장', '')}")
    lines.append(f"소재지: {replace_map.get('소재지', '')}")
    lines.append(f"설립구분: {replace_map.get('설립구분', '')}")
    lines.append(f"전화번호: {replace_map.get('전화번호', '')}")
    lines.append(f"FAX번호: {replace_map.get('FAX번호', '')}")
    lines.append("")
    lines.append("[측정 조건]")
    lines.append(f"측정일자: {replace_map.get('측정일자', '')}")
    lines.append(f"측정시간: {replace_map.get('측정시간', '')}")
    lines.append(f"측정장소: {replace_map.get('측정장소', '')}")
    lines.append(f"측정기관: {replace_map.get('측정기관', '')}")
    lines.append(f"측정자: {replace_map.get('측정자', '')}")
    lines.append("")
    lines.append("[보고서3 요약]")
    lines.append(replace_map.get("보고서3_요약", ""))
    return "\n".join(lines)


def generate_hwp_from_template(template_path, output_path, replace_map):
    """엑셀 데이터로 새 한글 문서를 생성"""

    if template_path is None:
        print("오류: 템플릿 파일을 찾을 수 없습니다.")
        return

    if not template_path.exists():
        print("오류: 템플릿 파일이 존재하지 않습니다.")
        print("현재 찾는 경로:", template_path)
        return

    OUTPUT_DIR.mkdir(exist_ok=True)

    if output_path.exists():
        try:
            output_path.unlink()
        except PermissionError:
            print("오류: 기존 결과 파일이 열려 있어서 삭제할 수 없습니다.")
            print("닫아야 하는 파일:", output_path)
            return

    hwp = None

    try:
        hwp = win32.gencache.EnsureDispatch("HWPFrame.HwpObject")

        try:
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass

        print("\n한글 파일 생성 시작:", output_path)
        hwp.Open(str(template_path))

        # 기존 템플릿을 비우고 새 내용으로 덮어쓴다.
        try:
            hwp.HAction.GetDefault("SelectAll", hwp.HParameterSet.HSelectAll.HSet)
            hwp.HAction.Execute("SelectAll", hwp.HParameterSet.HSelectAll.HSet)
            hwp.HAction.GetDefault("Delete", hwp.HParameterSet.HDelete.HSet)
            hwp.HAction.Execute("Delete", hwp.HParameterSet.HDelete.HSet)
        except Exception:
            pass

        report_content = build_report_content(replace_map)
        hwp.HAction.GetDefault("InsertText", hwp.HParameterSet.HInsertText.HSet)
        hwp.HParameterSet.HInsertText.Text = report_content
        hwp.HAction.Execute("InsertText", hwp.HParameterSet.HInsertText.HSet)

        print("새 한글 파일 저장:", output_path)
        hwp.SaveAs(str(output_path))

    except Exception as e:
        print("한글 자동화 중 오류 발생:")
        print(e)

    finally:
        if hwp is not None:
            hwp.Quit()


def generate_hwp_reports(excel_path, basic_info, report3_results):
    """A/B 한글 보고서 생성"""

    template_a_path = find_template_file("A")
    template_b_path = find_template_file("B")

    print("\n==============================")
    print("한글 템플릿 확인")
    print("==============================")
    print("A 템플릿:", template_a_path)
    print("B 템플릿:", template_b_path)

    replace_map = create_replace_map(basic_info, report3_results)

    output_a_path = OUTPUT_DIR / f"{excel_path.stem} -A.hwp"
    output_b_path = OUTPUT_DIR / f"{excel_path.stem} -B.hwp"

    generate_hwp_from_template(template_a_path, output_a_path, replace_map)
    generate_hwp_from_template(template_b_path, output_b_path, replace_map)

    print("\n한글 보고서 생성 완료!")


# ==============================
# main 실행 함수
# ==============================

def main():
    excel_path = find_excel_file()

    basic_info, report3_results = read_excel_data(excel_path)

    if basic_info is None or report3_results is None:
        return

    print("\n==============================")
    print("학교 기본정보")
    print("==============================")
    for key, value in basic_info.items():
        print(f"{key}: {value}")

    print("\n==============================")
    print("보고서3 측정결과")
    print("==============================")
    print(f"총 {len(report3_results)}개 측정결과 추출됨")

    for result in report3_results[:10]:
        print(result)

    save_json(basic_info, report3_results)

    print("\n데이터 추출 완료!")

    generate_hwp_reports(excel_path, basic_info, report3_results)


if __name__ == "__main__":
    main()