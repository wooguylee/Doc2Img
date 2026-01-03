"""
파일명을 한글에서 영어로 변환하는 스크립트
"""

import os
import re

# 변환할 폴더 경로
TARGET_FOLDER = r"Z:\Downloads\TESTEST"

# 한글 → 영어 파일명 매핑
RENAME_MAP = {
    "(양식)위임장(미성년 자녀 친권 ).hwp": "form_power_of_attorney_minor_child_custody.hwp",
    "(양식)위임장(일반).hwp": "form_power_of_attorney_general.hwp",
    "14. 경기남부) 전세사기피해자(우선공급) 확약서a.hwp": "14_gyeonggi_south_jeonse_fraud_victim_priority_supply_confirmation.hwp",
    "8. 단절 배우자 각서.pdf": "08_disconnected_spouse_pledge.pdf",
    "경기남부) 전세임대 도배장판 시공요청서.pdf": "gyeonggi_south_jeonse_rental_wallpaper_flooring_request.pdf",
    "계약금_영수증a.hwp": "deposit_receipt.hwp",
    "기금상환확약서_기금대출a.hwp": "fund_repayment_confirmation_fund_loan.hwp",
    "매수자_확인서.pdf": "buyer_confirmation.pdf",
    "반환확약서_241231.hwp": "return_confirmation_241231.hwp",
    "부동산폐업시_대금(수수료)청구서.pdf": "real_estate_closure_fee_invoice.pdf",
    "분양권소지자_각서_(임대인,입주자).pdf": "sale_rights_holder_pledge_landlord_tenant.pdf",
    "임대인 중개수수료 지급요청서.pdf": "landlord_brokerage_fee_payment_request.pdf",
    "입주자_본인부담금_청구서.pdf": "tenant_self_payment_invoice.pdf",
    "재계약불가_적용유예_확인서.hwp": "no_renewal_deferral_confirmation.hwp",
}


def preview_changes():
    """변경 사항 미리보기"""
    print("=" * 60)
    print("파일명 변환 미리보기")
    print("=" * 60)
    print(f"대상 폴더: {TARGET_FOLDER}\n")
    
    files = os.listdir(TARGET_FOLDER)
    changes = []
    
    for old_name in files:
        if old_name in RENAME_MAP:
            new_name = RENAME_MAP[old_name]
            changes.append((old_name, new_name))
            print(f"[변환] {old_name}")
            print(f"    → {new_name}\n")
        else:
            print(f"[유지] {old_name}\n")
    
    return changes


def rename_files():
    """파일명 변환 실행"""
    print("\n" + "=" * 60)
    print("파일명 변환 실행")
    print("=" * 60)
    
    success = 0
    errors = []
    
    for old_name, new_name in RENAME_MAP.items():
        old_path = os.path.join(TARGET_FOLDER, old_name)
        new_path = os.path.join(TARGET_FOLDER, new_name)
        
        if os.path.exists(old_path):
            try:
                os.rename(old_path, new_path)
                print(f"✓ {old_name} → {new_name}")
                success += 1
            except Exception as e:
                errors.append(f"{old_name}: {str(e)}")
                print(f"✗ {old_name}: {str(e)}")
        else:
            print(f"- 파일 없음: {old_name}")
    
    print(f"\n완료: {success}개 파일 변환됨")
    if errors:
        print(f"오류: {len(errors)}개")


def main():
    """메인 함수"""
    # 미리보기
    changes = preview_changes()
    
    if not changes:
        print("변환할 파일이 없습니다.")
        return
    
    # 사용자 확인
    print("=" * 60)
    response = input(f"\n{len(changes)}개 파일을 변환하시겠습니까? (y/n): ")
    
    if response.lower() == 'y':
        rename_files()
    else:
        print("취소되었습니다.")


if __name__ == "__main__":
    main()
