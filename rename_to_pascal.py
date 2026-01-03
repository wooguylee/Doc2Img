"""
파일명을 PascalCase로 변환하고 단어를 최대 4개로 요약하는 스크립트
"""

import os

# 변환할 폴더 경로
TARGET_FOLDER = r"Z:\Downloads\TESTEST"

# 파일명 매핑 (snake_case → PascalCase, 최대 4단어로 요약)
RENAME_MAP = {
    "buyer_confirmation.pdf": "BuyerConfirmation.pdf",
    "deposit_receipt.hwp": "DepositReceipt.hwp",
    "disconnected_spouse_pledge.pdf": "SpousePledge.pdf",
    "form_power_of_attorney_general.hwp": "GeneralPowerOfAttorney.hwp",
    "form_power_of_attorney_minor_child_custody.hwp": "MinorCustodyAttorney.hwp",
    "fund_repayment_confirmation_fund_loan.hwp": "FundRepaymentConfirmation.hwp",
    "gyeonggi_south_jeonse_fraud_victim_priority_supply_confirmation.hwp": "JeonseFraudVictimConfirmation.hwp",
    "gyeonggi_south_jeonse_rental_wallpaper_flooring_request.pdf": "JeonseFlooringRequest.pdf",
    "landlord_brokerage_fee_payment_request.pdf": "LandlordBrokerageFeeRequest.pdf",
    "no_renewal_deferral_confirmation.hwp": "NoRenewalDeferral.hwp",
    "real_estate_closure_fee_invoice.pdf": "RealEstateClosureInvoice.pdf",
    "return_confirmation.hwp": "ReturnConfirmation.hwp",
    "sale_rights_holder_pledge_landlord_tenant.pdf": "SaleRightsHolderPledge.pdf",
    "tenant_self_payment_invoice.pdf": "TenantPaymentInvoice.pdf",
}


def preview_changes():
    """변경 사항 미리보기"""
    print("=" * 60)
    print("파일명 변환 미리보기 (PascalCase, 최대 4단어)")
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
