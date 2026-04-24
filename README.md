## 개요

정부 정책에 따른 개인정보 암·복호화 도입을 위해, 소스코드(MyBatis XML, MS-SQL 프로시저/함수)에서  
평문으로 사용 중인 개인정보 컬럼의 사용 위치를 자동으로 탐색하여 CSV로 정리합니다.

---

## 파일 구성

| 파일 | 설명 |
|------|------|
| `Info.txt` | 탐색 대상 `TABLE.COLUMN` 목록 (한 줄에 하나씩) |
| `Search-PersonalInfo.ps1` | 탐색 실행 스크립트 |
| `output.csv` | 탐색 결과 출력 파일 (탭 구분, UTF-8 BOM – Excel 한글 호환) |
| `Search-PersonalInfo-Guide.md` | 본 운영 가이드 |

---

## 1. 탐색 대상 컬럼 목록 수정 방법 (Info.txt)

### 형식 규칙

```
TABLENAME.COLUMNNAME
```

- 한 줄에 하나씩 입력
- 대소문자 구분 없음 (스크립트 내부에서 모두 대문자로 처리)
- 빈 줄은 자동으로 무시됨
- `TABLE.COLUMN` 형식이 아닌 줄(공백·특수문자 포함 등)은 무시됨

### 예시 (Info.txt 내용)

```
TACCOUNTINFO.REG_NO
TACCOUNTINFO.EMAIL
TACCOUNTINFO.PASSPORT_NO
TACCOUNTINFO.TEL_NO
TACCTMST.USERNAME
TACCTMST.BIRTHDAY
```

> ⚠️ **주의**: Info.txt 수정 후 반드시 스크립트를 다시 실행해야 output.csv가 갱신됩니다.
