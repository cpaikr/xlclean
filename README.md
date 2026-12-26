# xlclean

Excel 통합 문서를 원본은 그대로 두고 정리된 새 파일로 만드는 도구입니다.
Windows용 GUI와 자동화용 CLI를 함께 제공합니다.

- **수식을 값으로**(`xlclean values`): 수식을 Excel이 **마지막으로 저장한
  계산값**으로 바꿉니다.
- **스타일 정리**(`xlclean styles`): XLStylesTool처럼 쓰이지 않는 사용자 지정 셀
  스타일과 셀 서식을 지우고, 똑같아 보이는 셀 서식을 합칩니다. "서로 다른 셀
  서식이 너무 많습니다" 오류나 다른 통합 문서에서 복사되어 쌓인 수천 개의
  스타일을 정리할 때 씁니다.
- **시트 추출**(`xlclean extract`): 지정한 시트만 남긴 공유용 사본을 만듭니다.
  남긴 시트끼리의 수식은 그대로 두고, 지운 시트나 다른 통합 문서를 읽는 수식을
  마지막으로 저장된 계산값으로 바꿉니다. `INDIRECT`처럼 대상을 확인할 수 없는
  수식도 값으로 바꿉니다. 시트에서 한 직사각형 영역만 남길 수도 있으며
  (`--range`), 지운 셀을 읽는 수식은 같은 방식으로 값으로 바꿉니다. 자세한
  규칙은 [시트 추출 범위](#시트-추출-범위)에 있습니다.
- **프로필 실행**(`xlclean run`): 통합 문서 안의 `_xlclean` 시트에 적어 둔
  규칙대로 시트 추출, 수식 변환, 스타일 정리를 한 번에 실행합니다. 파일마다
  규칙이 달라도 명령 하나로 여러 파일을 처리합니다. 시트를 만드는 방법은
  [프로필](#프로필)에 있습니다.

> `values`와 `extract`는 수식을 계산하지 않습니다. Excel에서 통합 문서를 다시 계산하고
> 저장한 뒤 사용하세요. 특히 수동 계산 모드인 파일은 저장된 값이 오래되었을 수
> 있습니다.

## 안전 보장

- 원본 `.xlsx`, `.xlsm`, `.xlsb` 파일은 수정하지 않습니다.
- 파일별로 임시 복사본을 처리하고 다시 열어 확인한 뒤, 같은 출력 폴더에 한 번에
  게시합니다.
- 결과를 증명할 수 없으면 해당 파일 전체를 실패 처리하며 부분 출력은 남기지
  않습니다. 배치의 다른 파일은 계속 처리합니다.
- 기존 파일과 앞서 만든 출력은 덮어쓰지 않습니다. `Book.xlsx`의 첫 출력은
  `Book_수식제거.xlsx`(`values`), `Book_스타일정리.xlsx`(`styles`),
  `Book_시트추출.xlsx`(`extract`), `Book_<프로필 이름>.xlsx`(`run`)이고, 다음
  충돌은 `Book_수식제거 (2).xlsx`처럼 번호가 붙습니다.
- 취소 전에 완료된 출력은 유지하고, 처리 중이던 임시 파일은 정리합니다.
- `values`와 `styles`는 `.xlsm`과 `.xlsb`의 VBA 프로젝트를 그대로 둡니다.
  `extract`는 `--keep-vba`를 지정하지 않으면, `run`은 프로필에 `keep-vba` 행이
  없으면 VBA 프로젝트를 지웁니다.

지원 형식은 `.xlsx`, `.xlsm`, `.xlsb`(Excel 바이너리 통합 문서)입니다. 출력은
입력과 같은 형식으로 저장합니다. 이전 형식인 `.xls`, CSV 등은 지원하지 않습니다.

## 수식을 값으로 변환하는 범위

- 시작 행의 기본값은 `1`이며, 지정한 행부터 마지막 행까지 수식을 값으로
  바꿉니다. 시작 행 위의 수식은 유지합니다.
- 제외 패턴은 시트 이름에 대한 대소문자 구분 없는 부분 문자열입니다. 일치하는
  시트는 전체를 그대로 유지합니다.
- 대상 수식에 저장된 계산값이 없으면 해당 파일을 실패 처리합니다.
- 시작 행이 여러 셀에 걸친 수식 정의를 가르면 공유 수식은 안전한 경우 위쪽
  범위로 줄입니다. 배열 수식, 데이터 테이블 수식 또는 Excel 표 수식 범위를
  안전하게 나눌 수 없으면 해당 파일을 실패 처리합니다. 이 경우 시작 행을 `1`로
  바꾸거나 해당 수식 범위 뒤로 옮기세요.
- 범위 안의 Excel 표는 계산된 열 수식과 사용자 지정 요약 행 수식을 제거합니다.
  합계·평균 같은 요약 행 함수 설정은 유지하며, 요약 셀에는 저장된 값만
  남습니다. Excel은 요약 셀에 값이 있는데 함수 설정이 없는 표를 열지 못합니다.
- 수식을 제거한 통합 문서는 계산 체인을 삭제하고 다음에 열 때 전체 다시 계산을
  요청합니다. `.xlsb`는 변경된 시트의 바이너리 인덱스(빠른 로드용 보조 데이터)도
  삭제하며, Excel이 필요할 때 다시 만듭니다.

## 스타일 정리 범위

- **지우는 것**: 어떤 셀·행·열도 쓰지 않는 셀 서식, 그리고 쓰는 셀 서식이 없는
  사용자 지정 셀 스타일.
- **합치는 것**: 표시 형식·글꼴·채우기·테두리·맞춤·보호와 소속 셀 스타일까지
  모두 같은 셀 서식. 셀이 가리키는 번호만 바뀌고 모양은 바뀌지 않습니다.
- **유지하는 것**: 기본 제공 스타일(표준, 좋음, 제목 1 등), 표가 이름으로 쓰는
  스타일, 셀이 쓰는 스타일(서로 똑같아 보여도 이름이 다르면 그대로 둠), 그리고
  표시 형식·글꼴·채우기·테두리·조건부 서식 목록.
- 게시 전에 원본과 결과를 따로 다시 읽어 모든 셀·행·열의 서식이 똑같은지, 스타일
  정보 외의 내용이 원본과 같은지 확인합니다. 다르면 출력하지 않습니다.
- Excel 4.0 매크로 시트, 공유 통합 문서 변경 기록, Strict Open XML 형식, 이
  도구가 모르는 `.xlsb` 셀 레코드가 있으면 `unsupported-workbook-content`로
  실패합니다.
- 경고: 매크로가 있는 통합 문서에서 사용자 지정 스타일을 지웠을 때(매크로가
  스타일 이름을 쓸 수 있음), 정리 후에도 Excel의 서식 개수 한도(65,430)를 넘을
  때.
- 정리할 것이 없으면 원본과 같은 사본을 게시합니다.

## 시트 추출 범위

`extract`는 지정한 워크시트만 남긴 사본을 만듭니다. 원본에서 나머지 시트를
지우는 방식이라 남긴 시트의 서식, 테마, 열 너비, 인쇄 설정, 시트끼리의 수식이
그대로 남습니다.

- **남기는 것**: `--sheet`나 `--range`로 지정한 워크시트. 순서는 통합 문서의
  순서를 따릅니다. 남긴 시트만 읽는 수식, 정의된 이름, 표, 조건부 서식, 데이터
  유효성 검사, 차트, 피벗 테이블은 바꾸지 않습니다.
- **값으로 고정하는 것**: 남긴 시트의 수식이 지운 시트(그 시트의 표와 시트
  수준 이름, 그 시트를 걸치는 3차원 참조 포함), 다른 통합 문서, 지운 정의된
  이름을 읽으면 마지막으로 저장된 값으로 바꿉니다. `INDIRECT`와 시트 구성에
  따라 결과가 달라지는 함수(`SHEET`, `SHEETS`, `GET.CELL`, `GET.WORKBOOK`,
  `EVALUATE`, `TEXTREF`, `GET.DOCUMENT`, `NAMES`, `GET.DEF`)를 부르는 수식, 이
  도구가 끝까지 읽지 못한 수식도 값으로 바꿉니다. VBA 프로젝트를 지울 때는
  Excel에 없는 함수(VBA 함수나 추가 기능 함수)를 직접 또는 정의된 이름을 거쳐
  부르는 수식도 값으로 바꿉니다. 그대로 두면 다시 계산할 때 `#NAME?`이 되기
  때문입니다. 하나라도 값으로 바꾸면
  데이터 테이블(가상 분석)도 값으로 바꿉니다. 열 때 다시 계산하면서 고정된
  값으로 표를 새로 채우기 때문입니다. 배열 수식이나 동적 배열 수식을 하나라도
  값으로 바꾸면 분산 범위 연산자(`A1#`)를 쓰는 수식과 이름도 모두 값으로
  바꾸거나 지웁니다. 값으로 바꾼 수식은 더 이상 분산되지 않아 다시 계산하면
  `#REF!`가 되기 때문입니다. 수식을 잃을 수는 있어도 숫자를 잃지는 않습니다.
- **지우는 것**: 나머지 시트, 지운 시트를 읽는 정의된 이름과 표 수식 정의, 다른
  통합 문서 연결과 그 캐시 값, 남긴 피벗 테이블이 쓰지 않으면서 이 통합 문서의
  범위·표·이름을 원본으로 하는 피벗 캐시, 남긴 셀이 쓰지 않는 공유 문자열, 문서
  속성의 시트 목록, 미리 보기 그림, 웹 게시 항목. 시트를 지웠거나
  수식·이름·연결을 값으로 바꾸거나 지웠으면 계산 체인도 지우고, 결과를 열 때
  Excel이 전체를 다시 계산하도록 요청합니다. 세 형식 모두 같습니다.
- **VBA 프로젝트**: 기본으로 VBA 프로젝트와 그 디지털 서명을 지웁니다. 이
  도구는 코드를 고쳐 쓰지 않으므로, 남겨 두면 지운 시트를 쓰는 매크로와
  공유하려던 것이 아닌 코드가 그대로 따라가기 때문입니다. 확장자(`.xlsm`,
  `.xlsb`)와 통합 문서 형식은 바뀌지 않습니다. 남긴 시트에서 매크로를 지정한
  도형, 그림, 양식 컨트롤, ActiveX 컨트롤과 사용자 지정 리본은 그대로 남지만
  눌러도 동작하지 않습니다. VBA 함수를 부르는 셀 수식은 위와 같이 값으로
  바꾸지만, 조건부 서식이나 데이터 유효성 검사의 수식은 바꿀 수 없어 그대로
  남고 오류가 됩니다. 프로젝트가 필요하면 `--keep-vba`를 지정합니다. 이때
  프로젝트는 원본과 바이트 단위로 같고, 코드는 확인하지 않습니다.
- **파일을 실패 처리하는 것**: 조건부 서식, 데이터 유효성 검사, 스파크라인,
  차트, 도형 텍스트 연결, 연결된 그림, 양식 컨트롤, 피벗 테이블은 값으로 바꿀
  수 없습니다. 남긴 시트의 이런 항목이 지운 시트나 다른 통합 문서를 읽거나,
  값으로 바꾼 배열 수식이 있는데 분산 범위 연산자를 쓰면
  `unsupported-workbook-content`로 실패합니다. 슬라이서, 시간 표시 막대, Power
  Pivot 데이터 모델, 시트 밖에 둔 피벗 테이블이 있는 통합 문서와 워크시트가 아닌
  시트(차트 시트, 매크로 시트)를 지정한 경우도 같습니다. `.xlsb`의 사용자
  지정 보기, 시트에 붙은 웹 게시 항목, 이 도구가 모르는 레코드도 같은 종류로
  실패합니다. 지정한 시트가
  없거나 남길 시트가 모두 숨겨져 있으면 `invalid-input`, 값으로 바꿀 수식에
  저장된 계산값이 없으면 `missing-cached-value`로 실패합니다.
- **경고**: 수동 계산 모드(저장값이 오래되었을 수 있음), `INDIRECT` 같은 함수
  때문에 값으로 바꾼 수식 수, 조건부 서식이나 데이터 유효성 검사에 남아 대상을
  확인하지 못한 `INDIRECT` 같은 함수 수, 지운 시트를 가리키는 하이퍼링크 수
  (링크는 남지만 갈 곳이 없음), 지운 VBA 프로젝트의 함수를 불러 값으로 바꾼
  수식 수와 셀 밖에 남은 그런 수식 수, VBA 프로젝트를 지웠다는 사실, 지운
  프로젝트의 매크로를 부르던 남긴 시트의 도형과 컨트롤 수, 매크로를 부르는
  사용자 지정 리본. `--keep-vba`로 프로젝트를 남기면서 시트를 지웠으면
  코드를 확인하지 않아 지운 시트를 쓰는 매크로가 실패할 수 있다고
  경고합니다.
- **지우지 않는 것**: 사용자 지정 XML, 리치 데이터, 문서 속성, 프린터 설정,
  쓰이지 않는 스타일은 그대로 둡니다. 외부 데이터, OLAP 큐브, 통합,
  시나리오를 원본으로 하는 피벗 캐시도 쓰는 피벗 테이블이 없어도 캐시 값과 함께
  남습니다. `CUBEVALUE` 같은 큐브 함수는 피벗 테이블 없이 OLAP 캐시를 쓰기
  때문입니다. 지운 시트의 흔적이 이런 부분에 남을 수 있으니 공유 전에
  확인하세요. 쓰이지 않는 스타일은 결과에 `xlclean styles`를 실행해
  정리합니다.
- 게시 전에 원본과 결과를 다시 읽어, 남긴 시트의 모든 셀이 원본과 같은지(수식을
  지운 셀은 저장값이 같은지), 남은 참조가 모두 결과 안의 시트와 이름을
  가리키는지, 위에서 지운다고 한 것 말고는 원본의 부분, 관계, 정의된 이름이 모두
  남았는지, VBA 프로젝트는 지웠는지(`--keep-vba`면 원본과 같은지) 확인합니다.
  다르면 출력하지 않습니다.

### 셀 범위만 남기기

`--range 시트!영역`은 그 시트를 남기되 한 직사각형 영역(이하 범위)의 셀만
남깁니다. 영역은 `A1`, `A1:F200`, `A:C`, `1:10` 형식이고 `$`는 쓰지 않습니다.
시트마다 범위는 하나입니다. Excel에서 범위 밖을 잘라 다른 통합 문서로 옮긴 뒤
연결을 끊는 것과 비슷하지만, 남은 셀은 주소가 바뀌지 않고 자리를 옮기지
않습니다. 위의 시트 추출 규칙은 모두 그대로이고, 범위를 지정한 시트에는 다음이
더해집니다.

- **남기는 것**: 범위 안의 셀과 범위 안만 읽는 수식. 열 너비, 시트 보기, 인쇄
  설정, 시트 보호, 페이지 나누기, 머리글·바닥글 그림처럼 셀에 붙지 않은 시트
  설정. 범위 안에 완전히 들어 있는 병합 셀, 하이퍼링크, 조건부 서식, 데이터
  유효성 검사, 조사식, 표, 피벗 테이블, 자동 필터, 차트·그림·도형, 메모, 양식
  컨트롤, 스파크라인, 시나리오.
- **지우는 것**: 범위 밖의 셀(값, 수식, 서식)과 범위 밖에만 있는 행(높이, 숨김,
  서식 포함). 범위 밖에 완전히 있는 병합 셀, 하이퍼링크, 조건부 서식, 데이터
  유효성 검사, 조사식. 범위 밖 셀을 읽는 정의된 이름(인쇄 영역과 인쇄 제목
  포함), 아래에서 값으로 고정하는 함수나 계산된 범위를 쓰는 이름, 범위를
  지정한 시트를 상대 참조로 읽는 이름, 시트 이름 없이(`A1`, `!A1`) 셀을 읽는
  이름. 마지막 둘은 쓰는 위치에 따라 읽는 셀이 달라지기 때문입니다. 사용 범위는
  남은 셀의 범위로 줄어듭니다.
- **값으로 고정하는 것**: 어느 시트에 있든, 남긴 수식이 범위 밖 셀을 하나라도
  읽을 수 있으면 저장값으로 바꿉니다. `SUM(A:A)` 같은 열 전체나 행 전체 참조는
  범위가 그 열이나 행 전체를 덮지 않으면 값으로 바꿉니다. Excel에서 잘라 내면
  이런 수식이 조용히 다른 값을 내기 때문입니다. 범위를 지정한 시트가 하나라도
  있으면 남긴 모든 시트에서 인수에 적지 않은 셀을 읽을 수 있는 함수
  (`OFFSET`, `SUMIF`, `AVERAGEIF`, `LOOKUP`, `CELL`, `ABSREF`, `ACTIVE.CELL`,
  `SELECTION`)를 부르는 수식과, `A1:INDEX(B:B,3)`처럼 범위 연산자로 영역을
  만드는 수식도 값으로 바꿉니다. 예를 들어 `SUMIF($B$2:$B$12,">0",$C$10)`은
  `C10:C20`을 더합니다. 읽는 영역을 이 도구가 알 수 없기 때문입니다. 공유
  수식은 묶음 전체가 범위 안에 있고 모든 셀의 참조가 범위 안일 때만 수식으로
  남습니다. 범위를 지정한 시트가 있을 때 묶음의 범위(`ref`) 밖에서 같은 수식을
  공유하는 셀이 있으면 묶음 전체를 값으로 바꿉니다.
  배열 수식과 동적 배열 수식은 범위 경계를 걸치면 값으로 바꿉니다. 데이터
  테이블은 결과 셀, 그 위 행과 왼쪽 열, 입력 셀이 모두 범위 안일 때만 남습니다.
  표의 계산된 열 수식은 열 전체에 적용되므로 범위를 지정한 시트를 상대 참조로
  읽으면 정의를 지웁니다(셀에는 저장값이 남음). 열 전체 조회, `OFFSET`으로 만든
  동적 이름, 범위 아래까지 채운 수식은 대부분 값으로 바뀌거나 지워진다고 보면
  됩니다.
- **파일을 실패 처리하는 것**: 범위 경계를 걸치는 병합 셀, 하이퍼링크, 조건부
  서식, 데이터 유효성 검사. 범위 밖에 있거나 경계를 걸치는 표, 피벗
  테이블(페이지 필드 포함), 자동 필터와 정렬, 차트·그림·도형, 메모, 양식 컨트롤,
  OLE 개체, 스파크라인, 시나리오. 시작 셀과 끝 셀이 아니라 한 셀과 크기로
  저장되거나(`oneCellAnchor`) 셀 없이 위치로만 저장된(`absoluteAnchor`)
  차트·그림·도형. 크기와 위치가 열 너비와 행 높이에 따라 달라져 걸치는 셀을 알
  수 없기 때문입니다. Excel 속성에서 "위치만 변함"이나 "변하지 않음"으로 둔
  개체도 시작 셀과 끝 셀로 저장되므로 그 셀로 판단합니다. 범위 밖 셀을 읽는
  조건부 서식, 데이터 유효성 검사, 스파크라인, 차트, 도형 텍스트 연결, 연결된
  그림, 컨트롤 연결, 피벗 테이블 원본. 그 시트의 사용자 지정 보기와, 이 도구가
  위치를 확인하지 못하는 내용(스마트 태그, 시트의 웹 게시 항목, 통합 설정, 이
  도구가 모르는 요소나 레코드). 모두 `unsupported-workbook-content`이며,
  메시지에 시트와 항목, 위치가 나옵니다. 범위를 넓히거나 Excel에서 그 항목을
  지우거나 범위 안으로 옮긴 뒤 다시 실행하세요. `.xlsb`에서는 조사식과
  시나리오가 범위와 관계없이 실패하고, 범위를 지정한 시트의 머리글·바닥글 그림도
  실패합니다.
- **남는 한계**: 범위 밖 셀로 가는 하이퍼링크는 남고 빈 셀로 이동합니다. 경고에
  그 수가 나옵니다. `FORMULATEXT`나 `ISFORMULA`처럼 다른 셀이 수식인지 보는
  수식은 그 셀이 값으로 바뀌면 결과가 달라집니다. 조건부 서식, 데이터 유효성
  검사, 남긴 정의된 이름에 있는 `INDIRECT`나 시트 구성에 따라 결과가 달라지는
  함수는 대상을 확인할 수 없어 경고만 하고 남기므로, 지운 셀을 읽을 수
  있습니다. 지운 셀에 있던 리치 값(셀 안 그림 같은 `xl/richData` 항목)은 결과
  파일에 남습니다. 지운 시트의 경우와 같습니다.
- 게시 전에 결과를 다시 읽어 범위 안의 원본 셀이 모두 같은지(값으로 바꾼 셀은
  저장값이 같은지), 범위 밖에 셀과 행이 남지 않았는지, 원본에서 사라진 셀 수가
  `removedCells`와 같은지, 남은 참조와 개체가 모두 범위 안인지, 지운
  하이퍼링크의 관계가 사라졌는지 확인합니다.

[Windows GUI](#windows-gui)에서는 **시트 추출**을 선택하세요.

## 프로필

`run`은 통합 문서가 스스로 가지고 있는 규칙대로 그 파일을 정리합니다. 규칙은
`_xlclean`이라는 시트에 적고, 이름을 붙인 **프로필**로 묶습니다. 한 통합 문서에
고객용, 내부용처럼 프로필을 여러 개 둘 수 있습니다. 규칙이 파일과 함께 다니므로
파일마다 남길 시트와 옵션이 달라도 명령은 하나면 됩니다.

프로필은 다음 단계를 항상 이 순서로 실행하고, 마지막 결과 하나만 게시합니다.

1. **`extract`**: 모든 프로필이 실행합니다. `_xlclean` 시트를 지우고, `keep-vba`
   행이 없으면 VBA 프로젝트도 지웁니다. 남길 시트를 적었으면 그 시트만, 적지
   않았으면 `_xlclean`을 뺀 모든 시트를 남깁니다.
2. **`values`**: 프로필에 있으면 남은 시트의 수식을 값으로 바꿉니다.
3. **`styles`**: 프로필에 있으면 스타일을 정리합니다.

각 단계는 같은 이름의 명령과 똑같이 동작합니다. 바꾸는 범위, 게시 전 확인,
실패하는 경우, 경고가 모두 위에서 설명한 대로입니다. 한 단계라도 실패하면 그
파일은 아무것도 게시하지 않습니다.

### `_xlclean` 시트 만들기

이 도구는 원본을 바꾸지 않으므로 시트는 Excel에서 직접 만듭니다. 이름이
`_xlclean`인 워크시트를 추가하고 다음처럼 적습니다. 시트는 숨겨도 됩니다.

| | A | B | C | D | E |
| ---: | --- | --- | --- | --- | --- |
| **1** | xlclean | 1 | | | |
| **2** | profile | step | option | value | 메모 |
| **3** | client | extract | sheet | 요약 | |
| **4** | client | extract | range | 데이터!A1:F200 | G열부터 내부 원가 |
| **5** | client | values | | | |
| **6** | client | styles | | | |
| **7** | internal | values | start-row | 2 | |
| **8** | internal | values | exclude | TF | |

`client`는 `요약` 시트와 `데이터` 시트의 `A1:F200`만 남기고, 수식을 모두 값으로
바꾸고, 스타일을 정리합니다. `internal`은 `_xlclean`을 뺀 모든 시트를 남기고,
이름에 `TF`가 들어간 시트와 1행을 뺀 나머지 수식을 값으로 바꿉니다.

- `A1`은 `xlclean`, `B1`은 규칙 형식의 버전 `1`이고, 2행은 위와 같은
  머리글입니다. 3행부터 한 행에 설정을 하나씩 적습니다. 빈 행은 건너뛰고,
  `E`열부터는 읽지 않으므로 메모에 쓸 수 있습니다. 1행의 `C`, `D`열은 비워
  둡니다.
- `option`을 비운 행은 그 단계를 기본값으로 켭니다. 옵션을 적은 행도 단계를
  켭니다. 행의 순서는 실행 순서에 영향을 주지 않습니다.
- `profile`, `step`, `option`은 대소문자와 앞뒤 공백을 구분하지 않습니다.
  `value`는 적힌 그대로 씁니다.
- 프로필 이름은 출력 파일 이름에 들어가므로 글자(한글 포함), 숫자, `-`, `_`만
  쓸 수 있습니다.
- `A:D`에는 글자와 숫자만 직접 입력합니다. 수식은 저장된 값이 오래되었을 수
  있어 받지 않습니다. 줄바꿈이 든 셀도 받지 않습니다. `3-1`처럼 Excel이 날짜로
  바꾸는 시트 이름은 셀 서식을 텍스트로 바꾼 뒤 입력하세요. 날짜로 바뀐
  `exclude` 값은 어떤 시트와도 맞지 않아 오류 없이 무시됩니다.

| step | option | value | 반복 |
| --- | --- | --- | --- |
| `extract` | `sheet` | 남길 시트 이름. `--sheet`와 같습니다. | 가능 |
| `extract` | `range` | `데이터!A1:F200`. `--range`와 같습니다. | 시트마다 한 번 |
| `extract` | `keep-vba` | `yes`. VBA 프로젝트를 남깁니다. | 불가 |
| `values` | `start-row` | `1`~`1048576`. `--start-row`와 같습니다. | 불가 |
| `values` | `exclude` | 시트 이름 조각. `--exclude`와 같습니다. | 가능 |
| `styles` | (없음) | | |

### 프로필 확인과 실행

`profiles`는 시트를 읽어 프로필과 설정을 보여 주기만 하고 파일을 만들지
않습니다. 시트를 만들거나 고친 뒤에 먼저 실행해 보세요.

```powershell
xlclean profiles .\Model.xlsx
xlclean run --profile client --output .\out .\Model.xlsx
```

PowerShell은 `*.xlsx`를 풀어서 넘기지 않으므로 폴더 전체는 다음처럼 지정합니다.

```powershell
xlclean run --profile client --output .\out (Get-ChildItem *.xlsx)
```

- 4.6.0부터 `run`은 기본적으로 작성자, 마지막 편집자, 회사, 관리자,
  사용자 지정 문서 속성, 통합 문서의 로컬 저장 경로(`absPath`), Office 추가 기능
  작업창과 웹 확장, `wrn.*` 이름, 빈 Power Query 컨테이너를 지웁니다.
  이 단계를 건너뛰려면 `--keep-metadata`를 붙이세요.
  남길 수식에서 `wrn.*` 이름을 참조하면
  해당 파일의 출력을 중단합니다. 셀이나 메모 등에 개인정보가 남을 수 있으니
  공유 전에 사본을 확인하세요.
- `run`은 통합 문서마다 그 파일의 `_xlclean` 시트에서 같은 이름의 프로필을
  찾습니다. 시트나 프로필이 없는 파일은 `invalid-input`으로 실패하고 나머지는
  계속 처리합니다.
- 시트는 엄격하게 읽습니다. 모르는 단계나 옵션, 잘못된 값, 수식이 하나라도
  있으면 다른 프로필의 행이어도 파일 전체가 `invalid-input`으로 실패하며,
  메시지에 행이나 셀이 나옵니다. 규칙을 빠뜨린 채 공유용 사본을 만들지 않기
  위해서입니다.
- 시트 이름을 바꾸면 프로필의 이름도 고쳐야 합니다. 프로필이 없는 시트를
  가리키면 `run`은 그 프로필에서, `profiles`는 바로 실패합니다.
- `_xlclean`을 읽는 수식은 지운 시트를 읽는 수식이므로 값으로 바꿉니다.
- `extract`가 처리하지 않는 통합 문서(슬라이서, Power Pivot 데이터 모델 등)는
  `values`만 있는 프로필로도 실패합니다. 이런 파일에는 `xlclean values`나
  `xlclean styles`를 직접 쓰세요. 차트 시트가 있는 통합 문서는 남길 워크시트를
  `sheet` 행에 적어야 합니다.
- `values`, `styles`, `extract` 명령은 이 시트의 규칙을 쓰지 않습니다. 출력에
  `_xlclean` 시트가 남으면 경고합니다.

4.4.0 이하에는 `run`과 `profiles`가 없습니다.

## Windows GUI

릴리스의 `xlclean-gui-<version>-win-x64.zip`을 풀고 `XlClean.exe`를 실행합니다.
GUI 릴리스에는 .NET 런타임이 포함되어 있습니다. 시트 추출과 프로필 실행은
4.6.0부터 사용할 수 있습니다.

**작업**을 고르고 **파일 추가**를 누르거나 파일을 목록에 끌어 놓습니다.
출력 폴더와 아래 설정을 확인한 뒤 오른쪽 아래 실행 버튼을 누르세요.

- **수식을 값으로 바꾸기** - 시작 행과 제외할 시트 이름 조각을 지정할 수
  있습니다. 여러 조각은 쉼표나 세미콜론으로 구분합니다.
- **스타일 정리** - 추가 설정 없이 모든 시트의 스타일을 정리합니다.
- **시트 추출** - **전체 시트**에는 `요약`처럼 이름만, **셀 범위**에는
  `데이터!A1:F200`처럼 범위까지 한 줄에 하나씩 적습니다. 같은 시트는 두 칸을
  통틀어 한 번만 적으세요. 매크로를 남기려면 **VBA 프로젝트 유지**를 선택합니다.
- **프로필 실행** - **목록 읽기**로 각 파일의 `_xlclean` 규칙을 확인한 뒤
  프로필 이름을 선택하거나 직접 입력합니다. 목록 확인만으로는 파일을 만들지
  않습니다. 선택한 프로필이 없는 파일은 실패합니다. [프로필](#프로필) 실행 시
  메타데이터 정리를 건너뛰려면 **문서 메타데이터 유지**를 선택합니다.

처리가 끝나면 성공, 실패, 경고와 실제 저장 경로를 한 번에 보여 줍니다. 스타일
정리는 파일마다 셀 스타일과 셀 서식의 정리 전후 개수, 합친 서식 수도 보여
줍니다. 처리 중 취소하거나 창을 닫으면 현재 파일을 안전하게 정리한 뒤
종료합니다.

**업데이트.** 4.2.0부터 GUI는 시작할 때 백그라운드에서 최신 릴리스를 한 번
확인합니다. 이 설치를 바꿀 수 있는 새 버전이 있으면 실행 버튼 옆에 **새 버전
… 업데이트** 링크가 나타납니다. 누르고 확인하면 새 압축 파일을 내려받아 릴리스
매니페스트와 `SHA256SUMS.txt`로 검증하고, `XlClean.exe`와 라이선스 파일을
바꾼 뒤 다시 시작합니다. 교체에 실패하면 이전 파일로 되돌립니다. 릴리스에서
받은 그대로의 `XlClean.exe`만 업데이트하며, 압축을 푼 폴더에 쓰기 권한이
있어야 합니다. 확인과 업데이트 때만 `github.com`에 접속하고, 환경 변수
`XLCLEAN_NO_UPDATE_CHECK=1`이면 시작할 때 확인하지 않습니다. 4.1.0 이하에는 이
기능이 없으므로 새 릴리스를 한 번 직접 받으세요.

## CLI

`xlclean`은 런타임 설치가 필요 없는 단일 실행 파일입니다. 사람과 AI 에이전트가
같은 명령과 같은 출력 계약을 사용합니다.

> 4.0.0에서 도구 이름이 `excel-formula-remover`에서 `xlclean`으로 바뀌었고,
> 수식 변환은 `xlclean values` 하위 명령이 되었습니다. 3.x를 쓰던 경우 아래
> 절차로 새로 설치하세요. 새 설치는 이전 설치를 지우지 않습니다. 필요 없으면
> Windows에서는 `%LOCALAPPDATA%\excel-formula-remover` 폴더와 사용자 `PATH`의 그
> 항목을, Linux에서는 `~/.local/bin/excel-formula-remover`를 지우세요.

### CLI 설치

**지원 환경.** Windows x64, Linux x64(glibc). 다른 플랫폼용 실행 파일은 게시하지
않습니다. .NET 런타임이나 Excel은 필요하지 않습니다. 릴리스는
[공개 GitHub 릴리스](https://github.com/cpaikr/xlclean/releases)에서 로그인
없이 받습니다. Linux에서는 `curl`과 `tar`가 필요합니다.

**Windows.** 빈 작업 폴더의 PowerShell에서 실행합니다.

```powershell
$repo = "cpaikr/xlclean"
$api = "https://api.github.com/repos/$repo/releases/latest"
$tag = (Invoke-RestMethod $api -UseBasicParsing).tag_name
$version = $tag.TrimStart("v")
$base = "https://github.com/$repo/releases/download/$tag"
$archive = "xlclean-cli-$version-win-x64.zip"
$files = $archive, "SHA256SUMS.txt", "install.ps1", "verify-windows-install.ps1"
foreach ($name in $files) {
  Invoke-WebRequest "$base/$name" -OutFile $name -UseBasicParsing
}
.\install.ps1 -Archive ".\$archive" -Checksums ".\SHA256SUMS.txt"
```

**Linux.**

```sh
repo=cpaikr/xlclean
tag=$(curl -fsSL "https://api.github.com/repos/$repo/releases/latest" |
  sed -n 's/^ *"tag_name": "\(.*\)",$/\1/p')
base="https://github.com/$repo/releases/download/$tag"
archive="xlclean-cli-${tag#v}-linux-x64.tar.gz"
for name in "$archive" SHA256SUMS.txt install.sh; do
  curl -fsSLO "$base/$name"
done
sh install.sh "$archive" SHA256SUMS.txt
```

설치 스크립트는 SHA-256 체크섬과 압축 파일 내용을 확인하고, 새 실행 파일이
릴리스 버전을 보고하는지 실행해 본 뒤에만 기존 설치를 교체합니다. 확인에
실패하면 기존 설치를 그대로 둡니다. 압축 파일, `SHA256SUMS.txt`, 설치
스크립트는 반드시 같은 릴리스의 것을 사용하세요. 조직의 스크립트 실행 정책을
따르세요.

**PATH.** 기본 설치 위치는 Windows `%LOCALAPPDATA%\xlclean\bin`, Linux
`~/.local/bin`입니다. 다른 위치는 `-BinDirectory <폴더>` 또는 `install.sh`의 세
번째 인수로 지정합니다. 설치 스크립트는 `PATH`를 바꾸지 않습니다. Windows에서
사용자 `PATH`에 영구 등록하려면 다음을 실행하고 새 터미널을 여세요.

```powershell
$bin = "$env:LOCALAPPDATA\xlclean\bin"
$userPath = [Environment]::GetEnvironmentVariable("Path", "User")
$newPath = $userPath.TrimEnd(";") + ";$bin"
[Environment]::SetEnvironmentVariable("Path", $newPath, "User")
```

**설치 확인.** 먼저 전체 경로로, 다음에 명령 이름으로 확인합니다. 출력된 버전이
받은 릴리스와 같아야 합니다.

```powershell
$bin = "$env:LOCALAPPDATA\xlclean\bin"
& "$bin\xlclean.exe" --version
xlclean --help
```

패키지형 데스크톱 앱(에이전트 앱 포함)이 띄운 Windows 셸은 `%LOCALAPPDATA%`
쓰기가 앱 전용 저장소로 리디렉션될 수 있습니다. 설치 스크립트는 이런 위치를
거부하며, 이 경우 독립적으로 연 PowerShell에서 다시 실행하거나
`-BinDirectory "$env:USERPROFILE\.local\bin"`을 지정하세요. 호출한 앱 밖의
프로세스에서도 실행 파일과 `PATH` 등록이 보이는지는 다음으로 확인합니다.

```powershell
.\verify-windows-install.ps1 -ExpectedVersion $version
```

**업그레이드.** 4.2.0부터 다음 명령이 최신 안정 릴리스로 이 실행 파일을
바꿉니다. `--check`는 아무것도 바꾸지 않고 새 버전이 있는지만 알려 줍니다.

```powershell
xlclean upgrade --check
xlclean upgrade
```

릴리스에서 그대로 설치한 실행 파일만 업그레이드합니다. 실행 파일의 SHA-256이
그 릴리스의 매니페스트(`xlclean-release.json`)와 같아야 합니다. 새 압축 파일이
새 릴리스의 매니페스트와 `SHA256SUMS.txt`에 일치하고, 새 실행 파일이 새 버전을
보고해야 교체합니다. 교체에 실패하면 이전 실행 파일로 되돌리고, 되돌리지 못하면
남은 이름 바꾸기를 `error.help`에 알려 줍니다. 이 명령만 `github.com`에
접속하며, 다른 명령은 네트워크를 쓰지 않습니다. 설치 스크립트처럼 쓰기가
리디렉션되는 셸에서는 거부합니다. Windows에서는 교체된 이전 실행 파일이
`.xlclean-old-*`로 남았다가 다음 업그레이드 때 지워집니다. 동시 업그레이드를
막는 잠금 파일 `.xlclean-upgrade.lock`은 설치 폴더에 그대로 남습니다.

4.1.0 이하에는 이 명령이 없으므로 위 설치 절차로 한 번 새로 설치하세요. 새
릴리스의 파일로 설치 절차를 다시 실행하는 방법도 계속 쓸 수 있습니다.

### 사용

```powershell
xlclean values --output .\converted .\Book.xlsx
xlclean styles --output .\cleaned .\Bloated.xlsx
xlclean extract --output .\shared --sheet 요약 --sheet "KPI 표" .\Model.xlsx
xlclean extract --output .\shared --range "데이터!A1:F200" .\Model.xlsx
xlclean profiles .\Model.xlsx
xlclean run --output .\out --profile client .\Model.xlsx
```

`values`는 여러 파일, 시작 행, 제외 패턴을 함께 지정할 수 있습니다.

```powershell
xlclean values `
  --output .\converted `
  --start-row 2 `
  --exclude TF `
  --exclude "변동성" `
  .\Book.xlsx .\MacroBook.xlsm
```

두 작업을 모두 하려면 `values`의 출력에 `styles`를 실행합니다. `extract`의
출력에도 같은 방법으로 쓰이지 않는 스타일을 정리할 수 있습니다. 같은 파일에
되풀이해서 쓸 조합이면 [프로필](#프로필)로 적어 두는 편이 낫습니다.

`extract`의 `--sheet`와 `--range`는 남길 시트마다 한 번씩 씁니다. 시트 이름에
쉼표나 공백이 들어갈 수 있어 한 값에 여러 이름을 적지 않습니다. `--range`의 값은
마지막 `!`에서 나누므로 시트 이름은 따옴표 없이 그대로 씁니다. 한 시트를
`--sheet`와 `--range`에 함께 쓰거나 `--range`에 두 번 쓰면 사용 오류입니다.
배치의 모든 통합 문서에 지정한 시트가 모두 있어야 하며, 없는 파일은 실패
처리합니다.

### 옵션

| 옵션 | 명령 | 설명 |
| --- | --- | --- |
| `-o`, `--output <directory>` | `values`, `styles`, `extract`, `run` | 필수 출력 폴더. 한 번만 지정합니다. |
| `-r`, `--start-row <number>` | `values` | 변환을 시작할 행. 기본값 `1`, 범위 `1`~`1048576`. |
| `-x`, `--exclude <pattern>` | `values` | 수식을 유지할 시트 이름 조각. 여러 번 지정할 수 있습니다. |
| `-s`, `--sheet <name>` | `extract` | 남길 워크시트 이름. `--sheet`나 `--range`가 하나 이상 있어야 합니다. 여러 번 지정할 수 있으며, 대소문자를 구분하지 않고 이름 전체가 일치해야 합니다. `-`로 시작하는 이름은 `--sheet=<name>`으로 씁니다. |
| `--range <sheet>!<area>` | `extract` | 시트를 남기되 영역의 셀만 남깁니다. 영역은 `A1`, `A1:F200`, `A:C`, `1:10` 형식이고 `$`는 쓰지 않습니다. 시트마다 한 번, 여러 시트에 지정할 수 있습니다. 짧은 형식은 없습니다. |
| `--keep-vba` | `extract` | VBA 프로젝트를 지우지 않고 원본 그대로 남깁니다. 값을 받지 않습니다. |
| `--profile <name>` | `run` | 필수. 실행할 프로필 이름. 대소문자를 구분하지 않으며, 출력 파일 이름에는 적은 그대로 들어갑니다. |
| `--check` | `upgrade` | 새 버전 확인만 하고 아무것도 바꾸지 않습니다. |
| `-h`, `--help` | 모두 | 도움말. 명령 이름 뒤에 쓰면 그 명령의 도움말입니다. |
| `--version` | 모두 | `xlclean <version>`을 출력합니다. |
| `--` | 모두 | 이후 인수를 옵션이 아닌 입력 경로로 처리합니다. |

긴 옵션은 `--output=converted`처럼 `=` 형식으로도 지정할 수 있습니다. 인수 없이
실행하면 `--help`와 바이트 단위로 같은 도움말을 출력하고 `0`으로 종료합니다.
명령 없이 옵션을 쓰거나(3.x 형식) 알 수 없는 옵션을 쓰면 사용 오류입니다.

### 출력 형식

명령을 실행한 모든 경우 표준 출력에 JSON 문서 **하나**와 줄바꿈 하나를 쓰고,
표준 오류에는 아무것도 쓰지 않습니다. 사용 오류와 취소도 같은 형식입니다.
도움말과 버전만 일반 텍스트입니다.

```json
{
  "ok": false,
  "version": "4.0.0",
  "command": "styles",
  "files": [
    {
      "input": "Bloated.xlsx",
      "status": "converted",
      "output": "C:\\work\\cleaned\\Bloated_스타일정리.xlsx",
      "failure": null,
      "changes": {
        "cellStyles": { "before": 5003, "after": 4 },
        "cellFormats": { "before": 812, "after": 37 },
        "mergedCellFormats": 120
      },
      "warnings": []
    },
    {
      "input": "Macro.xlsm",
      "status": "failed",
      "output": null,
      "failure": { "kind": "unsupported-workbook-content", "message": "..." },
      "changes": null,
      "warnings": []
    }
  ],
  "summary": { "total": 2, "succeeded": 1, "failed": 1, "canceled": false },
  "error": null
}
```

실제 출력은 한 줄입니다. 위 예시는 읽기 쉽게 줄을 나눈 것입니다.

- `ok`: 모든 파일이 성공해 종료 코드가 `0`일 때만 `true`입니다.
- `command`: 실행한 명령(`values`, `styles`, `extract`, `run`, `profiles`,
  `upgrade`). 올바른 명령이 없으면 `null`.
- `files`: 요청 순서의 파일별 결과. `status`는 `converted` 또는 `failed`입니다.
  파일을 만들지 않는 `profiles`는 `converted` 대신 `valid`를 씁니다.
  출력 파일 이름은 충돌을 피해 정해지므로 항상 `output`에서 읽으세요.
- `changes`: 명령이 바꾼 내용. 실패한 파일은 `null`입니다.
  - `values`: `removedFormulas`, `removedTableFormulaDefinitions`,
    `processedSheets`, `excludedSheets`.
  - `styles`: `cellStyles`와 `cellFormats`의 전후 개수, `mergedCellFormats`.
  - `extract`: `keptSheets`와 `removedSheets`(통합 문서 순서의 시트 이름
    배열), `frozenFormulas`, `removedDefinedNames`, `removedExternalLinks`,
    `removedTableFormulaDefinitions`, `removedVbaProject`(원본의 VBA 프로젝트를
    지웠으면 `true`), `keptRanges`(범위를 지정한 시트의
    `{ "sheet", "range" }` 배열, 통합 문서 순서이며 범위는 `A1:F200` 형식이라
    `A:C`는 `A1:C1048576`이 됨), `removedCells`(남긴 시트에서 지운 셀 수).
    범위를 지정하지 않으면 `[]`와 `0`입니다.
  - `run`의 `removedMetadata`에는 지운 항목의 종류만 기록합니다. 지운 항목이
    없거나 `--keep-metadata`를 쓰면 빈 배열입니다.
  - `run`: `profile`(명령에 적은 이름), `extract`, `values`, `styles`. 각 단계는
    그 명령의 `changes`와 같은 객체이고, 프로필에 없는 단계는 `null`입니다.
- `profiles`: `profiles` 명령에만 있습니다. 프로필마다 `name`,
  `extract`(`sheets`, `ranges`, `keepVba`), `values`(`startRow`, `exclude`),
  `styles`(빈 객체)를 담은 배열이고, 없는 단계는 `null`입니다. `sheets`와
  `ranges`가 모두 비었으면 `_xlclean`을 뺀 모든 시트를 남긴다는 뜻입니다.
  실패한 파일은 배열 대신 `null`이며, 이 명령의 `output`과 `changes`는 항상
  `null`입니다.
- `failure.kind`: `invalid-input`, `missing-cached-value`,
  `formula-range-crosses-boundary`, `invalid-workbook`, `file-access`,
  `unsupported-workbook-content`, `unexpected` 중 하나입니다. `message`는
  진단용 문장이며 식별자가 아닙니다.
- `warnings`: 수동 계산 모드, 매크로가 있는 파일의 스타일 제거, 서식 한도
  초과, 시트 추출의 `INDIRECT`·하이퍼링크·VBA 프로젝트, 출력에 남은 `_xlclean`
  시트 같은 경고 문장입니다. `run`은 실행한 모든 단계의 경고를 모읍니다.
- `summary`: 전체, 성공, 실패 수와 취소 여부입니다.
- `error`: 명령 자체가 실패했을 때만 값이 있습니다. `kind`는 `usage` 또는
  `unexpected`이며, 이때 `files`는 비어 있습니다.

`upgrade`는 `files`와 `summary` 대신 `upgrade` 객체(`checkOnly`, `current`,
`latest`, `updateAvailable`, `updated`, `executable`, `release`)를 쓰고,
실패하면 `upgrade`가 `null`입니다. 오류 `kind`에는 `unsupported-installation`,
`network`, `invalid-release`, `verification-failed`, `busy`, `upgrade-failed`,
`recovery-required`, `canceled`가 더 있습니다. 자세한 내용은
`xlclean upgrade --help`를 보세요.

### 종료 코드

| 코드 | 의미 |
| ---: | --- |
| `0` | 모든 파일 성공, 또는 도움말·버전 출력 |
| `1` | 하나 이상의 파일 실패 또는 실행 중 오류(`error`) |
| `2` | 잘못된 CLI 인수 |
| `130` | 사용자 취소 |

취소 시에도 이미 완료된 파일 결과와 `summary.canceled: true`가 출력됩니다.
이때 `files`에는 취소 전에 끝난 파일만 들어 있습니다. Ctrl+C와 SIGTERM을 같은
취소로 처리합니다.

소스에서 CLI를 실행하려면 다음 명령을 사용합니다.

```powershell
dotnet run `
  --project .\src\XlClean.Cli\XlClean.Cli.csproj `
  -- `
  values --output .\converted .\Book.xlsx
```

## 에이전트 스킬

AI 에이전트용 스킬 원본은 [`skills/xlclean`](skills/xlclean/SKILL.md)에
있습니다. 명령 도움말이 알려 주지 못하는 판단을 담습니다. 어떤 명령을 쓸지,
저장값이 없는 파일(예: openpyxl로 만든 파일)의 처리, 오래된 저장값 경고, 스타일
정리의 경고, 실패 종류별 복구, 결과 보고 범위입니다. 설치 안내는 실행 파일이
없을 때만 읽도록 분리되어 있습니다.

[`skills` CLI](https://github.com/vercel-labs/skills)로 설치하거나, 저장소
클론에서 `skills/xlclean` 폴더 전체(`references/`, `agents/` 포함)를 사용하는
에이전트의 스킬 위치에 복사합니다.

```powershell
npx skills add cpaikr/xlclean --skill xlclean
```

수동 설치 예시는 Codex 기준입니다. Claude Code에서는 두 명령의
`.agents\skills`를 `.claude\skills`로 바꿉니다.

```powershell
New-Item -ItemType Directory -Force "$HOME\.agents\skills" | Out-Null
Copy-Item -Recurse .\skills\xlclean "$HOME\.agents\skills\"
```

스킬은 직접 호출할 때만 동작합니다. Codex에서는 `$xlclean`, Claude Code에서는
`/xlclean`을 사용합니다. 실행 파일은 위
절차로 따로 설치합니다. 실행 파일이 없으면 스킬이 에이전트에게 같은 설치
절차를 따르게 합니다. 3.x의 `excel-formula-remover` 스킬을 설치했다면 지우고
`xlclean`을 설치하세요.

## 개발과 검증

`main`에 푸시하거나 풀 리퀘스트를 열고 갱신하면 CI가 실행됩니다.
풀 리퀘스트가 없는 브랜치는 GitHub Actions에서 직접 검증할 수 있습니다.
릴리스 태그는 릴리스 워크플로에서 같은 검증을 거칩니다.

필수 도구는 `global.json`에 지정된 .NET SDK `10.0.110`, PowerShell 7, 그리고
PATH에서 실행 가능한 `rumdl`입니다. 새 클론에서 전체 검증은 다음 한 명령으로
실행합니다.

```powershell
pwsh -NoProfile -File .\scripts\check.ps1
```

이 스크립트는 잠금 파일 기반 복원, 포맷 확인, Release 빌드, 전체 테스트,
직접/전이 패키지 취약점 검사, Markdown 검사와 스킬 패키지 검사를 비대화식으로
수행합니다. 테스트에는 CLI를 외부 프로세스로 실행하는 계약 테스트가 포함됩니다.
테스트 결과는 `artifacts/test-results/`에 기록됩니다.

코드와 Markdown을 자동 포맷하려면 다음을 실행합니다.

```powershell
pwsh -NoProfile -File .\scripts\format.ps1
```

검증을 통과한 뒤 새 SemVer 버전의 릴리스 산출물을 로컬에서 만들려면 다음을
실행합니다. Windows에서 실행하며, Windows CLI 압축 파일을 설치 스크립트로 설치한
뒤 설치된 실행 파일에 프로세스 계약 테스트를 실행합니다.

```powershell
pwsh -NoProfile -File .\scripts\publish.ps1 1.0.0
```

Linux 압축 파일은 Linux에서 같은 검증을 실행합니다.

```sh
pwsh -NoProfile -File ./scripts/test-artifact.ps1 artifacts/publish/1.0.0 1.0.0
```

정식 릴리스는 `v<version>` 태그를 푸시하면 `.github/workflows/release.yml`이
전체 검증, 게시, Windows·Linux 산출물 검증을 거쳐 GitHub 릴리스를 만듭니다.
게시된 태그와 자산은 바꾸지 않으며, 수정은 새 버전으로 합니다.

## 릴리스 산출물 계약

`publish.ps1`은 기존 버전 디렉터리를 변경하지 않으며 다음 파일만
`artifacts/publish/<version>/`에 게시합니다. 3.x 릴리스의 자산 이름은
`xlclean` 대신 `excel-formula-remover`, GUI 실행 파일은
`ExcelFormulaRemover.exe`입니다.

- `xlclean-gui-<version>-win-x64.zip`: Windows x64용 자체 포함, 단일 파일
  GUI(`XlClean.exe`, `LICENSE.md`, `THIRD-PARTY-NOTICES.txt`)
- `xlclean-cli-<version>-win-x64.zip`: Windows x64용 자체 포함, 단일 파일
  CLI(`xlclean.exe`, `LICENSE.md`, `THIRD-PARTY-NOTICES.txt`)
- `xlclean-cli-<version>-linux-x64.tar.gz`: Linux x64(glibc)용 자체 포함, 단일
  파일 CLI(`xlclean`, `LICENSE.md`, `THIRD-PARTY-NOTICES.txt`)
- `SHA256SUMS.txt`: 세 압축 파일의 SHA-256 체크섬
- `xlclean-release.json`: 4.2.0부터. 업그레이드가 읽는 릴리스 매니페스트로,
  압축 파일마다 이름, SHA-256, 안에 든 실행 파일의 SHA-256을 담습니다.
- `install.ps1`, `install.sh`, `verify-windows-install.ps1`: CLI 설치와 설치
  확인 스크립트

세 압축 파일의 `THIRD-PARTY-NOTICES.txt`는 저장소의
[THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt)에 그 빌드가 포함한 .NET
런타임 팩의 라이선스와 고지를 이어 붙여 만듭니다. 설치 스크립트는 실행 파일만
설치합니다.

CLI는 트리밍하지 않은 자체 포함 빌드이며 압축 파일 하나가 약 34MB입니다.

현재 릴리스 바이너리는 코드 서명되지 않습니다. Windows에서 알 수 없는 게시자나
SmartScreen 경고가 표시될 수 있으므로 신뢰하는 배포 경로에서 받은 파일인지와
`SHA256SUMS.txt`를 확인하고, 조직의 보안 정책을 우회하지 마세요.

## 프로젝트 구조

```text
src/
  XlClean.Core/                   OpenXML·XLSB 변환 엔진과 결과 모델
  XlClean.Cli/                    비대화식 CLI 어댑터
  XlClean.App/                    Windows WinForms GUI
  XlClean.Update/                 CLI와 GUI가 함께 쓰는 검증된 자체 업그레이드
tests/
  XlClean.Core.Tests/             변환 안전성·충실도 테스트
  XlClean.Cli.Tests/              파싱·출력·종료 코드와 프로세스 계약 테스트
  XlClean.App.Tests/              GUI 지원 로직·수명 주기 테스트
  XlClean.Update.Tests/           릴리스 검증·교체·복구 테스트
skills/
  xlclean/                        AI 에이전트용 CLI 소비자 스킬
scripts/
  check.ps1                       전체 검증 게이트
  format.ps1                      코드와 Markdown 포맷
  publish.ps1                     버전 고정 릴리스 생성
  test-artifact.ps1               게시된 CLI 압축 파일 설치·계약 검증
  install/                        릴리스에 포함되는 CLI 설치 스크립트
PLAN.md                           현재 프로젝트 상태와 제약
plans/rewrite.md                  2026 재작성 설계 기록
plans/agent-cli.md                에이전트용 CLI와 스킬 설계 기록
plans/style-cleanup.md            xlclean 이름 변경과 스타일 정리 설계
plans/self-upgrade.md             자체 업그레이드 설계
plans/extract.md                  시트 추출 설계
plans/extract-range.md            시트 추출의 셀 범위(--range) 설계
plans/profiles.md                 통합 문서에 담는 프로필(_xlclean 시트) 설계
```

`Core`, `Cli`, `Update`는 `net10.0`입니다. `Core`와 `Cli`는 Windows API에
의존하지 않고, `Update`는 Windows에서만 교체 파일의 실제 경로를 확인하는 함수
하나를 호출합니다. 게시하는 CLI 실행 파일은 Windows x64와 Linux x64용입니다.
`App`만 `net10.0-windows`와 WinForms에 의존하므로 GUI 실행은
Windows 전용입니다.

## 라이선스

Elastic License 2.0. [LICENSE.md](LICENSE.md)를 참고하세요. 릴리스 실행
파일에 포함된 Open XML SDK와 .NET 런타임의 라이선스 고지는
[THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt)와 각 릴리스 압축 파일에
있습니다.
