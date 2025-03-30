# XLFunctions Menual

## 목차
1. [금리 스왑 관련 함수](#금리-스왑-관련-함수)
2. [채권 관련 함수](#채권-관련-함수)
3. [금리 커브 관련 함수](#금리-커브-관련-함수) 
4. [시나리오 관련 함수](#시나리오-관련-함수)
5. [스케줄 관련 함수](#스케줄-관련-함수)
6. [달력 관련 함수](#달력-관련-함수)
7. [Day Count 관련 함수](#day-count-관련-함수)
8. [시장 데이터 관련 함수](#시장-데이터-관련-함수)
9. [유틸리티 함수](#유틸리티-함수)

## 금리 스왑 관련 함수

### qre.VanillaSwap
일반 금리 스왑 평가 함수 (테이블 입력 방식)

```excel
=qre.VanillaSwap(inputData, optionArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| inputData | 스왑 입력 데이터 테이블 | Range | Y |
| optionArg | 옵션 인자 | String | N |

**반환값**: 스왑 평가 결과 테이블

### qr.VanillaSwap
일반 금리 스왑 평가 함수 (개별 인자 입력 방식)

```excel
=qr.VanillaSwap(notional, maturityTenor, fixedRate, swapSide, tradeDate, swapCode, curveData, valueDate, outputType, optionalArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| notional | 명목금액 | Double | Y |
| maturityTenor | 만기 | String | Y |
| fixedRate | 고정금리 | Double | Y |
| swapSide | 스왑 포지션(rec/pay) | String | Y |
| tradeDate | 거래일 | Date | Y |
| swapCode | 스왑 코드 | String | Y |
| curveData | 금리 커브 데이터 | Range | Y |
| valueDate | 평가일 | Date | Y |
| outputType | 출력 타입 | String | N |
| optionalArg | 옵션 인자 | String | N |

**반환값**: 스왑 평가 결과 테이블

### qre.VanillaCRSwap
교차통화 스왑 평가 함수 (테이블 입력 방식)

```excel
=qre.VanillaCRSwap(inputData, optionArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| inputData | 스왑 입력 데이터 테이블 | Range | Y |
| optionArg | 옵션 인자 | String | N |

**반환값**: 교차통화 스왑 평가 결과 테이블

### qr.VanillaCRSwap
교차통화 스왑 평가 함수 (개별 인자 입력 방식)

```excel
=qr.VanillaCRSwap(notional, maturityTenor, fixedRate, swapSide, exchangeRate, tradeDate, swapCode, baseCurveData, quoteCurveData, fxSpot, valueDate, outputType, optionalArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| notional | 명목금액 | Double | Y |
| maturityTenor | 만기 | String | Y |
| fixedRate | 고정금리 | Double | Y |
| swapSide | 스왑 포지션 | String | Y |
| exchangeRate | 환율 | Double | Y |
| tradeDate | 거래일 | Date | Y |
| swapCode | 스왑 코드 | String | Y |
| baseCurveData | 기준 통화 커브 데이터 | Range | Y |
| quoteCurveData | 상대 통화 커브 데이터 | Range | Y |
| fxSpot | 현물환율 | Double | Y |
| valueDate | 평가일 | Date | Y |
| outputType | 출력 타입 | String | N |
| optionalArg | 옵션 인자 | String | N |

**반환값**: 교차통화 스왑 평가 결과 테이블

### qre.VanillaBSwap
베이시스 스왑 평가 함수 (테이블 입력 방식)

```excel
=qre.VanillaBSwap(inputData, optionArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| inputData | 스왑 입력 데이터 테이블 | Range | Y |
| optionArg | 옵션 인자 | String | N |

**반환값**: 베이시스 스왑 평가 결과 테이블

### qr.VanillaBSwap
베이시스 스왑 평가 함수 (개별 인자 입력 방식)

```excel
=qr.VanillaBSwap(notional, maturityTenor, basisSpread, swapSide, exchangeRate, tradeDate, swapCode, baseCurveData, quoteCurveData, fxSpot, valueDate, outputType, optionalArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| notional | 명목금액 | Double | Y |
| maturityTenor | 만기 | String | Y |
| basisSpread | 베이시스 스프레드 | Double | Y |
| swapSide | 스왑 포지션 | String | Y |
| exchangeRate | 환율 | Double | Y |
| tradeDate | 거래일 | Date | Y |
| swapCode | 스왑 코드 | String | Y |
| baseCurveData | 기준 통화 커브 데이터 | Range | Y |
| quoteCurveData | 상대 통화 커브 데이터 | Range | Y |
| fxSpot | 현물환율 | Double | Y |
| valueDate | 평가일 | Date | Y |
| outputType | 출력 타입 | String | N |
| optionalArg | 옵션 인자 | String | N |

**반환값**: 베이시스 스왑 평가 결과 테이블

## 채권 관련 함수

### qr.FixedBond
고정금리 채권 평가 함수

```excel
=qr.FixedBond(notional, maturity, fixedRate, bondSide, issueDate, bondCode, curveData, valueDate, outputType, optionalArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| notional | 명목금액 | Double | Y |
| maturity | 만기 | String | Y |
| fixedRate | 고정금리 | Double | Y |
| bondSide | 채권 포지션 | String | Y |
| issueDate | 발행일 | Date | Y |
| bondCode | 채권 코드 | String | Y |
| curveData | 금리 커브 데이터 | Range | Y |
| valueDate | 평가일 | Date | Y |
| outputType | 출력 타입 | String | N |
| optionalArg | 옵션 인자 | String | N |

**반환값**: 채권 평가 결과 테이블

### qre.FixedBond
고정금리 채권 평가 함수 (테이블 입력 방식)

```excel
=qre.FixedBond(inputData, optionArg)
```

| 파라미터 | 설명 | 타입 | 필수여부 |
|---------|------|------|----------|
| inputData | 채권 입력 데이터 테이블 | Range | Y |
| optionArg | 옵션 인자 | String | N |

**반환값**: 채권 평가 결과 테이블

## 금리 커브 관련 함수

### qr.BootstrapBond
채권 금리로부터 금리 커브 생성

**파라미터**
- refDate: 기준일
- yieldQuoteData: 채권 수익률 데이터
- curveType: 커브 타입
- optionArg: 옵션 인자

**반환값**
- 금리 커브 데이터 테이블

### qr.BootstrapIRS
스왑 금리로부터 금리 커브 생성

**파라미터**
- refDate: 기준일
- swapQuoteData: 스왑 금리 데이터
- curveType: 커브 타입
- optionArg: 옵션 인자

**반환값**
- 금리 커브 데이터 테이블

### qr.MultiDatesBootstrapIRS
여러 기준일의 스왑 금리로부터 금리 커브 생성

**파라미터**
- swapQuoteData: 스왑 금리 데이터 테이블
- curveType: 커브 타입
- optionArg: 옵션 인자

**반환값**
- 여러 기준일의 금리 커브 데이터 테이블

### qr.BootstrapIRSDual
이중 커브 방식의 금리 커브 생성

**파라미터**
- refDate: 기준일
- swapQuoteData: 스왑 금리 데이터
- curveType: 커브 타입
- discountCurveData: 할인 커브 데이터
- optionArg: 옵션 인자

**반환값**
- 금리 커브 데이터 테이블

### qr.BootstrapCCBS
교차통화 베이시스 스왑 금리로부터 금리 커브 생성

**파라미터**
- refDate: 기준일
- basisQuoteData: 베이시스 스왑 금리 데이터
- curveType: 커브 타입
- baseCurveData: 기준 통화 커브 데이터
- quoteCurveData: 상대 통화 커브 데이터
- fxSpot: 현물환율
- optionArg: 옵션 인자

**반환값**
- 금리 커브 데이터 테이블

### qr.BootstrapCCFS
교차통화 고정-변동 스왑 금리로부터 금리 커브 생성

**파라미터**
- refDate: 기준일
- fixedQuoteData: 고정금리 데이터
- curveType: 커브 타입
- baseCurveData: 기준 통화 커브 데이터
- fxRate: 환율
- optionArg: 옵션 인자

**반환값**
- 금리 커브 데이터 테이블

### qr.InterpolateYieldCurve
금리 커브 보간

**파라미터**
- refDate: 기준일
- curveData: 금리 커브 데이터
- dateOrTime: 보간할 시점
- optionArg: 옵션 인자

**반환값**
- 보간된 금리 데이터 테이블

## 시나리오 관련 함수

### xn.ScenearioGenerate
시나리오 생성

**파라미터**
- models: 모델 배열
- calcs: 계산 배열
- corr: 상관관계 행렬
- refDate: 기준일
- timeGrid: 시간 격자
- rsg: 난수 생성기 설정
- optionArg: 옵션 인자

**반환값**
- 시나리오 생성 결과

### xn.GBMConstModel
기하 브라운 운동 모델 생성

**파라미터**
- name: 모델 이름
- s0: 초기값
- rf: 무위험 이자율
- div: 배당률
- vol: 변동성
- trigger: 트리거

**반환값**
- 모델 ID

### xn.HullWhite1FModel
1요인 Hull-White 모델 생성

**파라미터**
- name: 모델 이름
- curveData: 금리 커브 데이터
- alpha: 평균회귀 속도
- sigma: 변동성
- trigger: 트리거

**반환값**
- 모델 ID

### xn.SpotRateCalc
현물 금리 계산기 생성

**파라미터**
- name: 계산기 이름
- model: 모델 이름
- maturity: 만기
- compounding: 복리 방식
- trigger: 트리거

**반환값**
- 계산기 ID

### xn.ForwardRateCalc
선도 금리 계산기 생성

**파라미터**
- name: 계산기 이름
- model: 모델 이름
- start: 시작 시점
- maturity: 만기
- compounding: 복리 방식
- trigger: 트리거

**반환값**
- 계산기 ID

### xn.DiscountFactorCalc
할인 계수 계산기 생성

**파라미터**
- name: 계산기 이름
- model: 모델 이름
- trigger: 트리거

**반환값**
- 계산기 ID

### xn.DiscountBondCalc
할인 채권 계산기 생성

**파라미터**
- name: 계산기 이름
- model: 모델 이름
- maturity: 만기
- trigger: 트리거

**반환값**
- 계산기 ID

### xn.MathFormulaCalc
수식 계산기 생성

**파라미터**
- name: 계산기 이름
- assets: 자산 배열
- expression: 수식
- trigger: 트리거

**반환값**
- 계산기 ID

## 스케줄 관련 함수

### qr.MakeCpnSchedule
쿠폰 스케줄 생성

**파라미터**
- refDate: 기준일
- maturityTenor: 만기
- cpnTenor: 쿠폰 주기
- resetTenor: 리셋 주기
- calendar: 달력
- convention: 영업일 규칙
- rule: 날짜 생성 규칙
- endOfMonth: 월말 여부
- fixingDays: 고정일 수
- paymentLag: 지급 지연일

**반환값**
- 쿠폰 스케줄 테이블

## 달력 관련 함수

### qr.IsHoliday
휴일 여부 확인

**파라미터**
- calendar: 달력 이름
- dates: 날짜 배열

**반환값**
- 휴일 여부 배열

### qr.GetHoliday
휴일 목록 조회

**파라미터**
- calendar: 달력 이름
- startDate: 시작일
- endDate: 종료일
- optionArg: 옵션 인자

**반환값**
- 휴일 목록 테이블

### qr.GetBusinessday
영업일 목록 조회

**파라미터**
- calendar: 달력 이름
- startDate: 시작일
- endDate: 종료일
- optionArg: 옵션 인자

**반환값**
- 영업일 목록 테이블

### qr.CalendarList
달력 목록 조회

**파라미터**
- optionArg: 옵션 인자

**반환값**
- 달력 목록 테이블

### qr.CalendarAdvance
날짜 이동

**파라미터**
- refDate: 기준일
- tenorOrDays: 이동 기간 또는 일수 배열
- calendar: 달력 이름

**반환값**
- 이동된 날짜 테이블

## Day Count 관련 함수

### qr.DayCounterList
Day Count 방식 목록 조회

**파라미터**
- optionArg: 옵션 인자

**반환값**
- Day Count 방식 목록 테이블

### qr.YearFrac
연단위 일수 계산

**파라미터**
- refDate: 기준일
- dates: 날짜 배열
- dayCounter: Day Count 방식

**반환값**
- 연단위 일수 테이블

## 시장 데이터 관련 함수

### mk.MarketData
시장 데이터 조회

**파라미터**
- key: 데이터 키
- marketName: 시장 이름
- refDate: 기준일
- repoName: 저장소 이름
- optionArg: 옵션 인자

**반환값**
- 시장 데이터 테이블

### mke.MarketData
시장 데이터 조회 (테이블 입력 방식)

**파라미터**
- inputData: 입력 데이터 테이블
- optionArg: 옵션 인자

**반환값**
- 시장 데이터 테이블

### mk.GetConventionData
시장 관례 데이터 조회

**파라미터**
- name: 관례 이름
- optionArg: 옵션 인자

**반환값**
- 시장 관례 데이터 테이블

### mk.GetFixingsData
고정 데이터 조회

**파라미터**
- name: 데이터 이름
- startDate: 시작일
- endDate: 종료일
- optionArg: 옵션 인자

**반환값**
- 고정 데이터 테이블

## 유틸리티 함수

### qr.UserInfo
사용자 정보 조회

**반환값**
- 사용자 정보 테이블

### qr.CurrentRepoName
현재 저장소 이름 조회

**반환값**
- 저장소 이름

### qr.MergeMultiColumns
여러 열 병합

**파라미터**
- columns1~7: 병합할 열 데이터

**반환값**
- 병합된 데이터 테이블

### qr.RegexIsMatch
정규식 매칭 여부 확인

**파라미터**
- inputRng: 입력 데이터 범위
- pattern: 정규식 패턴

**반환값**
- 매칭 여부 테이블

### qr.RegexMatches
정규식 매칭 결과 조회

**파라미터**
- inputArr: 입력 데이터 배열
- pattern: 정규식 패턴

**반환값**
- 매칭 결과 테이블

### qr.GetTableRowRegex
테이블에서 정규식으로 행 조회

**파라미터**
- resultTable: 결과 테이블
- patterns: 정규식 패턴 배열

**반환값**
- 조회된 행 테이블

### qr.GetTableRow
테이블에서 행 이름으로 행 조회

**파라미터**
- resultTable: 결과 테이블
- rowNames: 행 이름 배열

**반환값**
- 조회된 행 테이블

### qr.GetTableRowColumn
테이블에서 특정 행과 열의 값 조회

**파라미터**
- resultTable: 결과 테이블
- rowName: 행 이름
- columnIdx: 열 인덱스

**반환값**
- 조회된 값

### qr.GetTableColumns
테이블에서 열 조회

**파라미터**
- tableData: 테이블 데이터
- headers: 열 헤더 배열
- optionArg: 옵션 인자

**반환값**
- 조회된 열 테이블

### qr.ToRangeArr
범위를 배열로 변환

**파라미터**
- arg1~7: 변환할 범위 데이터

**반환값**
- 변환된 배열

### qr.Version
버전 정보 조회

**반환값**
- 버전 정보 