# Notebook Inspection Automation

Windows 노트북의 하드웨어 정보를 자동 수집하고 작업자의 수동 검수 결과를 합쳐 `합격`, `재검수`, `불합격`을 판정하는 PowerShell Windows Forms 도구입니다.

![Notebook Inspection Automation GUI preview](docs/assets/inspection-automation-preview.svg)

## What I Built / 만든 것

노트북 검수에서 반복되는 모델·시리얼·CPU·메모리·저장장치·배터리 확인을 자동화하고, 포트와 키보드처럼 사람이 직접 확인해야 하는 항목은 GUI에서 기록하도록 구성했습니다. 자동 진단과 수동 체크 결과는 하나의 판정과 리포트로 통합됩니다.

## Inspection Flow / 검수 흐름

```text
기본 정보 입력
    ↓
WMI/CIM 하드웨어 자동 수집
    ↓
배터리 리포트 분석
    ↓
키보드·포트 수동 검사
    ↓
판정 규칙 적용
    ↓
CSV 이력 저장 / HTML 기반 PDF 출력
```

## Main Features / 주요 기능

- 모델명, 시리얼, CPU, RAM, SSD 자동 수집
- Wi-Fi, 카메라, 스피커 등 장치 인식 상태 확인
- `powercfg /batteryreport`에서 설계 용량, 완충 용량, 효율, 사이클 수 분석
- 별도 키보드 테스트 창에서 정상·확인 필요·불량 기록
- USB, HDMI, LAN, 오디오, 충전 포트 검사
- 자동 진단 결과와 작업자 체크 결과 통합
- 검수 이력 CSV 저장과 목록 다시 불러오기
- HTML 리포트 생성 후 PDF 인쇄 흐름 제공

## Judgment Rules / 판정 규칙

| 조건 | 결과 |
| --- | --- |
| 하나 이상의 `불량` 항목 | `불합격` |
| 불량은 없지만 `확인필요` 항목 존재 | `재검수` |
| 배터리 잔량 또는 효율이 80% 미만 | `재검수` |
| 배터리 사이클이 500회 이상 | `재검수` |
| 모든 항목 정상 | `합격` |

## Development / 개발 방식

- 조회 실패가 전체 검수를 중단하지 않도록 WMI/CIM, `powercfg`, 장치 조회를 안전 실행 함수로 감쌌습니다.
- 자동으로 확인 가능한 항목과 작업자의 물리적 확인이 필요한 항목을 분리했습니다.
- 판정 기준을 하나의 결과 계산 함수에 모아 화면 표시, CSV, PDF가 같은 결과를 사용하도록 했습니다.
- HTML 출력 시 사용자 입력을 인코딩해 리포트에 안전하게 포함합니다.
- 실제 시리얼, 검수자명, 검수 이력은 로컬 `data/`와 `reports/`에만 저장합니다.

## Tech Stack / 기술 스택

| 영역 | 기술 |
| --- | --- |
| Runtime | PowerShell |
| GUI | Windows Forms |
| System API | WMI/CIM, PnP device query, `powercfg` |
| Output | CSV, HTML/PDF print |
| Platform | Windows |

## Run / 실행

```bat
run_inspection_app.bat
```

또는:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\driver_gui.ps1
```

## Output / 출력

```text
data/inspections.csv
reports/
```

## Repository Structure / 저장소 구조

```text
inspection-automation/
├── driver_gui.ps1
├── run_inspection_app.bat
├── docs/assets/
└── README.md
```

## License

MIT License
