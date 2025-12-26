# New Data Grid Widget

내부에서 사용하는 칼럼과 데이터를 자동으로 연계받아 사용하는 위젯입니다.

## 칼럼 수신 로직

- 칼럼 Entity (@todo 이름 정해지면 그거로 변경해야 함)에는 해당 칼럼의 Type Code가 존재함.
  - 해당 Type Code는 칼럼이 사용되는 페이지가 어느 곳인지를 정의하는 코드
  - Type Code는 Property로 입력 받음
- Type Code가 입력되면 Widget에서 칼럼을 불러옴
  - 필터 기준은 Type Code, Visible 여부

## Row 수신 로직

- Widget의 Property로 수신할 Row의 Entity 이름을 입력 받음
- 입력 받은 Entity 이름을 가지고 데이터를 모두 조회함
- 조회 받은 데이터 내의 JSON 값을 활용해 데이터 노출

## 구현해줘야 하는 기능들

- 드래그 앤 드롭 가능
- 복사 / 붙여넣기 가능
- Mendix 연계 기능
  - Add Row
  - Copy Row
  - Delete Row
  - Excel Download
  - Excel Upload
  - Save

## Mendix 연계 기능

- Property에 Grid ID를 입력 받고, 해당 ID를 기능 호출 시 사용해야 함, 모든 함수의 가장 첫 번째 매개변수로 추가
- Mendix 연계 기능은 JS Action에서 받아올 수 있도록 window.pantosGrid.[id].[function_name] 으로 구성
- 컴포넌트 초기화 시 API expose, cleanup 시 API delete
- 컴포넌트가 초기화가 되었는지 알 수 있도록 window.pantosGrid.[id].getLoaded 라는 boolean 함수 추가
  - 초기화 완료되었을때 true로 변경
  - cleanup 시 false로 변경
- 이 기능을 편하게 쓸 수 있게 JS Action 만들어둬야 함
