# Excel Viewer

Microsoft Office 없이 Excel 파일을 읽기 전용으로 열어보는 Windows 앱입니다.
`.xlsx`, `.xls`, `.xlsm`, `.xlsb` 파일을 지원합니다.

## 실행

.NET 10 SDK가 설치된 Windows에서 프로젝트 폴더의 터미널을 열고 실행합니다.

```powershell
dotnet run
```

앱에서 **파일 > 열기** 또는 **Ctrl+O**를 누르고 파일을 선택하세요.
상단의 시트 목록으로 다른 시트를 볼 수 있습니다.

## 테스트

프로젝트 폴더의 터미널에서 다음 명령을 실행합니다.

```powershell
dotnet test Tests\ExcelViewer.Tests\ExcelViewer.Tests.csproj
```

`.xlsx`와 `.xls` 파일의 시트와 셀 읽기, 원본 파일 보존 및 오류 처리를 확인합니다.
화면 조작이나 Excel 서식 표시는 자동 테스트에 포함되어 있지 않습니다.

## 참고

- 파일은 수정하거나 저장하지 않습니다.
- 수식은 파일에 저장된 계산 결과를 표시하며 다시 계산하지 않습니다.
- 셀 색상, 글꼴, 병합, 차트와 같은 Excel 서식은 표시하지 않습니다.
- 암호로 보호된 파일은 열 수 없습니다. 큰 파일은 읽는 데 시간이 걸리고 메모리를 많이 사용할 수 있습니다.