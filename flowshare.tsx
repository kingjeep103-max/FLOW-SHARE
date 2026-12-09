import React, { useState, useMemo, useEffect, useRef, useCallback } from 'react';
import {
  Workflow,
  Search,
  Sparkles,
  Copy,
  Check,
  Heart,
  Plus,
  X,
  Download,
  Terminal,
  Zap,
  Share2,
  Bot,
  AlertCircle,
  CheckCircle2,
  Menu,
  BookOpen,
  Sliders,
  Layers,
  Mail,
  ArrowRight,
  ShieldAlert,
  LayoutGrid,
  List,
  RotateCcw,
  ChevronDown,
  ChevronUp,
  MessageSquare,
  Send,
  Filter,
  Clock,
  Tag,
  Compass,
  Play,
  PlayCircle,
  ExternalLink,
  Upload,
  Film,
  LogIn,
  LogOut,
  User,
  UserPlus,
  Lock,
  ShieldCheck
} from 'lucide-react';
import AuthModal from './src/components/AuthModal.jsx';
import ProtectedRoute from './src/components/ProtectedRoute.jsx';
import AdminPage from './src/components/AdminPage.jsx';
import { useAuth } from './src/context/AuthContext.jsx';
import { supabase, getUserDisplayName } from './src/lib/supabase.js';

/**
 * 8개 실무 자동화 프로세스 초기 데이터셋
 * - 실제 Power Automate Desktop(PAD)에서 활용 가능한 Robin 스크립트 형식 포함
 * - 사전 준비물, 단계별 가이드, 변수 수정 안내, 액션 태그, 샘플 댓글 포함
 */
const INITIAL_FLOWS = [
  {
    id: 'flow-1',
    title: '다수 엑셀 파일 시트 하나로 자동 취합하기',
    summary: '특정 폴더 안의 모든 .xlsx 파일 데이터를 읽어 하나의 통합 마스터 시트로 자동 병합합니다.',
    category: '엑셀/문서',
    difficulty: '입문',
    copyCount: 482,
    likeCount: 134,
    author: '자동화장인',
    createdAt: '2026-11-20',
    actionTags: ['엑셀', 'Excel.ReadFromExcel', 'Folder.GetFiles', 'LOOP'],
    prerequisites: '취합할 엑셀 파일들을 바탕화면의 "excel_input" 폴더에 모아두고, 모든 파일의 열 구조를 동일하게 맞춰주세요.',
    stepsGuide: [
      '지정된 폴더(TargetFolder)에서 모든 .xlsx 파일 목록을 가져옵니다.',
      '결과를 취합할 새 통합 엑셀 문서를 실행합니다.',
      '반복문으로 각 엑셀 파일을 열어 2행(헤더 제외)부터 끝 행까지 데이터를 읽습니다.',
      '통합 엑셀의 비어 있는 마지막 행 아래에 데이터를 이어 붙인 뒤 저장합니다.'
    ],
    variablesGuide: 'TargetFolder 변수 경로를 본인의 엑셀 파일 폴더 경로로 수정하세요. 헤더까지 포함하려면 StartRow를 1로 변경합니다.',
    robinScript: `SET TargetFolder TO $'''C:\\Users\\User\\Desktop\\excel_input'''
Folder.GetFiles Folder: TargetFolder FileFilter: $'''*.xlsx''' IncludeSubfolders: False FailOnAccessDenied: True SortBy1: Folder.SortBy.NoSort SortDescending1: False Files=> ExcelFiles
Excel.LaunchExcel.LaunchUnderExistingProcess Visible: True Instance=> MasterExcel
LOOP FOREACH CurrentFile IN ExcelFiles
    Excel.LaunchExcel.LaunchAndOpenUnderExistingProcess Path: CurrentFile.FullName Visible: False ReadOnly: True Instance=> TempExcel
    Excel.GetFirstFreeColumnRow Instance: TempExcel FirstFreeColumn=> FirstFreeCol FirstFreeRow=> FirstFreeRow
    Excel.ReadFromExcel.ReadCells Instance: TempExcel StartColumn: 1 StartRow: 2 EndColumn: FirstFreeCol - 1 EndRow: FirstFreeRow - 1 ReadAsText: False FirstLineIsHeader: False RangeValue=> ExtractedData
    Excel.GetFirstFreeRowOnColumn Instance: MasterExcel Column: $'''A''' FirstFreeRowOnColumn=> MasterNextRow
    Excel.WriteToExcel.WriteCell Instance: MasterExcel Value: ExtractedData Column: $'''A''' Row: MasterNextRow
    Excel.CloseExcel.Close Instance: TempExcel
END
Display.ShowMessageDialog.ShowMessage Title: $'''취합 완료''' Message: $'''총 %ExcelFiles.Count%개의 엑셀 파일 취합이 완료되었습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-101', author: '김대리', content: '매주 금요일 지점별 실적 파일 20개 합치는데 30분 걸리던 걸 10초 만에 끝냈습니다!', createdAt: '2026-11-22' },
      { id: 'c-102', author: '박주임', content: 'StartRow만 1로 바꿔서 첫 번째 파일 헤더도 같이 가져오게 응용했습니다. 감사합니다.', createdAt: '2026-11-23' }
    ]
  },
  {
    id: 'flow-2',
    title: '폴더 내 파일명 일괄 변경 및 날짜 접두사 붙이기',
    summary: '선택한 폴더 안의 모든 파일 이름 앞에 오늘 날짜(YYYYMMDD_) 접두사를 자동으로 붙여 정리합니다.',
    category: '파일/폴더 정리',
    difficulty: '입문',
    copyCount: 365,
    likeCount: 98,
    author: '정리왕김대리',
    createdAt: '2026-11-18',
    actionTags: ['파일정리', 'File.RenameFiles', 'DateTime'],
    prerequisites: '별도 사전 준비물이 없습니다. 실행 시 폴더 선택 창이 자동으로 열립니다.',
    stepsGuide: [
      '현재 시스템 날짜를 가져와 YYYYMMDD 형식의 텍스트로 변환합니다.',
      '사용자가 정리할 대상 폴더를 직접 선택할 수 있도록 대화상자를 띄웁니다.',
      '선택된 폴더의 모든 파일 목록을 불러와 이름 앞에 날짜 접두사를 일괄 추가합니다.'
    ],
    variablesGuide: '날짜 형식을 변경하고 싶다면 CustomFormat의 yyyyMMdd를 yyyy-MM-dd 등으로 수정하세요.',
    robinScript: `DateTime.GetCurrentDateTime.Local DateTimeFormat: DateTime.DateTimeFormat.DateOnly CurrentDateTime=> CurrentDate
Text.ConvertDateTimeToText.FromCustomDateTime DateTime: CurrentDate CustomFormat: $'''yyyyMMdd''' Result=> TodayStr
Display.SelectFolder Description: $'''파일명 앞에 날짜를 붙일 폴더를 선택하세요''' InitialDirectory: $'''C:\\''' IsTopMost: True SelectedFolder=> TargetFolder ButtonPressed=> ButtonPressed
Folder.GetFiles Folder: TargetFolder FileFilter: $'''*''' IncludeSubfolders: False FailOnAccessDenied: True Files=> FilesToRename
File.RenameFiles.RenameAddText Files: FilesToRename TextToAdd: $'''%TodayStr%_''' AddTextPosition: File.AddTextPosition.BeforeName IfFileExists: File.IfFileExists.DoNothing RenamedFiles=> RenamedFiles
Display.ShowMessageDialog.ShowMessage Title: $'''변경 완료''' Message: $'''총 %RenamedFiles.Count%개 파일명 앞에 %TodayStr%_ 접두사를 추가했습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-201', author: '문서요정', content: '스캔한 영수증 파일 정리할 때 완전 필수템입니다!', createdAt: '2026-11-21' }
    ]
  },
  {
    id: 'flow-3',
    title: '다운로드 폴더 확장자별 자동 분류 정리기',
    summary: '지저분한 다운로드 폴더의 파일들을 문서(PDF/DOCX), 이미지(JPG/PNG), 압축(ZIP) 폴더로 자동 이동합니다.',
    category: '파일/폴더 정리',
    difficulty: '입문',
    copyCount: 319,
    likeCount: 112,
    author: '칼퇴요정',
    createdAt: '2026-11-21',
    actionTags: ['파일정리', 'Folder.Create', 'File.Move', 'SWITCH'],
    prerequisites: '정리 대상이 되는 다운로드 폴더 경로만 확인해 두세요.',
    stepsGuide: [
      '다운로드 폴더 내 하위 폴더를 제외한 모든 파일 목록을 가져옵니다.',
      '각 파일의 확장자(소문자 기준)를 확인해 문서/이미지/압축/기타로 분류합니다.',
      '해당 카테고리 폴더가 없으면 자동 생성하고 파일을 이동시킵니다.'
    ],
    variablesGuide: 'DownloadDir 변수를 본인의 Windows 사용자 계정에 맞는 다운로드 경로로 수정하세요.',
    robinScript: `SET DownloadDir TO $'''C:\\Users\\User\\Downloads'''
Folder.GetFiles Folder: DownloadDir FileFilter: $'''*''' IncludeSubfolders: False FailOnAccessDenied: True Files=> AllFiles
LOOP FOREACH CurrentFile IN AllFiles
    Text.ChangeCase Text: CurrentFile.Extension Case: Text.CaseOption.LowerCase Result=> Ext
    IF (Ext = $'''.pdf''' OR Ext = $'''.xlsx''' OR Ext = $'''.docx''') THEN
        SET DestFolder TO $'''%DownloadDir%\\문서'''
    ELSE IF (Ext = $'''.jpg''' OR Ext = $'''.png''' OR Ext = $'''.webp''') THEN
        SET DestFolder TO $'''%DownloadDir%\\이미지'''
    ELSE IF (Ext = $'''.zip''' OR Ext = $'''.7z''') THEN
        SET DestFolder TO $'''%DownloadDir%\\압축파일'''
    ELSE
        SET DestFolder TO $'''%DownloadDir%\\기타'''
    END
    IF (Folder.IfFolderExists.DoesNotExist Path: DestFolder) THEN
        Folder.Create FolderPath: DownloadDir FolderName: DestFolder.Name Folder=> CreatedFolder
    END
    File.Move Files: CurrentFile Destination: DestFolder IfFileExists: File.IfFileExists.Overwrite MovedFiles=> MovedFiles
END
Display.ShowMessageDialog.ShowMessage Title: $'''정리 완료''' Message: $'''다운로드 폴더 파일 분류가 완료되었습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-301', author: '미니멀리스트', content: '500개 넘게 쌓여있던 다운로드 폴더가 3초 만에 깨끗해졌습니다.', createdAt: '2026-11-23' }
    ]
  },
  {
    id: 'flow-4',
    title: '거래처별 월말 안내 이메일 및 첨부파일 일괄 발송',
    summary: '엑셀에 정리된 거래처 목록(이메일, 담당자명, 첨부파일 경로)을 읽어 Outlook으로 맞춤형 메일을 자동 발송합니다.',
    category: '이메일/메신저',
    difficulty: '중급',
    copyCount: 289,
    likeCount: 91,
    author: '오피스히어로',
    createdAt: '2026-11-15',
    actionTags: ['이메일', 'Outlook.SendEmail', 'Excel.ReadFromExcel'],
    prerequisites: 'PC에 Microsoft Outlook 데스크탑 앱이 로그인되어 있어야 하며, 거래처 목록 엑셀(A:이메일, B:담당자명, C:첨부파일경로)을 준비하세요.',
    stepsGuide: [
      '거래처 목록이 저장된 엑셀 파일을 열어 데이터를 테이블로 읽어옵니다.',
      '로컬 Outlook 인스턴스를 실행합니다.',
      '행 단위로 반복하며 담당자명을 본문에 삽입하고, 지정된 거래명세서 파일을 첨부해 메일을 발송합니다.'
    ],
    variablesGuide: 'ClientExcelPath(엑셀 경로), SenderAccount(발신 이메일 주소), 메일 제목/본문 문구를 환경에 맞게 수정하세요.',
    robinScript: `SET ClientExcelPath TO $'''C:\\Users\\User\\Desktop\\clients_list.xlsx'''
SET SenderAccount TO $'''finance@company.com'''
Excel.LaunchExcel.LaunchAndOpenUnderExistingProcess Path: ClientExcelPath Visible: False ReadOnly: True Instance=> ExcelInst
Excel.GetFirstFreeColumnRow Instance: ExcelInst FirstFreeColumn=> LastCol FirstFreeRow=> LastRow
Excel.ReadFromExcel.ReadCells Instance: ExcelInst StartColumn: 1 StartRow: 2 EndColumn: 3 EndRow: LastRow - 1 ReadAsText: True FirstLineIsHeader: False RangeValue=> ClientTable
Excel.CloseExcel.Close Instance: ExcelInst
Outlook.Launch Instance=> OutlookInst
LOOP FOREACH Row IN ClientTable
    Outlook.SendEmailThroughOutlook.SendEmail Instance: OutlookInst Account: SenderAccount SendTo: Row[0] Subject: $'''[월말 정산 안내] %Row[1]% 담당자님 거래명세서 송부드립니다.''' Body: $'''안녕하세요, %Row[1]% 담당자님.\n이번 달 거래명세서를 첨부하여 송부드립니다. 확인 부탁드립니다.''' IsBodyHtml: False Attachments: Row[2]
END
Outlook.Close Instance: OutlookInst
Display.ShowMessageDialog.ShowMessage Title: $'''발송 완료''' Message: $'''총 %ClientTable.RowsCount%곳의 거래처에 메일 발송을 완료했습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-401', author: '회계팀최과장', content: '오발송 걱정 없이 테스트 계정으로 먼저 돌려보고 실전 투입했는데 정확하네요!', createdAt: '2026-11-19' }
    ]
  },
  {
    id: 'flow-5',
    title: 'PDF 문서 텍스트 자동 추출 및 엑셀 정리',
    summary: '폴더 내 여러 PDF 파일(영수증·계약서·청구서)에서 텍스트를 일괄 추출해 파일명과 함께 엑셀 시트로 정리합니다.',
    category: '엑셀/문서',
    difficulty: '입문',
    copyCount: 342,
    likeCount: 105,
    author: '문서자동화랩',
    createdAt: '2026-11-19',
    actionTags: ['PDF', '엑셀', 'Pdf.ExtractText', 'Excel.WriteToExcel'],
    prerequisites: '텍스트 선택이 가능한 PDF 파일들이 들어 있는 폴더를 준비하세요(스캔 이미지는 OCR 액션 필요).',
    stepsGuide: [
      'PDF 폴더에서 모든 .pdf 파일 목록을 불러옵니다.',
      '새 엑셀 문서를 열고 A열에 파일명, B열에 추출 텍스트 헤더를 작성합니다.',
      '각 PDF에서 전체 텍스트를 추출해 엑셀 행에 순서대로 기록합니다.'
    ],
    variablesGuide: 'PdfFolder 변수 값을 본인의 PDF 보관 폴더 경로로 수정하세요.',
    robinScript: `SET PdfFolder TO $'''C:\\Users\\User\\Desktop\\pdf_docs'''
Folder.GetFiles Folder: PdfFolder FileFilter: $'''*.pdf''' IncludeSubfolders: False FailOnAccessDenied: True Files=> PdfFiles
Excel.LaunchExcel.LaunchUnderExistingProcess Visible: True Instance=> ExcelInst
Excel.WriteToExcel.WriteCell Instance: ExcelInst Value: $'''파일명''' Column: $'''A''' Row: 1
Excel.WriteToExcel.WriteCell Instance: ExcelInst Value: $'''추출된 텍스트''' Column: $'''B''' Row: 1
SET RowIdx TO 2
LOOP FOREACH PdfFile IN PdfFiles
    Pdf.ExtractTextFromPDF.ExtractText PDFFile: PdfFile.FullName DetectLayout: True ExtractedText=> ExtractedText
    Excel.WriteToExcel.WriteCell Instance: ExcelInst Value: PdfFile.Name Column: $'''A''' Row: RowIdx
    Excel.WriteToExcel.WriteCell Instance: ExcelInst Value: ExtractedText Column: $'''B''' Row: RowIdx
    SET RowIdx TO RowIdx + 1
END
Display.ShowMessageDialog.ShowMessage Title: $'''추출 완료''' Message: $'''총 %PdfFiles.Count%개의 PDF 텍스트 정리가 완료되었습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-501', author: '총무팀이대리', content: '청구서 PDF 40개에서 금액이랑 날짜 뽑아내는 데 기반 코드로 아주 잘 썼습니다.', createdAt: '2026-11-22' }
    ]
  },
  {
    id: 'flow-6',
    title: '쇼핑몰 경쟁사 상품 가격 및 리뷰 자동 수집',
    summary: '지정한 키워드로 쇼핑몰 검색 결과 페이지에서 상품명, 판매가, 리뷰 수를 자동 추출해 엑셀 파일로 저장합니다.',
    category: '웹/크롤링',
    difficulty: '중급',
    copyCount: 418,
    likeCount: 147,
    author: '데이터수집가',
    createdAt: '2026-11-22',
    actionTags: ['크롤링', 'WebAutomation', 'ExtractData', '엑셀'],
    prerequisites: 'Chrome 또는 Edge 브라우저에 Power Automate 공식 웹 확장 프로그램이 설치 및 활성화되어 있어야 합니다.',
    stepsGuide: [
      '조사할 상품 키워드를 입력받는 입력창을 띄웁니다.',
      'Chrome 브라우저를 실행해 대상 쇼핑몰 검색 페이지로 이동합니다.',
      '웹 데이터 추출 액션으로 상품명, 가격, 리뷰 수 리스트를 수집합니다.',
      '수집한 데이터를 새 엑셀 시트에 기록하고 브라우저를 종료합니다.'
    ],
    variablesGuide: 'TargetUrl의 쇼핑몰 주소와 CSS 선택자(Control)를 모니터링하려는 쇼핑몰 구조에 맞게 수정하세요.',
    robinScript: `Display.InputDialog Title: $'''모니터링 키워드''' Message: $'''수집할 상품 키워드를 입력하세요:''' DefaultValue: $'''무선 키보드''' InputType: Display.InputType.SingleLine IsTopMost: True UserInput=> Keyword ButtonPressed=> ButtonPressed
SET TargetUrl TO $'''https://shopping.example.com/search?q=%Keyword%'''
WebAutomation.LaunchChrome.LaunchChrome Url: TargetUrl WindowState: WebAutomation.BrowserWindowState.Maximized ClearCache: False ClearCookies: False WaitForPageToLoadTimeout: 60 BrowserInstance=> Browser
WebAutomation.ExtractData.ExtractList BrowserInstance: Browser Control: $'''div.product-card''' ExtractionParameters: {[$'''h3.title''', $'''Own Text'''], [$'''span.price''', $'''Own Text'''], [$'''span.review-cnt''', $'''Own Text''']} PostProcessData: False TimeoutInSeconds: 60 ExtractedData=> ProductList
Excel.LaunchExcel.LaunchUnderExistingProcess Visible: True Instance=> ExcelInst
Excel.WriteToExcel.WriteCell Instance: ExcelInst Value: ProductList Column: $'''A''' Row: 1
WebAutomation.CloseWebBrowser BrowserInstance: Browser
Display.ShowMessageDialog.ShowMessage Title: $'''수집 완료''' Message: $'''%Keyword% 상품 정보 %ProductList.RowsCount%건을 수집했습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-601', author: '스마트스토어대표', content: '매일 아침 경쟁사 가격 변동 체크하는 시간이 1/10로 줄었어요!', createdAt: '2026-11-24' }
    ]
  },
  {
    id: 'flow-7',
    title: '이미지 폴더 일괄 리사이즈 및 파일 형식 변환',
    summary: '블로그·상세페이지용으로 폴더 내 모든 PNG/JPG 이미지의 가로폭을 1080px로 맞추고 경량 JPG로 일괄 변환합니다.',
    category: '이미지 처리',
    difficulty: '중급',
    copyCount: 254,
    likeCount: 83,
    author: '네클리아',
    createdAt: '2026-11-17',
    actionTags: ['이미지', 'PowerShell', 'Folder.GetFiles'],
    prerequisites: '원본 이미지 폴더(raw)와 변환 결과가 저장될 출력 폴더(resized)를 미리 생성해 두세요.',
    stepsGuide: [
      '원본 폴더에서 JPG, PNG 이미지 파일 목록을 가져옵니다.',
      '내장 PowerShell 스크립트를 호출해 비율을 유지하며 가로폭 1080px로 리사이즈합니다.',
      '변환된 이미지를 JPG 포맷으로 출력 폴더에 저장합니다.'
    ],
    variablesGuide: 'SourceDir(원본 경로), OutputDir(출력 경로), 그리고 스크립트 내 $newW = 1080 값을 원하는 픽셀로 조정하세요.',
    robinScript: `SET SourceDir TO $'''C:\\Images\\raw'''
SET OutputDir TO $'''C:\\Images\\resized'''
Folder.GetFiles Folder: SourceDir FileFilter: $'''*.jpg;*.png''' IncludeSubfolders: False FailOnAccessDenied: True Files=> ImageFiles
LOOP FOREACH Img IN ImageFiles
    Scripting.RunPowershellScript Script: $'''Add-Type -AssemblyName System.Drawing
$img = [System.Drawing.Image]::FromFile(\"%Img.FullName%\")
$newW = 1080
$newH = [int]($img.Height * ($newW / $img.Width))
$bmp = New-Object System.Drawing.Bitmap($newW, $newH)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.DrawImage($img, 0, 0, $newW, $newH)
$bmp.Save(\"%OutputDir%\\%Img.NameWithoutExtension%.jpg\", [System.Drawing.Imaging.ImageFormat]::Jpeg)
$g.Dispose(); $bmp.Dispose(); $img.Dispose()''' ScriptOutput=> PSOutput
END
Display.ShowMessageDialog.ShowMessage Title: $'''변환 완료''' Message: $'''총 %ImageFiles.Count%개의 이미지 리사이즈 및 JPG 변환이 끝났습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-701', author: '마케터민지', content: '포토샵 액션 없이도 PAD만으로 상세페이지 이미지 용량 줄이기가 되네요.', createdAt: '2026-11-20' }
    ]
  },
  {
    id: 'flow-8',
    title: '매일 아침 주요 경제 지표(환율·지수) 수집 후 기록',
    summary: '금융 포털에서 원/달러 환율과 코스피 지수를 자동으로 읽어와 날짜별 누적 엑셀 장부에 기록합니다.',
    category: '웹/크롤링',
    difficulty: '입문',
    copyCount: 297,
    likeCount: 88,
    author: '재테크봇',
    createdAt: '2026-11-23',
    actionTags: ['크롤링', '엑셀', 'WebAutomation', 'DateTime'],
    prerequisites: '누적 기록할 엑셀 파일(market_log.xlsx)과 Chrome/Edge PAD 웹 확장 프로그램이 필요합니다.',
    stepsGuide: [
      '오늘 날짜(YYYY-MM-DD)를 구하고 금융 지표 웹페이지에 접속합니다.',
      '원/달러 환율과 코스피 지수 텍스트를 추출합니다.',
      '누적 엑셀 파일을 열어 마지막 빈 행에 [날짜, 환율, 코스피] 순으로 기록하고 저장합니다.'
    ],
    variablesGuide: 'LogExcelPath 변수를 본인의 누적 기록용 엑셀 파일 경로로 변경하세요.',
    robinScript: `SET LogExcelPath TO $'''C:\\Users\\User\\Desktop\\market_log.xlsx'''
DateTime.GetCurrentDateTime.Local DateTimeFormat: DateTime.DateTimeFormat.DateOnly CurrentDateTime=> NowDate
Text.ConvertDateTimeToText.FromCustomDateTime DateTime: NowDate CustomFormat: $'''yyyy-MM-dd''' Result=> TodayStr
WebAutomation.LaunchChrome.LaunchChrome Url: $'''https://finance.naver.com/marketindex/''' WindowState: WebAutomation.BrowserWindowState.Minimized ClearCache: False ClearCookies: False WaitForPageToLoadTimeout: 60 BrowserInstance=> Browser
WebAutomation.GetDetailsOfElementOnWebPage BrowserInstance: Browser Control: $'''span.value''' AttributeName: $'''Own Text''' AttributeValue=> UsdRate
WebAutomation.CloseWebBrowser BrowserInstance: Browser
Excel.LaunchExcel.LaunchAndOpenUnderExistingProcess Path: LogExcelPath Visible: False ReadOnly: False Instance=> ExcelInst
Excel.GetFirstFreeRowOnColumn Instance: ExcelInst Column: $'''A''' FirstFreeRowOnColumn=> NextRow
Excel.WriteToExcel.WriteCell Instance: ExcelInst Value: TodayStr Column: $'''A''' Row: NextRow
Excel.WriteToExcel.WriteCell Instance: ExcelInst Value: UsdRate Column: $'''B''' Row: NextRow
Excel.CloseExcel.CloseAndSave Instance: ExcelInst
Display.ShowMessageDialog.ShowMessage Title: $'''기록 완료''' Message: $'''%TodayStr% 원/달러 환율(%UsdRate%) 기록이 완료되었습니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`,
    comments: [
      { id: 'c-801', author: '수출입담당', content: '매일 아침 환율 보고서 작성 전에 한 번 클릭해 두면 딱 좋습니다.', createdAt: '2026-11-24' }
    ]
  }
];

const CATEGORIES = [
  '전체',
  '엑셀/문서',
  '웹/크롤링',
  '파일/폴더 정리',
  '이미지 처리',
  '이메일/메신저',
  '로컬컴퓨터 자동화'
];

const QUICK_HASHTAGS = [
  { label: '#엑셀', query: '엑셀' },
  { label: '#파일정리', query: '파일' },
  { label: '#크롤링', query: '크롤링' },
  { label: '#PDF', query: 'PDF' },
  { label: '#이미지', query: '이미지' },
  { label: '#이메일', query: '이메일' }
];

// 1분 설치 확인 테스트용 Robin 스크립트 (요청 원문 유지)
const TEST_ROBIN_SCRIPT = `Display.ShowMessageDialog.ShowMessage Title: $'''플로우쉐어(FlowShare) 설치 확인''' Message: $'''축하합니다! Power Automate Desktop이 정상적으로 작동하고 있습니다.\\n이제 플로우쉐어의 다양한 무료 자동화 레시피를 복사해 바로 사용해 보세요!''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK DefaultButton: Display.DefaultButton.Button1 IsTopMost: True ButtonPressed=> ButtonPressed`;
// 유튜브 설치 영상 정보 및 구간별 타임스탬프 (쿠키 차단 환경 대응용 nocookie 도메인 사용)
const YOUTUBE_EMBED_BASE = 'https://www.youtube-nocookie.com/embed/RC5uWI0VGQM';
const YOUTUBE_THUMBNAIL = 'https://img.youtube.com/vi/RC5uWI0VGQM/hqdefault.jpg';
const YOUTUBE_WATCH_URL = 'https://youtu.be/RC5uWI0VGQM';
const VIDEO_TIMESTAMPS = [
  { label: '00:00 MS Store 열기', seconds: 0 },
  { label: '00:13 설치 및 프로그램 실행', seconds: 13 },
  { label: '00:27 로그인 & 새 흐름 시작', seconds: 27 }
];

// 설치 가이드 FAQ 데이터
const INSTALL_FAQS = [
  {
    q: 'Ctrl + V를 눌렀는데 PAD 편집창에 아무것도 붙여넣어지지 않아요.',
    a: 'Power Automate Desktop 편집 화면의 왼쪽 액션 메뉴가 아니라, 가운데 빈 작업 캔버스(Main) 영역을 마우스로 한 번 클릭한 뒤 Ctrl + V를 눌러주세요.'
  },
  {
    q: '무료 개인 계정으로도 플로우쉐어의 모든 레시피를 실행할 수 있나요?',
    a: '네! PC 내부에서 동작하는 엑셀 처리, 파일/폴더 정리, 웹 브라우저 제어, PDF 추출 등은 Microsoft 개인 무료 계정으로 비용 없이 무제한 실행할 수 있습니다.'
  },
  {
    q: 'Microsoft Store 버전과 MSI 설치 파일 버전의 차이는 무엇인가요?',
    a: '개인 PC나 초보자는 관리자 권한이 필요 없고 자동 업데이트되는 Microsoft Store 버전을 권장합니다. 사내 보안 정책으로 Store 접속이 막혀 있는 경우에만 MSI 설치 파일을 사용하며, 두 버전은 동시에 설치하지 마세요.'
  },
  {
    q: '웹 크롤링 레시피 실행 시 브라우저 연결 오류가 발생해요.',
    a: 'PAD 상단 메뉴의 [도구] → [브라우저 확장]에서 사용 중인 Chrome 또는 Edge 확장 프로그램을 설치하고, 브라우저 확장 관리에서 "활성화" 상태인지 확인해 주세요.'
  }
];

// AI 빌더 가상 미리보기 예시
const AI_EXAMPLES = [
  {
    prompt: '매일 아침 바탕화면 "매출" 폴더의 엑셀 합계를 구해 내 이메일로 보내줘',
    generatedScript: `# [AI 자동 생성 미리보기] 매출 엑셀 합계 추출 및 메일 발송
Folder.GetFiles Folder: $'''C:\\Users\\User\\Desktop\\매출''' FileFilter: $'''*.xlsx''' Files=> SalesFiles
Excel.LaunchExcel.LaunchAndOpenUnderExistingProcess Path: SalesFiles[0].FullName Visible: False Instance=> ExcelInst
Excel.ReadFromExcel.ReadCell Instance: ExcelInst StartColumn: $'''E''' StartRow: 20 ReadAsText: True CellValue=> TotalSales
Outlook.SendEmailThroughOutlook.SendEmail Instance: OutlookInst To: $'''me@company.com''' Subject: $'''오늘의 매출 합계 보고''' Body: $'''금일 총 매출 합계는 %TotalSales%원 입니다.'''`
  },
  {
    prompt: '다운로드 폴더에서 30일 지난 PDF 파일만 찾아 "보관함" 폴더로 옮겨줘',
    generatedScript: `# [AI 자동 생성 미리보기] 30일 경과 PDF 파일 자동 이동
DateTime.GetCurrentDateTime.Local CurrentDateTime=> NowDate
Folder.GetFiles Folder: $'''C:\\Users\\User\\Downloads''' FileFilter: $'''*.pdf''' Files=> PdfFiles
LOOP FOREACH FileItem IN PdfFiles
    DateTime.Subtract FromDate: NowDate SubstractDate: FileItem.LastModified TimeUnit: DateTime.DifferenceTimeUnit.Days TimeDifference=> DaysOld
    IF DaysOld >= 30 THEN
        File.Move Files: FileItem Destination: $'''C:\\Users\\User\\Downloads\\보관함''' IfFileExists: File.FileIfExists.Overwrite
    END
END`
  },
  {
    prompt: '특정 쇼핑몰 상품 가격을 확인해서 5만원 이하일 때 알림 창 띄워줘',
    generatedScript: `# [AI 자동 생성 미리보기] 웹 상품 목표가 도달 알림
WebAutomation.LaunchChrome.LaunchChrome Url: $'''https://example-shop.com/item/123''' BrowserInstance=> Browser
WebAutomation.GetDetailsOfElementOnWebPage BrowserInstance: Browser Control: $'''span.price''' AttributeName: $'''Own Text''' AttributeValue=> PriceText
Text.ToNumber Text: PriceText Number=> CurrentPrice
IF CurrentPrice <= 50000 THEN
    Display.ShowMessageDialog.ShowMessage Title: $'''목표가 도달!''' Message: $'''현재 가격이 %CurrentPrice%원으로 내려갔습니다!''' IsTopMost: True
END`
  }
];

export default function App() {
  // === 1. 라우팅 및 전역 상태 ===
  const getInitialPage = () => {
    if (typeof window !== 'undefined') {
      if (window.location.hash === '#explore') return 'explore';
      if (window.location.hash === '#mypage') return 'mypage';
      if (window.location.hash === '#admin') return 'admin';
    }
    return 'home';
  };

  const [currentPage, setCurrentPage] = useState(getInitialPage); // 'home' | 'explore' | 'mypage' | 'admin'
  const [flows, setFlows] = useState(INITIAL_FLOWS);
  const [likedIds, setLikedIds] = useState(() => new Set(['flow-1', 'flow-6']));
  const [selectedFlowId, setSelectedFlowId] = useState(null);
  const [isRegisterOpen, setIsRegisterOpen] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  // Supabase 인증 컨텍스트 (JWT getClaims 검증 + onAuthStateChange 실시간 동기화)
  const {
    user: authUser,
    isAuthenticated,
    isAdmin,
    isLoading: isAuthLoading,
    isPasswordRecovery,
    displayName: userDisplayName,
    signOut,
    clearPasswordRecovery,
  } = useAuth();
  const [authModalOpen, setAuthModalOpen] = useState(false);
  const [authModalMode, setAuthModalMode] = useState('login'); // 'login' | 'signup'
  const [pendingAction, setPendingAction] = useState(null); // null | 'register'
  const [viewedMemberProfile, setViewedMemberProfile] = useState(null);

  const openAuthModal = (mode = 'login') => {
    setMobileMenuOpen(false);
    setAuthModalMode(mode);
    setAuthModalOpen(true);
  };

  // 로그인 보호 액션: 프로세스 등록은 인증된 회원만 가능
  const handleOpenRegister = () => {
    setMobileMenuOpen(false);
    if (!isAuthenticated) {
      setPendingAction('register');
      showToast('프로세스 등록은 로그인 후 이용할 수 있습니다.');
      openAuthModal('login');
      return;
    }
    setIsRegisterOpen(true);
  };

  const handleAuthSuccess = ({ type, user }) => {
    const displayName = getUserDisplayName(user);
    if (type === 'password-updated') {
      clearPasswordRecovery();
      showToast('새 비밀번호가 저장되었습니다! 이제 관리자 페이지도 바로 이용하실 수 있습니다.');
      return;
    }
    if (type === 'signup') {
      showToast(`${displayName}님, 회원가입을 환영합니다!`);
    } else {
      showToast(`${displayName}님, 다시 오신 것을 환영합니다!`);
    }
    if (pendingAction === 'register') {
      setPendingAction(null);
      setIsRegisterOpen(true);
    }
  };

  // 비밀번호 재설정 링크로 돌아온 경우 새 비밀번호 설정 모달 자동 열기
  useEffect(() => {
    if (isPasswordRecovery) {
      setAuthModalMode('update-password');
      setAuthModalOpen(true);
    }
  }, [isPasswordRecovery]);

  // 이메일 인증 링크 만료/오류(#error=...) 파라미터 감지 및 안내
  useEffect(() => {
    if (typeof window === 'undefined') return;
    const rawHash = window.location.hash || '';
    if (!rawHash.includes('error=')) return;
    const params = new URLSearchParams(rawHash.replace(/^#/, ''));
    const errorDesc = params.get('error_description') || params.get('error');
    if (errorDesc) {
      showToast('이메일 링크가 만료되었거나 이미 사용되었습니다. 로그인 창에서 인증 메일 재발송 또는 비밀번호 재설정을 이용해 주세요.');
      setAuthModalMode('login');
      setAuthModalOpen(true);
      window.history.replaceState(null, '', '#home');
    }
  }, []);

  const handleSignOut = async () => {
    setMobileMenuOpen(false);
    const { error } = await signOut();
    if (error) {
      showToast('로그아웃 중 오류가 발생했습니다. 다시 시도해 주세요.');
      return;
    }
    showToast('안전하게 로그아웃되었습니다.');
  };

  // 토스트 알림 상태
  const [toast, setToast] = useState({ visible: false, message: '' });

  // 랜딩페이지 퀵 검색 입력 상태
  const [heroSearchInput, setHeroSearchInput] = useState('');

  // 탐색 페이지 필터 및 뷰 상태
  const [explorerSearch, setExplorerSearch] = useState('');
  const [selectedCategory, setSelectedCategory] = useState('전체');
  const [selectedDifficulty, setSelectedDifficulty] = useState('전체'); // '전체' | '입문' | '중급'
  const [onlyBookmarked, setOnlyBookmarked] = useState(false);
  const [sortBy, setSortBy] = useState('popular'); // 'popular' | 'likes' | 'latest'
  const [viewMode, setViewMode] = useState('grid'); // 'grid' | 'list'

  // 설치 가이드 상태
  const [testCopied, setTestCopied] = useState(false);
  const [openFaqIdx, setOpenFaqIdx] = useState(0);
  const [videoStartSec, setVideoStartSec] = useState(0);
  const [videoAutoplay, setVideoAutoplay] = useState(false);
  const [videoReloadKey, setVideoReloadKey] = useState(0);
  const [isInstallVideoPlaying, setIsInstallVideoPlaying] = useState(false);
  const [localVideoUrl, setLocalVideoUrl] = useState(null);
  const [localVideoName, setLocalVideoName] = useState('');
  const localVideoRef = useRef(null);
  const fileInputRef = useRef(null);

  // 상세 모달 내 유튜브 영상 토글 상태
  const [showModalVideo, setShowModalVideo] = useState(false);

  // AI 빌더 상태
  const [aiPrompt, setAiPrompt] = useState(AI_EXAMPLES[0].prompt);
  const [aiPreviewCode, setAiPreviewCode] = useState(AI_EXAMPLES[0].generatedScript);
  const [isGenerating, setIsGenerating] = useState(false);
  const [waitlistEmail, setWaitlistEmail] = useState('');
  const [waitlistIdea, setWaitlistIdea] = useState('');
  const [waitlistSubmitted, setWaitlistSubmitted] = useState(false);

  // 상세 모달 댓글 입력 상태
  const [commentAuthor, setCommentAuthor] = useState('');
  const [commentContent, setCommentContent] = useState('');

  // 프로세스 등록 모달 폼 상태
  const [newFlow, setNewFlow] = useState({
    title: '',
    summary: '',
    category: '엑셀/문서',
    difficulty: '입문',
    prerequisites: '',
    stepsGuide: '',
    variablesGuide: '',
    robinScript: '',
    securityConfirmed: false
  });

  // 브라우저 해시 변경 동기화
  useEffect(() => {
    const handleHashChange = () => {
      if (window.location.hash === '#explore') {
        setCurrentPage('explore');
      } else if (window.location.hash === '#mypage') {
        setCurrentPage('mypage');
      } else if (window.location.hash === '#admin') {
        setCurrentPage('admin');
      } else if (window.location.hash === '#home' || window.location.hash === '') {
        setCurrentPage('home');
      }
    };
    window.addEventListener('hashchange', handleHashChange);
    return () => window.removeEventListener('hashchange', handleHashChange);
  }, []);

  // Supabase DB에서 공개 프로세스 및 댓글 실시간 불러오기
  const fetchFlowsFromSupabase = useCallback(async () => {
    if (!supabase) return;
    try {
      const [flowsRes, commentsRes] = await Promise.all([
        supabase
          .from('flows')
          .select('*')
          .eq('is_published', true)
          .order('created_at', { ascending: false }),
        supabase
          .from('flow_comments')
          .select('id, flow_id, author, content, created_at')
          .order('created_at', { ascending: true })
      ]);

      if (flowsRes.error || !flowsRes.data) return;

      const commentsByFlow = {};
      (commentsRes.data || []).forEach((c) => {
        if (!commentsByFlow[c.flow_id]) commentsByFlow[c.flow_id] = [];
        commentsByFlow[c.flow_id].push({
          id: c.id,
          author: c.author,
          content: c.content,
          createdAt: (c.created_at || '').slice(0, 10)
        });
      });

      const mapped = flowsRes.data.map((row) => ({
        id: row.id,
        title: row.title,
        summary: row.summary || '',
        category: row.category,
        difficulty: row.difficulty,
        copyCount: row.copy_count ?? 0,
        likeCount: row.like_count ?? 0,
        author: row.author,
        authorId: row.author_id || null,
        createdAt: (row.created_at || '').slice(0, 10),
        actionTags: Array.isArray(row.action_tags) ? row.action_tags : [],
        prerequisites: row.prerequisites || '',
        stepsGuide: Array.isArray(row.steps_guide) ? row.steps_guide : [],
        variablesGuide: row.variables_guide || '',
        robinScript: row.robin_script,
        comments: commentsByFlow[row.id] || []
      }));

      setFlows(mapped);
    } catch {
      // 오프라인 또는 미설정 시 초기 샘플 데이터 유지
    }
  }, []);

  useEffect(() => {
    fetchFlowsFromSupabase();
  }, [fetchFlowsFromSupabase]);

  // 모달이 닫히거나 다른 프로세스를 열 때 모달 내 영상 토글 초기화
  useEffect(() => {
    setShowModalVideo(false);
  }, [selectedFlowId]);

  // 로컬 동영상 Object URL 메모리 해제
  useEffect(() => {
    return () => {
      if (localVideoUrl) URL.revokeObjectURL(localVideoUrl);
    };
  }, [localVideoUrl]);

  // 제작한 MP4/WebM 파일을 현재 페이지 인라인 플레이어로 불러오기
  const handleSelectLocalVideo = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (localVideoUrl) URL.revokeObjectURL(localVideoUrl);
    const objectUrl = URL.createObjectURL(file);
    setLocalVideoUrl(objectUrl);
    setLocalVideoName(file.name);
    setIsInstallVideoPlaying(true);
    showToast(`"${file.name}" 영상을 현재 페이지 인라인 플레이어에 불러왔습니다.`);
  };

  // 설치 가이드 타임스탬프 이동 핸들러 (현재 페이지 인라인 재생)
  const handleJumpToTimestamp = (seconds) => {
    setVideoStartSec(seconds);
    if (localVideoUrl && localVideoRef.current) {
      localVideoRef.current.currentTime = seconds;
      localVideoRef.current.play().catch(() => { });
      return;
    }
    setIsInstallVideoPlaying(true);
    setVideoAutoplay(true);
    setVideoReloadKey((prev) => prev + 1);
  };

  // 히어로 CTA 클릭 시 설치 영상 섹션으로 스크롤 및 즉시 인라인 재생
  const handleWatchHeroVideo = () => {
    setVideoStartSec(0);
    setIsInstallVideoPlaying(true);
    setVideoAutoplay(true);
    setVideoReloadKey((prev) => prev + 1);
    navigateToHome('install-guide-video');
    if (localVideoUrl && localVideoRef.current) {
      setTimeout(() => {
        if (localVideoRef.current) {
          localVideoRef.current.currentTime = 0;
          localVideoRef.current.play().catch(() => { });
        }
      }, 150);
    }
  };

  // 현재 선택된 상세 프로세스 객체
  const selectedFlow = useMemo(
    () => flows.find((f) => f.id === selectedFlowId) || null,
    [flows, selectedFlowId]
  );

  // 토스트 알림 헬퍼
  const showToast = (message) => {
    setToast({ visible: true, message });
    setTimeout(() => {
      setToast((prev) => ({ ...prev, visible: false }));
    }, 3400);
  };

  // 클립보드 복사 유틸리티
  const copyToClipboard = async (text) => {
    try {
      if (navigator.clipboard && window.isSecureContext) {
        await navigator.clipboard.writeText(text);
      } else {
        const textarea = document.createElement('textarea');
        textarea.value = text;
        textarea.style.position = 'fixed';
        textarea.style.left = '-9999px';
        document.body.appendChild(textarea);
        textarea.select();
        document.execCommand('copy');
        document.body.removeChild(textarea);
      }
      return true;
    } catch {
      return false;
    }
  };

  // === 2. 페이지 내비게이션 헬퍼 ===
  const navigateToHome = (sectionId = null) => {
    setMobileMenuOpen(false);
    setCurrentPage('home');
    if (typeof window !== 'undefined') {
      window.history.replaceState(null, '', sectionId ? `#${sectionId}` : '#home');
    }
    if (sectionId) {
      setTimeout(() => {
        const el = document.getElementById(sectionId);
        if (el) el.scrollIntoView({ behavior: 'smooth' });
      }, 60);
    } else {
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }
  };

  const navigateToExplorer = (initialQuery = null) => {
    setMobileMenuOpen(false);
    if (initialQuery !== null) {
      setExplorerSearch(initialQuery);
      setSelectedCategory('전체');
      setSelectedDifficulty('전체');
      setOnlyBookmarked(false);
    }
    setCurrentPage('explore');
    if (typeof window !== 'undefined') {
      window.history.replaceState(null, '', '#explore');
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const navigateToMyPage = (memberProfile = null) => {
    setMobileMenuOpen(false);
    const isMemberObj =
      memberProfile && typeof memberProfile === 'object' && 'id' in memberProfile;
    if (isMemberObj && isAdmin && memberProfile.id !== authUser?.id) {
      setViewedMemberProfile(memberProfile);
    } else {
      setViewedMemberProfile(null);
    }
    setCurrentPage('mypage');
    if (typeof window !== 'undefined') {
      window.history.replaceState(null, '', '#mypage');
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const navigateToAdmin = () => {
    setMobileMenuOpen(false);
    setCurrentPage('admin');
    if (typeof window !== 'undefined') {
      window.history.replaceState(null, '', '#admin');
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  // 랜딩페이지 퀵 검색 제출 -> 탐색 페이지로 쿼리 전달하며 이동
  const handleHeroSearchSubmit = (e) => {
    e.preventDefault();
    navigateToExplorer(heroSearchInput.trim());
  };

  // === 3. 인터랙션 핸들러 ===
  const handleCopyFlowScript = async (flow) => {
    await copyToClipboard(flow.robinScript);
    setFlows((prev) =>
      prev.map((item) =>
        item.id === flow.id ? { ...item, copyCount: item.copyCount + 1 } : item
      )
    );
    showToast('클립보드에 복사되었습니다! PAD 새 흐름 편집창에서 Ctrl+V로 붙여넣으세요.');
  };

  const handleCopyTestScript = async () => {
    await copyToClipboard(TEST_ROBIN_SCRIPT);
    setTestCopied(true);
    showToast('클립보드에 복사되었습니다! PAD 새 흐름 편집창에서 Ctrl+V로 붙여넣으세요.');
    setTimeout(() => setTestCopied(false), 2500);
  };

  const handleToggleLike = (e, flowId) => {
    if (e) e.stopPropagation();
    const isLiked = likedIds.has(flowId);
    const nextLiked = new Set(likedIds);
    if (isLiked) {
      nextLiked.delete(flowId);
    } else {
      nextLiked.add(flowId);
    }
    setLikedIds(nextLiked);

    setFlows((prev) =>
      prev.map((item) =>
        item.id === flowId
          ? { ...item, likeCount: item.likeCount + (isLiked ? -1 : 1) }
          : item
      )
    );
    showToast(isLiked ? '저장(좋아요)을 취소했습니다.' : '내 보관함(좋아요)에 저장되었습니다.');
  };

  // 댓글 추가 핸들러 (Supabase DB 연동)
  const handleAddComment = async (e) => {
    e.preventDefault();
    if (!selectedFlow || !commentContent.trim()) return;

    const authorName = commentAuthor.trim() || userDisplayName || '익명사용자';
    const contentText = commentContent.trim();

    if (supabase && !isAuthenticated) {
      showToast('댓글 작성은 로그인 후 이용할 수 있습니다.');
      openAuthModal('login');
      return;
    }

    let insertedId = `c-${Date.now()}`;
    let createdDate = new Date().toISOString().slice(0, 10);

    if (supabase && authUser) {
      const { data, error } = await supabase
        .from('flow_comments')
        .insert({
          flow_id: selectedFlow.id,
          author: authorName,
          author_id: authUser.id,
          content: contentText
        })
        .select('id, created_at')
        .single();

      if (error) {
        showToast(`댓글 저장 중 오류가 발생했습니다: ${error.message}`);
        return;
      }
      if (data) {
        insertedId = data.id;
        createdDate = (data.created_at || createdDate).slice(0, 10);
      }
    }

    const newComment = {
      id: insertedId,
      author: authorName,
      content: contentText,
      createdAt: createdDate
    };
    setFlows((prev) =>
      prev.map((item) =>
        item.id === selectedFlow.id
          ? { ...item, comments: [...item.comments, newComment] }
          : item
      )
    );
    setCommentContent('');
    showToast('댓글이 등록되었습니다.');
  };

  // 새 프로세스 등록 핸들러 -> Supabase DB 저장 후 탐색 페이지로 이동
  const handleRegisterSubmit = async (e) => {
    e.preventDefault();
    if (!newFlow.title.trim() || !newFlow.robinScript.trim() || !newFlow.securityConfirmed) {
      return;
    }
    const parsedSteps = newFlow.stepsGuide
      .split('\n')
      .map((line) => line.trim())
      .filter(Boolean);

    const finalSummary =
      newFlow.summary.trim() || '커뮤니티 사용자가 공유한 실무 자동화 프로세스입니다.';
    const finalAuthor = userDisplayName || '나(방금 등록)';
    const finalTags = [newFlow.category.split('/')[0], '신규등록'];
    const finalPrereq = newFlow.prerequisites.trim() || '별도 사전 준비물이 없습니다.';
    const finalSteps =
      parsedSteps.length > 0
        ? parsedSteps
        : ['Power Automate Desktop에서 새 흐름을 만들고 아래 코드를 Ctrl+V로 붙여넣어 실행하세요.'];
    const finalVars =
      newFlow.variablesGuide.trim() || '코드 상단의 폴더 경로 및 변수를 본인 PC 환경에 맞게 확인해 주세요.';
    const finalScript = newFlow.robinScript.trim();

    let createdId = `flow-${Date.now()}`;
    let createdAtStr = new Date().toISOString().slice(0, 10);

    if (supabase && authUser) {
      const { data, error } = await supabase
        .from('flows')
        .insert({
          title: newFlow.title.trim(),
          summary: finalSummary,
          category: newFlow.category,
          difficulty: newFlow.difficulty,
          copy_count: 0,
          like_count: 1,
          author: finalAuthor,
          author_id: authUser.id,
          action_tags: finalTags,
          prerequisites: finalPrereq,
          steps_guide: finalSteps,
          variables_guide: finalVars,
          robin_script: finalScript,
          is_published: true
        })
        .select('id, created_at')
        .single();

      if (error) {
        showToast(`프로세스 DB 저장 실패: ${error.message}`);
        return;
      }
      if (data) {
        createdId = data.id;
        createdAtStr = (data.created_at || createdAtStr).slice(0, 10);
      }
    }

    const createdFlow = {
      id: createdId,
      title: newFlow.title.trim(),
      summary: finalSummary,
      category: newFlow.category,
      difficulty: newFlow.difficulty,
      copyCount: 0,
      likeCount: 1,
      author: finalAuthor,
      authorId: authUser?.id || null,
      createdAt: createdAtStr,
      actionTags: finalTags,
      prerequisites: finalPrereq,
      stepsGuide: finalSteps,
      variablesGuide: finalVars,
      robinScript: finalScript,
      comments: []
    };

    setFlows((prev) => [createdFlow, ...prev]);
    setLikedIds((prev) => new Set(prev).add(createdFlow.id));
    setIsRegisterOpen(false);
    setNewFlow({
      title: '',
      summary: '',
      category: '엑셀/문서',
      difficulty: '입문',
      prerequisites: '',
      stepsGuide: '',
      variablesGuide: '',
      robinScript: '',
      securityConfirmed: false
    });

    // 탐색 페이지로 이동 & 최신순 정렬로 바로 확인
    setExplorerSearch('');
    setSelectedCategory('전체');
    setSelectedDifficulty('전체');
    setOnlyBookmarked(false);
    setSortBy('latest');
    navigateToExplorer();
    showToast('새 자동화 프로세스가 등록되었습니다! 탐색 목록 최상단에서 확인해 보세요.');
  };

  // AI 빌더 미리보기 핸들러
  const handleSelectAiExample = (example) => {
    setAiPrompt(example.prompt);
    setIsGenerating(true);
    setTimeout(() => {
      setAiPreviewCode(example.generatedScript);
      setIsGenerating(false);
    }, 320);
  };

  const handleSimulateAiGenerate = (e) => {
    e.preventDefault();
    if (!aiPrompt.trim()) return;
    setIsGenerating(true);
    setTimeout(() => {
      const matched = AI_EXAMPLES.find((ex) => ex.prompt === aiPrompt.trim());
      if (matched) {
        setAiPreviewCode(matched.generatedScript);
      } else {
        setAiPreviewCode(`# [AI 자동 생성 미리보기]\n# 요청: ${aiPrompt.trim()}\nDisplay.ShowMessageDialog.ShowMessage Title: $'''플로우쉐어 AI 빌더''' Message: $'''요청하신 자동화 흐름이 AI 빌더 정식 출시 후 자동 생성됩니다.''' Icon: Display.Icon.Information Buttons: Display.Buttons.OK IsTopMost: True`);
      }
      setIsGenerating(false);
    }, 420);
  };

  const handleWaitlistSubmit = async (e) => {
    e.preventDefault();
    if (!waitlistEmail.trim()) return;

    if (supabase) {
      const { error } = await supabase.from('ai_waitlist').insert({
        email: waitlistEmail.trim(),
        idea: waitlistIdea.trim(),
        user_id: authUser?.id || null
      });
      if (error) {
        showToast(`알림 신청 저장 중 오류가 발생했습니다: ${error.message}`);
        return;
      }
    }

    setWaitlistSubmitted(true);
    showToast('AI 빌더 출시 알림 신청이 완료되었습니다!');
  };

  // === 4. 파생 데이터 계산 ===
  // 홈 화면 인기 Top 3 (복사 횟수 기준)
  const topPopularFlows = useMemo(() => {
    return [...flows].sort((a, b) => b.copyCount - a.copyCount).slice(0, 3);
  }, [flows]);

  // 카테고리별 프로세스 개수 계산
  const categoryCounts = useMemo(() => {
    const counts = { 전체: flows.length };
    CATEGORIES.forEach((cat) => {
      if (cat !== '전체') {
        counts[cat] = flows.filter((f) => f.category === cat).length;
      }
    });
    return counts;
  }, [flows]);

  // 탐색 페이지 필터 활성화 여부
  const hasActiveFilters =
    explorerSearch.trim() !== '' ||
    selectedCategory !== '전체' ||
    selectedDifficulty !== '전체' ||
    onlyBookmarked;

  const resetExplorerFilters = () => {
    setExplorerSearch('');
    setSelectedCategory('전체');
    setSelectedDifficulty('전체');
    setOnlyBookmarked(false);
  };

  // 탐색 페이지 필터링 & 정렬 결과
  const filteredAndSortedFlows = useMemo(() => {
    const q = explorerSearch.trim().toLowerCase();
    const filtered = flows.filter((flow) => {
      const matchCat = selectedCategory === '전체' || flow.category === selectedCategory;
      const matchDiff = selectedDifficulty === '전체' || flow.difficulty === selectedDifficulty;
      const matchBookmark = !onlyBookmarked || likedIds.has(flow.id);
      const matchQuery =
        !q ||
        flow.title.toLowerCase().includes(q) ||
        flow.summary.toLowerCase().includes(q) ||
        flow.category.toLowerCase().includes(q) ||
        flow.actionTags.some((t) => t.toLowerCase().includes(q));
      return matchCat && matchDiff && matchBookmark && matchQuery;
    });

    return [...filtered].sort((a, b) => {
      if (sortBy === 'popular') return b.copyCount - a.copyCount;
      if (sortBy === 'likes') return b.likeCount - a.likeCount;
      return b.createdAt.localeCompare(a.createdAt);
    });
  }, [flows, explorerSearch, selectedCategory, selectedDifficulty, onlyBookmarked, likedIds, sortBy]);

  // === 5. 페이지별 본문 렌더링 ===
  const renderPageContent = () => {
    switch (currentPage) {
      case 'admin':
        return (
          <AdminPage
            onRequireAuth={openAuthModal}
            onGoHome={() => navigateToHome()}
            onFlowsChanged={fetchFlowsFromSupabase}
            onOpenMemberMyPage={(memberProfile) => navigateToMyPage(memberProfile)}
            showToast={showToast}
          />
        );

      case 'mypage': {
        const isViewingOtherMember = Boolean(
          viewedMemberProfile && isAdmin && viewedMemberProfile.id !== authUser?.id
        );
        const targetName = isViewingOtherMember
          ? viewedMemberProfile.nickname?.trim() ||
            viewedMemberProfile.email?.split('@')[0] ||
            '회원'
          : userDisplayName;
        const targetEmail = isViewingOtherMember
          ? viewedMemberProfile.email
          : authUser?.email;
        const targetRole = isViewingOtherMember
          ? viewedMemberProfile.role
          : isAdmin
            ? 'admin'
            : 'member';
        const targetJoinedDate = (
          isViewingOtherMember ? viewedMemberProfile.created_at : authUser?.created_at
        )
          ? new Date(
              isViewingOtherMember ? viewedMemberProfile.created_at : authUser?.created_at
            ).toLocaleDateString('ko-KR')
          : '-';

        const savedFlows = flows.filter((f) => likedIds.has(f.id));
        const myFlows = flows.filter((f) =>
          isViewingOtherMember
            ? f.authorId === viewedMemberProfile.id || (targetName && f.author === targetName)
            : (authUser?.id && f.authorId === authUser.id) ||
              (userDisplayName && f.author === userDisplayName)
        );
        const memberComments = isViewingOtherMember
          ? flows.flatMap((f) =>
              (f.comments || [])
                .filter((c) => c.author === targetName)
                .map((c) => ({ ...c, flowId: f.id, flowTitle: f.title }))
            )
          : [];

        return (
          <ProtectedRoute
            title="마이페이지는 로그인 후 이용할 수 있습니다"
            description="저장한 자동화 레시피, 내가 등록한 프로세스, 계정 정보를 확인하려면 Supabase 계정으로 로그인해 주세요."
            onRequireAuth={openAuthModal}
            onGoHome={() => navigateToHome()}
          >
            <main className="max-w-6xl mx-auto px-4 sm:px-6 lg:px-8 py-10 sm:py-14 space-y-8">
              {/* 관리자 진입 시 상단 안내 바 */}
              {isAdmin && (
                <div className="flex flex-wrap items-center justify-between gap-3 px-4 py-3 rounded-2xl bg-indigo-50 border border-indigo-200/80 text-xs sm:text-sm">
                  <div className="flex items-center gap-2 text-indigo-800 font-semibold">
                    <ShieldCheck className="w-4 h-4 text-indigo-600 shrink-0" />
                    <span>
                      {isViewingOtherMember
                        ? `관리자 열람 모드: ${targetName} (${targetEmail})님의 마이페이지`
                        : '관리자 계정으로 내 마이페이지를 보고 있습니다.'}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={navigateToAdmin}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-white hover:bg-indigo-100 text-indigo-700 border border-indigo-200 text-xs font-bold transition-colors"
                  >
                    ← 관리자 페이지로 돌아가기
                  </button>
                </div>
              )}

              {/* 회원 프로필 요약 카드 */}
              <section className="bg-white rounded-3xl border border-slate-200/90 shadow-sm p-6 sm:p-8 flex flex-col sm:flex-row sm:items-center justify-between gap-6">
                <div className="flex items-center gap-4">
                  <div className="w-16 h-16 rounded-2xl bg-gradient-to-br from-blue-600 to-indigo-600 text-white text-2xl font-extrabold flex items-center justify-center shadow-md shrink-0">
                    {targetName.slice(0, 1).toUpperCase()}
                  </div>
                  <div>
                    <div
                      className={`inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[11px] font-bold mb-1.5 border ${
                        targetRole === 'admin'
                          ? 'bg-indigo-50 border-indigo-200 text-indigo-700'
                          : 'bg-emerald-50 border-emerald-200 text-emerald-700'
                      }`}
                    >
                      <ShieldCheck className="w-3.5 h-3.5" />
                      {targetRole === 'admin' ? '관리자 (admin)' : 'Supabase 인증 회원'}
                    </div>
                    <h1 className="text-xl sm:text-2xl font-extrabold text-slate-900">
                      {targetName}님의 마이페이지
                    </h1>
                    <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
                      {targetEmail} · 가입일 {targetJoinedDate}
                    </p>
                  </div>
                </div>
                {!isViewingOtherMember && (
                  <div className="flex flex-wrap items-center gap-2.5">
                    <button
                      onClick={handleOpenRegister}
                      className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold shadow-sm transition-colors"
                    >
                      <Plus className="w-4 h-4" />
                      새 프로세스 등록
                    </button>
                    <button
                      onClick={handleSignOut}
                      className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-sm font-semibold transition-colors"
                    >
                      <LogOut className="w-4 h-4" />
                      로그아웃
                    </button>
                  </div>
                )}
              </section>

              {/* 저장한 프로세스 목록 (본인 마이페이지 전용) */}
              {!isViewingOtherMember && (
                <section className="space-y-4">
                  <div className="flex items-center justify-between">
                    <h2 className="text-lg font-extrabold text-slate-900 flex items-center gap-2">
                      <Heart className="w-5 h-5 text-rose-500 fill-rose-500" />
                      내가 저장한 프로세스 ({savedFlows.length})
                    </h2>
                    <button
                      onClick={() => navigateToExplorer()}
                      className="text-xs font-semibold text-blue-600 hover:underline"
                    >
                      전체 레시피 탐색 →
                    </button>
                  </div>
                  {savedFlows.length === 0 ? (
                    <div className="bg-white rounded-2xl border border-dashed border-slate-300 p-10 text-center text-sm text-slate-500">
                      아직 저장한 프로세스가 없습니다. 마음에 드는 레시피에 하트(♥)를 눌러 보관해 보세요.
                    </div>
                  ) : (
                    <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-5">
                      {savedFlows.map((flow) => (
                        <div
                          key={flow.id}
                          onClick={() => setSelectedFlowId(flow.id)}
                          className="bg-white rounded-2xl p-5 border border-slate-200 hover:border-blue-300 hover:shadow-md transition-all cursor-pointer flex flex-col justify-between"
                        >
                          <div>
                            <div className="flex items-center justify-between gap-2 mb-2.5">
                              <span className="px-2.5 py-0.5 rounded-md bg-slate-100 text-slate-700 text-xs font-semibold">
                                {flow.category}
                              </span>
                              <span className="text-xs text-slate-400">{flow.difficulty}</span>
                            </div>
                            <h3 className="text-base font-bold text-slate-900 mb-1.5">{flow.title}</h3>
                            <p className="text-xs text-slate-600 line-clamp-2">{flow.summary}</p>
                          </div>
                          <div className="mt-4 pt-3 border-t border-slate-100 flex items-center justify-between text-xs text-slate-500">
                            <span>by {flow.author}</span>
                            <span className="inline-flex items-center gap-1">
                              <Copy className="w-3.5 h-3.5" /> {flow.copyCount}
                            </span>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </section>
              )}

              {/* 공유한 프로세스 목록 */}
              <section className="space-y-4">
                <h2 className="text-lg font-extrabold text-slate-900 flex items-center gap-2">
                  <Layers className="w-5 h-5 text-blue-600" />
                  {isViewingOtherMember
                    ? `${targetName}님이 공유한 프로세스 (${myFlows.length})`
                    : `내가 공유한 프로세스 (${myFlows.length})`}
                </h2>
                {myFlows.length === 0 ? (
                  <div className="bg-white rounded-2xl border border-dashed border-slate-300 p-10 text-center">
                    <p className="text-sm text-slate-600 font-medium">
                      아직 공유한 자동화 프로세스가 없습니다.
                    </p>
                    {!isViewingOtherMember && (
                      <button
                        onClick={handleOpenRegister}
                        className="mt-3 inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-blue-50 hover:bg-blue-100 text-blue-700 text-xs font-bold transition-colors"
                      >
                        <Plus className="w-4 h-4" />
                        첫 자동화 레시피 등록하기
                      </button>
                    )}
                  </div>
                ) : (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                    {myFlows.map((flow) => (
                      <div
                        key={flow.id}
                        onClick={() => setSelectedFlowId(flow.id)}
                        className="bg-white rounded-2xl p-5 border border-slate-200 hover:border-blue-300 hover:shadow-md transition-all cursor-pointer"
                      >
                        <div className="flex items-center justify-between gap-2 mb-2">
                          <span className="px-2.5 py-0.5 rounded-md bg-blue-50 text-blue-700 text-xs font-semibold">
                            {flow.category}
                          </span>
                          <span className="text-xs text-slate-400">{flow.createdAt}</span>
                        </div>
                        <h3 className="text-base font-bold text-slate-900 mb-1">{flow.title}</h3>
                        <p className="text-xs text-slate-600 line-clamp-2">{flow.summary}</p>
                      </div>
                    ))}
                  </div>
                )}
              </section>

              {/* 다른 회원 열람 시 작성 댓글 목록 */}
              {isViewingOtherMember && (
                <section className="space-y-4">
                  <h2 className="text-lg font-extrabold text-slate-900 flex items-center gap-2">
                    <MessageSquare className="w-5 h-5 text-emerald-600" />
                    {targetName}님이 작성한 댓글 ({memberComments.length})
                  </h2>
                  {memberComments.length === 0 ? (
                    <div className="bg-white rounded-2xl border border-dashed border-slate-300 p-8 text-center text-sm text-slate-500">
                      작성한 댓글이 없습니다.
                    </div>
                  ) : (
                    <div className="bg-white rounded-2xl border border-slate-200 divide-y divide-slate-100">
                      {memberComments.map((c) => (
                        <div
                          key={c.id}
                          onClick={() => setSelectedFlowId(c.flowId)}
                          className="p-4 hover:bg-slate-50 cursor-pointer transition-colors"
                        >
                          <div className="flex items-center justify-between gap-2 text-xs mb-1">
                            <span className="font-bold text-blue-600 truncate">{c.flowTitle}</span>
                            <span className="text-slate-400 shrink-0">{c.createdAt}</span>
                          </div>
                          <p className="text-sm text-slate-700">{c.content}</p>
                        </div>
                      ))}
                    </div>
                  )}
                </section>
              )}
            </main>
          </ProtectedRoute>
        );
      }

      case 'explore':
        return (
          <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 sm:py-12">
            {/* 탐색 페이지 헤더 */}
            <div className="flex flex-col md:flex-row md:items-end justify-between gap-4 mb-8">
              <div>
                <div className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-blue-50 text-blue-700 text-xs font-bold mb-2.5">
                  <Compass className="w-3.5 h-3.5" />
                  실무 자동화 레시피 라이브러리
                </div>
                <h1 className="text-2xl sm:text-3xl font-extrabold text-slate-900">
                  실무 자동화 프로세스 탐색
                </h1>
                <p className="text-sm sm:text-base text-slate-600 mt-1.5">
                  검증된 Power Automate Desktop 흐름을 검색하고 복사 한 번으로 내 업무에 적용하세요.
                </p>
              </div>
              <button
                onClick={handleOpenRegister}
                className="self-start md:self-auto inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold shadow-sm transition-colors"
              >
                <Plus className="w-4 h-4" />
                나만의 프로세스 공유하기
              </button>
            </div>

            {/* 탐색 검색창 및 추천 해시태그 */}
            <div className="bg-white rounded-2xl p-4 sm:p-5 border border-slate-200/80 shadow-sm mb-6">
              <div className="relative flex items-center">
                <Search className="w-5 h-5 text-slate-400 absolute left-4 pointer-events-none" />
                <input
                  type="text"
                  value={explorerSearch}
                  onChange={(e) => setExplorerSearch(e.target.value)}
                  placeholder="제목, 설명, 카테고리 또는 액션 태그로 검색 (예: 엑셀, PDF, 크롤링, Outlook)"
                  className="w-full pl-11 pr-10 py-3 rounded-xl border border-slate-300 bg-slate-50/70 focus:bg-white text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-500 transition-all"
                />
                {explorerSearch && (
                  <button
                    onClick={() => setExplorerSearch('')}
                    className="absolute right-3 p-1 rounded-lg text-slate-400 hover:text-slate-600 hover:bg-slate-200/60"
                    aria-label="검색어 지우기"
                  >
                    <X className="w-4 h-4" />
                  </button>
                )}
              </div>

              <div className="mt-3 flex flex-wrap items-center gap-2">
                <span className="text-xs font-semibold text-slate-500 mr-1">추천 태그:</span>
                {QUICK_HASHTAGS.map((tag) => (
                  <button
                    key={tag.label}
                    onClick={() => setExplorerSearch(tag.query)}
                    className={`px-2.5 py-1 rounded-lg text-xs font-semibold transition-colors ${explorerSearch.toLowerCase() === tag.query.toLowerCase()
                      ? 'bg-blue-600 text-white'
                      : 'bg-slate-100 hover:bg-slate-200 text-slate-700'
                      }`}
                  >
                    {tag.label}
                  </button>
                ))}
              </div>
            </div>

            {/* 2단 레이아웃: 좌측 필터 사이드바 + 우측 프로세스 리스트 */}
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
              {/* 좌측 필터 사이드바 */}
              <aside className="lg:col-span-3 bg-white rounded-2xl p-5 border border-slate-200/80 shadow-sm space-y-5 lg:sticky lg:top-24">
                <div className="flex items-center justify-between">
                  <h2 className="text-sm font-extrabold text-slate-900 flex items-center gap-1.5">
                    <Filter className="w-4 h-4 text-blue-600" />
                    상세 필터
                  </h2>
                  {hasActiveFilters && (
                    <button
                      onClick={resetExplorerFilters}
                      className="text-xs font-semibold text-blue-600 hover:text-blue-800 inline-flex items-center gap-1"
                    >
                      <RotateCcw className="w-3 h-3" />
                      초기화
                    </button>
                  )}
                </div>

                {/* 카테고리 필터 */}
                <div>
                  <h3 className="text-xs font-bold uppercase tracking-wider text-slate-500 mb-2.5">
                    카테고리
                  </h3>
                  <div className="space-y-1">
                    {CATEGORIES.map((cat) => {
                      const active = selectedCategory === cat;
                      return (
                        <button
                          key={cat}
                          onClick={() => setSelectedCategory(cat)}
                          className={`w-full flex items-center justify-between px-3 py-2 rounded-xl text-xs sm:text-sm font-medium transition-colors ${active
                            ? 'bg-blue-50 text-blue-700 font-bold border border-blue-200/70'
                            : 'text-slate-600 hover:bg-slate-50'
                            }`}
                        >
                          <span>{cat}</span>
                          <span
                            className={`px-2 py-0.5 rounded-full text-[11px] font-bold ${active
                              ? 'bg-blue-600 text-white'
                              : 'bg-slate-100 text-slate-500'
                              }`}
                          >
                            {categoryCounts[cat] || 0}
                          </span>
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* 난이도 필터 */}
                <div className="pt-4 border-t border-slate-100">
                  <h3 className="text-xs font-bold uppercase tracking-wider text-slate-500 mb-2.5">
                    난이도
                  </h3>
                  <div className="space-y-1.5">
                    {[
                      { value: '전체', label: '전체 난이도' },
                      { value: '입문', label: '입문 (복붙 즉시 실행)' },
                      { value: '중급', label: '중급 (변수 수정 필요)' }
                    ].map((opt) => {
                      const active = selectedDifficulty === opt.value;
                      return (
                        <button
                          key={opt.value}
                          onClick={() => setSelectedDifficulty(opt.value)}
                          className={`w-full text-left px-3 py-2 rounded-xl text-xs sm:text-sm font-medium transition-colors flex items-center gap-2 ${active
                            ? 'bg-indigo-50 text-indigo-700 font-bold border border-indigo-200/70'
                            : 'text-slate-600 hover:bg-slate-50'
                            }`}
                        >
                          <span
                            className={`w-2 h-2 rounded-full ${active ? 'bg-indigo-600' : 'bg-slate-300'
                              }`}
                          />
                          {opt.label}
                        </button>
                      );
                    })}
                  </div>
                </div>

                {/* 북마크(좋아요) 토글 스위치 */}
                <div className="pt-4 border-t border-slate-100">
                  <button
                    type="button"
                    onClick={() => setOnlyBookmarked(!onlyBookmarked)}
                    className="w-full flex items-center justify-between gap-3 text-left group"
                  >
                    <div>
                      <span className="block text-sm font-bold text-slate-800 group-hover:text-blue-600 transition-colors">
                        내가 저장한 프로세스만
                      </span>
                      <span className="text-xs text-slate-500">
                        좋아요 표시한 {likedIds.size}개 모아보기
                      </span>
                    </div>
                    <div
                      className={`w-11 h-6 rounded-full transition-colors p-0.5 shrink-0 ${onlyBookmarked ? 'bg-rose-500' : 'bg-slate-300'
                        }`}
                    >
                      <div
                        className={`w-5 h-5 rounded-full bg-white shadow transition-transform ${onlyBookmarked ? 'translate-x-5' : 'translate-x-0'
                          }`}
                      />
                    </div>
                  </button>
                </div>
              </aside>

              {/* 우측 프로세스 리스트 영역 */}
              <div className="lg:col-span-9">
                {/* 정렬 및 뷰 전환 툴바 */}
                <div className="flex flex-wrap items-center justify-between gap-3 mb-5 bg-white px-4 py-3 rounded-2xl border border-slate-200/80 shadow-sm">
                  <div className="flex items-center gap-2 text-xs sm:text-sm text-slate-600">
                    <span className="font-semibold text-slate-900">
                      {filteredAndSortedFlows.length}개
                    </span>
                    <span>의 자동화 레시피</span>
                    {hasActiveFilters && (
                      <button
                        onClick={resetExplorerFilters}
                        className="ml-2 inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-xs font-semibold text-slate-700"
                      >
                        <RotateCcw className="w-3 h-3" />
                        초기화
                      </button>
                    )}
                  </div>

                  <div className="flex items-center gap-3">
                    {/* 정렬 드롭다운 */}
                    <select
                      value={sortBy}
                      onChange={(e) => setSortBy(e.target.value)}
                      className="px-3 py-1.5 rounded-xl border border-slate-200 bg-slate-50 text-xs sm:text-sm font-semibold text-slate-700 focus:outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      <option value="popular">인기순 (복사 많은 순)</option>
                      <option value="likes">좋아요순</option>
                      <option value="latest">최신순</option>
                    </select>

                    {/* 레이아웃 전환 버튼 */}
                    <div className="inline-flex rounded-xl border border-slate-200 bg-slate-50 p-1">
                      <button
                        onClick={() => setViewMode('grid')}
                        className={`p-1.5 rounded-lg transition-colors ${viewMode === 'grid'
                          ? 'bg-white text-blue-600 shadow-sm'
                          : 'text-slate-500 hover:text-slate-800'
                          }`}
                        title="카드형 보기"
                        aria-label="카드형 보기"
                      >
                        <LayoutGrid className="w-4 h-4" />
                      </button>
                      <button
                        onClick={() => setViewMode('list')}
                        className={`p-1.5 rounded-lg transition-colors ${viewMode === 'list'
                          ? 'bg-white text-blue-600 shadow-sm'
                          : 'text-slate-500 hover:text-slate-800'
                          }`}
                        title="리스트형 보기"
                        aria-label="리스트형 보기"
                      >
                        <List className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                </div>

                {/* 결과 목록 */}
                {filteredAndSortedFlows.length === 0 ? (
                  <div className="bg-white rounded-3xl border border-dashed border-slate-300 p-14 text-center">
                    <Search className="w-11 h-11 text-slate-300 mx-auto mb-3" />
                    <p className="text-base font-bold text-slate-800">
                      조건에 맞는 자동화 프로세스가 없습니다.
                    </p>
                    <p className="text-sm text-slate-500 mt-1.5">
                      검색어나 카테고리·난이도 필터를 조정하거나 필터를 초기화해 보세요.
                    </p>
                    <button
                      onClick={resetExplorerFilters}
                      className="mt-5 inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold shadow-sm"
                    >
                      <RotateCcw className="w-4 h-4" />
                      필터 초기화
                    </button>
                  </div>
                ) : viewMode === 'grid' ? (
                  /* 카드형(Grid) 뷰 */
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                    {filteredAndSortedFlows.map((flow) => {
                      const isLiked = likedIds.has(flow.id);
                      return (
                        <div
                          key={flow.id}
                          onClick={() => setSelectedFlowId(flow.id)}
                          className="group bg-white rounded-2xl p-6 border border-slate-200/90 shadow-sm hover:shadow-md hover:border-blue-300 transition-all cursor-pointer flex flex-col justify-between"
                        >
                          <div>
                            <div className="flex items-center justify-between gap-2 mb-3">
                              <span className="px-2.5 py-1 rounded-md bg-blue-50 text-blue-700 text-xs font-semibold">
                                {flow.category}
                              </span>
                              <span
                                className={`px-2.5 py-1 rounded-md text-xs font-semibold ${flow.difficulty === '입문'
                                  ? 'bg-emerald-50 text-emerald-700 border border-emerald-200/70'
                                  : 'bg-amber-50 text-amber-700 border border-amber-200/70'
                                  }`}
                              >
                                {flow.difficulty}
                              </span>
                            </div>

                            <h3 className="text-lg font-bold text-slate-900 group-hover:text-blue-600 transition-colors mb-2 leading-snug">
                              {flow.title}
                            </h3>
                            <p className="text-sm text-slate-600 leading-relaxed line-clamp-2 mb-4">
                              {flow.summary}
                            </p>

                            {/* 액션 태그 */}
                            <div className="flex flex-wrap gap-1.5 mb-5">
                              {flow.actionTags.slice(0, 3).map((tag) => (
                                <span
                                  key={tag}
                                  className="px-2 py-0.5 rounded bg-slate-100 text-slate-500 text-[11px] font-medium"
                                >
                                  #{tag}
                                </span>
                              ))}
                            </div>
                          </div>

                          <div className="pt-4 border-t border-slate-100 flex items-center justify-between text-xs text-slate-500">
                            <div className="flex items-center gap-2">
                              <span className="font-semibold text-slate-700">{flow.author}</span>
                              <span className="text-slate-300">·</span>
                              <span>{flow.createdAt}</span>
                            </div>
                            <div className="flex items-center gap-3">
                              <span className="inline-flex items-center gap-1" title="복사 횟수">
                                <Copy className="w-3.5 h-3.5 text-slate-400" />
                                {flow.copyCount}
                              </span>
                              <span className="inline-flex items-center gap-1" title="댓글 수">
                                <MessageSquare className="w-3.5 h-3.5 text-slate-400" />
                                {flow.comments.length}
                              </span>
                              <button
                                onClick={(e) => handleToggleLike(e, flow.id)}
                                className={`inline-flex items-center gap-1 px-2 py-1 rounded-lg transition-colors ${isLiked
                                  ? 'bg-rose-50 text-rose-600 font-semibold'
                                  : 'hover:bg-slate-100 text-slate-500'
                                  }`}
                                title="좋아요/저장"
                              >
                                <Heart
                                  className={`w-3.5 h-3.5 ${isLiked ? 'fill-rose-500 text-rose-500' : ''
                                    }`}
                                />
                                {flow.likeCount}
                              </button>
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                ) : (
                  /* 리스트형(List) 뷰 */
                  <div className="space-y-3.5">
                    {filteredAndSortedFlows.map((flow) => {
                      const isLiked = likedIds.has(flow.id);
                      return (
                        <div
                          key={flow.id}
                          onClick={() => setSelectedFlowId(flow.id)}
                          className="group bg-white rounded-2xl p-5 border border-slate-200/90 shadow-sm hover:shadow-md hover:border-blue-300 transition-all cursor-pointer flex flex-col sm:flex-row sm:items-center justify-between gap-4"
                        >
                          <div className="flex-1 min-w-0">
                            <div className="flex flex-wrap items-center gap-2 mb-2">
                              <span className="px-2.5 py-0.5 rounded-md bg-blue-50 text-blue-700 text-xs font-semibold">
                                {flow.category}
                              </span>
                              <span
                                className={`px-2.5 py-0.5 rounded-md text-xs font-semibold ${flow.difficulty === '입문'
                                  ? 'bg-emerald-50 text-emerald-700'
                                  : 'bg-amber-50 text-amber-700'
                                  }`}
                              >
                                {flow.difficulty}
                              </span>
                              <span className="text-xs text-slate-400">
                                by {flow.author} · {flow.createdAt}
                              </span>
                            </div>
                            <h3 className="text-base sm:text-lg font-bold text-slate-900 group-hover:text-blue-600 transition-colors mb-1">
                              {flow.title}
                            </h3>
                            <p className="text-sm text-slate-600 line-clamp-1">
                              {flow.summary}
                            </p>
                          </div>

                          <div className="flex items-center gap-3 shrink-0 pt-3 sm:pt-0 border-t sm:border-t-0 border-slate-100">
                            <div className="flex items-center gap-3 text-xs text-slate-500 mr-1">
                              <span className="inline-flex items-center gap-1">
                                <Copy className="w-3.5 h-3.5 text-slate-400" />
                                {flow.copyCount}
                              </span>
                              <button
                                onClick={(e) => handleToggleLike(e, flow.id)}
                                className={`inline-flex items-center gap-1 px-2 py-1 rounded-lg transition-colors ${isLiked
                                  ? 'bg-rose-50 text-rose-600 font-semibold'
                                  : 'hover:bg-slate-100 text-slate-500'
                                  }`}
                              >
                                <Heart
                                  className={`w-3.5 h-3.5 ${isLiked ? 'fill-rose-500 text-rose-500' : ''
                                    }`}
                                />
                                {flow.likeCount}
                              </button>
                            </div>
                            <button
                              onClick={(e) => {
                                e.stopPropagation();
                                handleCopyFlowScript(flow);
                              }}
                              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-slate-900 hover:bg-blue-600 text-white text-xs font-semibold transition-colors"
                            >
                              <Copy className="w-3.5 h-3.5" />
                              코드 복사
                            </button>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            </div>
          </main>
        );

      case 'home':
      default:
        return (
          <main>
            {/* 1. 히어로 섹션 */}
            <section className="relative overflow-hidden bg-white border-b border-slate-200/80">
              <div className="absolute inset-0 bg-[radial-gradient(ellipse_at_top,_var(--tw-gradient-stops))] from-blue-50/90 via-white to-white pointer-events-none" />
              <div className="relative max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 pt-16 pb-20 sm:pt-24 sm:pb-24 text-center">
                <div className="inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-blue-50 border border-blue-200/80 text-blue-700 text-xs sm:text-sm font-semibold mb-6">
                  <Zap className="w-4 h-4 text-blue-600" />
                  <span>비용 0원 MS Power Automate Desktop 공유 허브</span>
                </div>

                <h1 className="text-3xl sm:text-5xl font-extrabold tracking-tight text-slate-900 leading-tight mb-5">
                  흐름을 나누는 <span className="text-blue-600">플로우쉐어</span>,
                  <br className="hidden sm:block" />{' '}
                  <span className="bg-gradient-to-r from-blue-600 to-indigo-600 bg-clip-text text-transparent">
                    AI가 완성하는 내일의 자동화
                  </span>
                </h1>

                <p className="max-w-2xl mx-auto text-base sm:text-lg text-slate-600 leading-relaxed mb-9">
                  Microsoft Power Automate Desktop으로 누구나 비용 부담 없이 반복 업무를 자동화하고 공유하세요.
                  검증된 레시피를 복붙 한 번으로 바로 실행하고, 곧 출시될 AI 자동 생성 기능까지 경험해 보세요.
                </p>

                {/* 연동된 퀵 검색창 -> 제출 시 탐색 페이지로 자동 이동 */}
                <form onSubmit={handleHeroSearchSubmit} className="max-w-xl mx-auto mb-8">
                  <div className="relative flex items-center">
                    <Search className="w-5 h-5 text-slate-400 absolute left-4 pointer-events-none" />
                    <input
                      type="text"
                      value={heroSearchInput}
                      onChange={(e) => setHeroSearchInput(e.target.value)}
                      placeholder="찾고 싶은 실무 자동화를 입력하세요 (예: 엑셀 취합, PDF, 크롤링)"
                      className="w-full pl-12 pr-28 py-4 rounded-2xl border border-slate-300 bg-white text-slate-900 placeholder:text-slate-400 shadow-sm focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500 text-sm sm:text-base transition-all"
                    />
                    <button
                      type="submit"
                      className="absolute right-2 px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-xs sm:text-sm font-semibold shadow-sm transition-colors"
                    >
                      탐색하기
                    </button>
                  </div>
                  <div className="mt-2.5 flex flex-wrap items-center justify-center gap-2 text-xs text-slate-500">
                    <span>인기 검색:</span>
                    {['엑셀', '파일정리', 'PDF', '크롤링'].map((kw) => (
                      <button
                        key={kw}
                        type="button"
                        onClick={() => navigateToExplorer(kw)}
                        className="hover:text-blue-600 underline underline-offset-2 font-medium"
                      >
                        #{kw}
                      </button>
                    ))}
                  </div>
                </form>

                {/* CTA 버튼 2개 */}
                <div className="flex flex-col sm:flex-row items-center justify-center gap-3.5">
                  <button
                    onClick={() => navigateToExplorer('')}
                    className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-6 py-3.5 rounded-xl bg-blue-600 hover:bg-blue-700 text-white font-semibold shadow-sm hover:shadow transition-all"
                  >
                    실무 프로세스 탐색하기
                    <ArrowRight className="w-4 h-4" />
                  </button>
                  <button
                    type="button"
                    onClick={handleWatchHeroVideo}
                    className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-6 py-3.5 rounded-xl bg-white hover:bg-slate-50 text-slate-700 font-semibold border border-slate-300 shadow-sm transition-all"
                  >
                    <PlayCircle className="w-4 h-4 text-rose-600" />
                    ▶ 37초 설치 영상 보기
                  </button>
                </div>
              </div>
            </section>

            {/* 2. 핵심 가치 3단 카드 섹션 */}
            <section className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-14 sm:py-16">
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <div className="bg-white rounded-2xl p-6 border border-slate-200/80 shadow-sm hover:shadow-md transition-shadow">
                  <div className="w-11 h-11 rounded-xl bg-blue-50 text-blue-600 flex items-center justify-center mb-4">
                    <Zap className="w-5 h-5" />
                  </div>
                  <h3 className="text-lg font-bold text-slate-900 mb-2">
                    비용 0원, 즉시 실행
                  </h3>
                  <p className="text-sm text-slate-600 leading-relaxed">
                    유료 RPA 구독이나 복잡한 코딩 없이, Microsoft가 무료로 제공하는 Power Automate Desktop으로 내 PC에서 바로 실행하세요.
                  </p>
                </div>

                <div className="bg-white rounded-2xl p-6 border border-slate-200/80 shadow-sm hover:shadow-md transition-shadow">
                  <div className="w-11 h-11 rounded-xl bg-emerald-50 text-emerald-600 flex items-center justify-center mb-4">
                    <Share2 className="w-5 h-5" />
                  </div>
                  <h3 className="text-lg font-bold text-slate-900 mb-2">
                    검증된 프로세스 공유
                  </h3>
                  <p className="text-sm text-slate-600 leading-relaxed">
                    엑셀 취합, PDF 추출, 쇼핑몰 모니터링까지. 현업에서 검증된 레시피를 복붙 한 번으로 내 업무에 즉시 적용할 수 있습니다.
                  </p>
                </div>

                <div className="bg-white rounded-2xl p-6 border border-indigo-200/80 shadow-sm hover:shadow-md transition-shadow">
                  <div className="w-11 h-11 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center mb-4">
                    <Bot className="w-5 h-5" />
                  </div>
                  <div className="flex items-center gap-2 mb-2">
                    <h3 className="text-lg font-bold text-slate-900">
                      AI 자동 생성
                    </h3>
                    <span className="px-2 py-0.5 text-[10px] font-bold rounded-full bg-indigo-50 text-indigo-600 border border-indigo-200">
                      Coming Soon
                    </span>
                  </div>
                  <p className="text-sm text-slate-600 leading-relaxed">
                    원하는 반복 업무를 한국어로 설명하기만 하면, AI API가 Power Automate Desktop 실행 코드를 자동으로 설계해 드립니다.
                  </p>
                </div>
              </div>
            </section>

            {/* 3. 인기 실무 프로세스 Top 3 미리보기 */}
            <section className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-10 sm:py-14">
              <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 mb-8">
                <div>
                  <span className="text-xs font-bold uppercase tracking-wider text-blue-600">
                    Featured Workflows
                  </span>
                  <h2 className="text-2xl sm:text-3xl font-extrabold text-slate-900 mt-1">
                    가장 많이 복사된 인기 실무 프로세스
                  </h2>
                  <p className="text-sm sm:text-base text-slate-600 mt-1.5">
                    카드를 클릭해 상세 가이드와 Robin 스크립트를 바로 확인해 보세요.
                  </p>
                </div>
                <button
                  onClick={() => navigateToExplorer('')}
                  className="self-start sm:self-auto inline-flex items-center gap-1.5 text-sm font-bold text-blue-600 hover:text-blue-800"
                >
                  전체 {flows.length}개 프로세스 보기
                  <ArrowRight className="w-4 h-4" />
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-6 mb-10">
                {topPopularFlows.map((flow, idx) => {
                  const isLiked = likedIds.has(flow.id);
                  return (
                    <div
                      key={flow.id}
                      onClick={() => setSelectedFlowId(flow.id)}
                      className="group bg-white rounded-2xl p-6 border border-slate-200/90 shadow-sm hover:shadow-md hover:border-blue-300 transition-all cursor-pointer flex flex-col justify-between relative"
                    >
                      <div>
                        <div className="flex items-center justify-between gap-2 mb-3.5">
                          <div className="flex items-center gap-2">
                            <span className="px-2 py-0.5 rounded-md bg-slate-900 text-white text-[11px] font-bold">
                              TOP {idx + 1}
                            </span>
                            <span className="px-2.5 py-0.5 rounded-md bg-blue-50 text-blue-700 text-xs font-semibold">
                              {flow.category}
                            </span>
                          </div>
                          <span
                            className={`px-2 py-0.5 rounded-md text-xs font-semibold ${flow.difficulty === '입문'
                              ? 'bg-emerald-50 text-emerald-700'
                              : 'bg-amber-50 text-amber-700'
                              }`}
                          >
                            {flow.difficulty}
                          </span>
                        </div>

                        <h3 className="text-lg font-bold text-slate-900 group-hover:text-blue-600 transition-colors mb-2 leading-snug">
                          {flow.title}
                        </h3>
                        <p className="text-sm text-slate-600 leading-relaxed line-clamp-2 mb-5">
                          {flow.summary}
                        </p>
                      </div>

                      <div className="pt-4 border-t border-slate-100 flex items-center justify-between text-xs text-slate-500">
                        <span className="font-medium text-slate-600">by {flow.author}</span>
                        <div className="flex items-center gap-3">
                          <span className="inline-flex items-center gap-1 font-semibold text-slate-700">
                            <Copy className="w-3.5 h-3.5 text-blue-500" />
                            {flow.copyCount}
                          </span>
                          <button
                            onClick={(e) => handleToggleLike(e, flow.id)}
                            className={`inline-flex items-center gap-1 px-2 py-1 rounded-md transition-colors ${isLiked
                              ? 'bg-rose-50 text-rose-600 font-semibold'
                              : 'hover:bg-slate-100 text-slate-500'
                              }`}
                          >
                            <Heart
                              className={`w-3.5 h-3.5 ${isLiked ? 'fill-rose-500 text-rose-500' : ''
                                }`}
                            />
                            {flow.likeCount}
                          </button>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>

              {/* 전용 탐색 페이지 이동 CTA 배너 */}
              <div className="text-center">
                <button
                  onClick={() => navigateToExplorer('')}
                  className="inline-flex items-center justify-center gap-2 px-8 py-4 rounded-2xl bg-slate-900 hover:bg-blue-600 text-white font-bold text-sm sm:text-base shadow-md hover:shadow-lg transition-all"
                >
                  전체 실무 프로세스 탐색하기
                  <ArrowRight className="w-5 h-5" />
                </button>
              </div>
            </section>

            {/* 4. 5분 PAD 설치 가이드 & 1분 테스트 섹션 */}
            <section id="install-guide" className="bg-white border-y border-slate-200/80 py-16 sm:py-20">
              <div className="max-w-5xl mx-auto px-4 sm:px-6 lg:px-8">
                <div className="text-center max-w-2xl mx-auto mb-10">
                  <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-blue-50 text-blue-700 text-xs font-bold mb-3">
                    <Download className="w-3.5 h-3.5" />
                    초보자 온보딩 가이드
                  </span>
                  <h2 className="text-2xl sm:text-3xl font-extrabold text-slate-900">
                    단 5분이면 충분합니다. PAD 무료 설치 &amp; 1분 테스트
                  </h2>
                  <p className="text-sm sm:text-base text-slate-600 mt-2.5">
                    Power Automate Desktop이 처음이신가요? 37초 설치 영상을 보고 아래 4단계만 따라 하면 바로 자동화를 실행할 수 있습니다.
                  </p>
                </div>

                {/* 설치 가이드 최상단 16:9 유튜브 인라인 플레이어 */}
                <div
                  id="install-guide-video"
                  className="mb-10 bg-slate-900 rounded-3xl p-4 sm:p-6 shadow-lg border border-slate-800 scroll-mt-24"
                >
                  <div className="flex flex-wrap items-center justify-between gap-2 mb-3.5 px-1">
                    <div className="flex items-center gap-2.5">
                      <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-rose-500/20 text-rose-300 border border-rose-500/30 text-xs font-bold">
                        <Play className="w-3 h-3 fill-rose-400 text-rose-400" />
                        37초 따라하기
                      </span>
                      <h3 className="text-sm sm:text-base font-bold text-white">
                        {localVideoUrl ? `로컬 영상 재생 중: ${localVideoName}` : 'MS 파워오토메이트 설치영상'}
                      </h3>
                    </div>

                    {/* 로컬 MP4 직접 재생 전환 버튼 */}
                    <div className="flex items-center gap-2">
                      <input
                        ref={fileInputRef}
                        type="file"
                        accept="video/mp4,video/webm,video/ogg"
                        onChange={handleSelectLocalVideo}
                        className="hidden"
                      />
                      {localVideoUrl ? (
                        <button
                          type="button"
                          onClick={() => {
                            URL.revokeObjectURL(localVideoUrl);
                            setLocalVideoUrl(null);
                            setLocalVideoName('');
                          }}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs font-semibold border border-slate-700 transition-colors"
                        >
                          <Film className="w-3.5 h-3.5" />
                          유튜브 임베드로 전환
                        </button>
                      ) : (
                        <button
                          type="button"
                          onClick={() => fileInputRef.current?.click()}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-blue-600/20 hover:bg-blue-600/30 text-blue-300 text-xs font-semibold border border-blue-500/30 transition-colors"
                        >
                          <Upload className="w-3.5 h-3.5" />
                          제작한 MP4 파일로 직접 재생
                        </button>
                      )}
                    </div>
                  </div>

                  {/* 반응형 16:9 인라인 플레이어 컨테이너 */}
                  <div className="relative w-full aspect-video rounded-2xl overflow-hidden bg-black border border-slate-700/80">
                    {localVideoUrl ? (
                      <video
                        ref={localVideoRef}
                        src={localVideoUrl}
                        controls
                        playsInline
                        autoPlay
                        className="w-full h-full object-contain bg-black"
                      />
                    ) : isInstallVideoPlaying ? (
                      <iframe
                        key={`install-yt-${videoStartSec}-${videoReloadKey}`}
                        src={`${YOUTUBE_EMBED_BASE}?start=${videoStartSec}&autoplay=${videoAutoplay ? 1 : 0}&rel=0&playsinline=1&modestbranding=1`}
                        title="MS 파워오토메이트 설치영상"
                        referrerPolicy="strict-origin-when-cross-origin"
                        allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share"
                        allowFullScreen
                        className="w-full h-full border-0"
                      />
                    ) : (
                      <button
                        type="button"
                        onClick={() => {
                          setIsInstallVideoPlaying(true);
                          setVideoAutoplay(true);
                          setVideoReloadKey((prev) => prev + 1);
                        }}
                        className="group relative w-full h-full flex items-center justify-center focus:outline-none"
                        aria-label="페이지 안에서 영상 바로 재생"
                      >
                        <img
                          src={YOUTUBE_THUMBNAIL}
                          alt="MS 파워오토메이트 설치영상 썸네일"
                          className="w-full h-full object-cover opacity-80 group-hover:opacity-95 group-hover:scale-[1.02] transition-all duration-300"
                        />
                        <div className="absolute inset-0 bg-gradient-to-t from-slate-950/80 via-slate-950/20 to-transparent" />
                        <div className="relative z-10 flex flex-col items-center gap-3">
                          <div className="w-16 h-16 sm:w-20 sm:h-20 rounded-full bg-rose-600 group-hover:bg-rose-500 text-white flex items-center justify-center shadow-2xl ring-4 ring-white/25 group-hover:scale-105 transition-all">
                            <Play className="w-8 h-8 sm:w-9 sm:h-9 fill-white ml-1" />
                          </div>
                          <span className="px-3.5 py-1.5 rounded-full bg-slate-950/80 text-white text-xs sm:text-sm font-semibold border border-white/15">
                            클릭하여 현재 페이지에서 바로 재생 (37초)
                          </span>
                        </div>
                      </button>
                    )}
                  </div>

                  {/* 구간별 타임스탬프 버튼 및 재생 안내 */}
                  <div className="mt-4 flex flex-col gap-3">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="text-xs font-semibold text-slate-400 mr-1">
                        구간 바로가기:
                      </span>
                      {VIDEO_TIMESTAMPS.map((ts) => {
                        const isActive = isInstallVideoPlaying && videoStartSec === ts.seconds;
                        return (
                          <button
                            key={ts.seconds}
                            type="button"
                            onClick={() => handleJumpToTimestamp(ts.seconds)}
                            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold transition-all ${isActive
                              ? 'bg-blue-600 text-white shadow-sm'
                              : 'bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700'
                              }`}
                          >
                            <Play className="w-3 h-3 fill-current" />
                            {ts.label}
                          </button>
                        );
                      })}
                    </div>

                    {!localVideoUrl && (
                      <p className="text-[11px] text-slate-400 leading-relaxed bg-slate-950/60 border border-slate-800 rounded-xl px-3.5 py-2.5">
                        <strong className="text-slate-200">인라인 재생이 차단되는 경우:</strong> ① YouTube Studio 동영상 설정에서 <strong className="text-slate-200">[퍼가기 허용]</strong>이 켜져 있는지 확인해 주세요. ② 현재 미리보기(Preview) 샌드박스 환경에서는 유튜브가 보안상 외부 도메인 재생을 막을 수 있으므로, 우측 상단의 <strong className="text-blue-300">[제작한 MP4 파일로 직접 재생]</strong> 버튼으로 바로 테스트해 보실 수 있습니다.
                      </p>
                    )}
                  </div>
                </div>

                <div className="space-y-6">
                  {/* Step 1 */}
                  <div className="bg-slate-50 rounded-2xl p-6 border border-slate-200/80">
                    <div className="flex items-start gap-4">
                      <div className="w-8 h-8 rounded-full bg-blue-600 text-white font-bold text-sm flex items-center justify-center shrink-0 mt-0.5">
                        1
                      </div>
                      <div className="flex-1">
                        <h3 className="text-lg font-bold text-slate-900 mb-1.5">
                          Windows 11 기본 내장 여부 확인하기
                        </h3>
                        <p className="text-sm text-slate-600 leading-relaxed">
                          Windows 11 사용자라면 별도 설치 없이 이미 내장되어 있을 수 있습니다.
                          작업 표시줄 검색창에서 <strong className="text-slate-900 bg-white px-1.5 py-0.5 rounded border border-slate-200">Power Automate</strong>를 검색해 파란색 화살표 앱이 보이면 바로 <strong>Step 3</strong>으로 이동하세요.
                        </p>
                      </div>
                    </div>
                  </div>

                  {/* Step 2 */}
                  <div className="bg-slate-50 rounded-2xl p-6 border border-slate-200/80">
                    <div className="flex items-start gap-4">
                      <div className="w-8 h-8 rounded-full bg-blue-600 text-white font-bold text-sm flex items-center justify-center shrink-0 mt-0.5">
                        2
                      </div>
                      <div className="flex-1">
                        <h3 className="text-lg font-bold text-slate-900 mb-3">
                          Power Automate Desktop 무료 설치하기 (Store vs MSI)
                        </h3>
                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 mb-4">
                          <a
                            href="https://apps.microsoft.com/detail/9nftch6j7fhv?hl=ko-KR&gl=KR"
                            target="_blank"
                            rel="noopener noreferrer"
                            className="group block bg-white p-4 rounded-xl border border-blue-200 hover:border-blue-400 shadow-sm hover:shadow-md transition-all cursor-pointer"
                          >
                            <div className="flex items-center justify-between mb-1.5">
                              <span className="font-bold text-slate-900 group-hover:text-blue-600 transition-colors text-sm inline-flex items-center gap-1.5">
                                방법 A. Microsoft Store
                                <ExternalLink className="w-3.5 h-3.5 text-blue-500" />
                              </span>
                              <span className="px-2 py-0.5 text-[10px] font-bold rounded-full bg-blue-50 text-blue-700">
                                초보자 권장
                              </span>
                            </div>
                            <p className="text-xs text-slate-600 leading-relaxed">
                              PC의 Microsoft Store 앱에서 <strong>Power Automate</strong>를 검색해 설치합니다. 관리자 권한이 필요 없고 최신 버전이 자동 업데이트됩니다.
                            </p>
                            <span className="mt-2.5 inline-flex items-center gap-1 text-[11px] font-semibold text-blue-600 group-hover:underline">
                              Microsoft Store 페이지로 이동
                              <ArrowRight className="w-3 h-3" />
                            </span>
                          </a>
                          <a
                            href="https://learn.microsoft.com/ko-kr/power-automate/desktop-flows/install"
                            target="_blank"
                            rel="noopener noreferrer"
                            className="group block bg-white p-4 rounded-xl border border-slate-200 hover:border-blue-400 shadow-sm hover:shadow-md transition-all cursor-pointer"
                          >
                            <div className="flex items-center justify-between mb-1.5">
                              <span className="font-bold text-slate-900 group-hover:text-blue-600 transition-colors text-sm inline-flex items-center gap-1.5">
                                방법 B. 공식 설치 파일 (MSI)
                                <ExternalLink className="w-3.5 h-3.5 text-slate-400 group-hover:text-blue-500 transition-colors" />
                              </span>
                              <span className="px-2 py-0.5 text-[10px] font-bold rounded-full bg-slate-100 text-slate-600">
                                사내 PC용
                              </span>
                            </div>
                            <p className="text-xs text-slate-600 leading-relaxed">
                              사내 보안 정책으로 Store 접속이 제한된 경우 Microsoft 공식 페이지에서 <code className="text-[11px] bg-slate-100 px-1 rounded">Setup.Microsoft.PowerAutomate.exe</code>를 받아 설치합니다.
                            </p>
                            <span className="mt-2.5 inline-flex items-center gap-1 text-[11px] font-semibold text-slate-600 group-hover:text-blue-600 group-hover:underline transition-colors">
                              Microsoft 공식 설치 페이지로 이동
                              <ArrowRight className="w-3 h-3" />
                            </span>
                          </a>
                        </div>
                        <div className="flex items-start gap-2 text-xs text-amber-800 bg-amber-50 border border-amber-200/80 rounded-xl p-3">
                          <ShieldAlert className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                          <span>
                            <strong>설치 주의사항:</strong> Microsoft Store 버전과 MSI 설치 파일 버전은 한 PC에 동시 설치 시 충돌이 발생할 수 있으므로 한 가지 방식만 선택해 설치해 주세요.
                          </span>
                        </div>
                      </div>
                    </div>
                  </div>

                  {/* Step 3 */}
                  <div className="bg-slate-50 rounded-2xl p-6 border border-slate-200/80">
                    <div className="flex items-start gap-4">
                      <div className="w-8 h-8 rounded-full bg-blue-600 text-white font-bold text-sm flex items-center justify-center shrink-0 mt-0.5">
                        3
                      </div>
                      <div className="flex-1">
                        <h3 className="text-lg font-bold text-slate-900 mb-1.5">
                          개인 Microsoft 계정 로그인 및 브라우저 확장 준비
                        </h3>
                        <p className="text-sm text-slate-600 leading-relaxed">
                          앱 실행 후 무료 개인 Microsoft 계정(Outlook, Hotmail 등)으로 로그인하세요.
                          유료 체험판 팝업이 뜨더라도 닫으면 데스크탑 자동화를 무료로 이용할 수 있습니다.
                          웹 크롤링 레시피를 쓰신다면 첫 실행 시 안내되는 <strong>Chrome / Edge 확장 프로그램</strong>도 함께 활성화해 두세요.
                        </p>
                      </div>
                    </div>
                  </div>

                  {/* Step 4 */}
                  <div className="bg-gradient-to-br from-slate-900 to-slate-800 rounded-2xl p-6 sm:p-7 text-white shadow-lg">
                    <div className="flex items-start gap-4">
                      <div className="w-8 h-8 rounded-full bg-blue-500 text-white font-bold text-sm flex items-center justify-center shrink-0 mt-0.5">
                        4
                      </div>
                      <div className="flex-1 min-w-0">
                        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-3">
                          <div>
                            <h3 className="text-lg font-bold text-white">
                              1분 설치 확인 테스트 (첫 자동화 실행)
                            </h3>
                            <p className="text-xs sm:text-sm text-slate-300 mt-1">
                              PAD에서 <strong>[+ 새 흐름]</strong>을 만든 뒤, 아래 코드를 복사해 빈 편집창에 <strong>Ctrl + V</strong> 하고 실행(▶)을 눌러보세요.
                            </p>
                          </div>
                          <button
                            onClick={handleCopyTestScript}
                            className="self-start sm:self-auto inline-flex items-center gap-1.5 px-4 py-2 rounded-lg bg-blue-600 hover:bg-blue-500 text-white text-xs sm:text-sm font-semibold transition-colors shrink-0"
                          >
                            {testCopied ? (
                              <>
                                <Check className="w-4 h-4" />
                                복사 완료!
                              </>
                            ) : (
                              <>
                                <Copy className="w-4 h-4" />
                                테스트 코드 복사
                              </>
                            )}
                          </button>
                        </div>

                        <div className="bg-slate-950/80 rounded-xl p-4 border border-slate-700/80 overflow-x-auto">
                          <pre className="text-xs sm:text-[13px] font-mono text-blue-200 whitespace-pre-wrap break-all leading-relaxed">
                            {TEST_ROBIN_SCRIPT}
                          </pre>
                        </div>

                        <div className="mt-3 flex items-center gap-2 text-xs text-emerald-300">
                          <CheckCircle2 className="w-4 h-4 shrink-0" />
                          <span>화면에 &quot;축하합니다! Power Automate Desktop이 정상적으로 작동하고 있습니다.&quot; 팝업이 뜨면 준비 완료입니다!</span>
                        </div>
                      </div>
                    </div>
                  </div>
                </div>

                {/* 설치 가이드 FAQ 아코디언 */}
                <div className="mt-12">
                  <h3 className="text-lg font-extrabold text-slate-900 mb-4">
                    자주 묻는 질문 (FAQ)
                  </h3>
                  <div className="space-y-3">
                    {INSTALL_FAQS.map((faq, idx) => {
                      const isOpen = openFaqIdx === idx;
                      return (
                        <div
                          key={idx}
                          className="bg-slate-50 rounded-2xl border border-slate-200/80 overflow-hidden"
                        >
                          <button
                            onClick={() => setOpenFaqIdx(isOpen ? null : idx)}
                            className="w-full px-5 py-4 text-left flex items-center justify-between gap-4 hover:bg-slate-100/70 transition-colors"
                          >
                            <span className="text-sm font-bold text-slate-800">
                              Q. {faq.q}
                            </span>
                            {isOpen ? (
                              <ChevronUp className="w-4 h-4 text-slate-500 shrink-0" />
                            ) : (
                              <ChevronDown className="w-4 h-4 text-slate-500 shrink-0" />
                            )}
                          </button>
                          {isOpen && (
                            <div className="px-5 pb-4 pt-1 text-sm text-slate-600 leading-relaxed border-t border-slate-200/60 bg-white">
                              {faq.a}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>
            </section>

            {/* 5. AI 빌더 예고 (Coming Soon) 섹션 */}
            <section id="ai-builder" className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-16 sm:py-24">
              <div className="rounded-3xl bg-gradient-to-br from-indigo-950 via-slate-900 to-blue-950 p-6 sm:p-12 text-white shadow-xl border border-indigo-500/20">
                <div className="grid grid-cols-1 lg:grid-cols-12 gap-10 items-start">
                  <div className="lg:col-span-5 space-y-6">
                    <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-indigo-500/20 border border-indigo-400/30 text-indigo-200 text-xs font-bold">
                      <Sparkles className="w-3.5 h-3.5 text-indigo-300" />
                      AI API 자동화 빌더 · Coming Soon
                    </div>

                    <h2 className="text-2xl sm:text-3xl font-extrabold leading-tight">
                      말로 설명하면 AI가
                      <br />
                      <span className="text-blue-400">PAD 코드를 직접 짜드립니다</span>
                    </h2>

                    <p className="text-sm sm:text-base text-slate-300 leading-relaxed">
                      원하는 레시피를 찾지 못하셨나요? 곧 출시될 플로우쉐어 AI 빌더에 필요한 반복 업무를 한국어로 입력하면, 바로 복사해서 쓸 수 있는 Power Automate Desktop 흐름을 자동 생성해 드립니다.
                    </p>

                    <div className="bg-white/5 backdrop-blur-sm rounded-2xl p-5 border border-white/10">
                      <h3 className="text-sm font-bold text-white mb-3 flex items-center gap-2">
                        <Mail className="w-4 h-4 text-blue-400" />
                        출시 알림 &amp; 베타 테스터 우선 신청
                      </h3>

                      {waitlistSubmitted ? (
                        <div className="bg-emerald-500/15 border border-emerald-400/30 rounded-xl p-4 text-center">
                          <CheckCircle2 className="w-8 h-8 text-emerald-400 mx-auto mb-2" />
                          <p className="text-sm font-bold text-emerald-200">
                            사전 알림 신청이 완료되었습니다!
                          </p>
                          <p className="text-xs text-slate-300 mt-1">
                            AI 빌더 베타 오픈 시 입력하신 이메일로 가장 먼저 안내해 드릴게요.
                          </p>
                        </div>
                      ) : (
                        <form onSubmit={handleWaitlistSubmit} className="space-y-3">
                          <input
                            type="email"
                            required
                            value={waitlistEmail}
                            onChange={(e) => setWaitlistEmail(e.target.value)}
                            placeholder="알림 받을 이메일 주소"
                            className="w-full px-3.5 py-2.5 rounded-xl bg-slate-900/80 border border-slate-700 text-sm text-white placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-500"
                          />
                          <input
                            type="text"
                            value={waitlistIdea}
                            onChange={(e) => setWaitlistIdea(e.target.value)}
                            placeholder="AI로 만들고 싶은 자동화 업무 (선택)"
                            className="w-full px-3.5 py-2.5 rounded-xl bg-slate-900/80 border border-slate-700 text-sm text-white placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-blue-500"
                          />
                          <button
                            type="submit"
                            className="w-full py-2.5 rounded-xl bg-blue-600 hover:bg-blue-500 text-white text-sm font-semibold transition-colors shadow-sm"
                          >
                            출시 알림 신청하기
                          </button>
                        </form>
                      )}
                    </div>
                  </div>

                  {/* 우측 인터랙티브 프롬프트 미리보기 */}
                  <div className="lg:col-span-7 bg-slate-950/70 rounded-2xl border border-slate-700/80 p-5 sm:p-6 shadow-inner">
                    <div className="flex items-center justify-between mb-4">
                      <div className="flex items-center gap-2 text-xs font-semibold text-slate-300">
                        <Terminal className="w-4 h-4 text-indigo-400" />
                        <span>AI 프롬프트 → PAD 코드 생성 미리보기</span>
                      </div>
                      <span className="text-[11px] text-slate-400">예시 클릭 체험</span>
                    </div>

                    <div className="flex flex-wrap gap-2 mb-4">
                      {AI_EXAMPLES.map((ex, idx) => (
                        <button
                          key={idx}
                          type="button"
                          onClick={() => handleSelectAiExample(ex)}
                          className={`text-left text-xs px-3 py-1.5 rounded-lg border transition-all ${aiPrompt === ex.prompt
                            ? 'bg-indigo-600/30 border-indigo-400 text-indigo-100'
                            : 'bg-slate-900 border-slate-700 text-slate-300 hover:border-slate-500'
                            }`}
                        >
                          예시 {idx + 1}: {ex.prompt.slice(0, 22)}...
                        </button>
                      ))}
                    </div>

                    <form onSubmit={handleSimulateAiGenerate} className="flex gap-2 mb-4">
                      <input
                        type="text"
                        value={aiPrompt}
                        onChange={(e) => setAiPrompt(e.target.value)}
                        placeholder="원하는 자동화 작업을 자연어로 입력해 보세요..."
                        className="flex-1 px-3.5 py-2.5 rounded-xl bg-slate-900 border border-slate-700 text-xs sm:text-sm text-white placeholder:text-slate-500 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                      <button
                        type="submit"
                        className="px-4 py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-500 text-white text-xs sm:text-sm font-semibold inline-flex items-center gap-1.5 shrink-0 transition-colors"
                      >
                        <Sparkles className="w-4 h-4" />
                        미리보기
                      </button>
                    </form>

                    <div className="bg-slate-900 rounded-xl border border-slate-800 p-4 min-h-[200px]">
                      {isGenerating ? (
                        <div className="flex flex-col items-center justify-center h-44 text-indigo-300 gap-2">
                          <Sparkles className="w-6 h-6 animate-pulse" />
                          <span className="text-xs font-medium">AI가 PAD 흐름을 설계하고 있습니다...</span>
                        </div>
                      ) : (
                        <pre className="text-xs font-mono text-emerald-300 whitespace-pre-wrap break-all leading-relaxed overflow-x-auto">
                          {aiPreviewCode}
                        </pre>
                      )}
                    </div>
                  </div>
                </div>
              </div>
            </section>
          </main>
        );
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans selection:bg-blue-100 selection:text-blue-900 flex flex-col">
      {/* === 공유 글로벌 내비게이션 바 (GNB) === */}
      <header className="sticky top-0 z-40 bg-white/90 backdrop-blur-md border-b border-slate-200/80">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          {/* 로고 (클릭 시 랜딩페이지 이동) */}
          <button
            onClick={() => navigateToHome()}
            className="flex items-center gap-2.5 group focus:outline-none"
          >
            <div className="w-9 h-9 rounded-xl bg-gradient-to-br from-blue-600 to-indigo-600 flex items-center justify-center text-white shadow-sm group-hover:shadow-md transition-shadow">
              <Workflow className="w-5 h-5" />
            </div>
            <div className="flex flex-col text-left">
              <span className="text-base font-bold tracking-tight text-slate-900 leading-none">
                플로우쉐어
              </span>
              <span className="text-[11px] font-semibold tracking-wider text-blue-600 uppercase mt-0.5">
                FlowShare
              </span>
            </div>
          </button>

          {/* 데스크톱 내비게이션 링크 */}
          <nav className="hidden md:flex items-center gap-2 text-sm font-semibold">
            <button
              onClick={() => navigateToHome()}
              className={`px-3.5 py-2 rounded-xl transition-colors ${currentPage === 'home'
                ? 'bg-blue-50 text-blue-700'
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                }`}
            >
              홈
            </button>
            <button
              onClick={() => navigateToExplorer()}
              className={`px-3.5 py-2 rounded-xl transition-colors flex items-center gap-1.5 ${currentPage === 'explore'
                ? 'bg-blue-50 text-blue-700'
                : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                }`}
            >
              <span>프로세스 탐색</span>
              <span className="px-1.5 py-0.5 text-[10px] rounded-full bg-slate-200/80 text-slate-700">
                {flows.length}
              </span>
            </button>
            <button
              onClick={() => navigateToHome('install-guide')}
              className="px-3.5 py-2 rounded-xl text-slate-600 hover:text-slate-900 hover:bg-slate-100 transition-colors"
            >
              설치 가이드
            </button>
            <button
              onClick={() => navigateToHome('ai-builder')}
              className="px-3.5 py-2 rounded-xl text-slate-600 hover:text-indigo-700 hover:bg-indigo-50/60 transition-colors flex items-center gap-1.5"
            >
              <span>AI 빌더</span>
              <span className="px-2 py-0.5 text-[10px] font-bold uppercase tracking-wide rounded-full bg-indigo-50 text-indigo-600 border border-indigo-200">
                Coming Soon
              </span>
            </button>
          </nav>

          {/* 우측 CTA 및 모바일 햄버거 버튼 */}
          <div className="flex items-center gap-2">
            {!isAuthLoading && (
              authUser ? (
                <div className="hidden md:flex items-center gap-2">
                  <button
                    onClick={navigateToMyPage}
                    className="inline-flex items-center gap-2 px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-blue-50 border border-slate-200/80 text-xs font-semibold text-slate-700 hover:text-blue-700 transition-colors"
                    title={`${authUser.email || userDisplayName} · 마이페이지 이동`}
                  >
                    <span className="w-6 h-6 rounded-full bg-gradient-to-br from-blue-600 to-indigo-600 text-white text-[11px] font-bold flex items-center justify-center shrink-0">
                      {userDisplayName.slice(0, 1).toUpperCase()}
                    </span>
                    <span className="max-w-[110px] truncate">{userDisplayName}</span>
                  </button>
                  <button
                    onClick={handleSignOut}
                    className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-200 bg-white hover:bg-slate-50 text-slate-600 hover:text-slate-900 text-xs font-semibold transition-colors"
                    title="로그아웃"
                  >
                    <LogOut className="w-3.5 h-3.5" />
                    로그아웃
                  </button>
                </div>
              ) : (
                <div className="hidden md:flex items-center gap-1.5">
                  <button
                    onClick={() => openAuthModal('login')}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-slate-700 hover:text-blue-700 hover:bg-blue-50 text-sm font-semibold transition-colors"
                  >
                    <LogIn className="w-4 h-4" />
                    로그인
                  </button>
                  <button
                    onClick={() => openAuthModal('signup')}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 text-slate-700 text-sm font-semibold transition-colors"
                  >
                    <UserPlus className="w-4 h-4 text-blue-600" />
                    회원가입
                  </button>
                </div>
              )
            )}
            <button
              onClick={() => setMobileMenuOpen(!mobileMenuOpen)}
              className="md:hidden p-2 rounded-xl text-slate-600 hover:bg-slate-100"
              aria-label="메뉴 열기"
            >
              {mobileMenuOpen ? <X className="w-5 h-5" /> : <Menu className="w-5 h-5" />}
            </button>
          </div>
        </div>

        {/* 모바일 드롭다운 메뉴 */}
        {mobileMenuOpen && (
          <div className="md:hidden bg-white border-b border-slate-200 px-4 py-4 space-y-2 shadow-lg">
            <button
              onClick={() => navigateToHome()}
              className={`block w-full text-left px-3 py-2.5 rounded-xl text-sm font-semibold ${currentPage === 'home' ? 'bg-blue-50 text-blue-700' : 'text-slate-700'
                }`}
            >
              홈
            </button>
            <button
              onClick={() => navigateToExplorer()}
              className={`flex items-center justify-between w-full text-left px-3 py-2.5 rounded-xl text-sm font-semibold ${currentPage === 'explore' ? 'bg-blue-50 text-blue-700' : 'text-slate-700'
                }`}
            >
              <span>프로세스 탐색</span>
              <span className="px-2 py-0.5 text-xs rounded-full bg-slate-100 text-slate-600">
                {flows.length}
              </span>
            </button>
            <button
              onClick={() => navigateToHome('install-guide')}
              className="block w-full text-left px-3 py-2.5 rounded-xl text-sm font-semibold text-slate-700"
            >
              설치 가이드
            </button>
            <button
              onClick={() => navigateToHome('ai-builder')}
              className="flex items-center gap-2 w-full text-left px-3 py-2.5 rounded-xl text-sm font-semibold text-slate-700"
            >
              <span>AI 빌더</span>
              <span className="px-2 py-0.5 text-[10px] font-bold rounded-full bg-indigo-50 text-indigo-600 border border-indigo-200">
                Coming Soon
              </span>
            </button>
            {!isAuthLoading && (
              <div className="pt-2 mt-2 border-t border-slate-100">
                {authUser ? (
                  <div className="flex items-center justify-between gap-2 px-2 py-1.5">
                    <div className="flex items-center gap-2 min-w-0">
                      <span className="w-7 h-7 rounded-full bg-gradient-to-br from-blue-600 to-indigo-600 text-white text-xs font-bold flex items-center justify-center shrink-0">
                        {userDisplayName.slice(0, 1).toUpperCase()}
                      </span>
                      <div className="min-w-0">
                        <p className="text-sm font-bold text-slate-800 truncate">{userDisplayName}</p>
                        <p className="text-[11px] text-slate-500 truncate">{authUser.email}</p>
                      </div>
                    </div>
                    <button
                      onClick={handleSignOut}
                      className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg border border-slate-200 text-xs font-semibold text-slate-600 hover:bg-slate-50 shrink-0"
                    >
                      <LogOut className="w-3.5 h-3.5" />
                      로그아웃
                    </button>
                  </div>
                ) : (
                  <div className="grid grid-cols-2 gap-2">
                    <button
                      onClick={() => openAuthModal('login')}
                      className="flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl border border-slate-300 bg-white text-slate-700 text-sm font-semibold"
                    >
                      <LogIn className="w-4 h-4" />
                      로그인
                    </button>
                    <button
                      onClick={() => openAuthModal('signup')}
                      className="flex items-center justify-center gap-1.5 px-3 py-2.5 rounded-xl bg-slate-900 text-white text-sm font-semibold"
                    >
                      <UserPlus className="w-4 h-4" />
                      회원가입
                    </button>
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </header>

      {/* === 현재 페이지 본문 === */}
      <div className="flex-1">{renderPageContent()}</div>

      {/* === 푸터 === */}
      <footer className="bg-white border-t border-slate-200 py-10 mt-12">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 flex flex-col sm:flex-row items-center justify-between gap-4 text-sm text-slate-500">
          <div className="flex items-center gap-2">
            <Workflow className="w-5 h-5 text-blue-600" />
            <span className="font-bold text-slate-800">플로우쉐어 (FlowShare)</span>
            <span className="hidden sm:inline text-slate-300">|</span>
            <span className="text-xs">비용 0원 Power Automate Desktop 자동화 공유 플랫폼</span>
          </div>
          <div className="flex items-center gap-3 text-xs text-slate-400">
            <p>© {new Date().getFullYear()} FlowShare. All rights reserved.</p>
            <span className="text-slate-300">|</span>
            <a
              href="#admin"
              onClick={(e) => {
                e.preventDefault();
                navigateToAdmin();
              }}
              className="text-slate-400 hover:text-slate-700 hover:underline transition-colors"
            >
              관리자
            </a>
          </div>
        </div>
      </footer>

      {/* === 공유 모달 1: 프로세스 상세 모달 === */}
      {selectedFlow && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4"
          onClick={() => setSelectedFlowId(null)}
        >
          <div
            className="bg-white rounded-2xl max-w-2xl w-full max-h-[90vh] overflow-y-auto shadow-2xl border border-slate-200"
            onClick={(e) => e.stopPropagation()}
          >
            {/* 모달 헤더 */}
            <div className="sticky top-0 bg-white/95 backdrop-blur border-b border-slate-100 px-6 py-4 flex items-start justify-between gap-4 z-10">
              <div>
                <div className="flex flex-wrap items-center gap-2 mb-1.5">
                  <span className="px-2.5 py-0.5 rounded-md bg-blue-50 text-blue-700 text-xs font-semibold">
                    {selectedFlow.category}
                  </span>
                  <span
                    className={`px-2.5 py-0.5 rounded-md text-xs font-semibold ${selectedFlow.difficulty === '입문'
                      ? 'bg-emerald-50 text-emerald-700'
                      : 'bg-amber-50 text-amber-700'
                      }`}
                  >
                    난이도: {selectedFlow.difficulty}
                  </span>
                  <span className="text-xs text-slate-400 flex items-center gap-1">
                    by {selectedFlow.author} · <Clock className="w-3 h-3" /> {selectedFlow.createdAt}
                  </span>
                </div>
                <h3 className="text-xl font-extrabold text-slate-900 leading-snug">
                  {selectedFlow.title}
                </h3>
              </div>
              <button
                onClick={() => setSelectedFlowId(null)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
                aria-label="닫기"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* 모달 본문 */}
            <div className="p-6 space-y-6">
              <p className="text-sm text-slate-600 leading-relaxed">
                {selectedFlow.summary}
              </p>

              {/* 액션 태그 */}
              <div className="flex flex-wrap items-center gap-1.5">
                <Tag className="w-3.5 h-3.5 text-slate-400 mr-1" />
                {selectedFlow.actionTags.map((tag) => (
                  <span
                    key={tag}
                    className="px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-600 text-xs font-medium"
                  >
                    #{tag}
                  </span>
                ))}
              </div>

              {/* 사전 준비물 */}
              <div className="bg-blue-50/70 border border-blue-100 rounded-xl p-4">
                <h4 className="text-xs font-bold uppercase tracking-wider text-blue-700 mb-1.5 flex items-center gap-1.5">
                  <AlertCircle className="w-4 h-4" />
                  사전 준비물
                </h4>
                <p className="text-sm text-slate-700 leading-relaxed">
                  {selectedFlow.prerequisites}
                </p>
              </div>

              {/* 단계별 작동 순서 */}
              <div>
                <h4 className="text-sm font-bold text-slate-900 mb-2.5 flex items-center gap-1.5">
                  <Layers className="w-4 h-4 text-blue-600" />
                  작동 순서 요약
                </h4>
                <ol className="space-y-2">
                  {selectedFlow.stepsGuide.map((step, i) => (
                    <li key={i} className="flex items-start gap-2.5 text-sm text-slate-700">
                      <span className="w-5 h-5 rounded-full bg-slate-100 text-slate-700 font-bold text-xs flex items-center justify-center shrink-0 mt-0.5">
                        {i + 1}
                      </span>
                      <span>{step}</span>
                    </li>
                  ))}
                </ol>
              </div>

              {/* 수정할 변수 안내 */}
              <div className="bg-amber-50/80 border border-amber-200/70 rounded-xl p-4">
                <h4 className="text-xs font-bold uppercase tracking-wider text-amber-800 mb-1.5 flex items-center gap-1.5">
                  <Sliders className="w-4 h-4" />
                  복사 후 수정할 변수 안내
                </h4>
                <p className="text-sm text-amber-950 leading-relaxed">
                  {selectedFlow.variablesGuide}
                </p>
              </div>

              {/* Robin 스크립트 코드 블록 + 복사 버튼 */}
              <div>
                <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
                  <h4 className="text-sm font-bold text-slate-900 flex items-center gap-1.5">
                    <Terminal className="w-4 h-4 text-slate-700" />
                    PAD Robin 스크립트
                  </h4>
                  <button
                    onClick={() => handleCopyFlowScript(selectedFlow)}
                    className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold shadow-sm transition-all active:scale-[0.98]"
                  >
                    <Copy className="w-3.5 h-3.5" />
                    코드 복사하기
                  </button>
                </div>
                <div className="bg-slate-900 rounded-xl p-4 overflow-x-auto border border-slate-800">
                  <pre className="text-xs font-mono text-slate-100 whitespace-pre-wrap break-all leading-relaxed">
                    {selectedFlow.robinScript}
                  </pre>
                </div>
                {/* 설치 가이드 인라인 링크 및 37초 설치 영상 토글 버튼 */}
                <div className="mt-3 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <span className="text-slate-500">
                    PAD 새 흐름 편집창 클릭 후 <kbd className="px-1.5 py-0.5 bg-slate-100 border border-slate-300 rounded font-mono text-[11px]">Ctrl + V</kbd>
                  </span>
                  <div className="flex flex-wrap items-center gap-3">
                    <button
                      type="button"
                      onClick={() => setShowModalVideo((prev) => !prev)}
                      className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg font-semibold transition-colors ${showModalVideo
                        ? 'bg-rose-100 text-rose-700 border border-rose-200'
                        : 'bg-rose-50 hover:bg-rose-100 text-rose-600 border border-rose-200/80'
                        }`}
                    >
                      <PlayCircle className="w-3.5 h-3.5" />
                      {showModalVideo ? '설치 영상 닫기' : '▶ 37초 PAD 설치 영상 보기'}
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setSelectedFlowId(null);
                        navigateToHome('install-guide');
                      }}
                      className="inline-flex items-center gap-1 text-blue-600 hover:text-blue-800 font-semibold"
                    >
                      <BookOpen className="w-3.5 h-3.5" />
                      설치 가이드 보기
                    </button>
                  </div>
                </div>

                {/* 모달 내 펼쳐지는 16:9 인라인 설치 영상 플레이어 */}
                {showModalVideo && (
                  <div className="mt-3.5 p-3.5 rounded-2xl bg-slate-900 border border-slate-800 shadow-inner">
                    <div className="flex items-center justify-between mb-2.5 px-1">
                      <span className="text-xs font-bold text-white flex items-center gap-1.5">
                        <Play className="w-3.5 h-3.5 fill-rose-400 text-rose-400" />
                        {localVideoUrl ? `로컬 영상: ${localVideoName}` : 'MS 파워오토메이트 설치영상 (37초)'}
                      </span>
                      <span className="text-[11px] font-medium text-slate-400">
                        모달 내 인라인 재생
                      </span>
                    </div>
                    <div className="relative w-full aspect-video rounded-xl overflow-hidden bg-black">
                      {localVideoUrl ? (
                        <video
                          src={localVideoUrl}
                          controls
                          playsInline
                          autoPlay
                          className="w-full h-full object-contain bg-black"
                        />
                      ) : (
                        <iframe
                          src={`${YOUTUBE_EMBED_BASE}?autoplay=1&rel=0&playsinline=1&modestbranding=1`}
                          title="MS 파워오토메이트 설치영상"
                          referrerPolicy="strict-origin-when-cross-origin"
                          allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share"
                          allowFullScreen
                          className="w-full h-full border-0"
                        />
                      )}
                    </div>
                  </div>
                )}
              </div>

              {/* 댓글 및 질문 섹션 */}
              <div className="pt-5 border-t border-slate-200">
                <h4 className="text-sm font-bold text-slate-900 mb-3 flex items-center gap-1.5">
                  <MessageSquare className="w-4 h-4 text-blue-600" />
                  질문 &amp; 사용 후기 ({selectedFlow.comments.length})
                </h4>

                <div className="space-y-3 mb-4">
                  {selectedFlow.comments.length === 0 ? (
                    <p className="text-xs text-slate-400 py-2">
                      아직 댓글이 없습니다. 첫 번째 사용 후기나 질문을 남겨보세요!
                    </p>
                  ) : (
                    selectedFlow.comments.map((c) => (
                      <div
                        key={c.id}
                        className="bg-slate-50 rounded-xl p-3.5 border border-slate-100"
                      >
                        <div className="flex items-center justify-between text-xs mb-1">
                          <span className="font-bold text-slate-800">{c.author}</span>
                          <span className="text-slate-400">{c.createdAt}</span>
                        </div>
                        <p className="text-sm text-slate-600">{c.content}</p>
                      </div>
                    ))
                  )}
                </div>

                {/* 새 댓글 작성 폼 */}
                <form onSubmit={handleAddComment} className="space-y-2">
                  <div className="flex flex-col sm:flex-row gap-2">
                    <input
                      type="text"
                      value={commentAuthor}
                      onChange={(e) => setCommentAuthor(e.target.value)}
                      placeholder={userDisplayName ? `${userDisplayName} (기본)` : '닉네임 (선택)'}
                      className="sm:w-32 px-3 py-2 rounded-xl border border-slate-300 text-xs focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                    <input
                      type="text"
                      required
                      value={commentContent}
                      onChange={(e) => setCommentContent(e.target.value)}
                      placeholder="잘 작동하나요? 궁금한 점이나 팁을 남겨주세요..."
                      className="flex-1 px-3 py-2 rounded-xl border border-slate-300 text-xs focus:outline-none focus:ring-2 focus:ring-blue-500"
                    />
                    <button
                      type="submit"
                      className="inline-flex items-center justify-center gap-1 px-4 py-2 rounded-xl bg-slate-900 hover:bg-blue-600 text-white text-xs font-semibold transition-colors shrink-0"
                    >
                      <Send className="w-3.5 h-3.5" />
                      등록
                    </button>
                  </div>
                </form>
              </div>
            </div>

            {/* 모달 하단 액션 바 */}
            <div className="border-t border-slate-100 px-6 py-4 bg-slate-50 rounded-b-2xl flex items-center justify-between">
              <div className="flex items-center gap-4 text-xs text-slate-600">
                <span className="inline-flex items-center gap-1 font-semibold">
                  <Copy className="w-3.5 h-3.5 text-blue-600" />
                  복사 {selectedFlow.copyCount}회
                </span>
                <button
                  onClick={(e) => handleToggleLike(e, selectedFlow.id)}
                  className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border font-semibold transition-colors ${likedIds.has(selectedFlow.id)
                    ? 'bg-rose-50 border-rose-200 text-rose-600'
                    : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-100'
                    }`}
                >
                  <Heart
                    className={`w-3.5 h-3.5 ${likedIds.has(selectedFlow.id) ? 'fill-rose-500 text-rose-500' : ''
                      }`}
                  />
                  {likedIds.has(selectedFlow.id) ? '저장됨' : '좋아요/저장'} ({selectedFlow.likeCount})
                </button>
              </div>
              <button
                onClick={() => setSelectedFlowId(null)}
                className="px-4 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:bg-slate-200/70"
              >
                닫기
              </button>
            </div>
          </div>
        </div>
      )}

      {/* === 공유 모달 2: 프로세스 등록 모달 === */}
      {isRegisterOpen && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4"
          onClick={() => setIsRegisterOpen(false)}
        >
          <div
            className="bg-white rounded-2xl max-w-xl w-full max-h-[90vh] overflow-y-auto shadow-2xl border border-slate-200"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="sticky top-0 bg-white/95 backdrop-blur px-6 py-4 border-b border-slate-100 flex items-center justify-between z-10">
              <div>
                <h3 className="text-lg font-extrabold text-slate-900">
                  새 자동화 프로세스 등록
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  직접 만든 PAD 흐름을 공유하면 탐색 페이지에 즉시 게시됩니다.
                </p>
              </div>
              <button
                onClick={() => setIsRegisterOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleRegisterSubmit} className="p-6 space-y-4">
              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  프로세스 제목 *
                </label>
                <input
                  type="text"
                  required
                  value={newFlow.title}
                  onChange={(e) => setNewFlow({ ...newFlow, title: e.target.value })}
                  placeholder="예: 폴더 내 중복 파일 자동 삭제하기"
                  className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>

              <div className="grid grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">
                    카테고리
                  </label>
                  <select
                    value={newFlow.category}
                    onChange={(e) => setNewFlow({ ...newFlow, category: e.target.value })}
                    className="w-full px-3 py-2 rounded-xl border border-slate-300 text-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                  >
                    {CATEGORIES.filter((c) => c !== '전체').map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-bold text-slate-700 mb-1">
                    난이도
                  </label>
                  <select
                    value={newFlow.difficulty}
                    onChange={(e) => setNewFlow({ ...newFlow, difficulty: e.target.value })}
                    className="w-full px-3 py-2 rounded-xl border border-slate-300 text-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500"
                  >
                    <option value="입문">입문 (복붙 즉시 실행)</option>
                    <option value="중급">중급 (변수 수정 필요)</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  한 줄 요약 *
                </label>
                <input
                  type="text"
                  required
                  value={newFlow.summary}
                  onChange={(e) => setNewFlow({ ...newFlow, summary: e.target.value })}
                  placeholder="이 자동화가 어떤 반복 업무를 해결해 주는지 간단히 적어주세요."
                  className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  사전 준비물 (선택)
                </label>
                <input
                  type="text"
                  value={newFlow.prerequisites}
                  onChange={(e) => setNewFlow({ ...newFlow, prerequisites: e.target.value })}
                  placeholder="예: 바탕화면에 input 폴더 생성, Chrome 확장 설치 필요"
                  className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  작동 순서 요약 (줄바꿈으로 단계 구분)
                </label>
                <textarea
                  rows={3}
                  value={newFlow.stepsGuide}
                  onChange={(e) => setNewFlow({ ...newFlow, stepsGuide: e.target.value })}
                  placeholder={'1단계: 대상 폴더에서 파일 목록 가져오기\n2단계: 조건에 맞는 파일 필터링 후 이동'}
                  className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  수정해야 할 변수 안내 (선택)
                </label>
                <input
                  type="text"
                  value={newFlow.variablesGuide}
                  onChange={(e) => setNewFlow({ ...newFlow, variablesGuide: e.target.value })}
                  placeholder="예: TargetDir 변수를 본인 PC 폴더 경로로 수정하세요."
                  className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-sm focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  PAD 흐름 코드 (Ctrl+A → Ctrl+C 붙여넣기) *
                </label>
                <textarea
                  required
                  rows={4}
                  value={newFlow.robinScript}
                  onChange={(e) => setNewFlow({ ...newFlow, robinScript: e.target.value })}
                  placeholder="Power Automate Desktop 편집창에서 복사한 Robin 스크립트를 붙여넣으세요."
                  className="w-full px-3.5 py-2 rounded-xl border border-slate-300 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-blue-500"
                />
              </div>

              {/* 필수 보안/개인정보 확인 체크박스 */}
              <label className="flex items-start gap-2.5 p-3.5 rounded-xl bg-amber-50 border border-amber-200/80 cursor-pointer">
                <input
                  type="checkbox"
                  required
                  checked={newFlow.securityConfirmed}
                  onChange={(e) =>
                    setNewFlow({ ...newFlow, securityConfirmed: e.target.checked })
                  }
                  className="mt-0.5 w-4 h-4 rounded border-amber-400 text-blue-600 focus:ring-blue-500"
                />
                <span className="text-xs text-amber-900 leading-relaxed font-medium">
                  코드 내 개인 경로, 비밀번호, API 키 등 민감 정보가 포함되어 있는지 확인했습니다. (필수)
                </span>
              </label>

              <div className="pt-2 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setIsRegisterOpen(false)}
                  className="px-4 py-2 rounded-xl border border-slate-300 text-sm font-semibold text-slate-600 hover:bg-slate-50"
                >
                  취소
                </button>
                <button
                  type="submit"
                  className="px-5 py-2 rounded-xl bg-blue-600 hover:bg-blue-700 text-white text-sm font-semibold shadow-sm"
                >
                  등록하고 탐색 페이지로 이동
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* === 공유 모달 3: Supabase 로그인 / 회원가입 모달 === */}
      <AuthModal
        isOpen={authModalOpen}
        initialMode={authModalMode}
        onClose={() => {
          setAuthModalOpen(false);
          setPendingAction(null);
        }}
        onAuthSuccess={handleAuthSuccess}
      />

      {/* === 하단 토스트 알림 === */}
      {toast.visible && (
        <div className="fixed bottom-6 left-1/2 -translate-x-1/2 z-50 px-5 py-3 rounded-xl bg-slate-900 text-white text-xs sm:text-sm font-medium shadow-xl flex items-center gap-2.5 border border-slate-700 max-w-[92vw]">
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{toast.message}</span>
        </div>
      )}
    </div>
  );
}