Option Strict On : Option Explicit On
'==========================================================
'Class Name : clsBarcodeText
'Function   : 바코드 칸(HID 입력)에 한글이 들어오면 영어 대문자로 바꾼다
'Framwork   : VB2022 Framework4.8
'Memo       : - PC 입력기가 한글 상태면 키보드형(HID) 리더의 A8 이 "ㅁ8", F3SP 가 "ㄹ3네" 처럼 들어온다
'               → 두벌식 자판에서 그 글자를 치는 키(영문)로 되돌린 뒤 대문자로 만든다 (2026-12-02 지시)
'             - 완성 글자(가 ~ 힣)는 초성 / 중성 / 종성으로 나눠 키 순서대로 바꾼다 (예 : 네 → S P, 닭 → E K F R)
'             - 낱자(ㄱ ~ ㅣ)도 바꾼다. 쌍자음(ㄲ ㄸ ㅃ ㅆ ㅉ)과 ㅒ ㅖ 는 Shift 키라 한 글자(R E Q T W / O P)로 바꾼다
'             - 한글이 아닌 글자(숫자, 영문, 기호)는 그대로 둔다
'Issue      : 2026/12/02  Rev 0.00    YSH       New Release
'==========================================================

Public NotInheritable Class clsBarcodeText

    '완성 글자 초성 19 (ㄱ ㄲ ㄴ ㄷ ㄸ ㄹ ㅁ ㅂ ㅃ ㅅ ㅆ ㅇ ㅈ ㅉ ㅊ ㅋ ㅌ ㅍ ㅎ)
    Private Shared ReadOnly CHO_KEYS() As String = {"R", "R", "S", "E", "E", "F", "A", "Q", "Q", "T", "T", "D", "W", "W", "C", "Z", "X", "V", "G"}

    '완성 글자 중성 21 (ㅏ ㅐ ㅑ ㅒ ㅓ ㅔ ㅕ ㅖ ㅗ ㅘ ㅙ ㅚ ㅛ ㅜ ㅝ ㅞ ㅟ ㅠ ㅡ ㅢ ㅣ) - 낱자 모음도 같은 순서
    Private Shared ReadOnly JUNG_KEYS() As String = {"K", "O", "I", "O", "J", "P", "U", "P", "H", "HK", "HO", "HL", "Y", "N", "NJ", "NP", "NL", "B", "M", "ML", "L"}

    '완성 글자 종성 28 (없음 ㄱ ㄲ ㄳ ㄴ ㄵ ㄶ ㄷ ㄹ ㄺ ㄻ ㄼ ㄽ ㄾ ㄿ ㅀ ㅁ ㅂ ㅄ ㅅ ㅆ ㅇ ㅈ ㅊ ㅋ ㅌ ㅍ ㅎ)
    Private Shared ReadOnly JONG_KEYS() As String = {"", "R", "R", "RT", "S", "SW", "SG", "E", "F", "FR", "FA", "FQ", "FT", "FX", "FV", "FG", "A", "Q", "QT", "T", "T", "D", "W", "C", "Z", "X", "V", "G"}

    '낱자 자음 30 (U+3131 ㄱ ~ U+314E ㅎ : ㄱ ㄲ ㄳ ㄴ ㄵ ㄶ ㄷ ㄸ ㄹ ㄺ ㄻ ㄼ ㄽ ㄾ ㄿ ㅀ ㅁ ㅂ ㅃ ㅄ ㅅ ㅆ ㅇ ㅈ ㅉ ㅊ ㅋ ㅌ ㅍ ㅎ)
    Private Shared ReadOnly JAMO_CONS_KEYS() As String = {"R", "R", "RT", "S", "SW", "SG", "E", "E", "F", "FR", "FA", "FQ", "FT", "FX", "FV", "FG", "A", "Q", "Q", "QT", "T", "T", "D", "W", "W", "C", "Z", "X", "V", "G"}

    Private Const SYLLABLE_FIRST As Integer = &HAC00        '가
    Private Const SYLLABLE_LAST As Integer = &HD7A3         '힣
    Private Const JAMO_CONS_FIRST As Integer = &H3131       'ㄱ
    Private Const JAMO_VOWEL_FIRST As Integer = &H314F      'ㅏ
    Private Const JAMO_VOWEL_LAST As Integer = &H3163       'ㅣ

    Private Sub New()
    End Sub

    Public Shared Function HasHangul(ByVal text As String) As Boolean
        If String.IsNullOrEmpty(text) Then Return False
        For Each ch As Char In text
            Dim c As Integer = AscW(ch)
            If (c >= SYLLABLE_FIRST AndAlso c <= SYLLABLE_LAST) OrElse (c >= JAMO_CONS_FIRST AndAlso c <= JAMO_VOWEL_LAST) Then Return True
        Next
        Return False
    End Function

    Public Shared Function HangulToUpper(ByVal text As String) As String
        '==========================================================================================
        'Function : 한글 → 두벌식 자판의 영문 키 (대문자). 한글이 아닌 글자는 그대로
        '==========================================================================================
        If String.IsNullOrEmpty(text) Then Return text
        Dim sb As New System.Text.StringBuilder(text.Length * 2)
        For Each ch As Char In text
            Dim c As Integer = AscW(ch)
            If c >= SYLLABLE_FIRST AndAlso c <= SYLLABLE_LAST Then
                Dim idx As Integer = c - SYLLABLE_FIRST
                sb.Append(CHO_KEYS(idx \ (21 * 28)))
                sb.Append(JUNG_KEYS((idx Mod (21 * 28)) \ 28))
                sb.Append(JONG_KEYS(idx Mod 28))
            ElseIf c >= JAMO_CONS_FIRST AndAlso c < JAMO_VOWEL_FIRST Then
                sb.Append(JAMO_CONS_KEYS(c - JAMO_CONS_FIRST))
            ElseIf c >= JAMO_VOWEL_FIRST AndAlso c <= JAMO_VOWEL_LAST Then
                sb.Append(JUNG_KEYS(c - JAMO_VOWEL_FIRST))
            Else
                sb.Append(ch)
            End If
        Next
        Return sb.ToString
    End Function

End Class
