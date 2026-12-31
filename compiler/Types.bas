Attribute VB_Name = "Types"
' Constants and Types shared by every part of the compiler. No state lives here.
Option Explicit

' Token kinds
Public Const TK_EOF As Long = 0
Public Const TK_NEWLINE As Long = 1     ' end of a line (a ":" is TK_COLON)
Public Const TK_COLON As Long = 2
Public Const TK_IDENT As Long = 3       ' names and keywords; Text keeps the spelling
Public Const TK_INTEGER As Long = 4     ' Text: the decimal digits, without sign; Suffix: type char
Public Const TK_STRING As Long = 5      ' Text: the value, quotes removed
Public Const TK_OP As Long = 6          ' Text: the operator
Public Const TK_LINENUMBER As Long = 7  ' a number at the start of a line
Public Const TK_FLOAT As Long = 8       ' Text: the number as written; Suffix: type char
Public Const TK_ASM As Long = 10        ' a line between Asm and End Asm, as written
Public Const TK_DATE As Long = 9        ' a date literal. Text: its Double's bits (SoftFloat)

Public Const ADDRESS_RULE As String = "the address is a number like &H100000, a multiple of 16"

' Node kinds
Public Const ERR_LIBRARY As Long = 20001      ' the standard library lacks what Err.Description names (Compilation.Lacks)

Public Const ND_MODULE As Long = 1
' The first character of a name that means std-lib's, whatever the program has of that name (Compilation.DropQualifiers).
Public Const STD_MARK As String = "~"
Public Const ANY_CONTROL As String = "+"                      ' among the names called late: Controls.Add gets a control that is not known (CodeGen.NoteProgID)
Public Const ASKS_MARK As String = "UbeAsksByName"          ' in a component's file, before the names of the members it calls by name (ComTypes.AsksOf)
Public Const PROC_MARK As String = "`"        ' the first character of a name that means a procedure, though a variable has that name too (Compilation.NamesBeside)
Public Const COM_MARK As String = "^"         ' ^library^type: a name of a type library (compiler/DESIGN.md "References")

Public Const OWN_LIB As String = "="          ' as the library: the program itself (code that ComServer writes)
Public Const MADE_LIB As String = "+"         ' the description of the component that is made
Public Const ND_PROC As Long = 2        ' Text: name; A: params; B: body; Flags: PF_*; TypeId: result
Public Const ND_PARAM As Long = 3       ' Text: name; Flags: PM_*; TypeId
Public Const ND_DIM As Long = 4         ' Text: name; TypeId; Flags: DF_*
Public Const ND_DECLARE As Long = 5     ' Text: name; A: params; Text2: library; Text3: alias
Public Const ND_IMPLEMENTS As Long = 6    ' Text: the interface (class) name; TypeId after resolving; Flags 1: Inherits
Public Const ND_EVENT As Long = 7       ' Event of a class. Text: name; A: params (ND_PARAM); Flags: PF_NONAMED
Public Const ND_ASSIGN As Long = 10     ' A: target; B: value; Flags: 1 Line Input #
Public Const ND_CALL As Long = 11       ' A: callee expression (name or member); B: arguments
Public Const ND_IF As Long = 12         ' A: condition; B: then-list; C: else-list (may be an ND_IF)
Public Const ND_FOR As Long = 13        ' A: variable; B: from; C: to; D: step (0: none); E: body
Public Const ND_FOREACH As Long = 56    ' A: variable; B: the array; E: body
Public Const ND_DO As Long = 14         ' A: condition (0: none); B: body; Flags: DO_*
Public Const ND_EXIT As Long = 15       ' Flags: EX_*
Public Const ND_ONERROR As Long = 16    ' Flags: OE_*; Text: label
Public Const ND_RESUME As Long = 17     ' Flags: RS_*; Text: label
Public Const ND_LABEL As Long = 18      ' Text: label name
Public Const ND_GOTO As Long = 19       ' Text: label name
Public Const ND_ERROR As Long = 20      ' A: the number (Error statement)
Public Const ND_END As Long = 21     ' End; Flags 1: Stop (its message first)
Public Const ND_CALLNEW As Long = 22    ' as ND_CALL
Public Const ND_WHILE As Long = 23      ' A: condition; B: body
Public Const ND_SET As Long = 24        ' A: target; B: value (Set target = value)
Public Const ND_SELECT As Long = 25     ' A: test value; B: chain of ND_CASE
Public Const ND_CASE As Long = 26       ' A: chain of ND_CASEITEM (0 for Case Else); B: body; Flags: 1 Case Else
Public Const ND_CASEITEM As Long = 27   ' Flags: CI_*; A: value (or low end); B: high end; Text: Is operator
Public Const ND_BOUND As Long = 28      ' one dimension of Dim/ReDim: A: lower (0: Option Base); B: upper
Public Const ND_REDIM As Long = 29      ' A: the array; B: chain of ND_BOUND; Flags: 1 Preserve, 2 As New; TypeId: As type (TY_NONE: none)
Public Const ND_ERASE As Long = 30      ' A: chain of ND_ARG, the arrays
Public Const ND_LSET As Long = 32       ' A: target; B: value; Flags: 1 RSet (LSet or RSet target = value)
Public Const ND_TYPE As Long = 31       ' a Type block. Text: the name. A: chain of member ND_DIM. Flags: DF_PUBLIC
Public Const ND_WITH As Long = 34       ' A: the object or UDT; B: the body
Public Const ND_GOSUB As Long = 35     ' Text: label name
Public Const ND_RETURN As Long = 36
Public Const ND_ONGOTO As Long = 37     ' On A GoTo|GoSub labels: B: chain of ND_GOTO (one per label); Flags: 1 GoSub
Public Const ND_RAISE As Long = 38      ' RaiseEvent: Text: the event's name; B: arguments (ND_ARG)
Public Const ND_ENUM As Long = 33       ' an Enum block. Text: the name. A: chain of member ND_DIM (DF_ENUM). Flags: DF_PUBLIC
Public Const ND_NUM As Long = 40        ' a whole number: Text: digits, Text2: type character; else TypeId TY_DOUBLE, TY_SINGLE or TY_DATE, Text: its Double bits (SoftFloat), or TY_CURRENCY, Text: its units of 1/10000
Public Const ND_STR As Long = 41        ' Text: value
Public Const ND_NAME As Long = 42       ' Text: name
Public Const ND_MEMBER As Long = 43     ' A: left; Text: member name
Public Const ND_INDEX As Long = 44      ' A: callee; B: arguments (name(args)); Flags: 1 written callee!name
Public Const ND_BINARY As Long = 45     ' Text: operator (lower case); A, B
Public Const ND_UNARY As Long = 46      ' Text: "-" or "not"; A
Public Const ND_ARG As Long = 47        ' A: expression (list item)
Public Const ND_BOOL As Long = 48       ' Flags: 0 False, 1 True
Public Const ND_MISSING As Long = 49    ' an argument left out (f a, , c): the Optional default is used
Public Const ND_NEW As Long = 50        ' New Class: TypeText, then TypeId
Public Const ND_NOTHING As Long = 51
Public Const ND_TYPEOF As Long = 52     ' TypeOf A Is Class: TypeText, then TypeId
Public Const ND_NAMEDARG As Long = 54   ' Name:=value in an argument list (the A of its ND_ARG): Text: the name; A: the value
Public Const ND_BYVAL As Long = 61      ' ByVal x in an argument list (what its ND_ARG or ND_NAMEDARG holds): A: x
Public Const ND_WITHREF As Long = 53    ' the leading dot of .Name: what the With C (an ND_WITH) holds
Public Const ND_PRINT As Long = 57      ' Print #, Write # (Flags 1) and Debug.Print (Flags 2). A: the file's number (Debug.Print: 0); B: the items (ND_ARG); Text: a letter for every part (Files.FilesPrint)
Public Const ND_INPUT As Long = 58      ' Input #. A: the file's number; B: the variables (ND_ARG)
Public Const ND_GETPUT As Long = 59     ' Get, and Put (Flags 1). A: the file's number; B: the record (0: none); C: the variable or value
Public Const ND_LIBPROC As Long = 60    ' a procedure of an Internal module of std-lib, as a callee. Text: the module; Text2: the procedure
Public Const ND_ASSERT As Long = 62      ' Debug.Assert A
Public Const ND_SYNCLOCK As Long = 63    ' A: the object; B: the body
Public Const ND_ASM As Long = 64         ' Asm: A its ND_ASMLINEs; Text the registers after Uses, a | after each; Flags 1: SaveAll
Public Const ND_ASMLINE As Long = 65     ' Text: the instruction, a name of the program in it as ChrW(1) number ChrW(2); A: the ND_NAMEs
Public Const ND_HIDES As Long = 66       ' std-lib only: Text: an inherited member or event that programs do not see from here on; Flags 1: they do again (Shows)
Public Const ND_ITEMS As Long = 67       ' the items of a Print on an object, the one argument of its member @Print: B: the items (ND_ARG); Text: as ND_PRINT's
Public Const ND_ADDRESSOF As Long = 55  ' AddressOf: Text: the procedure; Text2: its module when written Module.Name

' Procedure flags
Public Const PF_FUNCTION As Long = 1
Public Const PF_PUBLIC As Long = 2
Public Const PF_PROPGET As Long = 4
Public Const PF_PROPLET As Long = 8
Public Const PF_PROPSET As Long = 16
Public Const PF_FRIEND As Long = 32
Public Const PF_DEFAULT As Long = 64     ' the default member (Attribute VB_UserMemId = 0)
Public Const PF_STATIC As Long = 128     ' Static Sub/Function/Property: every local is Static
Public Const PF_NONAMED As Long = 256    ' Attribute Name.UBE_NamedArgs = False: takes no named arguments (VB6's built-in forms)
Public Const PF_ARGNEEDED As Long = 512  ' Attribute Name.UBE_ArgumentNeeded = True: a call gives at least one argument

Public Const VT_FIRST As Long = 7       ' the slots of a class's vtable before its own members: IUnknown's and IDispatch's
Public Const PF_UNICODE As Long = 2048   ' Declare Unicode: texts go to the other side as UTF-16
Public Const PF_COPY As Long = 4096      ' the project's copy of a procedure of the library, or a new one in it (LibraryCopy=)
Public Const PF_NEWENUM As Long = 1024    ' gives the enumerator of For Each (Attribute VB_UserMemId = -4)

' Procedure kinds (a property's Get, Let and Set share a name), also the kinds of class slots
Public Const PK_PLAIN As Long = 0       ' Sub, Function, Declare
Public Const PK_GET As Long = 1
Public Const PK_LET As Long = 2
Public Const PK_SET As Long = 3

' Parameter flags
Public Const PM_BYVAL As Long = 1
Public Const PM_PARAMARRAY As Long = 2   ' ParamArray X() As Variant
Public Const PM_BESIDE As Long = 4       ' its procedure also calls a function of the same name (Compilation.PartNames)

' Do flags
Public Const DO_WHILE As Long = 1       ' else Until
Public Const DO_TEST_AT_END As Long = 2

' ND_CASEITEM flags
Public Const CI_VALUE As Long = 0        ' Case value
Public Const CI_RANGE As Long = 1        ' Case low To high
Public Const CI_IS As Long = 2           ' Case Is op value

' Kinds of compiler constants (#Const, CondComp, -d)
Public Const CK_NUMBER As Long = 0       ' a whole number (Long)
Public Const CK_BOOLEAN As Long = 1      ' -1 or 0
Public Const CK_STRING As Long = 2
Public Const CK_DOUBLE As Long = 3       ' its bits (SoftFloat) in the String
Public Const CK_CURRENCY As Long = 4     ' its units of 1/10000 in decimal in the String

' Exit flags
Public Const EX_SUB As Long = 1
Public Const EX_FUNCTION As Long = 2
Public Const EX_FOR As Long = 3
Public Const EX_DO As Long = 4
Public Const EX_PROPERTY As Long = 5

' On Error flags
Public Const OE_GOTO As Long = 1
Public Const OE_GOTO0 As Long = 2
Public Const OE_GOTOMINUS1 As Long = 3
Public Const OE_RESUMENEXT As Long = 4

' Resume flags
Public Const RS_SAME As Long = 1
Public Const RS_NEXT As Long = 2
Public Const RS_LABEL As Long = 3

' Dim flags
Public Const DF_PUBLIC As Long = 1
Public Const DF_MODULE As Long = 2
Public Const DF_NEW As Long = 4         ' Dim x As New Class
Public Const DF_ENUM As Long = 8        ' a member of an Enum (Parser.ParseEnumBlock)
Public Const DF_STATIC As Long = 16     ' a Static local (also every Dim of a Static procedure)
Public Const DF_PERTHREAD As Long = 64  ' PerThread: every thread has its own (a variable of a standard module)
Public Const DF_FORMTHREAD As Long = 256 ' PerFormThread (std-lib only): the same where each thread has windows of its own (Compilation.ManyHomes), else one for all
Public Const DF_CONTROL As Long = 128    ' a control of a form: cannot be Set, and a reference to it loads the form
Public Const DF_WITHEVENTS As Long = 32 ' WithEvents Name As Class (a variable of a class)

' Types
Public Const TY_NONE As Long = 0
Public Const TY_BOOLEAN As Long = 1
Public Const TY_BYTE As Long = 2
Public Const TY_INTEGER As Long = 3
Public Const TY_LONG As Long = 4
Public Const TY_LONGLONG As Long = 5   ' LongPtr is the same type
Public Const TY_STRING As Long = 6
Public Const TY_DOUBLE As Long = 7
Public Const TY_SINGLE As Long = 8
Public Const TY_NOTHING As Long = 9      ' the type of the word Nothing: fits every object type
Public Const TY_UNRESOLVED As Long = 10  ' a class name not resolved yet (TypeText holds it)
Public Const TY_FIXPEND As Long = 11     ' String * length, the length not worked out yet (E: its node)
Public Const TY_CURRENCY As Long = 12    ' a LongLong of 1/10000ths
Public Const TY_VARIANT As Long = 13     ' 24 bytes of storage; its value is their address (DESIGN.md "Variants")
Public Const TY_DECIMAL As Long = 14     ' 16 bytes, an i128: a Decimal's bytes as in a Variant, with 0 for its type word (std-lib Decimals)
Public Const TY_DATE As Long = 15        ' a Double: days since 1899-12-30 (compiler DateText, std-lib Dates)
Public Const TY_LONG128 As Long = 16     ' 16 bytes, an i128
Public Const TY_OBJECT As Long = 17     ' As Object, until ResolveTypes makes it the type of std-lib's class Object
Public Const TY_CLASS As Long = 1000     ' + the module index of a class module: that class's type
Public Const TY_FIXSTR As Long = 8388608 ' + an index into Compilation's fixed lengths: String * n (2^23)
Public Const TY_UDT As Long = 16777216   ' + the index of a user-defined type in Compilation (2^24)
' A class is TY_CLASS <= type < TY_FIXSTR; a fixed-length String TY_FIXSTR <= type < TY_UDT; a
' user-defined type is type >= TY_UDT.
' An array of element type T has the type -T - 1 (Compilation.ArrayOf): never a class or a number.
' ND_DIM of an array: TypeId is the array type; B is the chain of ND_BOUND (0: a dynamic array).

' Type libraries (TypeLibrary.cls): what its functions fill in
Public Const TKIND_ENUM As Long = 0
Public Const TKIND_RECORD As Long = 1
Public Const TKIND_MODULE As Long = 2
Public Const TKIND_INTERFACE As Long = 3
Public Const TKIND_DISPATCH As Long = 4
Public Const TKIND_COCLASS As Long = 5
Public Const TKIND_ALIAS As Long = 6
Public Const TKIND_UNION As Long = 7
Public Const TYPEFLAG_DUAL As Long = 64
Public Const PARAMFLAG_RETVAL As Long = 8
Public Const PARAMFLAG_HASDEFAULT As Long = 32
Public Const VAR_CONST As Long = 2
Public Const VT_R8 As Long = 5
Public Const VT_CY As Long = 6
Public Const VT_DATE As Long = 7
Public Const VT_BSTR As Long = 8
Public Const VT_I8 As Long = 20
Public Const VT_UI8 As Long = 21
Public Const VT_VOID As Long = 24
Public Const VT_HRESULT As Long = 25
Public Const VT_PTR As Long = 26
Public Const VT_SAFEARRAY As Long = 27
Public Const VT_CARRAY As Long = 28
Public Const VT_USERDEFINED As Long = 29
' where a component for Linux has its type library
Public Const TYPELIB_SECTION As String = ".ube.typelib"

Public Type TlbValue
    Vt As Long              ' 0: no value
    Low As Long             ' its bits
    High As Long
    Text As String          ' VT_BSTR
End Type

Public Type TlbType
    Name As String
    Kind As Long            ' TKIND_
    Guid As String
    Flags As Long
    Major As Long
    Minor As Long
    Size As Long
    Align As Long
    VftSize As Long
    FuncCount As Long
    VarCount As Long
    ImplCount As Long
    First As Long           ' a class: where its interfaces begin
    Base As Long            ' an interface: the one it extends; an alias: the description of what it means
    DllName As String       ' a module
    HelpContext As Long
    HelpText As String
End Type

Public Type TlbFunc
    Name As String
    MemId As Long
    Kind As Long            ' FUNCKIND
    Invoke As Long          ' 1 method, 2 Property Get, 4 Let, 8 Set
    CallConv As Long
    Flags As Long
    Vft As Long             ' its place in the table of the interface, in bytes
    Result As Long          ' the description of its type
    First As Long           ' its first parameter in the list of parameters
    ParamCount As Long
    OptCount As Long
    Entry As String         ' in a module: its name in the DLL, or its number
    Ordinal As Long
    HelpContext As Long
    HelpText As String
End Type

Public Type TlbParam
    Name As String
    Desc As Long
    Flags As Long
    Value As TlbValue
End Type

Public Type TlbVar
    Name As String
    MemId As Long
    Kind As Long            ' 0 field, 2 constant, 3 property of a dispatch interface
    Desc As Long
    Flags As Long
    Offset As Long
    Value As TlbValue
    HelpContext As Long
    HelpText As String
End Type
