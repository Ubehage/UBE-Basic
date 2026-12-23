Attribute VB_Name = "modUnit"
'One source file being compiled (a unit) and its tokens, tree and first error. Each stage of the compiler
'writes only into the unit it works on, so units can later be compiled side by side on several threads.
Option Explicit

'Token kinds.
Public Const TOKEN_END_OF_LINE As Long = 1
Public Const TOKEN_END_OF_FILE As Long = 2
Public Const TOKEN_NAME As Long = 3
Public Const TOKEN_NUMBER As Long = 4
Public Const TOKEN_STRING As Long = 5
Public Const TOKEN_SYMBOL As Long = 6
Public Const TOKEN_FLOAT As Long = 7      'a number with a point or an exponent, or ending in ! or # (modFloat)
Public Const TOKEN_ASM_LINE As Long = 8   'one instruction line of an Asm block: its text up to a comment, without the spaces
                                          'around it; the names in it follow as tokens of their own (modLexer, ScanAsmLine)
Public Const TOKEN_ASM_LABEL As Long = 9  'a label of an Asm block, where it is defined (again:) or used (jnz again; the
                                          'parser makes the name tokens of its uses this kind)

'Node kinds.
Public Const NODE_MODULE As Long = 1
Public Const NODE_ATTRIBUTE As Long = 2
Public Const NODE_OPTION_EXPLICIT As Long = 3
Public Const NODE_SUB As Long = 4
Public Const NODE_FUNCTION As Long = 5
Public Const NODE_ASSIGNMENT As Long = 6
Public Const NODE_NUMBER As Long = 7
Public Const NODE_NEGATE As Long = 8
Public Const NODE_ADD As Long = 9
Public Const NODE_SUBTRACT As Long = 10
Public Const NODE_MULTIPLY As Long = 11
Public Const NODE_DIM As Long = 12        'one variable of a Dim: Token = its name, Extra = its type's token, Flags = its type
Public Const NODE_NAME As Long = 13       'a name in an expression: Token = the name, Link = its Dim
Public Const NODE_COMPARE As Long = 14    'Flags = one of the COMPARE_ values
Public Const NODE_NOT As Long = 15
Public Const NODE_AND As Long = 16
Public Const NODE_OR As Long = 17
Public Const NODE_XOR As Long = 18
Public Const NODE_EQV As Long = 19
Public Const NODE_IMP As Long = 20
Public Const NODE_BOOLEAN As Long = 21    'True or False: Flags = -1 or 0
Public Const NODE_IF As Long = 22         'an If: its children are its branches; Flags = 1 for a one-line If
Public Const NODE_BRANCH As Long = 23     'If, ElseIf or Else: the condition's first node in Flags and top node
                                          'in Extra (both 0 for Else); its children are its statements
Public Const NODE_LOOP As Long = 24       'Do ... Loop or While ... Wend (Flags = a LOOP_ value); its children
                                          'are its statements, with its condition as a test node where it is
                                          'checked: first (Do While, While) or last (Loop While)
Public Const NODE_EXIT As Long = 25       'Exit Do or Exit Loop: Link = the loop it leaves
Public Const NODE_WHILE_TEST As Long = 26 'goes on while the condition is True, else leaves its loop;
                                          'the condition's first node in Flags, its top node in Extra
Public Const NODE_UNTIL_TEST As Long = 27 'leaves its loop when the condition is True, else goes on
Public Const NODE_FOR_VALUE As Long = 28  'the start, end or (optional) step of a For: its loop's first two
                                          'or three children; the expression's first node in Flags, top in Extra

Public Const NODE_SELECT As Long = 29     'Select Case: the value's first node in Flags, top node in Extra; its
                                          'children are its Cases
Public Const NODE_CASE As Long = 30       'a Case (Flags = 1 for Case Else): its items first, then its statements
Public Const NODE_CASE_VALUE As Long = 31 'a Case item compared with the Select's value: the expression's first
                                          'node in Flags, top in Extra; Link = a COMPARE_ value (EQUAL without Is)
Public Const NODE_CASE_LOW As Long = 32   'the low end of a range (a To b); always followed by its NODE_CASE_HIGH
Public Const NODE_CASE_HIGH As Long = 33  'the high end of a range
Public Const NODE_INT_DIVIDE As Long = 34 'a \ b: whole-number division, cut toward 0
Public Const NODE_MOD As Long = 35        'a Mod b: the remainder, with the sign of a
Public Const NODE_CALL As Long = 36       'a call in an expression: Token = the name, Link = the procedure; its
                                          'children are its NODE_ARGUMENTs; Flags = 1 when it is a statement;
                                          'Extra = the NODE_MEMBER whose last member is the array when it is an
                                          'element of an array in a record (T(1).V(2)), else 0; Bounds = the
                                          'procedure when the checks chose it (Date = X sets the clock, X.Name = 5 calls a
                                          'Property Let), else 0
Public Const NODE_CALL_STATEMENT As Long = 37 'a call as a statement: Token = the name; its expression (ending in
                                          'its NODE_CALL) has its first node in Flags, its top node in Extra;
                                          'Length = 1 when it is written with Call
Public Const NODE_ARGUMENT As Long = 38   'one argument of a call, right after its expression (its child);
                                          'Link = the parameter it is passed to; Flags = ARGUMENT_BY_REFERENCE
                                          'when the variable itself is passed. One left out for an Optional
                                          'parameter gets a NODE_NAME of the default as its child from the
                                          'checks, made after it; one the call did not write at all (left
                                          'out at the end) is made by the checks too, after the call
Public Const NODE_FOREIGN As Long = 39    'the procedures and module variables of another module of the program,
                                          'copied under the root of this unit so its checks and IR can use them:
                                          'Flags = that module's unit number, Extra = its name (a token made for
                                          'it); each copy's Origin is its node number in that module
Public Const NODE_CONST As Long = 40      'one constant of a Const: Token = its name (As and its type's name
                                          'follow it when written), Flags = its type, Link = VARIABLE_PUBLIC
                                          'when other modules see it; its value's expression starts at the next
                                          'node and Extra is its top node (0 in a copy); Value = its value;
                                          'Record = its NODE_ENUM when it is a member of an Enum (see there)
Public Const NODE_LABEL As Long = 41      'a line label: Token = its name or line number
Public Const NODE_GOTO As Long = 42       'GoTo: Token = the label's name or number, Link = its NODE_LABEL
Public Const NODE_ERR As Long = 43        'Err or Err.Number in an expression: the number of the last run-time error
Public Const NODE_WAS_ERROR As Long = 44  'WasError in an expression: True once per error (Boolean)
Public Const NODE_ERR_CLEAR As Long = 45  'Err.Clear
Public Const NODE_ERR_SET As Long = 46    'Err = <value>, Err.Number or Err.HelpContext = <value> (Link: its ERR_MEMBER_
                                          'value): the value's first node in Flags, top node in Extra (as NODE_ASSIGNMENT)
Public Const NODE_ON_ERROR As Long = 47   'On Error: Flags = one of the ON_ERROR_ values; for ON_ERROR_GOTO Token = the
                                          'label's name or number and Link = its NODE_LABEL
Public Const NODE_RESUME As Long = 48     'Resume: Flags = one of the RESUME_ values; for RESUME_LABEL Token = the label's
                                          'name or number and Link = its NODE_LABEL
Public Const NODE_ERR_RAISE As Long = 49  'Err.Raise <number>[, <source>, <description>, <help file>, <help context>]: the
                                          'number's first node in Flags, top node in Extra; with a description, its first
                                          'node in Member and its NODE_ARGUMENT in Offset (0 without one); the NODE_ARGUMENT
                                          'of a source in Record, of a help file in Length, of a help context in Size (0
                                          'without one), each with its expression's first node in its Member
Public Const NODE_LIBRARY As Long = 50    'the last child of a Sub or Function declared with Declare: Token = the DLL's
                                          'name (a string token), Extra = the Alias string token or 0
Public Const NODE_LAST_DLL_ERROR As Long = 51 'Err.LastDllError in an expression: the error the last DLL call left; with
                                          'Extra = CONTEXT_ERR_HELP_CONTEXT, Err.HelpContext (a Long of the context there)
Public Const NODE_TYPE As Long = 52       'a user-defined type: Token = its first token (Public, Private, Global or
                                          'Type), Extra = its name token, Link = VARIABLE_PUBLIC unless Private;
                                          'its children are its members, Dims in order
Public Const NODE_MEMBER As Long = 53     'members after a call of a Function that returns a record (Make(7).A.L), or
                                          'after an array's element (T(1).A.L): its child is the call (NODE_INDEX);
                                          'Token = the first member's name, Extra = the last's (the names are every
                                          'second token); Member and Offset as for a name; Flags = CALL_TARGET when a
                                          'value is stored into it; Index = the NODE_CALL of the element when its last
                                          'member is an array (T(1).V(2))
Public Const NODE_LEN As Long = 54        'Len(X) or LenB(X) (Flags = 1): its child is X, Extra = X's first node; Size = the
                                          'size it gives, worked out by the checks (X is never worked out, as in VB6);
                                          'Size = -1 for a String variable, whose length is read when the program runs
Public Const NODE_UNUSED As Long = 55     'a node of the X of Len(X), after the checks: the emitter skips it
Public Const NODE_WITH As Long = 56       'With <object or record> ... End With: Flags and Extra = the value's first and top
                                          'node; the first child is the With's place, a Dim that the names inside
                                          'starting with a dot read (CheckWith sets it up; Link: the place); the
                                          'statements follow; Origin: the With around it (while parsing)
'UBE's memory access, made from a NODE_CALL by the checks (Token = the name, Link = 0); its children are its
'arguments, each a NODE_ARGUMENT right after its expression (Link = 0).
Public Const NODE_VARPTR As Long = 57     'VarPtr(X): the address of a variable (its argument has Flags = ARGUMENT_BY_REFERENCE)
Public Const NODE_PEEK As Long = 58       'PeekByte ... PeekLongPtr(<address>) in an expression: Extra = the type it reads
Public Const NODE_POKE As Long = 59       'PokeByte ... PokeLongPtr <address>, <value> (Flags = 1, a statement): Extra = the type it writes
Public Const NODE_BOUND As Long = 60      'one bound of an array's dimension, in the list of its Dim's Bounds (lower, upper,
                                          'lower, upper, ...; linked by NextSibling, not part of the tree): its expression
                                          'follows it (Extra = the top node, 0 for a lower bound left out); Flags = its
                                          'type (LongLong), Value = its value once worked out (modWhole)
Public Const NODE_INDEX As Long = 61      'an element of an array, made from a NODE_CALL by the checks: Link = the array's
                                          'Dim; for an array in a record, Link, Member and Offset as for a name of
                                          'it (R.V(2): Link = R, Member = V's Dim), or Extra = the NODE_MEMBER that
                                          'gives it (T(1).V(2); Link = 0, Member = V's Dim); its children are the
                                          'indexes, each a NODE_ARGUMENT (Link = 0); Flags = CALL_TARGET when a value
                                          'is stored into it
Public Const NODE_ARRAY_BOUND As Long = 62 'LBound(A[, n]), UBound(A[, n]) or IsArray(A), made from a NODE_CALL by the checks: Extra =
                                          'the array's Dim, Flags = 1 for UBound, 2 for IsArray (True); the array's name and its argument are
                                          'NODE_UNUSED, the dimension (if given) is the last child
Public Const NODE_STRING As Long = 63     'a string in quotes in an expression: Token = the string
Public Const NODE_CONCAT As Long = 64     'a & b, or a + b of two Strings (made by the checks): a new String; Flags = the
                                          'VALUE_ of a plus 4 times the VALUE_ of b, set by the checks
                                          'a string comparison is a NODE_COMPARE with Size = 1
Public Const NODE_STRING_FUNCTION As Long = 65 'Mid$, Left$, Right$, AscW, ChrW$ or String$ (also without $), made
                                          'from a NODE_CALL by the checks: Extra = one of the STRING_FUNCTION_
                                          'values, Link = 0 (a Mid$ that only gives AscW its first character: that
                                          'AscW, MarkCharacterRead); its children are its arguments, each a NODE_ARGUMENT
                                          'right after its expression (Link = 0); gives a new String (AscW a number)
Public Const NODE_MID_TARGET As Long = 66 'the target of the Mid$ statement, Mid$(S, Start[, Length]) = Value, made from
                                          'the assignment's NODE_CALL by the checks (Link = 0): its arguments as for
                                          'NODE_STRING_FUNCTION; it gives no value itself
Public Const NODE_REDIM As Long = 67      'one array of a ReDim: Token = its name, Link = its Dim (set by the checks); Flags = 1
                                          'with Preserve; Bounds = its new bounds as for a Dim (expressions worked out
                                          'when it runs); Extra = the token of the type after As, or 0
Public Const NODE_ERASE As Long = 68      'one array of an Erase: Token = its name, Link = its Dim (set by the checks)
Public Const NODE_BYTES_SET As Long = 69  '<dynamic Byte array> = <String>, made from a NODE_ASSIGNMENT by the checks (its
                                          'target and value as there)
Public Const NODE_ARRAY_SET As Long = 70  '<dynamic array> = <array>, made from a NODE_ASSIGNMENT by the checks (its target
                                          'and value as there; the value is the name of an array of the same type)
Public Const NODE_STRPTR As Long = 71     'StrPtr(S): the address of a String variable's characters, 0 for the null String (its
                                          'argument has Flags = ARGUMENT_BY_REFERENCE, as VarPtr's; made like a NODE_VARPTR)
Public Const NODE_ERR_TEXT_SET As Long = 72 'Err.Description, Err.Source or Err.HelpFile = <value> (Link: its ERR_MEMBER_
                                          'value), made from a NODE_ASSIGNMENT by the checks (its value as there; Size =
                                          'CONVERT_TO_STRING etc. for a number)
Public Const NODE_ENUM As Long = 73       'an Enum: Token = its first token (Public, Private, Global or Enum), Extra = its
                                          'name token, Link = VARIABLE_PUBLIC unless Private. Its members are NODE_CONSTs
                                          'under the root after it (type Long, Link as the Enum's), each with Record = the
                                          'NODE_ENUM and Member = the member before it (0 for the first); a member written
                                          'without a value has Extra = 0: the one before plus 1, the first 0 (VB6). The name
                                          'of an Enum is a type: Long
Public Const NODE_FLOAT As Long = 74      'a Single or Double number in an expression (TOKEN_FLOAT): Token = the number
Public Const NODE_DIVIDE As Long = 75     'a / b: division with a fraction, a Double (a Single when both are Singles, or
                                          'a Single and a Byte, Integer or Boolean, as VB6)
Public Const NODE_POWER As Long = 76      'a ^ b: always a Double (VB6), worked out by the library's Power (std-lib\Math.bas)
Public Const NODE_VARIANT_OPERATION As Long = 77 'an operator with a Variant operand (made by the checks from its node):
                                          'Extra = the operator's node kind, Link = the library's VariantArithmetic
                                          '(so it gives a Variant as a call of it does), Offset and Index = the VarType
                                          'its first and second operand get when it is no Variant (0 for a Variant);
                                          'Length as for a Variant's name (VariantReadType)
Public Const VARIANT_ITEM As Long = 3000 'Extra of a NODE_VARIANT_OPERATION that reads an element of the array a Variant holds
                                          '(V(1, 2), V(0)(1)): Link = the library's VariantItem, Holder = the Variant's Dim
                                          'or the node that gives it, its children the indexes (MakeVariantItem)
Public Const VARIANT_ITEM_STORE As Long = 3001 'Extra of the same node as the target of a store (V(1) = 5, Set V(0) = X):
                                          'Link = the library's VariantItemStore, the rest as VARIANT_ITEM's
Public Const VARIANT_ITEM_PLACE As Long = 3002 'Extra of the same node on a store's way to its element (V(1) in V(1)(2) = 5):
                                          'Link = the library's VariantItemPlace, which gives the element's own Variant
Public Const VARIANT_ITEM_LINK As Long = 3003 'Extra of the same node passed itself to a ByRef Variant parameter (V(2) in
                                          'Bump V(2); VB6): its value is the list of indexes, the argument (ARGUMENT_LINKED,
                                          'Length LINKED_ITEM) gets the element through the library's VariantItemLink
Public Const VARIANT_ITEM_TEXT As Long = 3004 'Extra of the same node as the String the Mid statement changes (Mid(V(1),
                                          '2, 1) = "x"): its value is the list of indexes; the library's VariantItemText
                                          '(Link) gives the address of the element's String (CheckMidTarget)
Public Const LINKED_ITEM As Long = 12      'Length of such an argument: the element's VarType is known only when it runs
Public Const LINKED_VARIANT As Long = 16396 'Length of an argument (ARGUMENT_LINKED) that is a Variant passed itself to a
                                          'ParamArray: VB6's VT_BYREF + VT_VARIANT; the element links to it (Variants.bas)
Public Const NODE_CLASS As Long = 78      'a class of the program as this unit knows it (CopyClass), under the root: Extra =
                                          'a token with its name, Flags = its unit number; its children are copies of its
                                          'Public members (procedures and fields), each with Origin = its node there
Public Const NODE_SET As Long = 79        'Set <target> = <object>: as NODE_ASSIGNMENT (Token = the target's name, Link = its
                                          'Dim, the value's first node in Flags and top node in Extra; an
                                          'element or members of one: Index = the target's top node, as there)
Public Const NODE_NEW As Long = 80        'New <class> in an expression: Extra = the class's name token, Record = its
                                          'NODE_CLASS (set by the checks)
Public Const NODE_NOTHING As Long = 81    'Nothing in an expression: no object
Public Const NODE_IS As Long = 82         'a Is b: True when two objects are the same object (or both Nothing)
Public Const NODE_ME As Long = 83         'Me alone in a class's procedure: the object it runs for
Public Const NODE_TYPEOF As Long = 84     'TypeOf <object> Is <class>: True when the object is of the class (of any, for
                                          'Object); its child is the object's expression, Extra = the class's name token,
                                          'Record = its NODE_CLASS (set by the checks; 0 for Object)
Public Const NODE_ARRAY_TAKE As Long = 85 '<dynamic array> = <call of a Function that returns an array>, made from a
                                          'NODE_ASSIGNMENT by the checks (its target and value as there): the array
                                          'takes the block the call gives
Public Const NODE_LAST_ERROR As Long = 86 'LastError or LastError.Number in an expression: the number of the last
                                          'run-time error that reached the program (T39)
Public Const NODE_ASM As Long = 87        'an Asm block (T40), made from the NODE_CALL of its NODE_CALL_STATEMENT by the checks:
                                          'Token = Asm, whose lines (TOKEN_ASM_LINE) follow up to End Asm; its children are
                                          'the names its instructions use, each a NODE_ARGUMENT right after its NODE_NAME
                                          '(Link = 0), in the order they are written; a variable's argument has Flags =
                                          'ARGUMENT_BY_REFERENCE (its place), a constant's 0 (its value)
Public Const NODE_ADDRESS_OF As Long = 88 'AddressOf <procedure> (T42): Token = AddressOf, Extra = the procedure's name
                                          'token, Qualifier = the module's name token (AddressOf Module1.Proc) or 0;
                                          'Link = the procedure's node (set by the checks): a LongPtr, the address of a
                                          'routine the system can call (EmitCallbackEntry)
Public Const NODE_LOCK As Long = 89       'LockEnter <address> or LockLeave <address> (T43), statements only the
                                          'library can write (MemoryKind): Extra = LOCK_ENTER or LOCK_LEAVE; its argument
                                          '(Flags = ARGUMENT_ADDRESS) is the address of the lock, a Long, 0 while free
Public Const LOCK_ENTER As Long = 1
Public Const LOCK_LEAVE As Long = 2

'Numeric of an expression node, set by the checks: what kind of number it gives. 0 is a whole number of type
'Long or larger (UBE works out every whole number in 64 bits); NUMERIC_SMALL a whole number of type Byte,
'Integer or Boolean (a Single with one stays a Single, VB6); TYPE_SINGLE and TYPE_DOUBLE a floating-point
'number. Wanted is what its user needs: 0 a whole number (a Single or Double is rounded half to even, error 6
'when it does not fit 64 bits), TYPE_SINGLE or TYPE_DOUBLE that number (a whole number is converted), or
'TYPE_BOOLEAN a whole number that is -1 for any value but 0 (If D Then, a Boolean = D), or WANTED_BYTE_OF_BOOLEAN
'a Boolean stored into a Byte: 255 for any value but 0 (VB6, measured; owner 2026-12-13). The emitter converts
'every node's value from its Numeric to its Wanted right after working it out.
Public Const NUMERIC_SMALL As Long = 1
Public Const WANTED_BYTE_OF_BOOLEAN As Long = -1

'Extra of NODE_STRING_FUNCTION: which function.
Public Const STRING_FUNCTION_MID As Long = 1
Public Const STRING_FUNCTION_LEFT As Long = 2
Public Const STRING_FUNCTION_RIGHT As Long = 3
Public Const STRING_FUNCTION_ASCW As Long = 4
Public Const STRING_FUNCTION_CHRW As Long = 5
Public Const STRING_FUNCTION_STRING As Long = 6        'String$ of a String
Public Const STRING_FUNCTION_STRING_CODE As Long = 7   'String$ of a character code (set by the checks)
Public Const STRING_FUNCTION_STRCOMP As Long = 8       'StrComp(A, B[, vbBinaryCompare]): -1, 0 or 1
Public Const STRING_FUNCTION_CSTR As Long = 9          'CStr of a whole number
Public Const STRING_FUNCTION_INSTR As Long = 10        'InStr(Text, Part)
Public Const STRING_FUNCTION_INSTR_START As Long = 11  'InStr(Start, Text, Part) (set by the checks)
Public Const STRING_FUNCTION_CLNG As Long = 12         'CLng of a String
Public Const STRING_FUNCTION_CLNG_NUMBER As Long = 13  'CLng of a number or Boolean (set by the checks): no routine
Public Const STRING_FUNCTION_JOIN As Long = 14         'Join(A, Separator) of a String array
Public Const STRING_FUNCTION_JOIN_SPACED As Long = 15  'Join(A): " " between the elements (set by the checks)
Public Const STRING_FUNCTION_ERR_TEXT As Long = 16     'Err.Description: the text of Err.Number (no arguments)
Public Const STRING_FUNCTION_HEX As Long = 17          'Hex$ of a whole number
Public Const STRING_FUNCTION_JOIN_VARIANT As Long = 18 'Join(A, Separator) of a Variant array (set by the checks)
Public Const STRING_FUNCTION_JOIN_VARIANT_SPACED As Long = 19 'Join(A) of a Variant array (set by the checks)
Public Const STRING_FUNCTION_UCASE As Long = 20         'UCase$(S)
Public Const STRING_FUNCTION_LCASE As Long = 21         'LCase$(S)
Public Const STRING_FUNCTION_TRIM As Long = 22          'Trim$(S): spaces at both ends
Public Const STRING_FUNCTION_LTRIM As Long = 23         'LTrim$(S)
Public Const STRING_FUNCTION_RTRIM As Long = 24         'RTrim$(S)
Public Const STRING_FUNCTION_SPACE As Long = 25         'Space$(N)
Public Const STRING_FUNCTION_STRREVERSE As Long = 26    'StrReverse$(S)
Public Const STRING_FUNCTION_INSTRREV As Long = 27      'InStrRev(Text, Part[, Start[, vbBinaryCompare]])
Public Const STRING_FUNCTION_REPLACE As Long = 28       'Replace$(Text, Find, With[, Start[, Count[, vbBinaryCompare]]])
Public Const STRING_FUNCTION_CHR As Long = 29           'Chr$(N): a Unicode character, 0 to 65535 (owner)
Public Const STRING_FUNCTION_CHRA As Long = 30          'ChrA$(N): the character of the byte N in the PC's code page
Public Const STRING_FUNCTION_ASCA As Long = 31          'AscA(S): the byte of S's first character in the PC's code page
Public Const STRING_FUNCTION_OCT As Long = 32           'Oct$(N): the octal digits of a whole number
Public Const STRING_FUNCTION_CSTR_STRING As Long = 33   'CStr of a String: a copy of it (set by the checks)
Public Const STRING_FUNCTION_CSTR_BOOLEAN As Long = 34  'CStr of a Boolean: "True" or "False" (set by the checks)
Public Const STRING_FUNCTION_LAST_ERROR_TEXT As Long = 35 'LastError.Description: as Err.Description, of LastError (T39)
Public Const STRING_FUNCTION_ERR_SOURCE As Long = 36    'Err.Source (no arguments)
Public Const STRING_FUNCTION_ERR_HELP_FILE As Long = 37 'Err.HelpFile (no arguments)
'The forms with a compare argument other than a constant 0 (set by the checks; 0.0.296): it is passed, a LongLong.
Public Const STRING_FUNCTION_STRCOMP_COMPARE As Long = 38  'StrComp(A, B, Compare)
Public Const STRING_FUNCTION_INSTR_COMPARE As Long = 39    'InStr(Start, Text, Part, Compare)
Public Const STRING_FUNCTION_INSTRREV_COMPARE As Long = 40 'InStrRev(Text, Part, Start, Compare)
Public Const STRING_FUNCTION_REPLACE_COMPARE As Long = 41  'Replace$(Text, Find, With, Start, Count, Compare)

'Which member of Err a NODE_ERR_TEXT_SET or NODE_ERR_SET sets (its Link).
Public Const ERR_MEMBER_NUMBER As Long = 0        'Err.Number (NODE_ERR_SET)
Public Const ERR_MEMBER_DESCRIPTION As Long = 0   'Err.Description (NODE_ERR_TEXT_SET)
Public Const ERR_MEMBER_SOURCE As Long = 1
Public Const ERR_MEMBER_HELP_FILE As Long = 2
Public Const ERR_MEMBER_HELP_CONTEXT As Long = 3

'UBE's built-in constants (VB6's): their places in SourceUnit.BuiltInConstants.
Public Const BUILT_IN_VBCR As Long = 1
Public Const BUILT_IN_VBLF As Long = 2
Public Const BUILT_IN_VBCRLF As Long = 3
Public Const BUILT_IN_VBNULLCHAR As Long = 4
Public Const BUILT_IN_VBTAB As Long = 5
Public Const BUILT_IN_VBBINARYCOMPARE As Long = 6
Public Const BUILT_IN_VBTEXTCOMPARE As Long = 7
Public Const BUILT_IN_VBUSESYSTEM As Long = 8
Public Const BUILT_IN_VBUSESYSTEMDAYOFWEEK As Long = 9
Public Const BUILT_IN_VBSUNDAY As Long = 10      'vbMonday to vbSaturday follow it, 11 to 16
Public Const BUILT_IN_VBFIRSTJAN1 As Long = 17   'vbFirstFourDays 18, vbFirstFullWeek 19
Public Const BUILT_IN_VBUPPERCASE As Long = 20   'StrConv's: vbLowerCase 21, vbProperCase 22, vbWide 23, vbNarrow 24,
                                                 'vbKatakana 25, vbHiragana 26, vbUnicode 27, vbFromUnicode 28
Public Const BUILT_IN_VBEMPTY As Long = 29       'VarType's: vbEmpty to vbDecimal (VarTypes 0 to 14) 29 to 43, vbByte 44,
                                                 'vbLongLong 45, vbUserDefinedType 46, vbArray 47
Public Const BUILT_IN_VBNEWLINE As Long = 48
Public Const BUILT_IN_VBBACK As Long = 49
Public Const BUILT_IN_VBFORMFEED As Long = 50
Public Const BUILT_IN_VBVERTICALTAB As Long = 51
Public Const BUILT_IN_VBNULLSTRING As Long = 52
Public Const BUILT_IN_VBOBJECTERROR As Long = 53
Public Const BUILT_IN_VBLONG128 As Long = 54     'VarType's vbLong128 (128, UBE's own)

'What an expression node gives, as the checks work it out (for & and comparisons).
Public Const VALUE_NUMBER As Long = 0
Public Const VALUE_STRING As Long = 1
Public Const VALUE_BOOLEAN As Long = 2      'True or False: & writes "True" or "False" (VB6)
Public Const VALUE_OBJECT As Long = 3       'an object (or Nothing): only Set, Is, an object parameter or a call through it takes one

'Size of a String variable or element read in an expression (NODE_NAME, NODE_INDEX) that a call may change
'before its value is used: it is read as a copy of its own, a new String (IsNewString; the checks' MarkCopiedRead).
Public Const READ_COPIED As Long = 1

'Size of an assignment or an argument whose value is stored into a variable (or parameter) of the other kind
'(owner, 2026-12-09: any store converts): its String is read as a number, or its number (Boolean) becomes a String.
Public Const CONVERT_TO_NUMBER As Long = 1
Public Const CONVERT_TO_STRING As Long = 2
Public Const CONVERT_BOOLEAN_TO_STRING As Long = 3
'Size of an assignment or argument whose value (no Variant) is stored into a Variant: its Length is the VarType
'it gets. An argument for a Variant parameter gets a Variant of the call's own (%v<node>), freed after the call.
Public Const CONVERT_TO_VARIANT As Long = 4
'Size of an argument whose Variant is passed as a copy of the call's own (%v<node>): to a ByVal Variant
'parameter, or a Variant that is no variable or element.
Public Const CONVERT_VARIANT_COPY As Long = 5
'Length of an expression node (a name, call, element or members) that is a Variant whose value is read: the
'type it is read as (a TYPE_: the library's VariantTo routine for it, std-lib\Variants.bas), or one of these.
Public Const READ_VARIANT_PENDING As Long = -1     'its user is not checked yet (an argument, an operand of &)
Public Const READ_VARIANT_CONDITION As Long = 100  'a condition: a Boolean, Null counts as False (VB6)
Public Const READ_VARIANT_TEXT As Long = 101       'an operand of &: a String, Null counts as "" (VB6)
Public Const READ_VARIANT_OBJECT As Long = 102     'the value of a Set, an operand of Is, an argument for an object parameter: the object it holds, else error 424
Public Const READ_VARIANT_TYPEOF As Long = 103     'the object of TypeOf: the object it holds (error 91 for Nothing), else 0 (TypeOf is False)

'What a Property procedure is (NodeInfo.Accessor): Get gives the value (a Function), Let stores a value, Set an object
'(Subs whose last parameter is the value).
Public Const PROPERTY_GET As Long = 1
Public Const PROPERTY_LET As Long = 2
Public Const PROPERTY_SET As Long = 3
'Size of the first NODE_ARGUMENT of a NODE_MID_TARGET whose String is in a Variant: the Variant becomes its
'text first (the library's VariantMakeText), then its characters change (EmitMidStatement).
Public Const MID_TARGET_VARIANT As Long = 1
'Length of a parameter declared ByVal As Variant: it is passed as the address of a copy the caller makes (its
'Link is PARAMETER_BYREF, so the procedure uses it as it uses a ByRef one).
Public Const PASSED_AS_COPY As Long = 1
'Length of a ParamArray parameter (always the last, an array of Variants): the caller makes that array of the
'arguments from there on, from 0 (VB6), each a NODE_ARGUMENT linked to it with Index = its call and Offset =
'its place in the array (EmitCall). The procedure only reads its elements so far.
Public Const PASSED_AS_ARGUMENTS As Long = 2
'Length of a parameter of a DLL's procedure declared As Any (VB6): a LongPtr's place for the address of what the
'caller passes, or (ByVal) a whole number or a String's characters; each argument gets a parameter of its own
'type in its NODE_ARGUMENT's Holder (modCheck: CheckDeclareArgument).
Public Const PASSED_AS_ANY As Long = 3

'What a Variant holds (its VarType, VB6's numbers; the Kind of the library's VariantData, std-lib\Variants.bas).
Public Const VARIANT_EMPTY As Long = 0
Public Const VARIANT_NULL As Long = 1
Public Const VARIANT_INTEGER As Long = 2
Public Const VARIANT_LONG As Long = 3
Public Const VARIANT_SINGLE As Long = 4
Public Const VARIANT_DOUBLE As Long = 5
Public Const VARIANT_CURRENCY As Long = 6
Public Const VARIANT_DATE As Long = 7
Public Const VARIANT_STRING As Long = 8
Public Const VARIANT_OBJECT As Long = 9    'an object (Number: its address, 0 for Nothing), with a reference of its own
Public Const VARIANT_ERROR As Long = 10   'an error value: a left-out Optional Variant holds 448 (IsMissing)
Public Const VARIANT_BOOLEAN As Long = 11
Public Const VARIANT_VARIANT As Long = 12  'only as an array's elements (VARIANT_ARRAY + 12): Variants of 24 bytes
Public Const VARIANT_BYTE As Long = 17
Public Const VARIANT_LONGLONG As Long = 20
Public Const VARIANT_LONG128 As Long = 128  'a Long128 (UBE's own): its low 64 bits in Number, its high 64 bits where Text is
Public Const DEFAULT_EMPTY As Long = -1   'Length of an Optional Variant's default written as Empty alone, and DEFAULT_NULL
Public Const DEFAULT_NULL As Long = -2    'as Null alone (not VARIANT_EMPTY, 0, which marks nothing, nor VARIANT_NULL, 1, a
                                           'String constant's mark of the null String; modCheck: CheckOptional)
Public Const VARIANT_ARRAY As Long = 8192  'plus its elements' VarType: an array of its own (Number: the address of its
                                           'block, as a dynamic array's, or 0 for none; Text 0), copied with the Variant
Public Const VARIANT_BYREF As Long = 16384 'added to an array's VarType: the array of a variable passed itself to a ByRef Variant
                                           'parameter (VB6's VT_BYREF; Number: the address of the array's place, so the
                                           'Variant owns nothing; EmitLinkedArgument)
Public Const ERASE_VARIANT As Long = 1     'Size of a NODE_ERASE of a Variant variable (Erase V): its array is given back,
                                           'its VarType kept; error 13 when it holds no array (CheckErase)
Public Const ARRAY_COPY As Long = -1       'Size of a NODE_REDIM or NODE_ERASE that reaches a member through an object bound late
                                           '(ReDim VV.V(2), Erase O.V): it reads the member (Index: that value, after the
                                           'statement's nodes for X(1).V, else from its Length) and fails, as it could change only
                                           'a copy (FindArrayStatement, EmitArrayCopy)
Public Const VARIANT_RECORD_PENDING As Long = -1   'the Record of a Type's Variant member until the Types are copied
Public Const FOREIGN_RECORD_PENDING As Long = -2   'the Record of a Type's member whose type is another module's, until the Types are copied

'Link of a Dim that is a parameter of its procedure (other Dims have 0 or one of the values below). A procedure's parameters are its
'Dim children with one of these Links, in order; the procedure's Flags is how many there are.
Public Const PARAMETER_BYVAL As Long = 1   'gets a copy of the value
Public Const PARAMETER_BYREF As Long = 2   'is the caller's variable (or a copy of an expression)

'Link of a module variable declared Public or Global: other modules see it. (Dim and Private: 0.)
Public Const VARIABLE_PUBLIC As Long = 3
'Link of a With's place (its first child) that holds the address of a record used itself (a variable, a member of
'one, an array's element), not a copy.
Public Const PLACE_ADDRESS As Long = 4
'Link of a procedure's variable declared Static, or with Dim in a Static Sub or Function: it lives as long as
'the program, like a module's variable, and keeps its value between calls; only its procedure sees it.
Public Const VARIABLE_STATIC As Long = 5

'Flags of NODE_ON_ERROR. On Error Resume Next takes the handler away as On Error GoTo 0 does (owner, 2026-12-09);
'an Err.Raise under it goes on with the next statement, as in VB6 (owner, 2026-12-20; LANGUAGE.md).
Public Const ON_ERROR_OFF As Long = 0     'On Error GoTo 0: no handler
Public Const ON_ERROR_GOTO As Long = 1    'On Error GoTo <label>
Public Const ON_ERROR_RESET As Long = 2   'On Error GoTo -1
Public Const ON_ERROR_RESUME_NEXT As Long = 3 'On Error Resume Next: no handler, and Err.Raise goes on

'Flags of NODE_RESUME.
Public Const RESUME_RETRY As Long = 0     'Resume, Resume 0: runs the statement that failed again
Public Const RESUME_NEXT As Long = 1      'Resume Next: goes on where UBE goes on without a handler
Public Const RESUME_LABEL As Long = 2     'Resume <label>

'Link of a NODE_FOREIGN that holds the Private declarations of its module (the other one holds the Public).
Public Const FOREIGN_PRIVATE As Long = 1
'Link of the NODE_FOREIGN of a predeclared class's object (SourceUnit.HoldsObject): its name wins over other
'modules' Public names of that name (VB6, measured 2026-12-12), not over the module's own.
Public Const FOREIGN_OBJECT As Long = 2

'Flags of a NODE_ARGUMENT whose expression is only the name of a variable, passed to a ByRef parameter: the
'variable itself is passed, not its value.
Public Const ARGUMENT_BY_REFERENCE As Long = 1
'Flags of the first argument of a Peek or Poke: an address, which must fit a LongPtr.
Public Const ARGUMENT_ADDRESS As Long = 2
'Flags of a NODE_ARGUMENT passed to an array parameter (A() As Long): the name of an array, passed itself.
Public Const ARGUMENT_ARRAY As Long = 3
'Flags of a NODE_ARGUMENT that is a variable of a type (a number, Boolean, String or object; an element or a
'member too) passed to a ByRef Variant parameter of the program's own procedure: VB6 passes the variable itself.
'The call's own Variant (CONVERT_TO_VARIANT, the variable's VarType in Length) gets the variable's value, and the
'procedure a link to the variable, through which a store into the Variant reaches it (EmitLinkedArgument).
Public Const ARGUMENT_LINKED As Long = 4
'Flags of the NODE_ARGUMENT of VarPtr or StrPtr given a value as a call's argument: a copy of its own (its type in the
'VarPtr's Offset), which lives until the call returns (0.0.285; modCheck: CheckTemporaryAddress).
Public Const ARGUMENT_TEMPORARY As Long = 5

'Flags of the NODE_CALL that an assignment's target A(...) is parsed into (an array's element, once checked).
Public Const CALL_TARGET As Long = 2
'The procedures of the library's module Files that a file statement becomes (modParser: ParseFileStatement);
'the parser gives the statement's NODE_CALL minus one of these as Bounds, and the checks find the procedure
'(CheckCall, FileProcedure).
Public Const FILE_OPEN As Long = 1
Public Const FILE_CLOSE As Long = 2
Public Const FILE_PRINT As Long = 3
Public Const FILE_LINE_INPUT As Long = 4
Public Const FILE_FLUSH As Long = 5
'The most dimensions an array may have (VB6: 60).
Public Const MAX_DIMENSIONS As Long = 60
'Bounds of the Dim of a dynamic array (Dim A() As Long): an array whose bounds are set when the program runs
'(ReDim). Its variable holds the address of its memory, or 0 before the first ReDim and after Erase.
Public Const DYNAMIC_BOUNDS As Long = -1

'What a record may hold that needs work as it is copied or ends (HoldsBelow), as bits.
Private Const HOLDS_STRINGS As Long = 1
Private Const HOLDS_ARRAYS As Long = 2
Private Const HOLDS_OBJECTS As Long = 4

'A procedure (NODE_SUB or NODE_FUNCTION) has its name token in Extra. A Function's first child is the Dim of
'its value, a variable with the Function's name (VB6: reading the name inside the Function reads the value);
'its Link is that Dim. NODE_EXIT links to the procedure for Exit Sub and Exit Function.

'Loops (Flags of NODE_LOOP). A For loop also has the counter's name token in Extra and its Dim in Link.
Public Const LOOP_DO As Long = 1
Public Const LOOP_WHILE_WEND As Long = 2
Public Const LOOP_FOR As Long = 3

'Comparisons (Flags of NODE_COMPARE).
Public Const COMPARE_EQUAL As Long = 1
Public Const COMPARE_NOT_EQUAL As Long = 2
Public Const COMPARE_LESS As Long = 3
Public Const COMPARE_GREATER As Long = 4
Public Const COMPARE_LESS_OR_EQUAL As Long = 5
Public Const COMPARE_GREATER_OR_EQUAL As Long = 6

'Expressions are built bottom-up: a node's children always have lower numbers than the node, and the nodes
'of one expression are numbered without gaps. Their first node is in the statement's Flags, their top node
'in its Extra, so they can be worked through in a loop from first to top (no recursion).

'A token: a piece of the source text. Tokens are counted from 1.
Public Type TokenInfo
  Kind As Long
  Start As Long     'index of its first code point in the unit's text (from 0)
  Length As Long    'number of code points
  Line As Long
  Column As Long
  WithNode As Long  'of the hidden name before a detached dot (.X inside a With): its With block (the parser marks it)
  TypeCharacter As Long 'a name written with a type character right after it (A%, F$): the TYPE_ code it gives; made
                        'negative once the checks found that it fits what the name stands for (TypeCharacterType)
  Bracketed As Boolean 'a name written in brackets ([Big Pear]): Start and Length are the text inside them, and the name is
                       'never a keyword (TokenIs)
End Type

'A node of the tree. Nodes are counted from 1; 0 means none (node 0 exists and stays empty, NoneIsEmpty).
Public Type NodeInfo
  Kind As Long
  Token As Long        'the token where the node starts; messages about the node point here
  Extra As Long        'per kind: the name token of a procedure or attribute, the top node of an assignment's
                       'expression, the token of a number (0 for one the compiler made: NumberText)
  Flags As Long        'per kind: the first node of an assignment's expression, the type of a Dim
  Link As Long         'the Dim a name or an assignment's target refers to (0 for Main), set by the checks
  FirstChild As Long
  LastChild As Long
  NextSibling As Long
  Parent As Long       'the node it was added under (0 for expression nodes)
  Origin As Long       'in a copy under a NODE_FOREIGN: the node number in the module it comes from; in a
                       'module's own NODE_CONST that waited: the constant it waited for; in a NODE_WITH:
                       'the With block it is inside of
  Qualifier As Long    'the first token of a name written with dots (Module2.S, X.L, N.A.L; Token is the last), or
                       '0; in a Dim of a Type of another module written Module2.TP, the module's name token
  Value As String      'a NODE_CONST's value (modWhole), once worked out; "" before; a NODE_NUMBER the compiler made:
                       'its digits (NumberText)
  Record As Long       'the NODE_TYPE of a Dim (variable, parameter, member, Function value) whose type is a
                       'record, and of a name or assignment target whose member path ends in a record
  Member As Long       'a name or assignment target with a member path: the Dim of the member it ends in; an
                       'Optional parameter's Dim: its default, a NODE_CONST outside the tree (Parent = the Dim,
                       'Token = the parameter's name), its value's expression after it (Extra = 0 without one)
  Offset As Long       'a member's Dim: its place in its record, in bytes; a name or assignment target: the place
                       'of its member in the variable; a NODE_TYPE: its alignment
  Size As Long         'a NODE_TYPE: its size in bytes, as laid out on 64-bit Windows (0 until the constant rounds
                       'lay it out, as its arrays may need constants of other modules); a NODE_LEN: the size it gives;
                       'an array's Dim: its bytes, once its bounds are worked out (0 before)
  Length As Long       'an assignment marked CONVERT_TO_VARIANT: the VarType its value gets (a NODE_TYPE's Len
                       'is its Size since 0.0.283); a String NODE_CONST: 1 when it is the null String
                       '(vbNullString, or a constant made from it alone); an Optional Variant's default without a
                       'value written: VARIANT_ERROR, so a left-out argument is "missing" (modCheck: CheckOptional),
                       'written as Null alone: DEFAULT_NULL, as Empty alone: DEFAULT_EMPTY; kept in the default's
                       'copies in other modules too
  Bounds As Long       'an array's Dim: its first NODE_BOUND (0 for a variable that is no array, DYNAMIC_BOUNDS for
                       'a dynamic one); a NODE_REDIM's new bounds; an element of the array an object's Variant field
                       'holds (X.V(1), Make().V(1): a NODE_VARIANT_OPERATION whose Holder is X's Dim or the node that gives the
                       'object): the field's copy
  Numeric As Long      'an expression node: the kind of number it gives (NUMERIC_SMALL above)
  Wanted As Long       'an expression node: the kind of number its user needs (NUMERIC_SMALL above)
  Index As Long        'an assignment (or Set) to an array's element: the NODE_CALL (then NODE_INDEX) of its target,
                       'or the NODE_MEMBER over it (T(1).L = 5), the top node of its target; a NODE_MEMBER: see there
  Holder As Long       'a call of an object's procedure (X.Run, Make().Twice(2)): what gives the object it is
                       'called with, the object variable's Dim or an expression node before the call (its Link
                       'is the procedure's copy under the class's NODE_CLASS); 0 for any other call. A NODE_MEMBER
                       'after an object (Make().Twice, A(1).Name): that object's node; the call after it takes it,
                       'or the member is the object's field (Member = the field's copy)
  HeldInVariant As Long 'a call through an object a variable holds (Holder = its Dim): 1 when that is a Variant (late
                       'binding, V.Name, R.V.Name: the object it holds is read, error 424 for none), else 0
  Accessor As Long     'a Property procedure: PROPERTY_GET, PROPERTY_LET or PROPERTY_SET (0 for a Sub or Function)
  MadeAtUse As Long    'a Dim declared As New <class> (a variable, field, record member or array of objects): 1, and
                       'its object is made where it is used while it holds Nothing (VB6: not where it is declared);
                       'else 0
  Chain As Long        'a reference written with dots (X.Other.Name, Make().Kid.Name; its NODE_NAME, NODE_CALL, NODE_MEMBER
                       'or store): the first of the NODE_UNUSED nodes the parser reserved before it (their Holder is
                       'it), which the checks use when objects stand in the middle of it (LowerChain); else 0
  Body As Long         'a procedure of a library module whose statements are not read yet (modParser: they are
                       'read when the program first needs the procedure, ReadLibraryBody): the token they start
                       'at, negative for a Static procedure; 0 once they are read, and for every other node
  NeedsArgument As Long 'a procedure marked Attribute <name>.UBE_ArgumentNeeded = True (modParser): 1, and a call
                       'must give at least one of its arguments (modCheck: CheckArgumentGiven); else 0
  PerThread As Long    'a module variable declared PerThread (T43), of which each thread has its own: 1 from the
                       'parser, then its place in each thread's context, in bytes from the context's start
                       '(modCheck: LayoutPerThread; a copy under a NODE_FOREIGN gets it too); else 0
  TextRead As Long     'an expression node that gives a String where a number is needed (owner, 2026-12-20: text where a
                       'number is needed works as in VB6): the type its text is read as. Above 0 for an operand of an
                       'operator with a number ("1" + 5, S > 3), read when the operator works: TYPE_DOUBLE, TYPE_CURRENCY,
                       'TYPE_BOOLEAN or TYPE_DATE (modCheck: ReadTextOperands; modEmit: EmitTextOperands). Below 0 (minus
                       'the type) for one read where it stands: a condition (TYPE_BOOLEAN), an index or bound (TYPE_LONGLONG),
                       'a For value (its counter's type), Err.Number's value and Err.Raise's (TYPE_LONG) (modCheck:
                       'MarkTextRead; modEmit: EmitTextRead). Else 0
End Type

'A source file and everything the compiler has found in it.
Public Type SourceUnit
  Path As String
  Index As Long           'the module's number in the program (from 1), for names in the IR
  FirstLibrary As Long    'the number of the library's first module: the program's modules come before it, the
                          'library's from it on (0 until the library is read)
  Target As Long          'the system the program is made for (modBuild's TARGET_WINDOWS or TARGET_LINUX)
  ModuleName As String    'its Attribute VB_Name, else the name the project gives it
  ModuleNamedBy As String 'where ModuleName comes from: "attribute", "project", or "file" (a source file given alone,
                          'named after its file; modCompiler LoadModules)
  IsClass As Boolean      'a class module (a project's Class= line, a .cls file), not a module
  HoldsObject As Boolean  'a hidden module that holds a predeclared class's object (modCompiler)
  IsConsole As Boolean    'a project with Console=Yes: a console program (modProject)
  ProjectName As String   'a project's Name= (modProject), "" without one
  ConditionalConstants As String 'the constants of conditional compilation this module is given, "name=value:" for each
                          '(modConditional): its project's CondComp= and, for the program's modules, the command
                          'line's -d; in a project file its own CondComp= (modProject)
  Text() As Long          'the source as code points (from 0), then the text of tokens made by AddNameToken
  TextLength As Long      'the source's length
  AddedText As Long       'how many code points AddNameToken put after the source
  TextRoom As Long        'how many code points Text has room for after AddNameToken grew it (0 before)
  Tokens() As TokenInfo
  TokenCount As Long
  FoldedNames() As String 'each token's text folded (TokenFolded), "" until asked for; from StartFoldedNames on
  FoldedRoom As Long      'how many tokens FoldedNames has room for (0: no cache yet)
  Nodes() As NodeInfo
  NodeCount As Long
  Root As Long            'the module's node
  OwnLast As Long         'the last of its own nodes under Root, set before other modules' copies come after them
                          '(modCheck: CollectUsedNames); 0 before, or when it has none (FirstAddedNode)
  Cursor As Long          'the parser's current token
  InnermostWith As Long   'the parser's innermost open With block (0 outside one), for names that start with a dot
  InStaticProcedure As Long 'the parser: 1 inside a Static Sub or Function (its Dims are Static), else 0
  ReferenceStop As Long   'the parser: the name of an array whose ( is a ReDim's bounds, not its element (ReDim X(2).A(5)), else 0
  ArrayBase As Long       'the lower bound of the module's arrays where they leave it out: 0, or 1 after Option Base 1
  BaseToken As Long       'the token of the module's Option Base (0 while there is none)
  ConsoleToken As Long    'the token of the module's Option Console (0 while there is none; modCompiler checks where)
  FirstArray As Long      'the name token of the module's first array, a Type's member included (0 while there is none)
  DefaultMember As Long   'a class: the name token of its default member, which VB6 marks with Attribute <name>.VB_UserMemId = 0
                          'in a procedure or Attribute <name>.VB_VarUserMemId = 0 after a field (modParser); 0 for none.
                          'Default members are not built yet: the checks only tell such a class apart
  ErrorText As String     'the first error; "" while there is none
  ErrorLine As Long       '0 when the error names no place in the file
  ErrorColumn As Long
  BuiltInConstants(1 To 54) As Long   'the NODE_CONST made for each built-in constant the module uses (BUILT_IN_), or 0
End Type

'Tells whether node 0 and token 0, which stand for "none", are still empty (every field). Anything stored there
'is a fault in UBE: it would mislead every later read of "no node". A new field of NodeInfo or TokenInfo goes
'here too.
Public Function NoneIsEmpty(Unit As SourceUnit) As Boolean
  If (Unit.NodeCount > 0) Then
    With Unit.Nodes(0)
      If ((.Kind Or .Token Or .Extra Or .Flags Or .Link Or .FirstChild Or .LastChild Or .NextSibling Or .Parent Or .Origin) <> 0) Then Exit Function
      If ((.Qualifier Or .Record Or .Member Or .Offset Or .Size Or .Length Or .Bounds Or .Index Or .Numeric Or .Wanted) <> 0) Then Exit Function
      If ((.Holder Or .HeldInVariant Or .Accessor Or .MadeAtUse Or .Chain Or .Body Or .NeedsArgument Or .PerThread) <> 0) Then Exit Function
      If (Len(.Value) > 0) Then Exit Function
    End With
  End If
  If (Unit.TokenCount > 0) Then
    With Unit.Tokens(0)
      If ((.Kind Or .Start Or .Length Or .Line Or .Column Or .WithNode Or .TypeCharacter) <> 0) Then Exit Function
    End With
  End If
  NoneIsEmpty = True
End Function

'Adds a token to the unit. A few empty tokens (Kind 0) always follow the last, so the parser may look a few
'tokens ahead of any token without reading past the array (a file that ended in "F(1, ," with its tokens
'filling the array exactly crashed so).
Public Sub AddToken(Unit As SourceUnit, ByVal Kind As Long, ByVal Start As Long, ByVal Length As Long, ByVal Line As Long, ByVal Column As Long)
  If (Unit.TokenCount = 0) Then
    ReDim Unit.Tokens(0 To 256) As TokenInfo
  ElseIf ((Unit.TokenCount + 8) >= UBound(Unit.Tokens)) Then
    ReDim Preserve Unit.Tokens(0 To (Unit.TokenCount * 2&)) As TokenInfo
  End If
  Unit.TokenCount = (Unit.TokenCount + 1)
  With Unit.Tokens(Unit.TokenCount)
    .Kind = Kind
    .Start = Start
    .Length = Length
    .Line = Line
    .Column = Column
    .WithNode = 0
    .TypeCharacter = 0
    .Bracketed = False
  End With
  'Room in the cache of folded names, once there is one (StartFoldedNames), for the tokens added since.
  If (Unit.FoldedRoom > 0) Then
    If (Unit.TokenCount > Unit.FoldedRoom) Then
      Unit.FoldedRoom = (Unit.TokenCount * 2&)
      ReDim Preserve Unit.FoldedNames(0 To Unit.FoldedRoom) As String
    End If
  End If
End Sub

'Starts the unit's cache of folded names (TokenFolded) once its source is parsed for the last time: from then
'on each name token is folded once, also the tokens of other modules' names added later (AddNameToken).
Public Sub StartFoldedNames(Unit As SourceUnit)
  Unit.FoldedRoom = (Unit.TokenCount + 256)
  ReDim Unit.FoldedNames(0 To Unit.FoldedRoom) As String
End Sub

'Adds a node as the last child of Parent (none when Parent is 0) and returns its number.
Public Function AddNode(Unit As SourceUnit, ByVal Kind As Long, ByVal Token As Long, ByVal Parent As Long) As Long
  If (Unit.NodeCount = 0) Then
    ReDim Unit.Nodes(0 To 64) As NodeInfo
  ElseIf (Unit.NodeCount = UBound(Unit.Nodes)) Then
    ReDim Preserve Unit.Nodes(0 To (Unit.NodeCount * 2&)) As NodeInfo
  End If
  Unit.NodeCount = (Unit.NodeCount + 1)
  Unit.Nodes(Unit.NodeCount).Kind = Kind
  Unit.Nodes(Unit.NodeCount).Token = Token
  Unit.Nodes(Unit.NodeCount).Parent = Parent
  If (Parent <> 0) Then
    If (Unit.Nodes(Parent).LastChild = 0) Then
      Unit.Nodes(Parent).FirstChild = Unit.NodeCount
    Else
      Unit.Nodes(Unit.Nodes(Parent).LastChild).NextSibling = Unit.NodeCount
    End If
    Unit.Nodes(Parent).LastChild = Unit.NodeCount
  End If
  AddNode = Unit.NodeCount
End Function

'Returns the first node under a unit's root that the checks added after its own (a NODE_FOREIGN or NODE_CLASS),
'or 0: a loop that looks only for those starts here, past the module's own declarations, which may be tens of
'thousands. Before OwnLast is set it is the root's first child.
Public Function FirstAddedNode(Unit As SourceUnit) As Long
  If (Unit.OwnLast = 0) Then
    FirstAddedNode = Unit.Nodes(Unit.Root).FirstChild
  Else
    FirstAddedNode = Unit.Nodes(Unit.OwnLast).NextSibling
  End If
End Function

'Returns the node after Node in the order of the nodes, past the nodes still reserved for a reference written
'with dots (NODE_UNUSED with a Holder, ReserveChain): what the parser made right after Node.
Public Function NodeAfter(Unit As SourceUnit, ByVal Node As Long) As Long
  Node = (Node + 1)
  Do While (Node < Unit.NodeCount)
    If (Unit.Nodes(Node).Kind <> NODE_UNUSED) Then Exit Do
    If (Unit.Nodes(Node).Holder = 0) Then Exit Do
    Node = (Node + 1)
  Loop
  NodeAfter = Node
End Function

'Gives a node that was made without a parent its children (Other is 0 for one child).
Public Sub SetChildren(Unit As SourceUnit, ByVal Node As Long, ByVal First As Long, ByVal Other As Long)
  Unit.Nodes(Node).FirstChild = First
  If (Other = 0) Then
    Unit.Nodes(Node).LastChild = First
  Else
    Unit.Nodes(First).NextSibling = Other
    Unit.Nodes(Node).LastChild = Other
  End If
End Sub

'Returns the statement after Node in the order of the source, going into blocks (an If's branches and their
'statements); 0 after the last statement of Procedure. A loop over parents: no recursion.
Public Function NextInSource(Unit As SourceUnit, ByVal Node As Long, ByVal Procedure As Long) As Long
  If (Unit.Nodes(Node).FirstChild <> 0) Then
    NextInSource = Unit.Nodes(Node).FirstChild
    Exit Function
  End If
  Do While (Node <> Procedure)
    If (Unit.Nodes(Node).NextSibling <> 0) Then
      NextInSource = Unit.Nodes(Node).NextSibling
      Exit Function
    End If
    Node = Unit.Nodes(Node).Parent
  Loop
End Function

'Returns the field of a class's objects after Node (0: the first one; 0 after the last): the class's variables
'(the module's Dims) in their order, then the Static variables of its procedures in the order of the source, as
'VB6 keeps one of each per object and ends them in that order (measured 2026-12-13).
Public Function NextClassField(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Item As Long
  Dim Procedure As Long

  If (Node = 0) Then
    Item = Unit.Nodes(Unit.Root).FirstChild
  ElseIf (Unit.Nodes(Node).Parent = Unit.Root) Then
    Item = Unit.Nodes(Node).NextSibling
  Else
    'A Static variable: the next one in its procedure, or in the procedures after it.
    Procedure = Node
    Do While (Unit.Nodes(Procedure).Parent <> Unit.Root)
      Procedure = Unit.Nodes(Procedure).Parent
    Loop
    NextClassField = NextStaticVariable(Unit, Procedure, Node)
    Exit Function
  End If
  Do While (Item <> 0)
    If (Unit.Nodes(Item).Kind = NODE_DIM) Then
      NextClassField = Item
      Exit Function
    End If
    Item = Unit.Nodes(Item).NextSibling
  Loop
  NextClassField = NextStaticVariable(Unit, Unit.Nodes(Unit.Root).FirstChild, 0)
End Function

'Returns the Static variable after Node (0: from the start) in Procedure, else the first one of the procedures
'after it among the module's nodes; 0 when there is none.
Private Function NextStaticVariable(Unit As SourceUnit, ByVal Procedure As Long, ByVal Node As Long) As Long
  Dim Statement As Long

  Do While (Procedure <> 0)
    If ((Unit.Nodes(Procedure).Kind = NODE_SUB) Or (Unit.Nodes(Procedure).Kind = NODE_FUNCTION)) Then
      If (Node = 0) Then
        Statement = Unit.Nodes(Procedure).FirstChild
      Else
        Statement = NextInSource(Unit, Node, Procedure)
      End If
      Do While (Statement <> 0)
        If (Unit.Nodes(Statement).Kind = NODE_DIM) Then
          If (Unit.Nodes(Statement).Link = VARIABLE_STATIC) Then
            NextStaticVariable = Statement
            Exit Function
          End If
        End If
        Statement = NextInSource(Unit, Statement, Procedure)
      Loop
    End If
    Node = 0
    Procedure = Unit.Nodes(Procedure).NextSibling
  Loop
End Function

'Adds a name token whose text is not in the source (a name copied from another module): its text goes after
'the source. Line and Column say where it is in its own file. Returns the token.
Public Function AddNameToken(Unit As SourceUnit, ByVal Text As String, ByVal Line As Long, ByVal Column As Long) As Long
  Dim Start As Long
  Dim Points() As Long
  Dim Count As Long
  Dim Index As Long

  Start = (Unit.TextLength + Unit.AddedText)
  Count = TextToCodePoints(Text, Points)
  If (Count > 0) Then
    'Room for the added names grows by doubling: ReDim Preserve copies the whole source each time (a program's
    'module gets hundreds of the library's names; with 10 MB of source that was seconds).
    If ((Start + Count) > Unit.TextRoom) Then
      Unit.TextRoom = ((Start + Count) + (Unit.AddedText + Count) + 1024)
      ReDim Preserve Unit.Text(0 To (Unit.TextRoom - 1)) As Long
    End If
    For Index = 0 To (Count - 1)
      Unit.Text(Start + Index) = Points(Index)
    Next Index
    Unit.AddedText = (Unit.AddedText + Count)
  End If
  AddToken Unit, TOKEN_NAME, Start, Count, Line, Column
  AddNameToken = Unit.TokenCount
End Function

'AddNameToken for the text of a token of another unit (Source), copied as code points, with its line and
'column there; its folded text too when Source has it already (TokenFolded). Returns the new token. A
'program that uses the Windows API copies hundreds of thousands of names this way.
Public Function CopyNameToken(Target As SourceUnit, Source As SourceUnit, ByVal Token As Long) As Long
  Dim Start As Long
  Dim Count As Long
  Dim From As Long
  Dim Index As Long

  Start = (Target.TextLength + Target.AddedText)
  Count = Source.Tokens(Token).Length
  From = Source.Tokens(Token).Start
  If (Count > 0) Then
    If ((Start + Count) > Target.TextRoom) Then
      Target.TextRoom = ((Start + Count) + (Target.AddedText + Count) + 1024)
      ReDim Preserve Target.Text(0 To (Target.TextRoom - 1)) As Long
    End If
    For Index = 0 To (Count - 1)
      Target.Text(Start + Index) = Source.Text(From + Index)
    Next Index
    Target.AddedText = (Target.AddedText + Count)
  End If
  AddToken Target, TOKEN_NAME, Start, Count, Source.Tokens(Token).Line, Source.Tokens(Token).Column
  CopyNameToken = Target.TokenCount
  If ((Token <= Source.FoldedRoom) And (Target.TokenCount <= Target.FoldedRoom)) Then
    Target.FoldedNames(Target.TokenCount) = Source.FoldedNames(Token)
  End If
End Function

'Tells whether a node is a parameter (ByVal or ByRef) of its procedure.
Public Function IsParameter(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind = NODE_DIM) Then
    IsParameter = ((Unit.Nodes(Node).Link = PARAMETER_BYVAL) Or (Unit.Nodes(Node).Link = PARAMETER_BYREF))
  End If
End Function

'Returns the type of what a checked name or assignment target refers to: its member's, else its Dim's or
'constant's, else (a Function called without parentheses) the Function value's.
Public Function ReferenceType(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Found As Long

  If (Unit.Nodes(Node).Member <> 0) Then
    ReferenceType = Unit.Nodes(Unit.Nodes(Node).Member).Flags
    Exit Function
  End If
  Found = Unit.Nodes(Node).Link
  If (Found = 0) Then Exit Function
  If ((Unit.Nodes(Found).Kind = NODE_SUB) Or (Unit.Nodes(Found).Kind = NODE_FUNCTION)) Then Found = Unit.Nodes(Found).Link
  If (Found <> 0) Then ReferenceType = Unit.Nodes(Found).Flags
End Function

'Returns the value (its Dim) of the Function that a checked call (a NODE_CALL, or a NODE_NAME linked to the
'Function) makes, when that Function returns an array (As <type>()); else 0.
Public Function ArrayCallValue(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Found As Long

  If ((Unit.Nodes(Node).Kind <> NODE_CALL) And (Unit.Nodes(Node).Kind <> NODE_NAME)) Then Exit Function
  If (Unit.Nodes(Node).Member <> 0) Then Exit Function
  Found = Unit.Nodes(Node).Link
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Kind <> NODE_FUNCTION) Then Exit Function
  Found = Unit.Nodes(Found).Link
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Found).Bounds <> 0) Then ArrayCallValue = Found
End Function

'Returns the Dim of the array of an element (NODE_INDEX): its Member for an array in a record or in what a
'Function gives (F()(2)), else its Link; of a call of a Function that returns an array, the Function's value.
Public Function ArrayOf(Unit As SourceUnit, ByVal Node As Long) As Long
  If (ArrayCallValue(Unit, Node) <> 0) Then
    ArrayOf = ArrayCallValue(Unit, Node)
  ElseIf (Unit.Nodes(Node).Member <> 0) Then
    ArrayOf = Unit.Nodes(Node).Member
  Else
    ArrayOf = Unit.Nodes(Node).Link
  End If
End Function

'Returns the NODE_TYPE of what a checked name or assignment target refers to, when that is a record; else 0.
Public Function ReferenceRecord(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Found As Long

  If (Unit.Nodes(Node).Member <> 0) Then
    ReferenceRecord = Unit.Nodes(Unit.Nodes(Node).Member).Record
    Exit Function
  End If
  Found = Unit.Nodes(Node).Link
  If (Found = 0) Then Exit Function
  If ((Unit.Nodes(Found).Kind = NODE_SUB) Or (Unit.Nodes(Found).Kind = NODE_FUNCTION)) Then Found = Unit.Nodes(Found).Link
  If (Found <> 0) Then ReferenceRecord = Unit.Nodes(Found).Record
End Function

'Returns a token's text.
Public Function TokenText(Unit As SourceUnit, ByVal Token As Long) As String
  TokenText = CodePointsToText(Unit.Text, Unit.Tokens(Token).Start, Unit.Tokens(Token).Length)
End Function

'Returns a procedure of UBE's library that the compiler calls itself (the String routines of the module
'Strings): the unit's own when it is that module of the library, else its copy under the unit's NODE_FOREIGN
'for that module (Public or Private), or 0 when the library has none. Names are lower case. A program's
'module of the same name does not count.
Public Function FindLibraryProcedure(Unit As SourceUnit, ByVal ModuleName As String, ByVal Name As String) As Long
  Dim Group As Long
  Dim Node As Long

  If ((Unit.Index >= Unit.FirstLibrary) And (Unit.FirstLibrary > 0) And (FoldName(Unit.ModuleName) = ModuleName)) Then
    Node = Unit.Nodes(Unit.Root).FirstChild
    Do While (Node <> 0)
      If ((Unit.Nodes(Node).Kind = NODE_SUB) Or (Unit.Nodes(Node).Kind = NODE_FUNCTION)) Then
        If TokenNameIs(Unit, Unit.Nodes(Node).Extra, Name) Then
          FindLibraryProcedure = Node
          Exit Function
        End If
      End If
      Node = Unit.Nodes(Node).NextSibling
    Loop
    Exit Function
  End If
  Group = FirstAddedNode(Unit)
  Do While (Group <> 0)
    If (Unit.Nodes(Group).Kind = NODE_FOREIGN) Then
      If ((Unit.Nodes(Group).Flags >= Unit.FirstLibrary) And (Unit.FirstLibrary > 0)) Then
        If TokenNameIs(Unit, Unit.Nodes(Group).Extra, ModuleName) Then
          Node = Unit.Nodes(Group).FirstChild
          Do While (Node <> 0)
            If ((Unit.Nodes(Node).Kind = NODE_SUB) Or (Unit.Nodes(Node).Kind = NODE_FUNCTION)) Then
              If TokenNameIs(Unit, Unit.Nodes(Node).Extra, Name) Then
                FindLibraryProcedure = Node
                Exit Function
              End If
            End If
            Node = Unit.Nodes(Node).NextSibling
          Loop
        End If
      End If
    End If
    Group = Unit.Nodes(Group).NextSibling
  Loop
End Function

'Returns the characters of a string token (without its quotes, "" made one quote) as UTF-16 code units in
'Units (from 0), the way VB6 keeps them: a code point above FFFF becomes two. Returns how many there are.
Public Function StringUnits(Unit As SourceUnit, ByVal Token As Long, Units() As Long) As Long
  Dim Position As Long
  Dim Last As Long
  Dim Code As Long
  Dim Count As Long

  ReDim Units(0 To (Unit.Tokens(Token).Length * 2&)) As Long
  Position = (Unit.Tokens(Token).Start + 1)
  Last = (Unit.Tokens(Token).Start + Unit.Tokens(Token).Length - 2)
  Do While (Position <= Last)
    Code = Unit.Text(Position)
    If (Code = 34&) Then Position = (Position + 1)
    If (Code > &HFFFF&) Then
      Units(Count) = (&HD800& + ((Code - &H10000) \ &H400&))
      Units(Count + 1) = (&HDC00& + ((Code - &H10000) Mod &H400&))
      Count = (Count + 2)
    Else
      Units(Count) = Code
      Count = (Count + 1)
    End If
    Position = (Position + 1)
  Loop
  StringUnits = Count
End Function

'Tells whether a record (TypeNode: its NODE_TYPE) holds Strings: as members, arrays of them, or in records it
'holds. Such a record is copied with copies of its Strings and frees them as it ends (modEmit).
Public Function RecordHasStrings(Unit As SourceUnit, ByVal TypeNode As Long) As Boolean
  RecordHasStrings = HoldsBelow(Unit, TypeNode, 0, HOLDS_STRINGS)
End Function

'Tells whether a record holds dynamic arrays: as members, or in records it holds. For a Declare they go as
'64-bit SAFEARRAYs, locked during the call (modEmit: EmitCall).
Public Function RecordHasArrays(Unit As SourceUnit, ByVal TypeNode As Long) As Boolean
  RecordHasArrays = HoldsBelow(Unit, TypeNode, 0, HOLDS_ARRAYS)
End Function

'Tells whether a record holds objects (references to objects of the program's classes): as members, arrays
'of them (also dynamic), or in records it holds.
Public Function RecordHasObjects(Unit As SourceUnit, ByVal TypeNode As Long) As Boolean
  RecordHasObjects = HoldsBelow(Unit, TypeNode, 0, HOLDS_OBJECTS)
End Function

'Tells whether a record needs routines to give back and copy what it holds (RecordRoutine in modEmit):
'Strings, dynamic arrays or objects, in it or in records in it.
Public Function RecordNeedsRoutines(Unit As SourceUnit, ByVal TypeNode As Long) As Boolean
  RecordNeedsRoutines = HoldsBelow(Unit, TypeNode, 0, ((HOLDS_STRINGS Or HOLDS_ARRAYS) Or HOLDS_OBJECTS))
End Function

'Tells whether a record holds any of Kinds (HOLDS_STRINGS: Strings; HOLDS_ARRAYS: dynamic arrays;
'HOLDS_OBJECTS: objects), Depth records down (a Type that holds itself, refused by the checks, ends the search
'at 1000).
Private Function HoldsBelow(Unit As SourceUnit, ByVal TypeNode As Long, ByVal Depth As Long, ByVal Kinds As Long) As Boolean
  Dim Member As Long

  If ((TypeNode = 0) Or (Depth > 1000)) Then Exit Function
  Member = Unit.Nodes(TypeNode).FirstChild
  Do While (Member <> 0)
    If (Unit.Nodes(Member).Kind = NODE_DIM) Then
      If ((Unit.Nodes(Member).Flags = TYPE_STRING) And ((Kinds And HOLDS_STRINGS) <> 0)) Then
        HoldsBelow = True
        Exit Function
      ElseIf ((Unit.Nodes(Member).Flags = TYPE_OBJECT) And ((Kinds And HOLDS_OBJECTS) <> 0)) Then
        HoldsBelow = True
        Exit Function
      ElseIf ((Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) And ((Kinds And HOLDS_ARRAYS) <> 0)) Then
        HoldsBelow = True
        Exit Function
      ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
        If HoldsBelow(Unit, Unit.Nodes(Member).Record, (Depth + 1), Kinds) Then
          HoldsBelow = True
          Exit Function
        End If
      End If
    End If
    Member = Unit.Nodes(Member).NextSibling
  Loop
End Function

'Tells whether a checked expression node makes a new String of its own when the program runs (& and the
'string functions that give a String, a call of a Function that returns a String, a String read as a copy:
'READ_COPIED): a temporary, freed where its value is used.
Public Function IsNewString(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Found As Long

  Select Case VariantReadType(Unit, Node)
    Case 0
    Case TYPE_STRING, READ_VARIANT_TEXT
      'A Variant read as a String: a new String (the library's VariantToString).
      IsNewString = True
      Exit Function
    Case Else
      Exit Function
  End Select
  Select Case Unit.Nodes(Node).Kind
    Case NODE_CONCAT
      IsNewString = True
    Case NODE_STRING_FUNCTION
      IsNewString = Not StringFunctionGivesNumber(Unit.Nodes(Node).Extra)
    Case NODE_CALL, NODE_NAME
      Found = Unit.Nodes(Node).Link
      If (Found <> 0) Then
        If (Unit.Nodes(Found).Kind = NODE_FUNCTION) Then
          'A Function's array of Strings is no String (ArrayCallValue).
          If ((Unit.Nodes(Found).Link <> 0) And (Unit.Nodes(Node).Member = 0)) Then
            If (Unit.Nodes(Unit.Nodes(Found).Link).Bounds = 0) Then IsNewString = (Unit.Nodes(Unit.Nodes(Found).Link).Flags = TYPE_STRING)
          End If
        ElseIf (Unit.Nodes(Found).Kind = NODE_DIM) Then
          IsNewString = (Unit.Nodes(Node).Size = READ_COPIED)
        End If
      End If
    Case NODE_INDEX, NODE_MEMBER
      IsNewString = (Unit.Nodes(Node).Size = READ_COPIED)
  End Select
End Function

'Returns what a checked expression node that is a Variant is read as (its Length: a TYPE_ or a READ_VARIANT_),
'or 0 for any other node.
Public Function VariantReadType(Unit As SourceUnit, ByVal Node As Long) As Long
  Select Case Unit.Nodes(Node).Kind
    Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_MEMBER, NODE_VARIANT_OPERATION
      VariantReadType = Unit.Nodes(Node).Length
  End Select
End Function

'Returns the library routine (in the module Variants, lower case) that reads a Variant's value as Reading (a
'VariantReadType above 0).
Public Function VariantReadRoutine(ByVal Reading As Long) As String
  Select Case Reading
    Case TYPE_STRING
      VariantReadRoutine = "varianttostring"
    Case READ_VARIANT_TEXT
      VariantReadRoutine = "varianttotext"
    Case READ_VARIANT_CONDITION
      VariantReadRoutine = "variantistrue"
    Case READ_VARIANT_OBJECT
      VariantReadRoutine = "varianttoobject"
    Case READ_VARIANT_TYPEOF
      VariantReadRoutine = "varianttypeofobject"
    Case TYPE_BOOLEAN
      VariantReadRoutine = "varianttoboolean"
    Case TYPE_BYTE
      VariantReadRoutine = "varianttobyte"
    Case TYPE_SINGLE
      VariantReadRoutine = "varianttosingle"
    Case TYPE_DOUBLE
      VariantReadRoutine = "varianttodouble"
    Case TYPE_CURRENCY
      VariantReadRoutine = "varianttocurrency"
    Case TYPE_DATE
      VariantReadRoutine = "varianttodate"
    Case TYPE_LONG128
      VariantReadRoutine = "varianttolong128"
    Case Else
      VariantReadRoutine = "varianttowhole"
  End Select
End Function

'Returns the library module that holds a string function's routine (Which: a STRING_FUNCTION_ value), as it is
'written: Strings, or Variants for Join of a Variant array.
Public Function StringFunctionModule(ByVal Which As Long) As String
  If ((Which = STRING_FUNCTION_JOIN_VARIANT) Or (Which = STRING_FUNCTION_JOIN_VARIANT_SPACED)) Then
    StringFunctionModule = "Variants"
  Else
    StringFunctionModule = "Strings"
  End If
End Function

'Returns the library routine (in the module StringFunctionModule names) that does a string function's work
'(Which: a STRING_FUNCTION_ value), as it is written.
Public Function StringFunctionRoutine(ByVal Which As Long) As String
  Select Case Which
    Case STRING_FUNCTION_JOIN_VARIANT
      StringFunctionRoutine = "VariantJoinArray"
    Case STRING_FUNCTION_JOIN_VARIANT_SPACED
      StringFunctionRoutine = "VariantJoinSpaced"
    Case STRING_FUNCTION_MID
      StringFunctionRoutine = "StringMid"
    Case STRING_FUNCTION_LEFT
      StringFunctionRoutine = "StringLeft"
    Case STRING_FUNCTION_RIGHT
      StringFunctionRoutine = "StringRight"
    Case STRING_FUNCTION_ASCW
      StringFunctionRoutine = "StringAscW"
    Case STRING_FUNCTION_CHRW
      StringFunctionRoutine = "StringChrW"
    Case STRING_FUNCTION_STRING_CODE
      StringFunctionRoutine = "StringRepeatCode"
    Case STRING_FUNCTION_STRCOMP
      StringFunctionRoutine = "StringCompare"
    Case STRING_FUNCTION_CSTR
      StringFunctionRoutine = "StringFromWhole"
    Case STRING_FUNCTION_INSTR, STRING_FUNCTION_INSTR_START
      StringFunctionRoutine = "StringFind"
    Case STRING_FUNCTION_CLNG
      StringFunctionRoutine = "StringToLong"
    Case STRING_FUNCTION_CLNG_NUMBER
      StringFunctionRoutine = ""
    Case STRING_FUNCTION_JOIN
      StringFunctionRoutine = "StringJoinArray"
    Case STRING_FUNCTION_JOIN_SPACED
      StringFunctionRoutine = "StringJoinSpaced"
    Case STRING_FUNCTION_ERR_TEXT, STRING_FUNCTION_LAST_ERROR_TEXT
      StringFunctionRoutine = "StringErrorText"
    Case STRING_FUNCTION_ERR_SOURCE, STRING_FUNCTION_ERR_HELP_FILE
      StringFunctionRoutine = "StringCopy"
    Case STRING_FUNCTION_HEX
      StringFunctionRoutine = "StringHex"
    Case STRING_FUNCTION_OCT
      StringFunctionRoutine = "StringOct"
    Case STRING_FUNCTION_CSTR_STRING
      StringFunctionRoutine = "StringCopy"
    Case STRING_FUNCTION_CSTR_BOOLEAN
      StringFunctionRoutine = "StringFromBoolean"
    Case STRING_FUNCTION_UCASE
      StringFunctionRoutine = "StringUpperCase"
    Case STRING_FUNCTION_LCASE
      StringFunctionRoutine = "StringLowerCase"
    Case STRING_FUNCTION_TRIM
      StringFunctionRoutine = "StringTrimSpaces"
    Case STRING_FUNCTION_LTRIM
      StringFunctionRoutine = "StringTrimSpacesStart"
    Case STRING_FUNCTION_RTRIM
      StringFunctionRoutine = "StringTrimSpacesEnd"
    Case STRING_FUNCTION_SPACE
      StringFunctionRoutine = "StringSpaces"
    Case STRING_FUNCTION_STRREVERSE
      StringFunctionRoutine = "StringReverse"
    Case STRING_FUNCTION_INSTRREV
      StringFunctionRoutine = "StringFindLast"
    Case STRING_FUNCTION_REPLACE
      StringFunctionRoutine = "StringReplace"
    Case STRING_FUNCTION_CHR
      StringFunctionRoutine = "StringChr"
    Case STRING_FUNCTION_CHRA
      StringFunctionRoutine = "StringChrA"
    Case STRING_FUNCTION_ASCA
      StringFunctionRoutine = "StringAscA"
    Case STRING_FUNCTION_STRCOMP_COMPARE
      StringFunctionRoutine = "StringTextCompare"
    Case STRING_FUNCTION_INSTR_COMPARE
      StringFunctionRoutine = "StringTextFind"
    Case STRING_FUNCTION_INSTRREV_COMPARE
      StringFunctionRoutine = "StringTextFindLast"
    Case STRING_FUNCTION_REPLACE_COMPARE
      StringFunctionRoutine = "StringTextReplace"
    Case Else
      StringFunctionRoutine = "StringRepeat"
  End Select
End Function

'Tells whether a string function (Which: a STRING_FUNCTION_ value) gives a number: AscW (and Asc), AscA, StrComp, InStr, InStrRev and
'CLng.
Public Function StringFunctionGivesNumber(ByVal Which As Long) As Boolean
  Select Case Which
    Case STRING_FUNCTION_ASCW, STRING_FUNCTION_ASCA, STRING_FUNCTION_STRCOMP, STRING_FUNCTION_INSTR, STRING_FUNCTION_INSTR_START, STRING_FUNCTION_INSTRREV, STRING_FUNCTION_CLNG, _
      STRING_FUNCTION_CLNG_NUMBER, STRING_FUNCTION_STRCOMP_COMPARE, STRING_FUNCTION_INSTR_COMPARE, STRING_FUNCTION_INSTRREV_COMPARE
      StringFunctionGivesNumber = True
  End Select
End Function

'Tells whether a string function (Which: a STRING_FUNCTION_ value) is StrComp, which gives an Integer (VB6, measured
'2026-12-22: VarType(StrComp(A, B)) is 2; until 0.0.296 a Long here).
Public Function IsStrCompFunction(ByVal Which As Long) As Boolean
  IsStrCompFunction = ((Which = STRING_FUNCTION_STRCOMP) Or (Which = STRING_FUNCTION_STRCOMP_COMPARE))
End Function

'Tells whether a token is the given word, ignoring the case of A-Z. Word is lower case ASCII. A name in brackets is
'never a keyword ([If], [True]), so it is never the word here; TokenNameIs compares names, brackets or not.
Public Function TokenIs(Unit As SourceUnit, ByVal Token As Long, ByVal Word As String) As Boolean
  If Unit.Tokens(Token).Bracketed Then Exit Function
  TokenIs = TokenNameIs(Unit, Token, Word)
End Function

'Tells whether a token is the name Word, written with or without brackets ([Len] is Len), ignoring the case of
'A-Z. Word is lower case.
Public Function TokenNameIs(Unit As SourceUnit, ByVal Token As Long, ByVal Word As String) As Boolean
  Dim Index As Long
  Dim Code As Long

  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  If (Unit.Tokens(Token).Length <> Len(Word)) Then Exit Function
  For Index = 0 To (Len(Word) - 1)
    Code = Unit.Text(Unit.Tokens(Token).Start + Index)
    If ((Code >= 65) And (Code <= 90)) Then Code = (Code + 32)
    If (Code <> AscW(Mid$(Word, (Index + 1), 1))) Then Exit Function
  Next Index
  TokenNameIs = True
End Function

'Returns where a token ends in the text: right after its last character, or after the ] of a name in brackets.
Public Function TokenSourceEnd(Unit As SourceUnit, ByVal Token As Long) As Long
  TokenSourceEnd = (Unit.Tokens(Token).Start + Unit.Tokens(Token).Length)
  If Unit.Tokens(Token).Bracketed Then TokenSourceEnd = (TokenSourceEnd + 1)
End Function

'Returns where a token starts in the text: at its first character, or at the [ of a name in brackets.
Public Function TokenSourceStart(Unit As SourceUnit, ByVal Token As Long) As Long
  TokenSourceStart = Unit.Tokens(Token).Start
  If Unit.Tokens(Token).Bracketed Then TokenSourceStart = (TokenSourceStart - 1)
End Function

'Returns a token's text with A-Z made lower case, for comparing names.
Public Function TokenFolded(Unit As SourceUnit, ByVal Token As Long) As String
  If ((Token > 0) And (Token <= Unit.FoldedRoom)) Then
    'Folding costs a pass over the characters; a name is looked up many times (StartFoldedNames).
    If (Len(Unit.FoldedNames(Token)) = 0) Then Unit.FoldedNames(Token) = FoldName(TokenText(Unit, Token))
    TokenFolded = Unit.FoldedNames(Token)
  Else
    TokenFolded = FoldName(TokenText(Unit, Token))
  End If
End Function

'Tells whether a token is a keyword (a word that cannot be a name). A name in brackets never is ([If]).
Public Function TokenIsKeyword(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If Unit.Tokens(Token).Bracketed Then Exit Function
  If (Unit.Tokens(Token).Kind = TOKEN_NAME) Then TokenIsKeyword = IsKeyword(TokenFolded(Unit, Token))
End Function

'Returns the type that the type character on a name token gives (A%, F$, Const F! = 0.5): TYPE_INTEGER (%),
'TYPE_LONG (&), TYPE_LONGLONG (&&), TYPE_SINGLE (!), TYPE_DOUBLE (#), TYPE_STRING ($), TYPE_CURRENCY (@); TYPE_NONE when it has none.
Public Function TypeCharacterType(Unit As SourceUnit, ByVal Token As Long) As Long
  If ((Token < 1) Or (Token > Unit.TokenCount)) Then Exit Function
  TypeCharacterType = Abs(Unit.Tokens(Token).TypeCharacter)
End Function

'Marks the type character on a name token as fitting what the name stands for; the checks refuse every one
'left unmarked (CheckTypeCharacters).
Public Sub ConfirmTypeCharacter(Unit As SourceUnit, ByVal Token As Long)
  Unit.Tokens(Token).TypeCharacter = -Abs(Unit.Tokens(Token).TypeCharacter)
End Sub

'Returns a name token as written, with its type character (A%, F$).
Public Function TokenTextWithCharacter(Unit As SourceUnit, ByVal Token As Long) As String
  TokenTextWithCharacter = TokenText(Unit, Token) & TypeCharacterText(TypeCharacterType(Unit, Token))
End Function

'Returns the type character of a type (TYPE_INTEGER: %), or "" for a type without one.
Public Function TypeCharacterText(ByVal TypeCode As Long) As String
  Select Case TypeCode
    Case TYPE_INTEGER
      TypeCharacterText = "%"
    Case TYPE_LONG
      TypeCharacterText = "&"
    Case TYPE_LONGLONG
      TypeCharacterText = "&&"
    Case TYPE_SINGLE
      TypeCharacterText = "!"
    Case TYPE_DOUBLE
      TypeCharacterText = "#"
    Case TYPE_STRING
      TypeCharacterText = "$"
    Case TYPE_CURRENCY
      TypeCharacterText = "@"
  End Select
End Function

'Tells whether a token is the given one-character symbol.
Public Function SymbolIs(Unit As SourceUnit, ByVal Token As Long, ByVal Symbol As String) As Boolean
  If (Unit.Tokens(Token).Kind <> TOKEN_SYMBOL) Then Exit Function
  SymbolIs = (Unit.Text(Unit.Tokens(Token).Start) = AscW(Symbol))
End Function

'Records the unit's first error; later ones are ignored. Line 0 means the error names no place.
Public Sub SetError(Unit As SourceUnit, ByVal Text As String, ByVal Line As Long, ByVal Column As Long)
  If (Len(Unit.ErrorText) > 0) Then Exit Sub
  Unit.ErrorText = Text
  Unit.ErrorLine = Line
  Unit.ErrorColumn = Column
End Sub

'Records an error at a token.
Public Sub SetErrorAt(Unit As SourceUnit, ByVal Token As Long, ByVal Text As String)
  SetError Unit, Text, Unit.Tokens(Token).Line, Unit.Tokens(Token).Column
End Sub

'Tells whether the unit has an error.
Public Function HasError(Unit As SourceUnit) As Boolean
  HasError = (Len(Unit.ErrorText) > 0)
End Function

'Returns the message for a run-time error that a handler of the compiler caught (Number and Description: Err's) while
'it tried to do What ("work out the value of K"): without memory (VB6's run time: error 7, or 14 for a String; UBE's
'library: 7) that the compiler ran out of memory, else a fault in UBE. The handler records it (SetErrorAt), so it
'reaches the report whatever the compiler: in the self-built one an error goes up one level only (0.0.295). It is the
'one place every "the compiler ran out of memory" message is made (modBuild's too), so it tells the host
'(HostNoteOutOfMemory), which on Linux may start the compile once more when more memory has become free (0.0.297).
Public Function CaughtErrorText(ByVal Number As Long, ByVal Description As String, ByVal What As String) As String
  If ((Number = 7) Or (Number = 14)) Then
    HostNoteOutOfMemory
    CaughtErrorText = "There is not memory enough to " & What & ": the compiler ran out of memory."
  Else
    CaughtErrorText = "Internal error " & CStr(Number) & " in UBE while trying to " & What & ": " & Description
  End If
End Function

'Returns the unit's error as a message: "<file>(<line>,<column>): error: <text>".
Public Function ErrorMessage(Unit As SourceUnit) As String
  If (Unit.ErrorLine > 0) Then
    ErrorMessage = Unit.Path & "(" & CStr(Unit.ErrorLine) & "," & CStr(Unit.ErrorColumn) & "): error: " & Unit.ErrorText
  Else
    ErrorMessage = Unit.Path & ": error: " & Unit.ErrorText
  End If
End Function
