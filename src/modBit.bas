Attribute VB_Name = "modBit"
Option Explicit

Private Const MAX_DATASIZE = SIZE_MEGA * 10

Public Enum Bit_Manipulation_Method
  bmFlip = &H1
  bmRemove = &H2
End Enum

Public Function ManipulateBitInFile(FileName As String, BytePosition As Currency, BitIndex As Integer, BitOperation As Bit_Manipulation_Method) As Boolean
  If (BitIndex < 1 Or BitIndex > 8) Then Exit Function
  Dim bFile As BinaryFileReader, bData() As Byte
  Set bFile = New BinaryFileReader
  ReDim bData(1 To 1) As Byte
  If OpenFileInFileReader(bFile, FileName, False) = False Then GoTo ExitManipulate
  If IsBytePositionInFile(bFile, BytePosition) = False Then GoTo ExitManipulate
  If SeekInFileReader(bFile, (BytePosition - 1)) = False Then GoTo ExitManipulate
  If ReadFromFileReader(bFile, bData()) = False Then GoTo ExitManipulate
  ManipulateSingleBitArray bData(), BitIndex, BitOperation
  If SeekInFileReader(bFile, (BytePosition - 1)) = False Then GoTo ExitManipulate
  If WriteToFileReader(bFile, bData()) = False Then GoTo ExitManipulate
  ManipulateBitInFile = True
ExitManipulate:
  CloseFileReader bFile
End Function

Public Function ManipulateBitToNewFile(SourceFileName As String, TargetFileName As String, BytePosition As Currency, BitIndex As Integer, BitOperation As Bit_Manipulation_Method) As Boolean
  If (BitIndex < 1 Or BitIndex > 8) Then Exit Function
  Dim bFileRead As BinaryFileReader, bFileWrite As BinaryFileReader, bData() As Byte, TotalSize As Currency
  Set bFileRead = New BinaryFileReader
  Set bFileWrite = New BinaryFileReader
  If OpenFileInFileReader(bFileRead, SourceFileName, True) = False Then GoTo ExitManipulate
  If IsBytePositionInFile(bFileRead, BytePosition, TotalSize) = False Then GoTo ExitManipulate
  If OpenFileInFileReader(bFileWrite, TargetFileName, False, True) = False Then GoTo ExitManipulate
  If CopyBytesFromFileToFile(bFileRead, bFileWrite, (BytePosition - 1)) = False Then GoTo ExitManipulate
  ReDim bData(1 To 1) As Byte
  If ReadFromFileReader(bFileRead, bData()) = False Then GoTo ExitManipulate
  ManipulateSingleBitArray bData(), BitIndex, BitOperation
  If WriteToFileReader(bFileWrite, bData()) = False Then GoTo ExitManipulate
  If CopyBytesFromFileToFile(bFileRead, bFileWrite, (TotalSize - BytePosition)) = False Then GoTo ExitManipulate
  ManipulateBitToNewFile = True
ExitManipulate:
  CloseFileReader bFileRead
  CloseFileReader bFileWrite
End Function

Private Sub ManipulateSingleBitArray(BitArray() As Byte, BitIndex As Integer, BitOperation As Bit_Manipulation_Method)
  If BitOperation = bmFlip Then
    BitArray(1) = FlipBit(BitArray(1), BitIndex)
  ElseIf BitOperation = bmRemove Then
    BitArray(1) = RemoveBit(BitArray(1), BitIndex)
  End If
End Sub

Private Function FlipBit(InByte As Byte, BitIndex As Integer) As Byte
  If (BitIndex < 1 Or BitIndex > 8) Then Exit Function
  Dim bitmask As Byte
  bitmask = 2 ^ (BitIndex - 1)
  FlipBit = InByte Xor bitmask
End Function

Private Function RemoveBit(InByte As Byte, BitIndex As Integer) As Byte
  If BitIndex < 1 Or BitIndex > 8 Then Exit Function
  Dim lowMask As Byte, lowPart As Byte, highPart As Byte
  lowMask = (2 ^ (BitIndex - 1)) - 1
  lowPart = InByte And lowMask
  highPart = (InByte And Not (lowMask Or (2 ^ (BitIndex - 1)))) \ 2
  RemoveBit = lowPart Or highPart
End Function

Private Function OpenFileInFileReader(FileReader As BinaryFileReader, FilePath As String, ReadOnly As Boolean, Optional ForceDeleteExistingFile As Boolean = False) As Boolean
  On Error GoTo OpenError
  If ReadOnly = True Then
    FileReader.OpenForRead FilePath
  Else
    FileReader.OpenFile FilePath, ForceDeleteExistingFile
  End If
  OpenFileInFileReader = True
ExitOpen:
  On Error GoTo 0
  Exit Function
OpenError:
  Select Case ShowErrorMessage("Opening file for " & IIf(ReadOnly, "read", "write"), Err.Description, Err.Number, FilePath)
    Case MessageBoxButtons.mbbRetry
      Resume
    Case Else
      Resume ExitOpen
  End Select
End Function

'Checks the byte position against the real size of the open file.
'The size shown in the window can be outdated if the file changed in the meantime.
Private Function IsBytePositionInFile(FileReader As BinaryFileReader, BytePosition As Currency, Optional FileSize As Currency) As Boolean
  On Error GoTo SizeError
  FileSize = FileReader.FileLen
  On Error GoTo 0
  If (BytePosition >= 1 And BytePosition <= FileSize) Then
    IsBytePositionInFile = True
  Else
    Call ShowErrorMessage("Finding the byte", "Byte position " & CStr(BytePosition) & " is outside the file. The file is " & CStr(FileSize) & " bytes long.", 0, FileReader.FileName, mbbOK)
  End If
  Exit Function
SizeError:
  Call ShowErrorMessage("Reading the file size", Err.Description, Err.Number, , mbbOK)
End Function

Private Function SeekInFileReader(FileReader As BinaryFileReader, Position As Currency) As Boolean
  On Error GoTo SeekError
  FileReader.SeekAbsolute Position
  SeekInFileReader = True
ExitSeek:
  On Error GoTo 0
  Exit Function
SeekError:
  Select Case ShowErrorMessage("Seeking in file", Err.Description, Err.Number)
    Case MessageBoxButtons.mbbRetry
      Resume
    Case Else
      Resume ExitSeek
  End Select
End Function

Private Sub CloseFileReader(FileReader As BinaryFileReader)
  If Not FileReader Is Nothing Then If FileReader.IsOpen() = True Then FileReader.CloseFile
End Sub

Private Function CopyBytesFromFileToFile(SourceFileReader As BinaryFileReader, TargetFileReader As BinaryFileReader, BytesToCopy As Currency) As Boolean
  Dim fData() As Byte, bSize As Currency, dSize As Currency
  bSize = BytesToCopy
  dSize = IIf(bSize >= MAX_DATASIZE, MAX_DATASIZE, bSize)
  If dSize <= 0 Then GoTo ExitCopySuccess
  ReDim fData(1 To dSize) As Byte
  Do While bSize > 0
    If bSize < dSize Then
      dSize = bSize
      ReDim fData(1 To dSize) As Byte
    End If
    If ReadFromFileReader(SourceFileReader, fData()) = False Then GoTo ExitCopy
    If WriteToFileReader(TargetFileReader, fData()) = False Then GoTo ExitCopy
    bSize = (bSize - dSize)
  Loop
ExitCopySuccess:
  CopyBytesFromFileToFile = True
ExitCopy:
End Function

Private Function ReadFromFileReader(SourceFileReader As BinaryFileReader, DataArray() As Byte) As Boolean
  Dim bytesRead As Long, fName As String
  On Error GoTo ReadError
  fName = SourceFileReader.FileName
  bytesRead = SourceFileReader.ReadBytes(DataArray())
  If bytesRead <> ((UBound(DataArray) - LBound(DataArray)) + 1) Then
    'The file ended before all the data was read. Never write a half-filled buffer.
    On Error GoTo 0
    Call ShowErrorMessage("Reading from file", "The file ended unexpectedly. It may have been changed by another program.", 0, fName, mbbOK)
    Exit Function
  End If
  ReadFromFileReader = True
ExitRead:
  On Error GoTo 0
  Exit Function
ReadError:
  Select Case ShowErrorMessage("Reading from file", Err.Description, Err.Number, fName)
    Case MessageBoxButtons.mbbRetry
      Resume
    Case Else
      Resume ExitRead
  End Select
End Function

Private Function WriteToFileReader(TargetFileReader As BinaryFileReader, DataArray() As Byte) As Boolean
  Dim fName As String
  On Error GoTo WriteError
  fName = TargetFileReader.FileName
  Call TargetFileReader.WriteBytes(DataArray())
  WriteToFileReader = True
ExitWrite:
  On Error GoTo 0
  Exit Function
WriteError:
  Select Case ShowErrorMessage("Writing to file", Err.Description, Err.Number, fName)
    Case MessageBoxButtons.mbbRetry
      Resume
    Case Else
      Resume ExitWrite
  End Select
End Function
