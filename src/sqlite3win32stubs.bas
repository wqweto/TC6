Attribute VB_Name = "sqlite3win32stubs"
'=========================================================================
' sqlite3win32stubs - stub_sqlite3_* wrappers of the built-in Windows
' SQLite (winsqlite3.dll) declares
'
' - The release build replaces the object of this module with VBSQLite's
'   sqlite3win32stubs.cobj (replace_cobj.bat), its naked stubs under the
'   same names jump to the statically linked SQLite. Calls to a Declare
'   are not routed through the module object, so every stub is a Public
'   procedure and the cobj has to define each of them (sqlite3win32stubs.cpp)
' - All declared functions are StdCall, so the module compiles unchanged
'   in VB6 (x86) and twinBASIC (x86/x64). The 8 CDecl/variadic printf-style
'   exports are intentionally NOT declared (see footer).
' - Handles/pointers are LongPtr; int is Long; sqlite3_int64 is LongLong on
'   x64 and Currency on x86/VB6 (both 8-byte) - see #If Win64 blocks below
' - SQLite is UTF-8: pass/receive LongPtr to byte buffers, not VB String
' - The core constants live in sqlite3win32helper.bas; for the full set of
'   result codes, flags and options refer to doc\sqlite3.h
'=========================================================================
Option Explicit

#If Win64 = 0 And TWINBASIC = 0 Then
Public Enum LongPtr
    [_]
End Enum
#End If

'--- winsqlite3.dll exports (263 declares)
Private Declare Function sqlite3_aggregate_context Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal nBytes As Long) As LongPtr
Private Declare Function sqlite3_auto_extension Lib "winsqlite3" (ByVal xEntryPoint As LongPtr) As Long
Private Declare Function sqlite3_autovacuum_pages Lib "winsqlite3" (ByVal db As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr, ByVal cb4 As LongPtr) As Long
Private Declare Function sqlite3_backup_finish Lib "winsqlite3" (ByVal p As LongPtr) As Long
Private Declare Function sqlite3_backup_init Lib "winsqlite3" (ByVal pDest As LongPtr, ByVal zDestName As LongPtr, ByVal pSource As LongPtr, ByVal zSourceName As LongPtr) As LongPtr
Private Declare Function sqlite3_backup_pagecount Lib "winsqlite3" (ByVal p As LongPtr) As Long
Private Declare Function sqlite3_backup_remaining Lib "winsqlite3" (ByVal p As LongPtr) As Long
Private Declare Function sqlite3_backup_step Lib "winsqlite3" (ByVal p As LongPtr, ByVal nPage As Long) As Long
Private Declare Function sqlite3_bind_blob Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal n As Long, ByVal cb5 As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_bind_blob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongLong, ByVal cb5 As LongPtr) As Long
#Else
Private Declare Function sqlite3_bind_blob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Currency, ByVal cb5 As LongPtr) As Long
#End If
Private Declare Function sqlite3_bind_double Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Double) As Long
Private Declare Function sqlite3_bind_int Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Long) As Long
#If Win64 Then
Private Declare Function sqlite3_bind_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongLong) As Long
#Else
Private Declare Function sqlite3_bind_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Currency) As Long
#End If
Private Declare Function sqlite3_bind_null Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As Long
Private Declare Function sqlite3_bind_parameter_count Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_bind_parameter_index Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zName As LongPtr) As Long
Private Declare Function sqlite3_bind_parameter_name Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_bind_pointer Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongPtr, ByVal cb5 As LongPtr) As Long
Private Declare Function sqlite3_bind_text Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Long, ByVal cb5 As LongPtr) As Long
Private Declare Function sqlite3_bind_text16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Long, ByVal cb5 As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_bind_text64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongLong, ByVal cb5 As LongPtr, ByVal encoding As Long) As Long
#Else
Private Declare Function sqlite3_bind_text64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Currency, ByVal cb5 As LongPtr, ByVal encoding As Long) As Long
#End If
Private Declare Function sqlite3_bind_value Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr) As Long
Private Declare Function sqlite3_bind_zeroblob Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal n As Long) As Long
#If Win64 Then
Private Declare Function sqlite3_bind_zeroblob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongLong) As Long
#Else
Private Declare Function sqlite3_bind_zeroblob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Currency) As Long
#End If
Private Declare Function sqlite3_blob_bytes Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_blob_close Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_blob_open Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zDb As LongPtr, ByVal zTable As LongPtr, ByVal zColumn As LongPtr, ByVal iRow As LongLong, ByVal dwFlags As Long, ByVal ppBlob As LongPtr) As Long
#Else
Private Declare Function sqlite3_blob_open Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zDb As LongPtr, ByVal zTable As LongPtr, ByVal zColumn As LongPtr, ByVal iRow As Currency, ByVal dwFlags As Long, ByVal ppBlob As LongPtr) As Long
#End If
Private Declare Function sqlite3_blob_read Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal Z As LongPtr, ByVal N As Long, ByVal iOffset As Long) As Long
#If Win64 Then
Private Declare Function sqlite3_blob_reopen Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongLong) As Long
#Else
Private Declare Function sqlite3_blob_reopen Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Currency) As Long
#End If
Private Declare Function sqlite3_blob_write Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal z As LongPtr, ByVal n As Long, ByVal iOffset As Long) As Long
Private Declare Function sqlite3_busy_handler Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As Long
Private Declare Function sqlite3_busy_timeout Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal ms As Long) As Long
Private Declare Function sqlite3_cancel_auto_extension Lib "winsqlite3" (ByVal xEntryPoint As LongPtr) As Long
Private Declare Function sqlite3_changes Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_changes64 Lib "winsqlite3" (ByVal p1 As LongPtr) As LongLong
#Else
Private Declare Function sqlite3_changes64 Lib "winsqlite3" (ByVal p1 As LongPtr) As Currency
#End If
Private Declare Function sqlite3_clear_bindings Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_close Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_close_v2 Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_collation_needed Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal cb3 As LongPtr) As Long
Private Declare Function sqlite3_collation_needed16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal cb3 As LongPtr) As Long
Private Declare Function sqlite3_column_blob Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
Private Declare Function sqlite3_column_bytes Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As Long
Private Declare Function sqlite3_column_bytes16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As Long
Private Declare Function sqlite3_column_count Lib "winsqlite3" (ByVal pStmt As LongPtr) As Long
Private Declare Function sqlite3_column_database_name Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_database_name16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_decltype Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_decltype16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_double Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As Double
Private Declare Function sqlite3_column_int Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As Long
#If Win64 Then
Private Declare Function sqlite3_column_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As LongLong
#Else
Private Declare Function sqlite3_column_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As Currency
#End If
Private Declare Function sqlite3_column_name Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal N As Long) As LongPtr
Private Declare Function sqlite3_column_name16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal N As Long) As LongPtr
Private Declare Function sqlite3_column_origin_name Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_origin_name16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_table_name Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_table_name16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_column_text Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
Private Declare Function sqlite3_column_text16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
Private Declare Function sqlite3_column_type Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As Long
Private Declare Function sqlite3_column_value Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
Private Declare Function sqlite3_commit_hook Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
Private Declare Function sqlite3_compileoption_get Lib "winsqlite3" (ByVal N As Long) As LongPtr
Private Declare Function sqlite3_compileoption_used Lib "winsqlite3" (ByVal zOptName As LongPtr) As Long
Private Declare Function sqlite3_complete Lib "winsqlite3" (ByVal sql As LongPtr) As Long
Private Declare Function sqlite3_complete16 Lib "winsqlite3" (ByVal sql As LongPtr) As Long
Private Declare Function sqlite3_context_db_handle Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_create_collation Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zName As LongPtr, ByVal eTextRep As Long, ByVal pArg As LongPtr, ByVal xCompare As LongPtr) As Long
Private Declare Function sqlite3_create_collation_v2 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zName As LongPtr, ByVal eTextRep As Long, ByVal pArg As LongPtr, ByVal xCompare As LongPtr, ByVal xDestroy As LongPtr) As Long
Private Declare Function sqlite3_create_collation16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zName As LongPtr, ByVal eTextRep As Long, ByVal pArg As LongPtr, ByVal xCompare As LongPtr) As Long
Private Declare Function sqlite3_create_filename Lib "winsqlite3" (ByVal zDatabase As LongPtr, ByVal zJournal As LongPtr, ByVal zWal As LongPtr, ByVal nParam As Long, ByVal azParam As LongPtr) As LongPtr
Private Declare Function sqlite3_create_function Lib "winsqlite3" (ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xFunc As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr) As Long
Private Declare Function sqlite3_create_function_v2 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xFunc As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr, ByVal xDestroy As LongPtr) As Long
Private Declare Function sqlite3_create_function16 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xFunc As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr) As Long
Private Declare Function sqlite3_create_module Lib "winsqlite3" (ByVal db As LongPtr, ByVal zName As LongPtr, ByVal p As LongPtr, ByVal pClientData As LongPtr) As Long
Private Declare Function sqlite3_create_module_v2 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zName As LongPtr, ByVal p As LongPtr, ByVal pClientData As LongPtr, ByVal xDestroy As LongPtr) As Long
Private Declare Function sqlite3_create_window_function Lib "winsqlite3" (ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr, ByVal xValue As LongPtr, ByVal xInverse As LongPtr, ByVal xDestroy As LongPtr) As Long
Private Declare Function sqlite3_data_count Lib "winsqlite3" (ByVal pStmt As LongPtr) As Long
Private Declare Function sqlite3_database_file_object Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_db_cacheflush Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_db_filename Lib "winsqlite3" (ByVal db As LongPtr, ByVal zDbName As LongPtr) As LongPtr
Private Declare Function sqlite3_db_handle Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_db_mutex Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_db_name Lib "winsqlite3" (ByVal db As LongPtr, ByVal N As Long) As LongPtr
Private Declare Function sqlite3_db_readonly Lib "winsqlite3" (ByVal db As LongPtr, ByVal zDbName As LongPtr) As Long
Private Declare Function sqlite3_db_release_memory Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_db_status Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal op As Long, ByVal pCur As LongPtr, ByVal pHiwtr As LongPtr, ByVal resetFlg As Long) As Long
Private Declare Function sqlite3_db_status64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongPtr, ByVal p5 As Long) As Long
Private Declare Function sqlite3_declare_vtab Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zSQL As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_deserialize Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSchema As LongPtr, ByVal pData As LongPtr, ByVal szDb As LongLong, ByVal szBuf As LongLong, ByVal mFlags As Long) As Long
#Else
Private Declare Function sqlite3_deserialize Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSchema As LongPtr, ByVal pData As LongPtr, ByVal szDb As Currency, ByVal szBuf As Currency, ByVal mFlags As Long) As Long
#End If
Private Declare Function sqlite3_drop_modules Lib "winsqlite3" (ByVal db As LongPtr, ByVal azKeep As LongPtr) As Long
Private Declare Function sqlite3_enable_load_extension Lib "winsqlite3" (ByVal db As LongPtr, ByVal onoff As Long) As Long
Private Declare Function sqlite3_enable_shared_cache Lib "winsqlite3" (ByVal p1 As Long) As Long
Private Declare Function sqlite3_errcode Lib "winsqlite3" (ByVal db As LongPtr) As Long
Private Declare Function sqlite3_errmsg Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_errmsg16 Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_error_offset Lib "winsqlite3" (ByVal db As LongPtr) As Long
Private Declare Function sqlite3_errstr Lib "winsqlite3" (ByVal p1 As Long) As LongPtr
Private Declare Function sqlite3_exec Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal sql As LongPtr, ByVal callback As LongPtr, ByVal p4 As LongPtr, ByVal errmsg As LongPtr) As Long
Private Declare Function sqlite3_expanded_sql Lib "winsqlite3" (ByVal pStmt As LongPtr) As LongPtr
Private Declare Function sqlite3_extended_errcode Lib "winsqlite3" (ByVal db As LongPtr) As Long
Private Declare Function sqlite3_extended_result_codes Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal onoff As Long) As Long
Private Declare Function sqlite3_file_control Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zDbName As LongPtr, ByVal op As Long, ByVal p4 As LongPtr) As Long
Private Declare Function sqlite3_filename_database Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_filename_journal Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_filename_wal Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_finalize Lib "winsqlite3" (ByVal pStmt As LongPtr) As Long
Private Declare Sub sqlite3_free Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Sub sqlite3_free_filename Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Sub sqlite3_free_table Lib "winsqlite3" (ByVal result As LongPtr)
Private Declare Function sqlite3_get_autocommit Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_get_auxdata Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal N As Long) As LongPtr
Private Declare Function sqlite3_get_clientdata Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr) As LongPtr
Private Declare Function sqlite3_get_table Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal pazResult As LongPtr, ByVal pnRow As LongPtr, ByVal pnColumn As LongPtr, ByVal pzErrmsg As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_hard_heap_limit64 Lib "winsqlite3" (ByVal N As LongLong) As LongLong
#Else
Private Declare Function sqlite3_hard_heap_limit64 Lib "winsqlite3" (ByVal N As Currency) As Currency
#End If
Private Declare Function sqlite3_initialize Lib "winsqlite3" () As Long
Private Declare Sub sqlite3_interrupt Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Function sqlite3_is_interrupted Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_keyword_check Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As Long
Private Declare Function sqlite3_keyword_count Lib "winsqlite3" () As Long
Private Declare Function sqlite3_keyword_name Lib "winsqlite3" (ByVal p1 As Long, ByVal p2 As LongPtr, ByVal p3 As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_last_insert_rowid Lib "winsqlite3" (ByVal p1 As LongPtr) As LongLong
#Else
Private Declare Function sqlite3_last_insert_rowid Lib "winsqlite3" (ByVal p1 As LongPtr) As Currency
#End If
Private Declare Function sqlite3_libversion Lib "winsqlite3" () As LongPtr
Private Declare Function sqlite3_libversion_number Lib "winsqlite3" () As Long
Private Declare Function sqlite3_limit Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal id As Long, ByVal newVal As Long) As Long
Private Declare Function sqlite3_load_extension Lib "winsqlite3" (ByVal db As LongPtr, ByVal zFile As LongPtr, ByVal zProc As LongPtr, ByVal pzErrMsg As LongPtr) As Long
Private Declare Function sqlite3_malloc Lib "winsqlite3" (ByVal p1 As Long) As LongPtr
#If Win64 Then
Private Declare Function sqlite3_malloc64 Lib "winsqlite3" (ByVal p1 As LongLong) As LongPtr
#Else
Private Declare Function sqlite3_malloc64 Lib "winsqlite3" (ByVal p1 As Currency) As LongPtr
#End If
#If Win64 Then
Private Declare Function sqlite3_memory_highwater Lib "winsqlite3" (ByVal resetFlag As Long) As LongLong
#Else
Private Declare Function sqlite3_memory_highwater Lib "winsqlite3" (ByVal resetFlag As Long) As Currency
#End If
#If Win64 Then
Private Declare Function sqlite3_memory_used Lib "winsqlite3" () As LongLong
#Else
Private Declare Function sqlite3_memory_used Lib "winsqlite3" () As Currency
#End If
#If Win64 Then
Private Declare Function sqlite3_msize Lib "winsqlite3" (ByVal p1 As LongPtr) As LongLong
#Else
Private Declare Function sqlite3_msize Lib "winsqlite3" (ByVal p1 As LongPtr) As Currency
#End If
Private Declare Function sqlite3_mutex_alloc Lib "winsqlite3" (ByVal p1 As Long) As LongPtr
Private Declare Sub sqlite3_mutex_enter Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Sub sqlite3_mutex_free Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Sub sqlite3_mutex_leave Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Function sqlite3_mutex_try Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_next_stmt Lib "winsqlite3" (ByVal pDb As LongPtr, ByVal pStmt As LongPtr) As LongPtr
Private Declare Function sqlite3_open Lib "winsqlite3" (ByVal filename As LongPtr, ByVal ppDb As LongPtr) As Long
Private Declare Function sqlite3_open_v2 Lib "winsqlite3" (ByVal filename As LongPtr, ByVal ppDb As LongPtr, ByVal dwFlags As Long, ByVal zVfs As LongPtr) As Long
Private Declare Function sqlite3_open16 Lib "winsqlite3" (ByVal filename As LongPtr, ByVal ppDb As LongPtr) As Long
Private Declare Function sqlite3_os_end Lib "winsqlite3" () As Long
Private Declare Function sqlite3_os_init Lib "winsqlite3" () As Long
Private Declare Function sqlite3_overload_function Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zFuncName As LongPtr, ByVal nArg As Long) As Long
Private Declare Function sqlite3_prepare Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
Private Declare Function sqlite3_prepare_v2 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
Private Declare Function sqlite3_prepare_v3 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal prepFlags As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
Private Declare Function sqlite3_prepare16 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
Private Declare Function sqlite3_prepare16_v2 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
Private Declare Function sqlite3_prepare16_v3 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal prepFlags As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
Private Declare Sub sqlite3_progress_handler Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal cb3 As LongPtr, ByVal p4 As LongPtr)
Private Declare Sub sqlite3_randomness Lib "winsqlite3" (ByVal N As Long, ByVal P As LongPtr)
Private Declare Function sqlite3_realloc Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
#If Win64 Then
Private Declare Function sqlite3_realloc64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongLong) As LongPtr
#Else
Private Declare Function sqlite3_realloc64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Currency) As LongPtr
#End If
Private Declare Function sqlite3_release_memory Lib "winsqlite3" (ByVal p1 As Long) As Long
Private Declare Function sqlite3_reset Lib "winsqlite3" (ByVal pStmt As LongPtr) As Long
Private Declare Sub sqlite3_reset_auto_extension Lib "winsqlite3" ()
Private Declare Sub sqlite3_result_blob Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
#If Win64 Then
Private Declare Sub sqlite3_result_blob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongLong, ByVal cb4 As LongPtr)
#Else
Private Declare Sub sqlite3_result_blob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Currency, ByVal cb4 As LongPtr)
#End If
Private Declare Sub sqlite3_result_double Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Double)
Private Declare Sub sqlite3_result_error Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long)
Private Declare Sub sqlite3_result_error_code Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long)
Private Declare Sub sqlite3_result_error_nomem Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Sub sqlite3_result_error_toobig Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Sub sqlite3_result_error16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long)
Private Declare Sub sqlite3_result_int Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long)
#If Win64 Then
Private Declare Sub sqlite3_result_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongLong)
#Else
Private Declare Sub sqlite3_result_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Currency)
#End If
Private Declare Sub sqlite3_result_null Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Sub sqlite3_result_pointer Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongPtr, ByVal cb4 As LongPtr)
Private Declare Sub sqlite3_result_subtype Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long)
Private Declare Sub sqlite3_result_text Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
Private Declare Sub sqlite3_result_text16 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
Private Declare Sub sqlite3_result_text16be Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
Private Declare Sub sqlite3_result_text16le Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
#If Win64 Then
Private Declare Sub sqlite3_result_text64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal z As LongPtr, ByVal n As LongLong, ByVal cb4 As LongPtr, ByVal encoding As Long)
#Else
Private Declare Sub sqlite3_result_text64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal z As LongPtr, ByVal n As Currency, ByVal cb4 As LongPtr, ByVal encoding As Long)
#End If
Private Declare Sub sqlite3_result_value Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr)
Private Declare Sub sqlite3_result_zeroblob Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal n As Long)
#If Win64 Then
Private Declare Function sqlite3_result_zeroblob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal n As LongLong) As Long
#Else
Private Declare Function sqlite3_result_zeroblob64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal n As Currency) As Long
#End If
Private Declare Function sqlite3_rollback_hook Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
Private Declare Function sqlite3_rtree_geometry_callback Lib "winsqlite3" (ByVal db As LongPtr, ByVal zGeom As LongPtr, ByVal xGeom As LongPtr, ByVal pContext As LongPtr) As Long
Private Declare Function sqlite3_rtree_query_callback Lib "winsqlite3" (ByVal db As LongPtr, ByVal zQueryFunc As LongPtr, ByVal xQueryFunc As LongPtr, ByVal pContext As LongPtr, ByVal xDestructor As LongPtr) As Long
Private Declare Function sqlite3_serialize Lib "winsqlite3" (ByVal db As LongPtr, ByVal zSchema As LongPtr, ByVal piSize As LongPtr, ByVal mFlags As Long) As LongPtr
Private Declare Function sqlite3_set_authorizer Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal xAuth As LongPtr, ByVal pUserData As LongPtr) As Long
Private Declare Sub sqlite3_set_auxdata Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal N As Long, ByVal p3 As LongPtr, ByVal cb4 As LongPtr)
Private Declare Function sqlite3_set_clientdata Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongPtr, ByVal cb4 As LongPtr) As Long
Private Declare Function sqlite3_set_errmsg Lib "winsqlite3" (ByVal db As LongPtr, ByVal errcode As Long, ByVal zErrMsg As LongPtr) As Long
#If Win64 Then
Private Declare Sub sqlite3_set_last_insert_rowid Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongLong)
#Else
Private Declare Sub sqlite3_set_last_insert_rowid Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Currency)
#End If
Private Declare Function sqlite3_setlk_timeout Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal ms As Long, ByVal dwFlags As Long) As Long
Private Declare Function sqlite3_shutdown Lib "winsqlite3" () As Long
Private Declare Function sqlite3_sleep Lib "winsqlite3" (ByVal p1 As Long) As Long
#If Win64 Then
Private Declare Function sqlite3_soft_heap_limit64 Lib "winsqlite3" (ByVal N As LongLong) As LongLong
#Else
Private Declare Function sqlite3_soft_heap_limit64 Lib "winsqlite3" (ByVal N As Currency) As Currency
#End If
Private Declare Function sqlite3_sourceid Lib "winsqlite3" () As LongPtr
Private Declare Function sqlite3_sql Lib "winsqlite3" (ByVal pStmt As LongPtr) As LongPtr
Private Declare Function sqlite3_status Lib "winsqlite3" (ByVal op As Long, ByVal pCurrent As LongPtr, ByVal pHighwater As LongPtr, ByVal resetFlag As Long) As Long
Private Declare Function sqlite3_status64 Lib "winsqlite3" (ByVal op As Long, ByVal pCurrent As LongPtr, ByVal pHighwater As LongPtr, ByVal resetFlag As Long) As Long
Private Declare Function sqlite3_step Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_stmt_busy Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_stmt_explain Lib "winsqlite3" (ByVal pStmt As LongPtr, ByVal eMode As Long) As Long
Private Declare Function sqlite3_stmt_isexplain Lib "winsqlite3" (ByVal pStmt As LongPtr) As Long
Private Declare Function sqlite3_stmt_readonly Lib "winsqlite3" (ByVal pStmt As LongPtr) As Long
Private Declare Function sqlite3_stmt_status Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal op As Long, ByVal resetFlg As Long) As Long
Private Declare Sub sqlite3_str_append Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zIn As LongPtr, ByVal N As Long)
Private Declare Sub sqlite3_str_appendall Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zIn As LongPtr)
Private Declare Sub sqlite3_str_appendchar Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal N As Long, ByVal C As Long)
Private Declare Function sqlite3_str_errcode Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_str_finish Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_str_length Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_str_new Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Sub sqlite3_str_reset Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Function sqlite3_str_value Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_strglob Lib "winsqlite3" (ByVal zGlob As LongPtr, ByVal zStr As LongPtr) As Long
Private Declare Function sqlite3_stricmp Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr) As Long
Private Declare Function sqlite3_strlike Lib "winsqlite3" (ByVal zGlob As LongPtr, ByVal zStr As LongPtr, ByVal cEsc As Long) As Long
Private Declare Function sqlite3_strnicmp Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long) As Long
Private Declare Function sqlite3_system_errno Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_table_column_metadata Lib "winsqlite3" (ByVal db As LongPtr, ByVal zDbName As LongPtr, ByVal zTableName As LongPtr, ByVal zColumnName As LongPtr, ByVal pzDataType As LongPtr, ByVal pzCollSeq As LongPtr, ByVal pNotNull As LongPtr, ByVal pPrimaryKey As LongPtr, ByVal pAutoinc As LongPtr) As Long
Private Declare Function sqlite3_threadsafe Lib "winsqlite3" () As Long
Private Declare Function sqlite3_total_changes Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_total_changes64 Lib "winsqlite3" (ByVal p1 As LongPtr) As LongLong
#Else
Private Declare Function sqlite3_total_changes64 Lib "winsqlite3" (ByVal p1 As LongPtr) As Currency
#End If
Private Declare Function sqlite3_trace_v2 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal uMask As Long, ByVal xCallback As LongPtr, ByVal pCtx As LongPtr) As Long
Private Declare Function sqlite3_txn_state Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal zSchema As LongPtr) As Long
Private Declare Function sqlite3_update_hook Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
Private Declare Function sqlite3_uri_boolean Lib "winsqlite3" (ByVal z As LongPtr, ByVal zParam As LongPtr, ByVal bDefault As Long) As Long
#If Win64 Then
Private Declare Function sqlite3_uri_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongLong) As LongLong
#Else
Private Declare Function sqlite3_uri_int64 Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Currency) As Currency
#End If
Private Declare Function sqlite3_uri_key Lib "winsqlite3" (ByVal z As LongPtr, ByVal N As Long) As LongPtr
Private Declare Function sqlite3_uri_parameter Lib "winsqlite3" (ByVal z As LongPtr, ByVal zParam As LongPtr) As LongPtr
Private Declare Function sqlite3_user_data Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_blob Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_bytes Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_value_bytes16 Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_value_double Lib "winsqlite3" (ByVal p1 As LongPtr) As Double
Private Declare Function sqlite3_value_dup Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_encoding Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Sub sqlite3_value_free Lib "winsqlite3" (ByVal p1 As LongPtr)
Private Declare Function sqlite3_value_frombind Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_value_int Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
#If Win64 Then
Private Declare Function sqlite3_value_int64 Lib "winsqlite3" (ByVal p1 As LongPtr) As LongLong
#Else
Private Declare Function sqlite3_value_int64 Lib "winsqlite3" (ByVal p1 As LongPtr) As Currency
#End If
Private Declare Function sqlite3_value_nochange Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_value_numeric_type Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_value_pointer Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_subtype Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_value_text Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_text16 Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_text16be Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_text16le Lib "winsqlite3" (ByVal p1 As LongPtr) As LongPtr
Private Declare Function sqlite3_value_type Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_vfs_find Lib "winsqlite3" (ByVal zVfsName As LongPtr) As LongPtr
Private Declare Function sqlite3_vfs_register Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal makeDflt As Long) As Long
Private Declare Function sqlite3_vfs_unregister Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_vtab_collation Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
Private Declare Function sqlite3_vtab_distinct Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_vtab_in Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal iCons As Long, ByVal bHandle As Long) As Long
Private Declare Function sqlite3_vtab_in_first Lib "winsqlite3" (ByVal pVal As LongPtr, ByVal ppOut As LongPtr) As Long
Private Declare Function sqlite3_vtab_in_next Lib "winsqlite3" (ByVal pVal As LongPtr, ByVal ppOut As LongPtr) As Long
Private Declare Function sqlite3_vtab_nochange Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_vtab_on_conflict Lib "winsqlite3" (ByVal p1 As LongPtr) As Long
Private Declare Function sqlite3_vtab_rhs_value Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal p2 As Long, ByVal ppVal As LongPtr) As Long
Private Declare Function sqlite3_wal_autocheckpoint Lib "winsqlite3" (ByVal db As LongPtr, ByVal N As Long) As Long
Private Declare Function sqlite3_wal_checkpoint Lib "winsqlite3" (ByVal db As LongPtr, ByVal zDb As LongPtr) As Long
Private Declare Function sqlite3_wal_checkpoint_v2 Lib "winsqlite3" (ByVal db As LongPtr, ByVal zDb As LongPtr, ByVal eMode As Long, ByVal pnLog As LongPtr, ByVal pnCkpt As LongPtr) As Long
Private Declare Function sqlite3_wal_hook Lib "winsqlite3" (ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
Private Declare Function sqlite3_win32_set_directory Lib "winsqlite3" (ByVal vType As Long, ByVal zValue As LongPtr) As LongPtr
Private Declare Function sqlite3_win32_set_directory16 Lib "winsqlite3" (ByVal vType As Long, ByVal zValue As LongPtr) As Long
Private Declare Function sqlite3_win32_set_directory8 Lib "winsqlite3" (ByVal vType As Long, ByVal zValue As LongPtr) As Long
'--- ext/misc/regexp.c of VBSQLite's sqlite3win32helper.c, not exported by winsqlite3.dll (SqliteOpen checks first)
Private Declare Function sqlite3_regexp_init Lib "winsqlite3" (ByVal db As LongPtr, ByVal pzErrMsg As LongPtr, ByVal pApi As LongPtr) As Long

'=========================================================================
' Functions
'=========================================================================

Public Function stub_sqlite3_aggregate_context(ByVal p1 As LongPtr, ByVal nBytes As Long) As LongPtr
    stub_sqlite3_aggregate_context = sqlite3_aggregate_context(p1, nBytes)
End Function

Public Function stub_sqlite3_auto_extension(ByVal xEntryPoint As LongPtr) As Long
    stub_sqlite3_auto_extension = sqlite3_auto_extension(xEntryPoint)
End Function

Public Function stub_sqlite3_autovacuum_pages(ByVal db As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr, ByVal cb4 As LongPtr) As Long
    stub_sqlite3_autovacuum_pages = sqlite3_autovacuum_pages(db, cb2, p3, cb4)
End Function

Public Function stub_sqlite3_backup_finish(ByVal p As LongPtr) As Long
    stub_sqlite3_backup_finish = sqlite3_backup_finish(p)
End Function

Public Function stub_sqlite3_backup_init(ByVal pDest As LongPtr, ByVal zDestName As LongPtr, ByVal pSource As LongPtr, ByVal zSourceName As LongPtr) As LongPtr
    stub_sqlite3_backup_init = sqlite3_backup_init(pDest, zDestName, pSource, zSourceName)
End Function

Public Function stub_sqlite3_backup_pagecount(ByVal p As LongPtr) As Long
    stub_sqlite3_backup_pagecount = sqlite3_backup_pagecount(p)
End Function

Public Function stub_sqlite3_backup_remaining(ByVal p As LongPtr) As Long
    stub_sqlite3_backup_remaining = sqlite3_backup_remaining(p)
End Function

Public Function stub_sqlite3_backup_step(ByVal p As LongPtr, ByVal nPage As Long) As Long
    stub_sqlite3_backup_step = sqlite3_backup_step(p, nPage)
End Function

Public Function stub_sqlite3_bind_blob(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal n As Long, ByVal cb5 As LongPtr) As Long
    stub_sqlite3_bind_blob = sqlite3_bind_blob(p1, p2, p3, n, cb5)
End Function

#If Win64 Then
Public Function stub_sqlite3_bind_blob64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongLong, ByVal cb5 As LongPtr) As Long
    stub_sqlite3_bind_blob64 = sqlite3_bind_blob64(p1, p2, p3, p4, cb5)
End Function
#Else
Public Function stub_sqlite3_bind_blob64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Currency, ByVal cb5 As LongPtr) As Long
    stub_sqlite3_bind_blob64 = sqlite3_bind_blob64(p1, p2, p3, p4, cb5)
End Function
#End If

Public Function stub_sqlite3_bind_double(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Double) As Long
    stub_sqlite3_bind_double = sqlite3_bind_double(p1, p2, p3)
End Function

Public Function stub_sqlite3_bind_int(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Long) As Long
    stub_sqlite3_bind_int = sqlite3_bind_int(p1, p2, p3)
End Function

#If Win64 Then
Public Function stub_sqlite3_bind_int64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongLong) As Long
    stub_sqlite3_bind_int64 = sqlite3_bind_int64(p1, p2, p3)
End Function
#Else
Public Function stub_sqlite3_bind_int64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Currency) As Long
    stub_sqlite3_bind_int64 = sqlite3_bind_int64(p1, p2, p3)
End Function
#End If

Public Function stub_sqlite3_bind_null(ByVal p1 As LongPtr, ByVal p2 As Long) As Long
    stub_sqlite3_bind_null = sqlite3_bind_null(p1, p2)
End Function

Public Function stub_sqlite3_bind_parameter_count(ByVal p1 As LongPtr) As Long
    stub_sqlite3_bind_parameter_count = sqlite3_bind_parameter_count(p1)
End Function

Public Function stub_sqlite3_bind_parameter_index(ByVal p1 As LongPtr, ByVal zName As LongPtr) As Long
    stub_sqlite3_bind_parameter_index = sqlite3_bind_parameter_index(p1, zName)
End Function

Public Function stub_sqlite3_bind_parameter_name(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_bind_parameter_name = sqlite3_bind_parameter_name(p1, p2)
End Function

Public Function stub_sqlite3_bind_pointer(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongPtr, ByVal cb5 As LongPtr) As Long
    stub_sqlite3_bind_pointer = sqlite3_bind_pointer(p1, p2, p3, p4, cb5)
End Function

Public Function stub_sqlite3_bind_text(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Long, ByVal cb5 As LongPtr) As Long
    stub_sqlite3_bind_text = sqlite3_bind_text(p1, p2, p3, p4, cb5)
End Function

Public Function stub_sqlite3_bind_text16(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Long, ByVal cb5 As LongPtr) As Long
    stub_sqlite3_bind_text16 = sqlite3_bind_text16(p1, p2, p3, p4, cb5)
End Function

#If Win64 Then
Public Function stub_sqlite3_bind_text64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongLong, ByVal cb5 As LongPtr, ByVal encoding As Long) As Long
    stub_sqlite3_bind_text64 = sqlite3_bind_text64(p1, p2, p3, p4, cb5, encoding)
End Function
#Else
Public Function stub_sqlite3_bind_text64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As Currency, ByVal cb5 As LongPtr, ByVal encoding As Long) As Long
    stub_sqlite3_bind_text64 = sqlite3_bind_text64(p1, p2, p3, p4, cb5, encoding)
End Function
#End If

Public Function stub_sqlite3_bind_value(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr) As Long
    stub_sqlite3_bind_value = sqlite3_bind_value(p1, p2, p3)
End Function

Public Function stub_sqlite3_bind_zeroblob(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal n As Long) As Long
    stub_sqlite3_bind_zeroblob = sqlite3_bind_zeroblob(p1, p2, n)
End Function

#If Win64 Then
Public Function stub_sqlite3_bind_zeroblob64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongLong) As Long
    stub_sqlite3_bind_zeroblob64 = sqlite3_bind_zeroblob64(p1, p2, p3)
End Function
#Else
Public Function stub_sqlite3_bind_zeroblob64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As Currency) As Long
    stub_sqlite3_bind_zeroblob64 = sqlite3_bind_zeroblob64(p1, p2, p3)
End Function
#End If

Public Function stub_sqlite3_blob_bytes(ByVal p1 As LongPtr) As Long
    stub_sqlite3_blob_bytes = sqlite3_blob_bytes(p1)
End Function

Public Function stub_sqlite3_blob_close(ByVal p1 As LongPtr) As Long
    stub_sqlite3_blob_close = sqlite3_blob_close(p1)
End Function

#If Win64 Then
Public Function stub_sqlite3_blob_open(ByVal p1 As LongPtr, ByVal zDb As LongPtr, ByVal zTable As LongPtr, ByVal zColumn As LongPtr, ByVal iRow As LongLong, ByVal dwFlags As Long, ByVal ppBlob As LongPtr) As Long
    stub_sqlite3_blob_open = sqlite3_blob_open(p1, zDb, zTable, zColumn, iRow, dwFlags, ppBlob)
End Function
#Else
Public Function stub_sqlite3_blob_open(ByVal p1 As LongPtr, ByVal zDb As LongPtr, ByVal zTable As LongPtr, ByVal zColumn As LongPtr, ByVal iRow As Currency, ByVal dwFlags As Long, ByVal ppBlob As LongPtr) As Long
    stub_sqlite3_blob_open = sqlite3_blob_open(p1, zDb, zTable, zColumn, iRow, dwFlags, ppBlob)
End Function
#End If

Public Function stub_sqlite3_blob_read(ByVal p1 As LongPtr, ByVal Z As LongPtr, ByVal N As Long, ByVal iOffset As Long) As Long
    stub_sqlite3_blob_read = sqlite3_blob_read(p1, Z, N, iOffset)
End Function

#If Win64 Then
Public Function stub_sqlite3_blob_reopen(ByVal p1 As LongPtr, ByVal p2 As LongLong) As Long
    stub_sqlite3_blob_reopen = sqlite3_blob_reopen(p1, p2)
End Function
#Else
Public Function stub_sqlite3_blob_reopen(ByVal p1 As LongPtr, ByVal p2 As Currency) As Long
    stub_sqlite3_blob_reopen = sqlite3_blob_reopen(p1, p2)
End Function
#End If

Public Function stub_sqlite3_blob_write(ByVal p1 As LongPtr, ByVal z As LongPtr, ByVal n As Long, ByVal iOffset As Long) As Long
    stub_sqlite3_blob_write = sqlite3_blob_write(p1, z, n, iOffset)
End Function

Public Function stub_sqlite3_busy_handler(ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As Long
    stub_sqlite3_busy_handler = sqlite3_busy_handler(p1, cb2, p3)
End Function

Public Function stub_sqlite3_busy_timeout(ByVal p1 As LongPtr, ByVal ms As Long) As Long
    stub_sqlite3_busy_timeout = sqlite3_busy_timeout(p1, ms)
End Function

Public Function stub_sqlite3_cancel_auto_extension(ByVal xEntryPoint As LongPtr) As Long
    stub_sqlite3_cancel_auto_extension = sqlite3_cancel_auto_extension(xEntryPoint)
End Function

Public Function stub_sqlite3_changes(ByVal p1 As LongPtr) As Long
    stub_sqlite3_changes = sqlite3_changes(p1)
End Function

#If Win64 Then
Public Function stub_sqlite3_changes64(ByVal p1 As LongPtr) As LongLong
    stub_sqlite3_changes64 = sqlite3_changes64(p1)
End Function
#Else
Public Function stub_sqlite3_changes64(ByVal p1 As LongPtr) As Currency
    stub_sqlite3_changes64 = sqlite3_changes64(p1)
End Function
#End If

Public Function stub_sqlite3_clear_bindings(ByVal p1 As LongPtr) As Long
    stub_sqlite3_clear_bindings = sqlite3_clear_bindings(p1)
End Function

Public Function stub_sqlite3_close(ByVal p1 As LongPtr) As Long
    stub_sqlite3_close = sqlite3_close(p1)
End Function

Public Function stub_sqlite3_close_v2(ByVal p1 As LongPtr) As Long
    stub_sqlite3_close_v2 = sqlite3_close_v2(p1)
End Function

Public Function stub_sqlite3_collation_needed(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal cb3 As LongPtr) As Long
    stub_sqlite3_collation_needed = sqlite3_collation_needed(p1, p2, cb3)
End Function

Public Function stub_sqlite3_collation_needed16(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal cb3 As LongPtr) As Long
    stub_sqlite3_collation_needed16 = sqlite3_collation_needed16(p1, p2, cb3)
End Function

Public Function stub_sqlite3_column_blob(ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
    stub_sqlite3_column_blob = sqlite3_column_blob(p1, iCol)
End Function

Public Function stub_sqlite3_column_bytes(ByVal p1 As LongPtr, ByVal iCol As Long) As Long
    stub_sqlite3_column_bytes = sqlite3_column_bytes(p1, iCol)
End Function

Public Function stub_sqlite3_column_bytes16(ByVal p1 As LongPtr, ByVal iCol As Long) As Long
    stub_sqlite3_column_bytes16 = sqlite3_column_bytes16(p1, iCol)
End Function

Public Function stub_sqlite3_column_count(ByVal pStmt As LongPtr) As Long
    stub_sqlite3_column_count = sqlite3_column_count(pStmt)
End Function

Public Function stub_sqlite3_column_database_name(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_database_name = sqlite3_column_database_name(p1, p2)
End Function

Public Function stub_sqlite3_column_database_name16(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_database_name16 = sqlite3_column_database_name16(p1, p2)
End Function

Public Function stub_sqlite3_column_decltype(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_decltype = sqlite3_column_decltype(p1, p2)
End Function

Public Function stub_sqlite3_column_decltype16(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_decltype16 = sqlite3_column_decltype16(p1, p2)
End Function

Public Function stub_sqlite3_column_double(ByVal p1 As LongPtr, ByVal iCol As Long) As Double
    stub_sqlite3_column_double = sqlite3_column_double(p1, iCol)
End Function

Public Function stub_sqlite3_column_int(ByVal p1 As LongPtr, ByVal iCol As Long) As Long
    stub_sqlite3_column_int = sqlite3_column_int(p1, iCol)
End Function

#If Win64 Then
Public Function stub_sqlite3_column_int64(ByVal p1 As LongPtr, ByVal iCol As Long) As LongLong
    stub_sqlite3_column_int64 = sqlite3_column_int64(p1, iCol)
End Function
#Else
Public Function stub_sqlite3_column_int64(ByVal p1 As LongPtr, ByVal iCol As Long) As Currency
    stub_sqlite3_column_int64 = sqlite3_column_int64(p1, iCol)
End Function
#End If

Public Function stub_sqlite3_column_name(ByVal p1 As LongPtr, ByVal N As Long) As LongPtr
    stub_sqlite3_column_name = sqlite3_column_name(p1, N)
End Function

Public Function stub_sqlite3_column_name16(ByVal p1 As LongPtr, ByVal N As Long) As LongPtr
    stub_sqlite3_column_name16 = sqlite3_column_name16(p1, N)
End Function

Public Function stub_sqlite3_column_origin_name(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_origin_name = sqlite3_column_origin_name(p1, p2)
End Function

Public Function stub_sqlite3_column_origin_name16(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_origin_name16 = sqlite3_column_origin_name16(p1, p2)
End Function

Public Function stub_sqlite3_column_table_name(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_table_name = sqlite3_column_table_name(p1, p2)
End Function

Public Function stub_sqlite3_column_table_name16(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_column_table_name16 = sqlite3_column_table_name16(p1, p2)
End Function

Public Function stub_sqlite3_column_text(ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
    stub_sqlite3_column_text = sqlite3_column_text(p1, iCol)
End Function

Public Function stub_sqlite3_column_text16(ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
    stub_sqlite3_column_text16 = sqlite3_column_text16(p1, iCol)
End Function

Public Function stub_sqlite3_column_type(ByVal p1 As LongPtr, ByVal iCol As Long) As Long
    stub_sqlite3_column_type = sqlite3_column_type(p1, iCol)
End Function

Public Function stub_sqlite3_column_value(ByVal p1 As LongPtr, ByVal iCol As Long) As LongPtr
    stub_sqlite3_column_value = sqlite3_column_value(p1, iCol)
End Function

Public Function stub_sqlite3_commit_hook(ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
    stub_sqlite3_commit_hook = sqlite3_commit_hook(p1, cb2, p3)
End Function

Public Function stub_sqlite3_compileoption_get(ByVal N As Long) As LongPtr
    stub_sqlite3_compileoption_get = sqlite3_compileoption_get(N)
End Function

Public Function stub_sqlite3_compileoption_used(ByVal zOptName As LongPtr) As Long
    stub_sqlite3_compileoption_used = sqlite3_compileoption_used(zOptName)
End Function

Public Function stub_sqlite3_complete(ByVal sql As LongPtr) As Long
    stub_sqlite3_complete = sqlite3_complete(sql)
End Function

Public Function stub_sqlite3_complete16(ByVal sql As LongPtr) As Long
    stub_sqlite3_complete16 = sqlite3_complete16(sql)
End Function

Public Function stub_sqlite3_context_db_handle(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_context_db_handle = sqlite3_context_db_handle(p1)
End Function

Public Function stub_sqlite3_create_collation(ByVal p1 As LongPtr, ByVal zName As LongPtr, ByVal eTextRep As Long, ByVal pArg As LongPtr, ByVal xCompare As LongPtr) As Long
    stub_sqlite3_create_collation = sqlite3_create_collation(p1, zName, eTextRep, pArg, xCompare)
End Function

Public Function stub_sqlite3_create_collation_v2(ByVal p1 As LongPtr, ByVal zName As LongPtr, ByVal eTextRep As Long, ByVal pArg As LongPtr, ByVal xCompare As LongPtr, ByVal xDestroy As LongPtr) As Long
    stub_sqlite3_create_collation_v2 = sqlite3_create_collation_v2(p1, zName, eTextRep, pArg, xCompare, xDestroy)
End Function

Public Function stub_sqlite3_create_collation16(ByVal p1 As LongPtr, ByVal zName As LongPtr, ByVal eTextRep As Long, ByVal pArg As LongPtr, ByVal xCompare As LongPtr) As Long
    stub_sqlite3_create_collation16 = sqlite3_create_collation16(p1, zName, eTextRep, pArg, xCompare)
End Function

Public Function stub_sqlite3_create_filename(ByVal zDatabase As LongPtr, ByVal zJournal As LongPtr, ByVal zWal As LongPtr, ByVal nParam As Long, ByVal azParam As LongPtr) As LongPtr
    stub_sqlite3_create_filename = sqlite3_create_filename(zDatabase, zJournal, zWal, nParam, azParam)
End Function

Public Function stub_sqlite3_create_function(ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xFunc As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr) As Long
    stub_sqlite3_create_function = sqlite3_create_function(db, zFunctionName, nArg, eTextRep, pApp, xFunc, xStep, xFinal)
End Function

Public Function stub_sqlite3_create_function_v2(ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xFunc As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr, ByVal xDestroy As LongPtr) As Long
    stub_sqlite3_create_function_v2 = sqlite3_create_function_v2(db, zFunctionName, nArg, eTextRep, pApp, xFunc, xStep, xFinal, xDestroy)
End Function

Public Function stub_sqlite3_create_function16(ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xFunc As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr) As Long
    stub_sqlite3_create_function16 = sqlite3_create_function16(db, zFunctionName, nArg, eTextRep, pApp, xFunc, xStep, xFinal)
End Function

Public Function stub_sqlite3_create_module(ByVal db As LongPtr, ByVal zName As LongPtr, ByVal p As LongPtr, ByVal pClientData As LongPtr) As Long
    stub_sqlite3_create_module = sqlite3_create_module(db, zName, p, pClientData)
End Function

Public Function stub_sqlite3_create_module_v2(ByVal db As LongPtr, ByVal zName As LongPtr, ByVal p As LongPtr, ByVal pClientData As LongPtr, ByVal xDestroy As LongPtr) As Long
    stub_sqlite3_create_module_v2 = sqlite3_create_module_v2(db, zName, p, pClientData, xDestroy)
End Function

Public Function stub_sqlite3_create_window_function(ByVal db As LongPtr, ByVal zFunctionName As LongPtr, ByVal nArg As Long, ByVal eTextRep As Long, ByVal pApp As LongPtr, ByVal xStep As LongPtr, ByVal xFinal As LongPtr, ByVal xValue As LongPtr, ByVal xInverse As LongPtr, ByVal xDestroy As LongPtr) As Long
    stub_sqlite3_create_window_function = sqlite3_create_window_function(db, zFunctionName, nArg, eTextRep, pApp, xStep, xFinal, xValue, xInverse, xDestroy)
End Function

Public Function stub_sqlite3_data_count(ByVal pStmt As LongPtr) As Long
    stub_sqlite3_data_count = sqlite3_data_count(pStmt)
End Function

Public Function stub_sqlite3_database_file_object(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_database_file_object = sqlite3_database_file_object(p1)
End Function

Public Function stub_sqlite3_db_cacheflush(ByVal p1 As LongPtr) As Long
    stub_sqlite3_db_cacheflush = sqlite3_db_cacheflush(p1)
End Function

Public Function stub_sqlite3_db_filename(ByVal db As LongPtr, ByVal zDbName As LongPtr) As LongPtr
    stub_sqlite3_db_filename = sqlite3_db_filename(db, zDbName)
End Function

Public Function stub_sqlite3_db_handle(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_db_handle = sqlite3_db_handle(p1)
End Function

Public Function stub_sqlite3_db_mutex(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_db_mutex = sqlite3_db_mutex(p1)
End Function

Public Function stub_sqlite3_db_name(ByVal db As LongPtr, ByVal N As Long) As LongPtr
    stub_sqlite3_db_name = sqlite3_db_name(db, N)
End Function

Public Function stub_sqlite3_db_readonly(ByVal db As LongPtr, ByVal zDbName As LongPtr) As Long
    stub_sqlite3_db_readonly = sqlite3_db_readonly(db, zDbName)
End Function

Public Function stub_sqlite3_db_release_memory(ByVal p1 As LongPtr) As Long
    stub_sqlite3_db_release_memory = sqlite3_db_release_memory(p1)
End Function

Public Function stub_sqlite3_db_status(ByVal p1 As LongPtr, ByVal op As Long, ByVal pCur As LongPtr, ByVal pHiwtr As LongPtr, ByVal resetFlg As Long) As Long
    stub_sqlite3_db_status = sqlite3_db_status(p1, op, pCur, pHiwtr, resetFlg)
End Function

Public Function stub_sqlite3_db_status64(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal p3 As LongPtr, ByVal p4 As LongPtr, ByVal p5 As Long) As Long
    stub_sqlite3_db_status64 = sqlite3_db_status64(p1, p2, p3, p4, p5)
End Function

Public Function stub_sqlite3_declare_vtab(ByVal p1 As LongPtr, ByVal zSQL As LongPtr) As Long
    stub_sqlite3_declare_vtab = sqlite3_declare_vtab(p1, zSQL)
End Function

#If Win64 Then
Public Function stub_sqlite3_deserialize(ByVal db As LongPtr, ByVal zSchema As LongPtr, ByVal pData As LongPtr, ByVal szDb As LongLong, ByVal szBuf As LongLong, ByVal mFlags As Long) As Long
    stub_sqlite3_deserialize = sqlite3_deserialize(db, zSchema, pData, szDb, szBuf, mFlags)
End Function
#Else
Public Function stub_sqlite3_deserialize(ByVal db As LongPtr, ByVal zSchema As LongPtr, ByVal pData As LongPtr, ByVal szDb As Currency, ByVal szBuf As Currency, ByVal mFlags As Long) As Long
    stub_sqlite3_deserialize = sqlite3_deserialize(db, zSchema, pData, szDb, szBuf, mFlags)
End Function
#End If

Public Function stub_sqlite3_drop_modules(ByVal db As LongPtr, ByVal azKeep As LongPtr) As Long
    stub_sqlite3_drop_modules = sqlite3_drop_modules(db, azKeep)
End Function

Public Function stub_sqlite3_enable_load_extension(ByVal db As LongPtr, ByVal onoff As Long) As Long
    stub_sqlite3_enable_load_extension = sqlite3_enable_load_extension(db, onoff)
End Function

Public Function stub_sqlite3_enable_shared_cache(ByVal p1 As Long) As Long
    stub_sqlite3_enable_shared_cache = sqlite3_enable_shared_cache(p1)
End Function

Public Function stub_sqlite3_errcode(ByVal db As LongPtr) As Long
    stub_sqlite3_errcode = sqlite3_errcode(db)
End Function

Public Function stub_sqlite3_errmsg(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_errmsg = sqlite3_errmsg(p1)
End Function

Public Function stub_sqlite3_errmsg16(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_errmsg16 = sqlite3_errmsg16(p1)
End Function

Public Function stub_sqlite3_error_offset(ByVal db As LongPtr) As Long
    stub_sqlite3_error_offset = sqlite3_error_offset(db)
End Function

Public Function stub_sqlite3_errstr(ByVal p1 As Long) As LongPtr
    stub_sqlite3_errstr = sqlite3_errstr(p1)
End Function

Public Function stub_sqlite3_exec(ByVal p1 As LongPtr, ByVal sql As LongPtr, ByVal callback As LongPtr, ByVal p4 As LongPtr, ByVal errmsg As LongPtr) As Long
    stub_sqlite3_exec = sqlite3_exec(p1, sql, callback, p4, errmsg)
End Function

Public Function stub_sqlite3_expanded_sql(ByVal pStmt As LongPtr) As LongPtr
    stub_sqlite3_expanded_sql = sqlite3_expanded_sql(pStmt)
End Function

Public Function stub_sqlite3_extended_errcode(ByVal db As LongPtr) As Long
    stub_sqlite3_extended_errcode = sqlite3_extended_errcode(db)
End Function

Public Function stub_sqlite3_extended_result_codes(ByVal p1 As LongPtr, ByVal onoff As Long) As Long
    stub_sqlite3_extended_result_codes = sqlite3_extended_result_codes(p1, onoff)
End Function

Public Function stub_sqlite3_file_control(ByVal p1 As LongPtr, ByVal zDbName As LongPtr, ByVal op As Long, ByVal p4 As LongPtr) As Long
    stub_sqlite3_file_control = sqlite3_file_control(p1, zDbName, op, p4)
End Function

Public Function stub_sqlite3_filename_database(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_filename_database = sqlite3_filename_database(p1)
End Function

Public Function stub_sqlite3_filename_journal(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_filename_journal = sqlite3_filename_journal(p1)
End Function

Public Function stub_sqlite3_filename_wal(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_filename_wal = sqlite3_filename_wal(p1)
End Function

Public Function stub_sqlite3_finalize(ByVal pStmt As LongPtr) As Long
    stub_sqlite3_finalize = sqlite3_finalize(pStmt)
End Function

Public Sub stub_sqlite3_free(ByVal p1 As LongPtr)
    sqlite3_free p1
End Sub

Public Sub stub_sqlite3_free_filename(ByVal p1 As LongPtr)
    sqlite3_free_filename p1
End Sub

Public Sub stub_sqlite3_free_table(ByVal result As LongPtr)
    sqlite3_free_table result
End Sub

Public Function stub_sqlite3_get_autocommit(ByVal p1 As LongPtr) As Long
    stub_sqlite3_get_autocommit = sqlite3_get_autocommit(p1)
End Function

Public Function stub_sqlite3_get_auxdata(ByVal p1 As LongPtr, ByVal N As Long) As LongPtr
    stub_sqlite3_get_auxdata = sqlite3_get_auxdata(p1, N)
End Function

Public Function stub_sqlite3_get_clientdata(ByVal p1 As LongPtr, ByVal p2 As LongPtr) As LongPtr
    stub_sqlite3_get_clientdata = sqlite3_get_clientdata(p1, p2)
End Function

Public Function stub_sqlite3_get_table(ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal pazResult As LongPtr, ByVal pnRow As LongPtr, ByVal pnColumn As LongPtr, ByVal pzErrmsg As LongPtr) As Long
    stub_sqlite3_get_table = sqlite3_get_table(db, zSql, pazResult, pnRow, pnColumn, pzErrmsg)
End Function

#If Win64 Then
Public Function stub_sqlite3_hard_heap_limit64(ByVal N As LongLong) As LongLong
    stub_sqlite3_hard_heap_limit64 = sqlite3_hard_heap_limit64(N)
End Function
#Else
Public Function stub_sqlite3_hard_heap_limit64(ByVal N As Currency) As Currency
    stub_sqlite3_hard_heap_limit64 = sqlite3_hard_heap_limit64(N)
End Function
#End If

Public Function stub_sqlite3_initialize() As Long
    stub_sqlite3_initialize = sqlite3_initialize()
End Function

Public Sub stub_sqlite3_interrupt(ByVal p1 As LongPtr)
    sqlite3_interrupt p1
End Sub

Public Function stub_sqlite3_is_interrupted(ByVal p1 As LongPtr) As Long
    stub_sqlite3_is_interrupted = sqlite3_is_interrupted(p1)
End Function

Public Function stub_sqlite3_keyword_check(ByVal p1 As LongPtr, ByVal p2 As Long) As Long
    stub_sqlite3_keyword_check = sqlite3_keyword_check(p1, p2)
End Function

Public Function stub_sqlite3_keyword_count() As Long
    stub_sqlite3_keyword_count = sqlite3_keyword_count()
End Function

Public Function stub_sqlite3_keyword_name(ByVal p1 As Long, ByVal p2 As LongPtr, ByVal p3 As LongPtr) As Long
    stub_sqlite3_keyword_name = sqlite3_keyword_name(p1, p2, p3)
End Function

#If Win64 Then
Public Function stub_sqlite3_last_insert_rowid(ByVal p1 As LongPtr) As LongLong
    stub_sqlite3_last_insert_rowid = sqlite3_last_insert_rowid(p1)
End Function
#Else
Public Function stub_sqlite3_last_insert_rowid(ByVal p1 As LongPtr) As Currency
    stub_sqlite3_last_insert_rowid = sqlite3_last_insert_rowid(p1)
End Function
#End If

Public Function stub_sqlite3_libversion() As LongPtr
    stub_sqlite3_libversion = sqlite3_libversion()
End Function

Public Function stub_sqlite3_libversion_number() As Long
    stub_sqlite3_libversion_number = sqlite3_libversion_number()
End Function

Public Function stub_sqlite3_limit(ByVal p1 As LongPtr, ByVal id As Long, ByVal newVal As Long) As Long
    stub_sqlite3_limit = sqlite3_limit(p1, id, newVal)
End Function

Public Function stub_sqlite3_load_extension(ByVal db As LongPtr, ByVal zFile As LongPtr, ByVal zProc As LongPtr, ByVal pzErrMsg As LongPtr) As Long
    stub_sqlite3_load_extension = sqlite3_load_extension(db, zFile, zProc, pzErrMsg)
End Function

Public Function stub_sqlite3_malloc(ByVal p1 As Long) As LongPtr
    stub_sqlite3_malloc = sqlite3_malloc(p1)
End Function

#If Win64 Then
Public Function stub_sqlite3_malloc64(ByVal p1 As LongLong) As LongPtr
    stub_sqlite3_malloc64 = sqlite3_malloc64(p1)
End Function
#Else
Public Function stub_sqlite3_malloc64(ByVal p1 As Currency) As LongPtr
    stub_sqlite3_malloc64 = sqlite3_malloc64(p1)
End Function
#End If

#If Win64 Then
Public Function stub_sqlite3_memory_highwater(ByVal resetFlag As Long) As LongLong
    stub_sqlite3_memory_highwater = sqlite3_memory_highwater(resetFlag)
End Function
#Else
Public Function stub_sqlite3_memory_highwater(ByVal resetFlag As Long) As Currency
    stub_sqlite3_memory_highwater = sqlite3_memory_highwater(resetFlag)
End Function
#End If

#If Win64 Then
Public Function stub_sqlite3_memory_used() As LongLong
    stub_sqlite3_memory_used = sqlite3_memory_used()
End Function
#Else
Public Function stub_sqlite3_memory_used() As Currency
    stub_sqlite3_memory_used = sqlite3_memory_used()
End Function
#End If

#If Win64 Then
Public Function stub_sqlite3_msize(ByVal p1 As LongPtr) As LongLong
    stub_sqlite3_msize = sqlite3_msize(p1)
End Function
#Else
Public Function stub_sqlite3_msize(ByVal p1 As LongPtr) As Currency
    stub_sqlite3_msize = sqlite3_msize(p1)
End Function
#End If

Public Function stub_sqlite3_mutex_alloc(ByVal p1 As Long) As LongPtr
    stub_sqlite3_mutex_alloc = sqlite3_mutex_alloc(p1)
End Function

Public Sub stub_sqlite3_mutex_enter(ByVal p1 As LongPtr)
    sqlite3_mutex_enter p1
End Sub

Public Sub stub_sqlite3_mutex_free(ByVal p1 As LongPtr)
    sqlite3_mutex_free p1
End Sub

Public Sub stub_sqlite3_mutex_leave(ByVal p1 As LongPtr)
    sqlite3_mutex_leave p1
End Sub

Public Function stub_sqlite3_mutex_try(ByVal p1 As LongPtr) As Long
    stub_sqlite3_mutex_try = sqlite3_mutex_try(p1)
End Function

Public Function stub_sqlite3_next_stmt(ByVal pDb As LongPtr, ByVal pStmt As LongPtr) As LongPtr
    stub_sqlite3_next_stmt = sqlite3_next_stmt(pDb, pStmt)
End Function

Public Function stub_sqlite3_open(ByVal filename As LongPtr, ByVal ppDb As LongPtr) As Long
    stub_sqlite3_open = sqlite3_open(filename, ppDb)
End Function

Public Function stub_sqlite3_open_v2(ByVal filename As LongPtr, ByVal ppDb As LongPtr, ByVal dwFlags As Long, ByVal zVfs As LongPtr) As Long
    stub_sqlite3_open_v2 = sqlite3_open_v2(filename, ppDb, dwFlags, zVfs)
End Function

Public Function stub_sqlite3_open16(ByVal filename As LongPtr, ByVal ppDb As LongPtr) As Long
    stub_sqlite3_open16 = sqlite3_open16(filename, ppDb)
End Function

Public Function stub_sqlite3_os_end() As Long
    stub_sqlite3_os_end = sqlite3_os_end()
End Function

Public Function stub_sqlite3_os_init() As Long
    stub_sqlite3_os_init = sqlite3_os_init()
End Function

Public Function stub_sqlite3_overload_function(ByVal p1 As LongPtr, ByVal zFuncName As LongPtr, ByVal nArg As Long) As Long
    stub_sqlite3_overload_function = sqlite3_overload_function(p1, zFuncName, nArg)
End Function

Public Function stub_sqlite3_prepare(ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
    stub_sqlite3_prepare = sqlite3_prepare(db, zSql, nByte, ppStmt, pzTail)
End Function

Public Function stub_sqlite3_prepare_v2(ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
    stub_sqlite3_prepare_v2 = sqlite3_prepare_v2(db, zSql, nByte, ppStmt, pzTail)
End Function

Public Function stub_sqlite3_prepare_v3(ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal prepFlags As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
    stub_sqlite3_prepare_v3 = sqlite3_prepare_v3(db, zSql, nByte, prepFlags, ppStmt, pzTail)
End Function

Public Function stub_sqlite3_prepare16(ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
    stub_sqlite3_prepare16 = sqlite3_prepare16(db, zSql, nByte, ppStmt, pzTail)
End Function

Public Function stub_sqlite3_prepare16_v2(ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
    stub_sqlite3_prepare16_v2 = sqlite3_prepare16_v2(db, zSql, nByte, ppStmt, pzTail)
End Function

Public Function stub_sqlite3_prepare16_v3(ByVal db As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByVal prepFlags As Long, ByVal ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
    stub_sqlite3_prepare16_v3 = sqlite3_prepare16_v3(db, zSql, nByte, prepFlags, ppStmt, pzTail)
End Function

Public Sub stub_sqlite3_progress_handler(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal cb3 As LongPtr, ByVal p4 As LongPtr)
    sqlite3_progress_handler p1, p2, cb3, p4
End Sub

Public Sub stub_sqlite3_randomness(ByVal N As Long, ByVal P As LongPtr)
    sqlite3_randomness N, P
End Sub

Public Function stub_sqlite3_realloc(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_realloc = sqlite3_realloc(p1, p2)
End Function

#If Win64 Then
Public Function stub_sqlite3_realloc64(ByVal p1 As LongPtr, ByVal p2 As LongLong) As LongPtr
    stub_sqlite3_realloc64 = sqlite3_realloc64(p1, p2)
End Function
#Else
Public Function stub_sqlite3_realloc64(ByVal p1 As LongPtr, ByVal p2 As Currency) As LongPtr
    stub_sqlite3_realloc64 = sqlite3_realloc64(p1, p2)
End Function
#End If

Public Function stub_sqlite3_release_memory(ByVal p1 As Long) As Long
    stub_sqlite3_release_memory = sqlite3_release_memory(p1)
End Function

Public Function stub_sqlite3_reset(ByVal pStmt As LongPtr) As Long
    stub_sqlite3_reset = sqlite3_reset(pStmt)
End Function

Public Sub stub_sqlite3_reset_auto_extension()
    sqlite3_reset_auto_extension
End Sub

Public Sub stub_sqlite3_result_blob(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
    sqlite3_result_blob p1, p2, p3, cb4
End Sub

#If Win64 Then
Public Sub stub_sqlite3_result_blob64(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongLong, ByVal cb4 As LongPtr)
    sqlite3_result_blob64 p1, p2, p3, cb4
End Sub
#Else
Public Sub stub_sqlite3_result_blob64(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Currency, ByVal cb4 As LongPtr)
    sqlite3_result_blob64 p1, p2, p3, cb4
End Sub
#End If

Public Sub stub_sqlite3_result_double(ByVal p1 As LongPtr, ByVal p2 As Double)
    sqlite3_result_double p1, p2
End Sub

Public Sub stub_sqlite3_result_error(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long)
    sqlite3_result_error p1, p2, p3
End Sub

Public Sub stub_sqlite3_result_error_code(ByVal p1 As LongPtr, ByVal p2 As Long)
    sqlite3_result_error_code p1, p2
End Sub

Public Sub stub_sqlite3_result_error_nomem(ByVal p1 As LongPtr)
    sqlite3_result_error_nomem p1
End Sub

Public Sub stub_sqlite3_result_error_toobig(ByVal p1 As LongPtr)
    sqlite3_result_error_toobig p1
End Sub

Public Sub stub_sqlite3_result_error16(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long)
    sqlite3_result_error16 p1, p2, p3
End Sub

Public Sub stub_sqlite3_result_int(ByVal p1 As LongPtr, ByVal p2 As Long)
    sqlite3_result_int p1, p2
End Sub

#If Win64 Then
Public Sub stub_sqlite3_result_int64(ByVal p1 As LongPtr, ByVal p2 As LongLong)
    sqlite3_result_int64 p1, p2
End Sub
#Else
Public Sub stub_sqlite3_result_int64(ByVal p1 As LongPtr, ByVal p2 As Currency)
    sqlite3_result_int64 p1, p2
End Sub
#End If

Public Sub stub_sqlite3_result_null(ByVal p1 As LongPtr)
    sqlite3_result_null p1
End Sub

Public Sub stub_sqlite3_result_pointer(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongPtr, ByVal cb4 As LongPtr)
    sqlite3_result_pointer p1, p2, p3, cb4
End Sub

Public Sub stub_sqlite3_result_subtype(ByVal p1 As LongPtr, ByVal p2 As Long)
    sqlite3_result_subtype p1, p2
End Sub

Public Sub stub_sqlite3_result_text(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
    sqlite3_result_text p1, p2, p3, cb4
End Sub

Public Sub stub_sqlite3_result_text16(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
    sqlite3_result_text16 p1, p2, p3, cb4
End Sub

Public Sub stub_sqlite3_result_text16be(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
    sqlite3_result_text16be p1, p2, p3, cb4
End Sub

Public Sub stub_sqlite3_result_text16le(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long, ByVal cb4 As LongPtr)
    sqlite3_result_text16le p1, p2, p3, cb4
End Sub

#If Win64 Then
Public Sub stub_sqlite3_result_text64(ByVal p1 As LongPtr, ByVal z As LongPtr, ByVal n As LongLong, ByVal cb4 As LongPtr, ByVal encoding As Long)
    sqlite3_result_text64 p1, z, n, cb4, encoding
End Sub
#Else
Public Sub stub_sqlite3_result_text64(ByVal p1 As LongPtr, ByVal z As LongPtr, ByVal n As Currency, ByVal cb4 As LongPtr, ByVal encoding As Long)
    sqlite3_result_text64 p1, z, n, cb4, encoding
End Sub
#End If

Public Sub stub_sqlite3_result_value(ByVal p1 As LongPtr, ByVal p2 As LongPtr)
    sqlite3_result_value p1, p2
End Sub

Public Sub stub_sqlite3_result_zeroblob(ByVal p1 As LongPtr, ByVal n As Long)
    sqlite3_result_zeroblob p1, n
End Sub

#If Win64 Then
Public Function stub_sqlite3_result_zeroblob64(ByVal p1 As LongPtr, ByVal n As LongLong) As Long
    stub_sqlite3_result_zeroblob64 = sqlite3_result_zeroblob64(p1, n)
End Function
#Else
Public Function stub_sqlite3_result_zeroblob64(ByVal p1 As LongPtr, ByVal n As Currency) As Long
    stub_sqlite3_result_zeroblob64 = sqlite3_result_zeroblob64(p1, n)
End Function
#End If

Public Function stub_sqlite3_rollback_hook(ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
    stub_sqlite3_rollback_hook = sqlite3_rollback_hook(p1, cb2, p3)
End Function

Public Function stub_sqlite3_rtree_geometry_callback(ByVal db As LongPtr, ByVal zGeom As LongPtr, ByVal xGeom As LongPtr, ByVal pContext As LongPtr) As Long
    stub_sqlite3_rtree_geometry_callback = sqlite3_rtree_geometry_callback(db, zGeom, xGeom, pContext)
End Function

Public Function stub_sqlite3_rtree_query_callback(ByVal db As LongPtr, ByVal zQueryFunc As LongPtr, ByVal xQueryFunc As LongPtr, ByVal pContext As LongPtr, ByVal xDestructor As LongPtr) As Long
    stub_sqlite3_rtree_query_callback = sqlite3_rtree_query_callback(db, zQueryFunc, xQueryFunc, pContext, xDestructor)
End Function

Public Function stub_sqlite3_serialize(ByVal db As LongPtr, ByVal zSchema As LongPtr, ByVal piSize As LongPtr, ByVal mFlags As Long) As LongPtr
    stub_sqlite3_serialize = sqlite3_serialize(db, zSchema, piSize, mFlags)
End Function

Public Function stub_sqlite3_set_authorizer(ByVal p1 As LongPtr, ByVal xAuth As LongPtr, ByVal pUserData As LongPtr) As Long
    stub_sqlite3_set_authorizer = sqlite3_set_authorizer(p1, xAuth, pUserData)
End Function

Public Sub stub_sqlite3_set_auxdata(ByVal p1 As LongPtr, ByVal N As Long, ByVal p3 As LongPtr, ByVal cb4 As LongPtr)
    sqlite3_set_auxdata p1, N, p3, cb4
End Sub

Public Function stub_sqlite3_set_clientdata(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongPtr, ByVal cb4 As LongPtr) As Long
    stub_sqlite3_set_clientdata = sqlite3_set_clientdata(p1, p2, p3, cb4)
End Function

Public Function stub_sqlite3_set_errmsg(ByVal db As LongPtr, ByVal errcode As Long, ByVal zErrMsg As LongPtr) As Long
    stub_sqlite3_set_errmsg = sqlite3_set_errmsg(db, errcode, zErrMsg)
End Function

#If Win64 Then
Public Sub stub_sqlite3_set_last_insert_rowid(ByVal p1 As LongPtr, ByVal p2 As LongLong)
    sqlite3_set_last_insert_rowid p1, p2
End Sub
#Else
Public Sub stub_sqlite3_set_last_insert_rowid(ByVal p1 As LongPtr, ByVal p2 As Currency)
    sqlite3_set_last_insert_rowid p1, p2
End Sub
#End If

Public Function stub_sqlite3_setlk_timeout(ByVal p1 As LongPtr, ByVal ms As Long, ByVal dwFlags As Long) As Long
    stub_sqlite3_setlk_timeout = sqlite3_setlk_timeout(p1, ms, dwFlags)
End Function

Public Function stub_sqlite3_shutdown() As Long
    stub_sqlite3_shutdown = sqlite3_shutdown()
End Function

Public Function stub_sqlite3_sleep(ByVal p1 As Long) As Long
    stub_sqlite3_sleep = sqlite3_sleep(p1)
End Function

#If Win64 Then
Public Function stub_sqlite3_soft_heap_limit64(ByVal N As LongLong) As LongLong
    stub_sqlite3_soft_heap_limit64 = sqlite3_soft_heap_limit64(N)
End Function
#Else
Public Function stub_sqlite3_soft_heap_limit64(ByVal N As Currency) As Currency
    stub_sqlite3_soft_heap_limit64 = sqlite3_soft_heap_limit64(N)
End Function
#End If

Public Function stub_sqlite3_sourceid() As LongPtr
    stub_sqlite3_sourceid = sqlite3_sourceid()
End Function

Public Function stub_sqlite3_sql(ByVal pStmt As LongPtr) As LongPtr
    stub_sqlite3_sql = sqlite3_sql(pStmt)
End Function

Public Function stub_sqlite3_status(ByVal op As Long, ByVal pCurrent As LongPtr, ByVal pHighwater As LongPtr, ByVal resetFlag As Long) As Long
    stub_sqlite3_status = sqlite3_status(op, pCurrent, pHighwater, resetFlag)
End Function

Public Function stub_sqlite3_status64(ByVal op As Long, ByVal pCurrent As LongPtr, ByVal pHighwater As LongPtr, ByVal resetFlag As Long) As Long
    stub_sqlite3_status64 = sqlite3_status64(op, pCurrent, pHighwater, resetFlag)
End Function

Public Function stub_sqlite3_step(ByVal p1 As LongPtr) As Long
    stub_sqlite3_step = sqlite3_step(p1)
End Function

Public Function stub_sqlite3_stmt_busy(ByVal p1 As LongPtr) As Long
    stub_sqlite3_stmt_busy = sqlite3_stmt_busy(p1)
End Function

Public Function stub_sqlite3_stmt_explain(ByVal pStmt As LongPtr, ByVal eMode As Long) As Long
    stub_sqlite3_stmt_explain = sqlite3_stmt_explain(pStmt, eMode)
End Function

Public Function stub_sqlite3_stmt_isexplain(ByVal pStmt As LongPtr) As Long
    stub_sqlite3_stmt_isexplain = sqlite3_stmt_isexplain(pStmt)
End Function

Public Function stub_sqlite3_stmt_readonly(ByVal pStmt As LongPtr) As Long
    stub_sqlite3_stmt_readonly = sqlite3_stmt_readonly(pStmt)
End Function

Public Function stub_sqlite3_stmt_status(ByVal p1 As LongPtr, ByVal op As Long, ByVal resetFlg As Long) As Long
    stub_sqlite3_stmt_status = sqlite3_stmt_status(p1, op, resetFlg)
End Function

Public Sub stub_sqlite3_str_append(ByVal p1 As LongPtr, ByVal zIn As LongPtr, ByVal N As Long)
    sqlite3_str_append p1, zIn, N
End Sub

Public Sub stub_sqlite3_str_appendall(ByVal p1 As LongPtr, ByVal zIn As LongPtr)
    sqlite3_str_appendall p1, zIn
End Sub

Public Sub stub_sqlite3_str_appendchar(ByVal p1 As LongPtr, ByVal N As Long, ByVal C As Long)
    sqlite3_str_appendchar p1, N, C
End Sub

Public Function stub_sqlite3_str_errcode(ByVal p1 As LongPtr) As Long
    stub_sqlite3_str_errcode = sqlite3_str_errcode(p1)
End Function

Public Function stub_sqlite3_str_finish(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_str_finish = sqlite3_str_finish(p1)
End Function

Public Function stub_sqlite3_str_length(ByVal p1 As LongPtr) As Long
    stub_sqlite3_str_length = sqlite3_str_length(p1)
End Function

Public Function stub_sqlite3_str_new(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_str_new = sqlite3_str_new(p1)
End Function

Public Sub stub_sqlite3_str_reset(ByVal p1 As LongPtr)
    sqlite3_str_reset p1
End Sub

Public Function stub_sqlite3_str_value(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_str_value = sqlite3_str_value(p1)
End Function

Public Function stub_sqlite3_strglob(ByVal zGlob As LongPtr, ByVal zStr As LongPtr) As Long
    stub_sqlite3_strglob = sqlite3_strglob(zGlob, zStr)
End Function

Public Function stub_sqlite3_stricmp(ByVal p1 As LongPtr, ByVal p2 As LongPtr) As Long
    stub_sqlite3_stricmp = sqlite3_stricmp(p1, p2)
End Function

Public Function stub_sqlite3_strlike(ByVal zGlob As LongPtr, ByVal zStr As LongPtr, ByVal cEsc As Long) As Long
    stub_sqlite3_strlike = sqlite3_strlike(zGlob, zStr, cEsc)
End Function

Public Function stub_sqlite3_strnicmp(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Long) As Long
    stub_sqlite3_strnicmp = sqlite3_strnicmp(p1, p2, p3)
End Function

Public Function stub_sqlite3_system_errno(ByVal p1 As LongPtr) As Long
    stub_sqlite3_system_errno = sqlite3_system_errno(p1)
End Function

Public Function stub_sqlite3_table_column_metadata(ByVal db As LongPtr, ByVal zDbName As LongPtr, ByVal zTableName As LongPtr, ByVal zColumnName As LongPtr, ByVal pzDataType As LongPtr, ByVal pzCollSeq As LongPtr, ByVal pNotNull As LongPtr, ByVal pPrimaryKey As LongPtr, ByVal pAutoinc As LongPtr) As Long
    stub_sqlite3_table_column_metadata = sqlite3_table_column_metadata(db, zDbName, zTableName, zColumnName, pzDataType, pzCollSeq, pNotNull, pPrimaryKey, pAutoinc)
End Function

Public Function stub_sqlite3_threadsafe() As Long
    stub_sqlite3_threadsafe = sqlite3_threadsafe()
End Function

Public Function stub_sqlite3_total_changes(ByVal p1 As LongPtr) As Long
    stub_sqlite3_total_changes = sqlite3_total_changes(p1)
End Function

#If Win64 Then
Public Function stub_sqlite3_total_changes64(ByVal p1 As LongPtr) As LongLong
    stub_sqlite3_total_changes64 = sqlite3_total_changes64(p1)
End Function
#Else
Public Function stub_sqlite3_total_changes64(ByVal p1 As LongPtr) As Currency
    stub_sqlite3_total_changes64 = sqlite3_total_changes64(p1)
End Function
#End If

Public Function stub_sqlite3_trace_v2(ByVal p1 As LongPtr, ByVal uMask As Long, ByVal xCallback As LongPtr, ByVal pCtx As LongPtr) As Long
    stub_sqlite3_trace_v2 = sqlite3_trace_v2(p1, uMask, xCallback, pCtx)
End Function

Public Function stub_sqlite3_txn_state(ByVal p1 As LongPtr, ByVal zSchema As LongPtr) As Long
    stub_sqlite3_txn_state = sqlite3_txn_state(p1, zSchema)
End Function

Public Function stub_sqlite3_update_hook(ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
    stub_sqlite3_update_hook = sqlite3_update_hook(p1, cb2, p3)
End Function

Public Function stub_sqlite3_uri_boolean(ByVal z As LongPtr, ByVal zParam As LongPtr, ByVal bDefault As Long) As Long
    stub_sqlite3_uri_boolean = sqlite3_uri_boolean(z, zParam, bDefault)
End Function

#If Win64 Then
Public Function stub_sqlite3_uri_int64(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As LongLong) As LongLong
    stub_sqlite3_uri_int64 = sqlite3_uri_int64(p1, p2, p3)
End Function
#Else
Public Function stub_sqlite3_uri_int64(ByVal p1 As LongPtr, ByVal p2 As LongPtr, ByVal p3 As Currency) As Currency
    stub_sqlite3_uri_int64 = sqlite3_uri_int64(p1, p2, p3)
End Function
#End If

Public Function stub_sqlite3_uri_key(ByVal z As LongPtr, ByVal N As Long) As LongPtr
    stub_sqlite3_uri_key = sqlite3_uri_key(z, N)
End Function

Public Function stub_sqlite3_uri_parameter(ByVal z As LongPtr, ByVal zParam As LongPtr) As LongPtr
    stub_sqlite3_uri_parameter = sqlite3_uri_parameter(z, zParam)
End Function

Public Function stub_sqlite3_user_data(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_user_data = sqlite3_user_data(p1)
End Function

Public Function stub_sqlite3_value_blob(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_value_blob = sqlite3_value_blob(p1)
End Function

Public Function stub_sqlite3_value_bytes(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_bytes = sqlite3_value_bytes(p1)
End Function

Public Function stub_sqlite3_value_bytes16(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_bytes16 = sqlite3_value_bytes16(p1)
End Function

Public Function stub_sqlite3_value_double(ByVal p1 As LongPtr) As Double
    stub_sqlite3_value_double = sqlite3_value_double(p1)
End Function

Public Function stub_sqlite3_value_dup(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_value_dup = sqlite3_value_dup(p1)
End Function

Public Function stub_sqlite3_value_encoding(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_encoding = sqlite3_value_encoding(p1)
End Function

Public Sub stub_sqlite3_value_free(ByVal p1 As LongPtr)
    sqlite3_value_free p1
End Sub

Public Function stub_sqlite3_value_frombind(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_frombind = sqlite3_value_frombind(p1)
End Function

Public Function stub_sqlite3_value_int(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_int = sqlite3_value_int(p1)
End Function

#If Win64 Then
Public Function stub_sqlite3_value_int64(ByVal p1 As LongPtr) As LongLong
    stub_sqlite3_value_int64 = sqlite3_value_int64(p1)
End Function
#Else
Public Function stub_sqlite3_value_int64(ByVal p1 As LongPtr) As Currency
    stub_sqlite3_value_int64 = sqlite3_value_int64(p1)
End Function
#End If

Public Function stub_sqlite3_value_nochange(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_nochange = sqlite3_value_nochange(p1)
End Function

Public Function stub_sqlite3_value_numeric_type(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_numeric_type = sqlite3_value_numeric_type(p1)
End Function

Public Function stub_sqlite3_value_pointer(ByVal p1 As LongPtr, ByVal p2 As LongPtr) As LongPtr
    stub_sqlite3_value_pointer = sqlite3_value_pointer(p1, p2)
End Function

Public Function stub_sqlite3_value_subtype(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_subtype = sqlite3_value_subtype(p1)
End Function

Public Function stub_sqlite3_value_text(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_value_text = sqlite3_value_text(p1)
End Function

Public Function stub_sqlite3_value_text16(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_value_text16 = sqlite3_value_text16(p1)
End Function

Public Function stub_sqlite3_value_text16be(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_value_text16be = sqlite3_value_text16be(p1)
End Function

Public Function stub_sqlite3_value_text16le(ByVal p1 As LongPtr) As LongPtr
    stub_sqlite3_value_text16le = sqlite3_value_text16le(p1)
End Function

Public Function stub_sqlite3_value_type(ByVal p1 As LongPtr) As Long
    stub_sqlite3_value_type = sqlite3_value_type(p1)
End Function

Public Function stub_sqlite3_vfs_find(ByVal zVfsName As LongPtr) As LongPtr
    stub_sqlite3_vfs_find = sqlite3_vfs_find(zVfsName)
End Function

Public Function stub_sqlite3_vfs_register(ByVal p1 As LongPtr, ByVal makeDflt As Long) As Long
    stub_sqlite3_vfs_register = sqlite3_vfs_register(p1, makeDflt)
End Function

Public Function stub_sqlite3_vfs_unregister(ByVal p1 As LongPtr) As Long
    stub_sqlite3_vfs_unregister = sqlite3_vfs_unregister(p1)
End Function

Public Function stub_sqlite3_vtab_collation(ByVal p1 As LongPtr, ByVal p2 As Long) As LongPtr
    stub_sqlite3_vtab_collation = sqlite3_vtab_collation(p1, p2)
End Function

Public Function stub_sqlite3_vtab_distinct(ByVal p1 As LongPtr) As Long
    stub_sqlite3_vtab_distinct = sqlite3_vtab_distinct(p1)
End Function

Public Function stub_sqlite3_vtab_in(ByVal p1 As LongPtr, ByVal iCons As Long, ByVal bHandle As Long) As Long
    stub_sqlite3_vtab_in = sqlite3_vtab_in(p1, iCons, bHandle)
End Function

Public Function stub_sqlite3_vtab_in_first(ByVal pVal As LongPtr, ByVal ppOut As LongPtr) As Long
    stub_sqlite3_vtab_in_first = sqlite3_vtab_in_first(pVal, ppOut)
End Function

Public Function stub_sqlite3_vtab_in_next(ByVal pVal As LongPtr, ByVal ppOut As LongPtr) As Long
    stub_sqlite3_vtab_in_next = sqlite3_vtab_in_next(pVal, ppOut)
End Function

Public Function stub_sqlite3_vtab_nochange(ByVal p1 As LongPtr) As Long
    stub_sqlite3_vtab_nochange = sqlite3_vtab_nochange(p1)
End Function

Public Function stub_sqlite3_vtab_on_conflict(ByVal p1 As LongPtr) As Long
    stub_sqlite3_vtab_on_conflict = sqlite3_vtab_on_conflict(p1)
End Function

Public Function stub_sqlite3_vtab_rhs_value(ByVal p1 As LongPtr, ByVal p2 As Long, ByVal ppVal As LongPtr) As Long
    stub_sqlite3_vtab_rhs_value = sqlite3_vtab_rhs_value(p1, p2, ppVal)
End Function

Public Function stub_sqlite3_wal_autocheckpoint(ByVal db As LongPtr, ByVal N As Long) As Long
    stub_sqlite3_wal_autocheckpoint = sqlite3_wal_autocheckpoint(db, N)
End Function

Public Function stub_sqlite3_wal_checkpoint(ByVal db As LongPtr, ByVal zDb As LongPtr) As Long
    stub_sqlite3_wal_checkpoint = sqlite3_wal_checkpoint(db, zDb)
End Function

Public Function stub_sqlite3_wal_checkpoint_v2(ByVal db As LongPtr, ByVal zDb As LongPtr, ByVal eMode As Long, ByVal pnLog As LongPtr, ByVal pnCkpt As LongPtr) As Long
    stub_sqlite3_wal_checkpoint_v2 = sqlite3_wal_checkpoint_v2(db, zDb, eMode, pnLog, pnCkpt)
End Function

Public Function stub_sqlite3_wal_hook(ByVal p1 As LongPtr, ByVal cb2 As LongPtr, ByVal p3 As LongPtr) As LongPtr
    stub_sqlite3_wal_hook = sqlite3_wal_hook(p1, cb2, p3)
End Function

Public Function stub_sqlite3_win32_set_directory(ByVal vType As Long, ByVal zValue As LongPtr) As LongPtr
    stub_sqlite3_win32_set_directory = sqlite3_win32_set_directory(vType, zValue)
End Function

Public Function stub_sqlite3_win32_set_directory16(ByVal vType As Long, ByVal zValue As LongPtr) As Long
    stub_sqlite3_win32_set_directory16 = sqlite3_win32_set_directory16(vType, zValue)
End Function

Public Function stub_sqlite3_win32_set_directory8(ByVal vType As Long, ByVal zValue As LongPtr) As Long
    stub_sqlite3_win32_set_directory8 = sqlite3_win32_set_directory8(vType, zValue)
End Function

Public Function stub_sqlite3_regexp_init(ByVal db As LongPtr, ByVal pzErrMsg As LongPtr, ByVal pApi As LongPtr) As Long
    stub_sqlite3_regexp_init = sqlite3_regexp_init(db, pzErrMsg, pApi)
End Function

'--- CDecl / C-variadic exports (8) - intentionally NOT declared so the
'--- module stays pure StdCall for VB6 (x86) and tB (x86/x64). Do string
'--- formatting VB-side; these are not needed on the data-access path:
'---   sqlite3_config, sqlite3_db_config, sqlite3_log, sqlite3_mprintf, sqlite3_snprintf, sqlite3_str_appendf, sqlite3_test_control, sqlite3_vtab_config

'--- The following winsqlite3.dll exports are data symbols or internal
'--- helpers with no public prototype in sqlite3.h. Declare when needed:
'---   data:     sqlite3_version (char[]), sqlite3_temp_directory,
'---             sqlite3_data_directory, sqlite3_fts3_may_be_corrupt,
'---             sqlite3_unsupported_selecttrace
'---   internal: sqlite3_win32_is_nt, sqlite3_win32_sleep,
'---             sqlite3_win32_write_debug, sqlite3_win32_mbcs_to_utf8[_v2],
'---             sqlite3_win32_utf8_to_mbcs[_v2], sqlite3_win32_unicode_to_utf8,
'---             sqlite3_win32_utf8_to_unicode
