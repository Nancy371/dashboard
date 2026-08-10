@echo off
cd /d "%~dp0\..\.."
python -c "import ast; ast.parse(open('backend/app/services/update_service.py',encoding='utf-8').read()); print('update_service.py: OK')" > backend\tests\_u4_check_result.txt 2>&1
python -c "import ast; ast.parse(open('backend/app/services/data_service.py',encoding='utf-8').read()); print('data_service.py: OK')" >> backend\tests\_u4_check_result.txt 2>&1
python -c "import ast; ast.parse(open('backend/app/simple_server.py',encoding='utf-8').read()); print('simple_server.py: OK')" >> backend\tests\_u4_check_result.txt 2>&1
python -c "import ast; ast.parse(open('backend/tests/test_u4_snapshot_update_rollback.py',encoding='utf-8').read()); print('test_u4: OK')" >> backend\tests\_u4_check_result.txt 2>&1
echo DONE >> backend\tests\_u4_check_result.txt
