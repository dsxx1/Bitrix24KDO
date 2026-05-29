@echo off
cd /d C:\Users\abdullinvf\Bitrix24KDO
python bitrix_filler.py --file шаблон_сотрудники.xlsx --user-id 9472 --dry-run > test_output.txt 2>&1
echo DONE >> test_output.txt
