MN State Divorce Case Search Tool - GitHub Proxy Ready

Upload these files/folders to your GitHub repository:

1. MN_Schedule_Tool.py
2. MN INPUT.txt
3. requirements.txt
4. .github/workflows/mn_daily_run.yml

Manual test:
- Go to GitHub repository > Actions.
- Open "MN Daily Case Search".
- Click "Run workflow".
- After completion, open the latest run and download the artifact named "MN_State_Divorce_Case_Search_Output".

Schedule:
- The workflow is set for daily 10:30 AM Asia/Kolkata time.

Optional proxy setup:
1. Go to GitHub repo > Settings > Secrets and variables > Actions.
2. Click New repository secret.
3. Name: PROXY_SERVER
4. Value examples:
   http://123.45.67.89:8080
   https://123.45.67.89:8080
   socks5://123.45.67.89:1080

Important:
- Free proxies are not reliable for daily automation.
- If your proxy has username/password, Chrome may not always accept it directly.
- Best option for authenticated proxy: use proxy provider IP whitelist, then keep PROXY_SERVER as http://proxy_ip:proxy_port.
- If PROXY_SERVER is not set, the code runs normally without proxy.
