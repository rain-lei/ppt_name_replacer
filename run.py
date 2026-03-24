from app import app

if __name__ == '__main__':
    print("启动PPT奖状批量生成工具Web应用...")
    print("请在浏览器中访问 http://127.0.0.1:5000")
    app.run(host='127.0.0.1', port=5000, debug=True)