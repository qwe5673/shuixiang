// 质检入口配置。
// passwordSha256：访问密码的 SHA-256 十六进制摘要。留空表示暂未启用密码，输入任意内容即可进入质检。
//   生成方法（PowerShell）：
//   [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes('你的密码'))).Replace('-','').ToLower()
// sessionHours：登录后在当前浏览器标签页内保持多少小时，关闭标签页即失效。
// 注意：这是本机页面上的访问入口，只能防止误入，不能替代服务器端的权限控制。
window.FRAMEWORDS_QC_CONFIG = {
  passwordSha256: '',
  sessionHours: 8
};
