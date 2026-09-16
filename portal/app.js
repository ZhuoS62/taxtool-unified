"use strict";

// 本机预览时把入口映射到现有本地服务；正式域名环境使用独立子域名。
const local = ["127.0.0.1", "localhost", "::1"].includes(window.location.hostname);
const localTargets = {
  card: "http://127.0.0.1:4173/",
  tax: "http://127.0.0.1:8090/",
  // 本机按实际服务端口连接；正式域名由 Nginx 按业务入口交叉转发。
  match: "http://127.0.0.1:8092/",
  recon: "http://127.0.0.1:8091/",
};
if (local) {
  document.querySelectorAll("[data-tool]").forEach((link) => {
    const target = localTargets[link.dataset.tool];
    if (target) link.href = target;
  });
}

document.querySelectorAll("[data-coming]").forEach((button) => {
  button.addEventListener("click", () => window.alert(button.dataset.coming));
});
