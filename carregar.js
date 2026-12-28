/* Carrega as bibliotecas da pasta vendor/ ou, se não existir, da raiz do repositório */
(function () {
  var libs = ["xlsx.full.min.js", "chart.umd.min.js", "chartjs-plugin-datalabels.min.js", "config.js", "app.js"];
  function load(i) {
    if (i >= libs.length) return;
    var name = libs[i], tries = /^(config|app)\.js$/.test(name) ? [name] : ["vendor/" + name, name];
    (function attempt(k) {
      var s = document.createElement("script"); s.src = tries[k] + (/^(config|app)/.test(name) ? "?v=" + Date.now() : "");
      s.onload = function () { load(i + 1); };
      s.onerror = function () {
        if (k + 1 < tries.length) attempt(k + 1);
        else document.getElementById("status").textContent = "Erro: não encontrei o arquivo " + name + " no repositório.";
      };
      document.body.appendChild(s);
    })(0);
  }
  load(0);
})();
