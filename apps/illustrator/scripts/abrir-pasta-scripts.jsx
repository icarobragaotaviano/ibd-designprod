/**
 * @ibd-id illustrator/abrir-pasta-scripts
 * @ibd-titulo Abrir pasta de scripts
 * @ibd-descricao Abre a pasta de scripts do Illustrator atual no Finder ou no Explorador de Arquivos.
 * @ibd-app illustrator
 * @ibd-versao 1.0.0
 * @ibd-tags scripts, pasta, instalação, Finder, Explorer
 */
#target illustrator

(function () {
    function idioma(nome) {
        return String(nome || "").replace(/-/g, "_").toLowerCase();
    }

    function abrir(pasta) {
        if (!pasta.execute()) {
            alert("Não foi possível abrir a pasta. Acesse o caminho manualmente:\n" + pasta.fsName);
        }
    }

    // O executável pode estar dentro de Support Files/Contents/Windows ou de um pacote .app.
    if (!app.path) {
        alert("O Illustrator não informou a pasta de instalação.");
        return;
    }
    var raiz = new Folder(app.path);
    var local = idioma(app.locale || $.locale);
    for (var nivel = 0; raiz && nivel <= 4; nivel++, raiz = raiz.parent) {
        var presets = new Folder(raiz.fullName + "/Presets");
        if (!presets.exists) continue;

        var idiomas = presets.getFiles() || [];
        var opcoes = [];
        for (var i = 0; i < idiomas.length; i++) {
            if (!(idiomas[i] instanceof Folder)) continue;
            var scripts = new Folder(idiomas[i].fullName + "/Scripts");
            if (!scripts.exists) continue;
            if (idioma(idiomas[i].name) === local) {
                abrir(scripts);
                return;
            }
            opcoes.push(scripts);
        }
        if (opcoes.length === 1) {
            abrir(opcoes[0]);
            return;
        }
        if (opcoes.length > 1) {
            var escolha = presets.selectDlg("Escolha a pasta Scripts do idioma desejado");
            if (escolha) abrir(escolha);
            return;
        }
        var direta = new Folder(presets.fullName + "/Scripts");
        if (direta.exists) {
            abrir(direta);
            return;
        }
    }
    alert("Pasta de scripts não encontrada. Procure Presets → idioma → Scripts na instalação do Illustrator:\n" + app.path.fsName);
}());
