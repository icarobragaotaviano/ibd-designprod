/**
 * @ibd-id illustrator/remover-mascaras
 * @ibd-titulo Remover máscaras de recorte
 * @ibd-descricao Libera os recortes do documento e apaga os caminhos de máscara, preservando a arte e os grupos.
 * @ibd-icone ai-mascara-objeto
 * @ibd-app illustrator
 * @ibd-versao 1.0.0
 * @ibd-tags máscara, recorte, clipping mask, liberar, limpar
 */
#target illustrator

(function () {
    if (!app.documents.length) {
        alert("Abra um documento no Illustrator.");
        return;
    }

    function ehMascara(item) {
        if (item.typename === "PathItem") return item.clipping;
        if (item.typename === "CompoundPathItem") {
            for (var i = 0; i < item.pathItems.length; i++) {
                if (item.pathItems[i].clipping) return true;
            }
        }
        return false;
    }

    function localizar(grupo) {
        // Nunca deduzir a máscara pela ordem dos objetos.
        var mascara = null;
        for (var i = 0; i < grupo.pageItems.length; i++) {
            var item = grupo.pageItems[i];
            if (item.parent !== grupo || !ehMascara(item)) continue;
            if (mascara) return null;
            mascara = item;
        }
        return mascara;
    }

    var grupos = app.activeDocument.groupItems;
    var alvos = [];
    var removidas = 0;
    var avisos = 0;
    var i;
    for (i = grupos.length - 1; i >= 0; i--) {
        if (grupos[i].clipped) alvos.push(grupos[i]);
    }
    if (!alvos.length) {
        alert("Nenhuma máscara de recorte encontrada.");
        return;
    }
    if (!confirm("Grupos com recorte: " + alvos.length +
        ".\nLiberar os recortes e apagar os caminhos de máscara em todo o documento, inclusive em camadas ocultas ou bloqueadas?\nA arte será preservada.")) return;

    function alterar(objeto, chave, valor, restaurar) {
        if (objeto[chave] === valor) return;
        restaurar.push([objeto, chave, objeto[chave]]);
        objeto[chave] = valor;
    }

    function remover(grupo) {
        var mascara = localizar(grupo);
        if (!mascara) return;
        var cadeia = [];
        var restaurar = [];
        var atual = mascara;
        while (atual.typename !== "Document") {
            cadeia.push(atual);
            atual = atual.parent;
        }
        try {
            for (var j = cadeia.length - 1; j >= 0; j--) {
                atual = cadeia[j];
                alterar(atual, "locked", false, restaurar);
                if (atual.typename === "Layer") alterar(atual, "visible", true, restaurar);
                else alterar(atual, "hidden", false, restaurar);
            }
            grupo.clipped = false;
            try {
                mascara.remove();
                removidas++;
            } catch (erro) {
                grupo.clipped = true;
                throw erro;
            }
        } finally {
            while (restaurar.length) {
                var estado = restaurar.pop();
                if (estado[0] === mascara && !grupo.clipped) continue;
                try { estado[0][estado[1]] = estado[2]; }
                catch (falha) { avisos++; }
            }
        }
    }

    for (i = 0; i < alvos.length; i++) {
        try { remover(alvos[i]); }
        catch (erro) { /* Continuar nos demais grupos e informar o total abaixo. */ }
    }
    alert("Máscaras removidas: " + removidas +
        "\nRecortes não processados: " + (alvos.length - removidas) +
        (avisos ? "\nFalhas ao restaurar bloqueio ou visibilidade: " + avisos : ""));
}());
