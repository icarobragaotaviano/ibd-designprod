const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const script = fs.readFileSync(__dirname + '/../apps/illustrator/scripts/remover-mascaras.jsx', 'utf8')
  .replace(/^#target .+$/m, '');

function executar(doc, aceitar = true) {
  const mensagens = [];
  vm.runInNewContext(script, {
    app: { documents: doc ? [doc] : [], activeDocument: doc },
    confirm: () => aceitar,
    alert: texto => mensagens.push(texto)
  });
  return mensagens.join('\n');
}

const doc = { typename: 'Document', groupItems: [] };
assert.match(executar(), /Abra um documento/);
assert.match(executar(doc), /Nenhuma/);
const camada = { typename: 'Layer', parent: doc, locked: true, visible: false };
function grupo(parent) {
  const g = { typename: 'GroupItem', parent, clipped: true, pageItems: [], hidden: false, locked: false };
  doc.groupItems.push(g);
  if (parent.pageItems) parent.pageItems.push(g);
  return g;
}
function caminho(parent, dados) {
  const item = {
    typename: 'PathItem', parent, hidden: false, locked: false,
    remove() {
      if (camada.locked || !camada.visible || this.locked || parent.clipped) throw Error('Bloqueado');
      parent.pageItems.splice(parent.pageItems.indexOf(this), 1);
    },
    ...dados
  };
  parent.pageItems.push(item);
  return item;
}

const externo = grupo(camada);
const interno = grupo(externo);
const arte = caminho(interno, { clipping: false });
caminho(interno, { clipping: true, locked: true });
caminho(externo, { typename: 'CompoundPathItem', pathItems: [{ clipping: false }, { clipping: true }] });
const desconhecido = grupo(camada);
const original = caminho(desconhecido, { clipping: false });
const falha = grupo(camada);
const protegido = caminho(falha, { clipping: true, hidden: true, remove() { throw Error('Protegido'); } });
executar(doc, false);
assert.equal(interno.pageItems.length, 2);
assert.equal(externo.clipped, true);
assert.match(executar(doc), /removidas: 2\nRecortes não processados: 2/);
assert.deepEqual(externo.pageItems, [interno]);
assert.deepEqual(interno.pageItems, [arte]);
assert.equal(interno.clipped, false);
assert.equal(externo.clipped, false);
assert.equal(desconhecido.clipped, true);
assert.equal(desconhecido.pageItems[0], original);
assert.equal(falha.clipped, true);
assert.equal(protegido.hidden, true);
assert.equal(camada.locked, true);
assert.equal(camada.visible, false);
console.log('Remoção de máscaras no Illustrator simulado aprovada.');
