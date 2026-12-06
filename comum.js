const esc = s => String(s ?? '').replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';');
const dinheiro = v => Number(v).toLocaleString('pt-BR', {style:'currency', currency:'BRL'});
const mesAtual = () => new Intl.DateTimeFormat('en-CA', {timeZone:'America/Sao_Paulo', year:'numeric', month:'2-digit'}).format(new Date()).slice(0,7);
