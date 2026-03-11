COMO ACESSAR NA REDE DA CLÍNICA (LAN)

1) No PC que vai "hospedar" o sistema (PC servidor), rode normalmente:
   - Windows: python run.py
   - (ou o comando que você já usa para iniciar)

2) Descubra o IP do PC servidor:
   - Abra o Prompt de Comando e rode: ipconfig
   - Procure por "IPv4" (exemplo: 192.168.0.10)

3) Nos outros computadores da MESMA rede (mesmo roteador/Wi‑Fi), abra o navegador e acesse:
   http://192.168.0.10:5000

4) Se não abrir:
   - Libere a porta 5000 no Firewall do Windows (Entrada).
   - Garanta que os PCs estão na mesma rede.
   - Confirme que o IP não mudou (ideal: fixar IP no roteador para o PC servidor).

DICA (opcional):
- Para o run.py abrir o navegador já com o IP da rede, você pode iniciar assim:
  set LAN_IP=192.168.0.10
  python run.py
