
from idp_engine import IDP, model_check, model_expand
from time import perf_counter

inicio = perf_counter()

print("Carregando o modelo...", flush=True)

kb = IDP.from_file("TCCRestricoesZ3.idp")
T, S = kb.get_blocks(["T", "S"])
print("Verificando satisfatibilidade...", flush=True)
resultado = model_check(T, S)
print(f"Resultado: {resultado}", flush=True)
if str(resultado).strip().lower() == "sat":
    print("Buscando uma alocacao valida...", flush=True)
    for modelo in model_expand(T, S, max=1, timeout_seconds=0):
        print(modelo, flush=True)
elif str(resultado).strip().lower() == "unsat":
    print("Nao existe solucao para as restricoes atuais.", flush=True)
else:
    print("O solver nao conseguiu determinar a satisfatibilidade.", flush=True)
tempo = perf_counter() - inicio
print(f"Tempo de execucao: {tempo:.2f} segundos")
