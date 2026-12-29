"""Llama herramientas de civil3d_mcp.py a través de un cliente MCP real (STDIO).

Uso (con Civil 3D abierto y un dibujo activo):
  .venv\\Scripts\\python.exe probar.py                -> lista las herramientas
  .venv\\Scripts\\python.exe probar.py info_dibujo
  .venv\\Scripts\\python.exe probar.py superficies "{\\"nombre\\": \\"Terreno\\"}"
"""
import asyncio
import json
import sys
from pathlib import Path

from fastmcp import Client
from fastmcp.client.transports import StdioTransport

AQUI = Path(__file__).parent


async def main():
    servidor = "civil3d_mcp.py"
    if len(sys.argv) > 1 and sys.argv[1].endswith(".py"):  # p. ej. probar.py civil3d_mcp.py info_dibujo
        servidor = sys.argv.pop(1)
    transporte = StdioTransport(command=sys.executable, args=[str(AQUI / servidor)], cwd=str(AQUI))
    async with Client(transporte, timeout=600) as cliente:
        if len(sys.argv) < 2:
            for h in await cliente.list_tools():
                print(f"- {h.name}: {h.description.splitlines()[0]}")
            return
        args = json.loads(sys.argv[2]) if len(sys.argv) > 2 else {}
        res = await cliente.call_tool(sys.argv[1], args, raise_on_error=False)
        for bloque in res.content:
            print(getattr(bloque, "text", bloque))
        if res.is_error:
            sys.exit(1)


if __name__ == "__main__":
    asyncio.run(main())
