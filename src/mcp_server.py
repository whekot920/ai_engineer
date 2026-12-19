from mcp.server.mcpserver import MCPServer
from catalog import query_price, query_stock, find_products
from dify_client import ask_knowledge

server = MCPServer("xingchen")
for func in (query_stock, query_price, find_products, ask_knowledge):
    server.tool()(func)

if __name__ == "__main__":
    server.run(transport="stdio")
