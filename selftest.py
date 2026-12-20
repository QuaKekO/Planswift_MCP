import asyncio, json, sys
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

async def main():
    params = StdioServerParameters(command=sys.executable, args=["server.py"])
    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()
            tools = await s.list_tools()
            print("tools:", [t.name for t in tools.tools])
            async def call(n, **a):
                res = await s.call_tool(n, a)
                txt = res.content[0].text if res.content else ""
                print(f"\n## {n} {a}\n{txt[:900]}{'...' if len(txt)>900 else ''}  [error={res.isError}]")
                return txt
            await call("planswift_status")
            await call("list_jobs")
            await call("list_pages")
            await call("list_takeoff_items", max_depth=1)
            await call("get_job_total", property_name="Qty", item_type="Area")
            await call("export_takeoff_xlsx")
            # write test on a scratch item, then clean up
            t = "\\Storages\\Local\\Jobs\\Sample Plan\\Takeoff"
            c = json.loads(await call("create_item", parent_path=t, item_type="Count", name="MCP TEST ITEM"))
            await call("set_property", path=c["path"], property_name="Name", value="MCP TEST RENAMED")
            await call("get_property", path=c["path"], property_name="Name")
            await call("delete_item", path=c["path"])
            await call("delete_item", path=c["path"], confirm=True)
            await call("list_takeoff_items", max_depth=1)
asyncio.run(main())
