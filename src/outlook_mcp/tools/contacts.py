"""Contacts and people search."""

from __future__ import annotations

from mcp.server.mcpserver import Context

from outlook_mcp.client import GraphError
from outlook_mcp.tools._common import Registrar, clamp, gid, graph_from, odata_str, parse_address

CONTACT_FIELDS = ("id,displayName,givenName,surname,emailAddresses,businessPhones,mobilePhone,"
                  "companyName,jobTitle,department")


def register(t: Registrar) -> None:
    @t.read
    async def find_people(ctx: Context, query: str, limit: int = 10) -> list[dict]:
        """Look up people by name or email: your contacts, colleagues in the company directory
        and people you communicate with, ranked by relevance. Use it to get an email address."""
        if not query.strip():
            raise GraphError("query must not be empty")
        g = graph_from(ctx)
        people = await g.get_list(
            g.mb("/people"),
            {"$search": f'"{query.replace(chr(34), "")}"',
             "$select": "displayName,scoredEmailAddresses,jobTitle,department,companyName,"
                        "officeLocation,phones"},
            limit=clamp(limit, hi=50),
        )
        out = []
        for p in people:
            p = dict(p)
            p["emails"] = [e.get("address") for e in p.pop("scoredEmailAddresses", None) or []]
            p["phones"] = [ph.get("number") for ph in p.get("phones") or []]
            out.append(p)
        return out

    @t.read
    async def list_contacts(ctx: Context, query: str = "", limit: int = 50) -> list[dict]:
        """Your saved Outlook contacts; `query` matches the start of the name or email."""
        g = graph_from(ctx)
        params = {"$select": CONTACT_FIELDS}
        if query.strip():
            q = odata_str(query.strip())
            params["$filter"] = (f"startswith(displayName,{q}) or startswith(givenName,{q}) or "
                                 f"startswith(surname,{q}) or "
                                 f"emailAddresses/any(a:startswith(a/address,{q}))")
        else:
            params["$orderby"] = "displayName"
        return await g.get_list(g.mb("/contacts"), params, limit=clamp(limit, hi=200))

    @t.write
    async def create_contact(
        ctx: Context, display_name: str, email: str = "", mobile_phone: str = "",
        business_phone: str = "", company: str = "", job_title: str = "",
    ) -> dict:
        """Save a new Outlook contact."""
        g = graph_from(ctx)
        c: dict = {"displayName": display_name}
        if email:
            c["emailAddresses"] = [{**parse_address(email)["emailAddress"], "name": display_name}]
        if mobile_phone:
            c["mobilePhone"] = mobile_phone
        if business_phone:
            c["businessPhones"] = [business_phone]
        if company:
            c["companyName"] = company
        if job_title:
            c["jobTitle"] = job_title
        r = await g.post(g.mb("/contacts"), c)
        return {"id": r.get("id"), "displayName": r.get("displayName")}

    @t.destructive
    async def delete_contact(ctx: Context, contact_id: str) -> dict:
        """Delete a saved contact."""
        g = graph_from(ctx)
        await g.delete(g.mb(f"/contacts/{gid(contact_id, 'contact_id')}"))
        return {"id": contact_id, "status": "deleted"}
