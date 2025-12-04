from __future__ import annotations

import os
import sys

from config import get_transport_config
from config import setup_logging
from dotenv import load_dotenv
from mcp_instance import mcp

# Load environment variables from .env file
load_dotenv()

# Set required environment variable for FastMCP
os.environ.setdefault(
    'FASTMCP_LOG_LEVEL',
    os.getenv('FASTMCP_LOG_LEVEL', 'INFO'),
)

# Import mcp instance first (prevents circular imports)

# 載入所有工具模組（工具自行從 mcp.tool 裝飾器註冊）


def run_server():
    """Run the Word Automation MCP Server with configurable transport."""
    # Get transport configuration
    config = get_transport_config()

    # Setup logging
    setup_logging(config['debug'])

    # Print startup information
    transport_type = config['transport']
    print(
        f'Starting Word Automation MCP Server '
        f'with {transport_type} transport...',
    )

    if config['debug']:
        print(f'Configuration: {config}')

    try:
        if transport_type == 'stdio':
            # Run with stdio transport (default, backward compatible)
            print('Server running on stdio transport')
            mcp.run(transport='stdio')

        elif transport_type == 'streamable-http':
            # Run with streamable HTTP transport
            url = (
                f"http://{config['host']}:" f"{config['port']}{config['path']}"
            )
            print(
                f'Server running on streamable-http transport at {url}',
            )
            mcp.run(
                transport='streamable-http',
                host=config['host'],
                port=config['port'],
                path=config['path'],
                stateless_http=config['stateless_http'],
            )

        elif transport_type == 'sse':
            # Run with SSE transport
            url = (
                f"http://{config['host']}:"
                f"{config['port']}{config['sse_path']}"
            )
            print(
                f'Server running on SSE transport at {url}',
            )
            mcp.run(
                transport='sse',
                host=config['host'],
                port=config['port'],
                path=config['sse_path'],
            )

    except KeyboardInterrupt:
        print('\nShutting down server...')
    except Exception as e:
        print(f'Error starting server: {e}')
        if config['debug']:
            import traceback

            traceback.print_exc()
        sys.exit(1)


def main():
    """Main entry point for the server."""
    run_server()


if __name__ == '__main__':
    main()
