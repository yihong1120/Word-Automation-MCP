from __future__ import annotations

import logging
import os
from dataclasses import dataclass
from pathlib import Path


@dataclass
class WordConfig:
    # 根目錄：LLM 給的路徑可以是相對路徑，會掛在這裡
    base_dir: Path = Path.cwd() / 'documents'

    # 是否顯示 Word 視窗（除錯時可以開 True，看 Word 在幹嘛）
    visible: bool = False

    # 開啟文件時預設 ReadOnly？
    read_only: bool = False


CONFIG = WordConfig()


def get_transport_config():
    """
    Get transport configuration from environment variables.

    Returns:
        dict: Transport configuration with type, host, port, and other settings
    """
    # Default configuration
    config = {
        'transport': 'streamable-http',
        'host': '0.0.0.0',
        'port': 9000,
        'path': '/mcp',
        'sse_path': '/sse',
        'stateless_http': True,
        'debug': False,
    }

    # Override with environment variables if provided
    transport = os.getenv('MCP_TRANSPORT', 'stdio').lower()

    # Validate transport type
    valid_transports = ['stdio', 'streamable-http', 'sse']
    if transport not in valid_transports:
        print(
            f"Warning: Invalid transport '{transport}'. "
            f"Falling back to 'stdio'.",
        )
        transport = 'stdio'

    config['transport'] = transport
    config['host'] = os.getenv('MCP_HOST', config['host'])

    # Use PORT from Render/cloud if available,
    # otherwise fall back to MCP_PORT or default
    config['port'] = int(
        os.getenv('PORT', os.getenv('MCP_PORT', config['port'])),
    )
    config['path'] = os.getenv('MCP_PATH', config['path'])
    config['sse_path'] = os.getenv('MCP_SSE_PATH', config['sse_path'])

    # Stateless HTTP mode (for streamable-http transport)
    config['stateless_http'] = os.getenv(
        'MCP_STATELESS_HTTP',
        'true',
    ).lower() in ('1', 'true', 'yes')

    # Debug mode
    config['debug'] = os.getenv(
        'MCP_DEBUG',
        '',
    ).lower() in ('1', 'true', 'yes')

    return config


def setup_logging(debug_mode):
    """
    Setup logging based on debug mode.

    Args:
        debug_mode (bool): Whether to enable debug logging
    """
    if debug_mode:
        logging.basicConfig(
            level=logging.DEBUG,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        )
        print('Debug logging enabled')
    else:
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
        )
