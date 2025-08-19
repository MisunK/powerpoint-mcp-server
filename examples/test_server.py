#!/usr/bin/env python3
"""
Simple test script to verify PowerPoint MCP Server functionality
Run this after setting up the server to ensure everything works correctly.
"""

import requests
import json
import time
import os

SERVER_URL = "http://localhost:8000"

def test_server():
    """Test the PowerPoint MCP server functionality"""
    print("Testing PowerPoint MCP Server...")
    print("=" * 50)
    
    # Test 1: Create a presentation
    print("\n1. Testing create_presentation...")
    response = requests.post(f"{SERVER_URL}/tools/create_presentation", 
                           json={"filename": "test_presentation.pptx"})
    if response.status_code == 200:
        print("✓ Presentation created successfully")
    else:
        print(f"✗ Failed to create presentation: {response.text}")
        return
    
    # Test 2: Add a slide
    print("\n2. Testing add_slide...")
    response = requests.post(f"{SERVER_URL}/tools/add_slide", 
                           json={
                               "filename": "test_presentation.pptx",
                               "title": "Test Slide",
                               "content": "This is a test slide created by the MCP server"
                           })
    if response.status_code == 200:
        print("✓ Slide added successfully")
    else:
        print(f"✗ Failed to add slide: {response.text}")
    
    # Test 3: Add a text box
    print("\n3. Testing add_text_box...")
    response = requests.post(f"{SERVER_URL}/tools/add_text_box", 
                           json={
                               "filename": "test_presentation.pptx",
                               "slide_number": 1,
                               "text": "Additional text content",
                               "left": 2.0,
                               "top": 4.0,
                               "width": 4.0,
                               "height": 1.0
                           })
    if response.status_code == 200:
        print("✓ Text box added successfully")
    else:
        print(f"✗ Failed to add text box: {response.text}")
    
    # Test 4: Read presentation info
    print("\n4. Testing read_presentation_info...")
    response = requests.post(f"{SERVER_URL}/tools/read_presentation_info", 
                           json={"filename": "test_presentation.pptx"})
    if response.status_code == 200:
        print("✓ Presentation info retrieved successfully")
        print("Preview:", response.json()[:200] + "..." if len(response.text) > 200 else response.text)
    else:
        print(f"✗ Failed to read presentation info: {response.text}")
    
    # Test 5: Extract text
    print("\n5. Testing extract_text...")
    response = requests.post(f"{SERVER_URL}/tools/extract_text", 
                           json={"filename": "test_presentation.pptx"})
    if response.status_code == 200:
        print("✓ Text extraction successful")
        print("Extracted text preview:", response.text[:100] + "..." if len(response.text) > 100 else response.text)
    else:
        print(f"✗ Failed to extract text: {response.text}")
    
    # Cleanup
    if os.path.exists("test_presentation.pptx"):
        os.remove("test_presentation.pptx")
        print("\n✓ Test file cleaned up")
    
    print("\n" + "=" * 50)
    print("Test completed! If all tests passed, your server is working correctly.")

def wait_for_server():
    """Wait for the server to start"""
    print("Waiting for server to start...")
    for i in range(30):  # Wait up to 30 seconds
        try:
            response = requests.get(f"{SERVER_URL}/health", timeout=1)
            if response.status_code == 200:
                print("✓ Server is running")
                return True
        except requests.ConnectionError:
            pass
        time.sleep(1)
        if i % 5 == 0:
            print(f"Still waiting... ({i}s)")
    
    print("✗ Server did not start within 30 seconds")
    return False

if __name__ == "__main__":
    print("PowerPoint MCP Server Test")
    print("Make sure the server is running in HTTP mode:")
    print("python pptx_mcp_server.py")
    print()
    
    input("Press Enter when the server is running...")
    
    if wait_for_server():
        test_server()
    else:
        print("Please start the server and try again")
